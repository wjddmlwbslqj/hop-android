use crate::drive::{read_response_bytes, HTTP_TIMEOUT_SECS, USER_AGENT};
use serde::Deserialize;
use std::collections::HashMap;
use std::net::{IpAddr, Ipv4Addr, Ipv6Addr, SocketAddr};
use std::sync::{Mutex, OnceLock};
use std::time::{Duration, Instant};
use ureq::config::{Config, IpFamily};
use ureq::http::uri::Scheme;
use ureq::http::Uri;
use ureq::unversioned::resolver::{DefaultResolver, ResolvedSocketAddrs, Resolver};
use ureq::unversioned::transport::{DefaultConnector, NextTimeout};
use ureq::Error;

const DOH_TIMEOUT: Duration = Duration::from_secs(5);
const DOH_CONNECT_TIMEOUT: Duration = Duration::from_secs(3);
const DOH_CACHE_TTL: Duration = Duration::from_secs(60);
const DOH_CACHE_MAX_ENTRIES: usize = 64;
const MAX_DOH_RESPONSE_BYTES: usize = 64 * 1024;
const MAX_RESOLVED_ADDRS: usize = 16;

const LOCAL_SUFFIXES: &[&str] = &[
    ".local",
    ".localhost",
    ".lan",
    ".home",
    ".home.arpa",
    ".internal",
    ".localdomain",
    ".corp",
    ".ts.net",
    ".invalid",
    ".test",
];

type DohCacheMap = HashMap<String, (Instant, Vec<IpAddr>)>;

static DOH_CACHE: OnceLock<Mutex<DohCacheMap>> = OnceLock::new();

#[derive(Debug, Deserialize)]
struct DohAnswer {
    #[serde(rename = "type")]
    rr_type: Option<u16>,
    data: Option<String>,
}

#[derive(Debug, Deserialize)]
struct DohResponse {
    #[serde(rename = "Status")]
    status: Option<u32>,
    #[serde(rename = "Answer")]
    answer: Option<Vec<DohAnswer>>,
}

#[derive(Debug, Default)]
pub struct DriveResolver {
    #[cfg(test)]
    test_doh_endpoints: Option<Vec<(String, &'static str)>>,
    #[cfg(test)]
    force_primary_fail: bool,
}

pub fn build_http_agent() -> ureq::Agent {
    let config = Config::builder()
        .timeout_global(Some(Duration::from_secs(HTTP_TIMEOUT_SECS)))
        .http_status_as_error(false)
        .allow_non_standard_methods(true)
        .user_agent(USER_AGENT)
        .build();
    ureq::Agent::with_parts(config, DefaultConnector::default(), DriveResolver::default())
}

fn is_retryable_dns_error(err: &Error) -> bool {
    matches!(err, Error::HostNotFound | Error::Io(_))
}

fn is_public_doh_candidate(host: &str) -> bool {
    let clean = host.trim().trim_end_matches('.').to_ascii_lowercase();
    if clean.is_empty() || clean.len() > 253 || !clean.contains('.') {
        return false;
    }
    if clean.parse::<IpAddr>().is_ok() {
        return false;
    }
    if !clean
        .bytes()
        .all(|b| b.is_ascii_alphanumeric() || b == b'-' || b == b'.')
    {
        return false;
    }
    !LOCAL_SUFFIXES.iter().any(|suffix| clean.ends_with(suffix))
}

fn parse_doh_ips(bytes: &[u8]) -> Vec<IpAddr> {
    let Ok(parsed) = serde_json::from_slice::<DohResponse>(bytes) else {
        return Vec::new();
    };
    if parsed.status.unwrap_or(0) != 0 {
        return Vec::new();
    }
    let mut ips = Vec::new();
    for ans in parsed.answer.unwrap_or_default() {
        let Some(data) = ans.data.as_deref() else {
            continue;
        };
        let ip = match ans.rr_type {
            Some(1) => data.trim().parse::<Ipv4Addr>().ok().map(IpAddr::V4),
            Some(28) => data.trim().parse::<Ipv6Addr>().ok().map(IpAddr::V6),
            _ => None,
        };
        if let Some(ip) = ip {
            if !ips.contains(&ip) {
                ips.push(ip);
            }
        }
    }
    ips
}

fn query_doh_endpoint(endpoint: &str, host: &str, rr_type: &str) -> Vec<IpAddr> {
    let config = Config::builder()
        .timeout_global(Some(DOH_TIMEOUT))
        .timeout_connect(Some(DOH_CONNECT_TIMEOUT))
        .http_status_as_error(false)
        .user_agent(USER_AGENT)
        .build();
    let agent = ureq::Agent::new_with_config(config);
    let url = format!("{endpoint}?name={host}&type={rr_type}");
    let Ok(mut resp) = agent
        .get(&url)
        .header("Accept", "application/dns-json")
        .call()
    else {
        return Vec::new();
    };
    if !(200..300).contains(&resp.status().as_u16()) {
        return Vec::new();
    }
    let Ok(bytes) = read_response_bytes(&mut resp, MAX_DOH_RESPONSE_BYTES) else {
        return Vec::new();
    };
    parse_doh_ips(&bytes)
}

fn cache_get(host_key: &str) -> Option<Vec<IpAddr>> {
    let cache = DOH_CACHE.get_or_init(|| Mutex::new(HashMap::new()));
    let mut map = cache.lock().ok()?;
    let now = Instant::now();
    match map.get(host_key) {
        Some((expires_at, ips)) if *expires_at > now => Some(ips.clone()),
        Some(_) => {
            map.remove(host_key);
            None
        }
        None => None,
    }
}

fn cache_put(host_key: String, ips: Vec<IpAddr>) {
    let cache = DOH_CACHE.get_or_init(|| Mutex::new(HashMap::new()));
    let Ok(mut map) = cache.lock() else {
        return;
    };
    let now = Instant::now();
    if map.len() >= DOH_CACHE_MAX_ENTRIES {
        map.retain(|_, (expires_at, _)| *expires_at > now);
        if map.len() >= DOH_CACHE_MAX_ENTRIES {
            if let Some(oldest_key) = map
                .iter()
                .min_by_key(|(_, (expires_at, _))| *expires_at)
                .map(|(k, _)| k.clone())
            {
                map.remove(&oldest_key);
            }
        }
    }
    map.insert(host_key, (now + DOH_CACHE_TTL, ips));
}

impl DriveResolver {
    fn doh_endpoints(&self, ip_family: IpFamily) -> Vec<(String, &'static str)> {
        #[cfg(test)]
        if let Some(ref custom) = self.test_doh_endpoints {
            return custom.clone();
        }
        #[cfg(target_os = "android")]
        {
            const IPV4: &[(&str, &str)] = &[
                ("https://1.1.1.1/dns-query", "A"),
                ("https://8.8.8.8/resolve", "A"),
            ];
            const IPV6: &[(&str, &str)] = &[
                ("https://[2606:4700:4700::1111]/dns-query", "AAAA"),
                ("https://[2001:4860:4860::8888]/resolve", "AAAA"),
            ];
            let selected = match ip_family {
                IpFamily::Any => [IPV4, IPV6].concat(),
                IpFamily::Ipv4Only => IPV4.to_vec(),
                IpFamily::Ipv6Only => IPV6.to_vec(),
            };
            selected
                .into_iter()
                .map(|(u, t)| (u.to_string(), t))
                .collect()
        }
        #[cfg(not(target_os = "android"))]
        {
            let _ = ip_family;
            Vec::new()
        }
    }

    fn pack_socket_addrs(
        &self,
        ips: &[IpAddr],
        port: u16,
        ip_family: IpFamily,
    ) -> Option<ResolvedSocketAddrs> {
        let mut addrs = self.empty();
        for addr in ip_family
            .keep_wanted(ips.iter().copied().map(|ip| SocketAddr::new(ip, port)))
            .take(MAX_RESOLVED_ADDRS)
        {
            addrs.push(addr);
        }
        (!addrs.is_empty()).then_some(addrs)
    }
}

impl Resolver for DriveResolver {
    fn resolve(
        &self,
        uri: &Uri,
        config: &Config,
        timeout: NextTimeout,
    ) -> Result<ResolvedSocketAddrs, Error> {
        #[cfg(test)]
        let forced_fail = self.force_primary_fail;
        #[cfg(not(test))]
        let forced_fail = false;

        let primary_err = if forced_fail {
            Error::HostNotFound
        } else {
            match DefaultResolver::default().resolve(uri, config, timeout) {
                Ok(addrs) => return Ok(addrs),
                Err(err) if is_retryable_dns_error(&err) => err,
                Err(err) => return Err(err),
            }
        };

        let default_port = match uri.scheme() {
            Some(s) if *s == Scheme::HTTP => 80,
            Some(s) if *s == Scheme::HTTPS => 443,
            _ => return Err(primary_err),
        };
        let Some(authority) = uri.authority() else {
            return Err(primary_err);
        };
        let port = authority.port_u16().unwrap_or(default_port);
        let raw_host = authority.host();
        let host = raw_host
            .strip_prefix('[')
            .and_then(|s| s.strip_suffix(']'))
            .unwrap_or(raw_host);
        if host.parse::<IpAddr>().is_ok() || host.eq_ignore_ascii_case("localhost") {
            return Err(primary_err);
        }

        #[cfg(target_os = "android")]
        for delay_ms in [350u64, 700u64] {
            std::thread::sleep(Duration::from_millis(delay_ms));
            if let Ok(addrs) = DefaultResolver::default().resolve(uri, config, timeout) {
                return Ok(addrs);
            }
        }

        if is_public_doh_candidate(host) {
            let host_key = host.trim().trim_end_matches('.').to_ascii_lowercase();
            let ip_family = config.ip_family();
            if let Some(cached) = cache_get(&host_key) {
                if let Some(addrs) = self.pack_socket_addrs(&cached, port, ip_family) {
                    return Ok(addrs);
                }
            }
            for (endpoint, rr_type) in self.doh_endpoints(ip_family) {
                let ips = query_doh_endpoint(&endpoint, &host_key, rr_type);
                if let Some(addrs) = self.pack_socket_addrs(&ips, port, ip_family) {
                    cache_put(host_key, ips);
                    return Ok(addrs);
                }
            }
        }

        Err(primary_err)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Read, Write};
    use std::net::TcpListener;
    use std::thread;

    #[test]
    fn filters_public_doh_candidates() {
        assert!(is_public_doh_candidate("oauth2.googleapis.com"));
        assert!(is_public_doh_candidate("www.googleapis.com."));
        assert!(is_public_doh_candidate("nas.example.com"));
        assert!(!is_public_doh_candidate("localhost"));
        assert!(!is_public_doh_candidate("127.0.0.1"));
        assert!(!is_public_doh_candidate("::1"));
        assert!(!is_public_doh_candidate("mynas.local"));
        assert!(!is_public_doh_candidate("box.ts.net"));
        assert!(!is_public_doh_candidate("foo.internal"));
        assert!(!is_public_doh_candidate("bad host"));
        assert!(!is_public_doh_candidate("singlelabel"));
    }

    #[test]
    fn parses_doh_json_answers_for_a_and_aaaa() {
        let mixed = br#"{"Status":0,"Answer":[{"type":5,"data":"alias.example."},{"type":1,"data":"1.2.3.4"},{"type":1,"data":"1.2.3.4"},{"type":28,"data":"2001:db8::1"}]}"#;
        let ips = parse_doh_ips(mixed);
        assert_eq!(
            ips,
            vec![
                IpAddr::V4(Ipv4Addr::new(1, 2, 3, 4)),
                IpAddr::V6("2001:db8::1".parse().unwrap()),
            ]
        );
        assert!(parse_doh_ips(br#"{"Status":3,"Answer":[{"type":1,"data":"1.2.3.4"}]}"#).is_empty());
        assert!(parse_doh_ips(b"not-json").is_empty());
    }

    #[test]
    fn resolver_falls_back_to_doh_endpoint_when_primary_dns_fails() {
        let doh_listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let doh_addr = doh_listener.local_addr().unwrap();
        let target_listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let target_addr = target_listener.local_addr().unwrap();

        let doh_thread = thread::spawn(move || {
            let (mut stream, _) = doh_listener.accept().unwrap();
            let mut buf = [0u8; 2048];
            let _ = stream.read(&mut buf);
            let body = r#"{"Status":0,"Answer":[{"type":1,"data":"127.0.0.1"}]}"#;
            let resp = format!(
                "HTTP/1.1 200 OK\r\nContent-Type: application/dns-json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{}",
                body.len(),
                body
            );
            stream.write_all(resp.as_bytes()).unwrap();
        });

        let target_thread = thread::spawn(move || {
            let (mut stream, _) = target_listener.accept().unwrap();
            let mut buf = [0u8; 2048];
            let _ = stream.read(&mut buf);
            stream
                .write_all(b"HTTP/1.1 200 OK\r\nContent-Type: text/plain\r\nContent-Length: 2\r\nConnection: close\r\n\r\nok")
                .unwrap();
        });

        let resolver = DriveResolver {
            test_doh_endpoints: Some(vec![(format!("http://{doh_addr}/dns-query"), "A")]),
            force_primary_fail: true,
        };
        let config = Config::builder().http_status_as_error(false).build();
        let agent = ureq::Agent::with_parts(config, DefaultConnector::default(), resolver);
        let url = format!("http://mock-oauth.example:{}/token", target_addr.port());
        let mut resp = agent.get(&url).call().unwrap();
        assert_eq!(resp.status().as_u16(), 200);
        let bytes = read_response_bytes(&mut resp, 1024).unwrap();
        assert_eq!(bytes, b"ok");

        doh_thread.join().unwrap();
        target_thread.join().unwrap();
    }
}
