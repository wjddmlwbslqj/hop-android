use crate::drive::store::{store_path, update_tokens_at, upsert_record_at, DriveMountRecord};
use crate::drive::{
    build_http_agent, google_drive, now_rfc3339_secs, onedrive, read_response_bytes,
    sanitize_error_message, unix_now_secs, DriveMountSummary, DriveOAuthPollResponse,
    DriveOAuthStartRequest, DriveOAuthStartResponse, DriveProviderKind, MAX_DRIVE_METADATA_BYTES,
};
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use base64::Engine as _;
use serde::Deserialize;
use sha2::{Digest, Sha256};
use std::collections::HashMap;
use std::io::{Read, Write};
use std::net::TcpListener;
use std::path::Path;
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::{Duration, Instant};
use tauri::AppHandle;
use url::Url;
use uuid::Uuid;

const GOOGLE_AUTH_URL: &str = "https://accounts.google.com/o/oauth2/v2/auth";
const GOOGLE_TOKEN_URL: &str = "https://oauth2.googleapis.com/token";
const GOOGLE_SCOPE: &str =
    "https://www.googleapis.com/auth/drive https://www.googleapis.com/auth/userinfo.email";

const ONEDRIVE_AUTH_URL: &str = "https://login.microsoftonline.com/common/oauth2/v2.0/authorize";
const ONEDRIVE_TOKEN_URL: &str = "https://login.microsoftonline.com/common/oauth2/v2.0/token";
const ONEDRIVE_SCOPE: &str = "Files.ReadWrite offline_access User.Read";
const CUSTOM_SCHEME_REDIRECT: &str = "net.golbin.hop://oauth/callback";
const OAUTH_STATIC_SUCCESS_HTML: &str = concat!(
    "<!doctype html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>HOP Drive</title></head>",
    "<body style=\"font-family:sans-serif;padding:32px;text-align:center\">",
    "<h2>HOP 인증 완료</h2><p>이 브라우저 창을 닫고 HOP 앱으로 돌아가세요.</p>",
    "<p style=\"margin-top:20px\"><a href=\"net.golbin.hop://oauth/callback?done=1\" style=\"display:inline-block;padding:10px 18px;border-radius:8px;background:#2563eb;color:#fff;text-decoration:none;font-weight:600\">HOP 앱으로 돌아가기</a></p>",
    "</body></html>"
);
const OAUTH_STATIC_ERROR_HTML: &str = concat!(
    "<!doctype html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>HOP Drive</title></head>",
    "<body style=\"font-family:sans-serif;padding:32px;text-align:center\">",
    "<h2>인증이 완료되지 않았습니다</h2><p>HOP 앱으로 돌아가 오류 내용을 확인해 주세요.</p>",
    "<p style=\"margin-top:20px\"><a href=\"net.golbin.hop://oauth/callback?done=1\" style=\"display:inline-block;padding:10px 18px;border-radius:8px;background:#2563eb;color:#fff;text-decoration:none;font-weight:600\">HOP 앱으로 돌아가기</a></p>",
    "</body></html>"
);

#[derive(Debug, Clone)]
pub enum OAuthSessionStatus {
    Pending,
    CodeReceived(String),
    Completed(DriveMountSummary),
    Failed(String),
    Cancelled,
}

#[derive(Debug, Clone)]
pub struct OAuthSession {
    pub kind: DriveProviderKind,
    pub mount_name: String,
    pub client_id: String,
    pub client_secret: Option<String>,
    pub root_folder_id: Option<String>,
    pub redirect_uri: String,
    pub code_verifier: String,
    pub state: String,
    pub status: OAuthSessionStatus,
}

#[derive(Clone, Default)]
pub struct DriveOAuthState {
    sessions: Arc<Mutex<HashMap<String, OAuthSession>>>,
}

#[derive(Debug, Deserialize)]
struct TokenEndpointResponse {
    access_token: Option<String>,
    refresh_token: Option<String>,
    expires_in: Option<u64>,
    error: Option<String>,
    error_description: Option<String>,
}

pub fn generate_pkce_pair() -> (String, String, String) {
    let mut entropy = [0u8; 32];
    entropy[..16].copy_from_slice(Uuid::new_v4().as_bytes());
    entropy[16..].copy_from_slice(Uuid::new_v4().as_bytes());
    let verifier = URL_SAFE_NO_PAD.encode(entropy);
    let challenge = URL_SAFE_NO_PAD.encode(Sha256::digest(verifier.as_bytes()));
    let state = format!("{}{}", Uuid::new_v4().simple(), Uuid::new_v4().simple());
    (verifier, challenge, state)
}

pub fn resolve_client_id(kind: DriveProviderKind, provided: Option<&str>) -> Result<String, String> {
    if let Some(id) = provided.map(str::trim).filter(|v| !v.is_empty()) {
        return Ok(id.to_string());
    }
    let env_id = match kind {
        DriveProviderKind::GoogleDrive => option_env!("HOP_GOOGLE_CLIENT_ID"),
        DriveProviderKind::OneDrive => option_env!("HOP_ONEDRIVE_CLIENT_ID"),
        DriveProviderKind::WebDav => None,
    };
    env_id
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .map(str::to_string)
        .ok_or_else(|| "OAuth Client ID가 필요합니다. Client ID를 입력하거나 직접 토큰 연결을 이용해 주세요.".to_string())
}

pub fn build_authorize_url(
    kind: DriveProviderKind,
    client_id: &str,
    redirect_uri: &str,
    code_challenge: &str,
    state: &str,
) -> Result<String, String> {
    let (base, scope, extra_google) = match kind {
        DriveProviderKind::GoogleDrive => (GOOGLE_AUTH_URL, GOOGLE_SCOPE, true),
        DriveProviderKind::OneDrive => (ONEDRIVE_AUTH_URL, ONEDRIVE_SCOPE, false),
        DriveProviderKind::WebDav => return Err("WebDAV는 OAuth 연결을 사용하지 않습니다.".to_string()),
    };
    let mut url = Url::parse(base).map_err(|_| "인증 URL 구성 실패".to_string())?;
    {
        let mut q = url.query_pairs_mut();
        q.append_pair("client_id", client_id)
            .append_pair("redirect_uri", redirect_uri)
            .append_pair("response_type", "code")
            .append_pair("scope", scope)
            .append_pair("code_challenge", code_challenge)
            .append_pair("code_challenge_method", "S256")
            .append_pair("state", state);
        if extra_google {
            q.append_pair("access_type", "offline").append_pair("prompt", "consent");
        }
    }
    Ok(url.into())
}

pub fn should_use_custom_scheme(kind: DriveProviderKind, requested: bool) -> bool {
    requested && kind != DriveProviderKind::GoogleDrive
}

pub fn start_oauth_flow(
    _app: &AppHandle,
    oauth_state: &DriveOAuthState,
    req: DriveOAuthStartRequest,
) -> Result<DriveOAuthStartResponse, String> {
    let client_id = resolve_client_id(req.kind, req.client_id.as_deref())?;
    let mount_name = req.name.trim();
    if mount_name.is_empty() {
        return Err("드라이브 표시 이름을 입력해 주세요.".to_string());
    }
    let (code_verifier, code_challenge, state_token) = generate_pkce_pair();
    let session_id = Uuid::new_v4().to_string();

    let (listener, redirect_uri) = if should_use_custom_scheme(req.kind, req.use_custom_scheme) {
        (None, CUSTOM_SCHEME_REDIRECT.to_string())
    } else {
        let listener = TcpListener::bind("127.0.0.1:0")
            .map_err(|e| format!("로컬 OAuth 콜백 포트 열기 실패: {e}"))?;
        let port = listener
            .local_addr()
            .map_err(|e| format!("로컬 OAuth 포트 조회 실패: {e}"))?
            .port();
        (Some(listener), format!("http://127.0.0.1:{port}/oauth/callback"))
    };

    let auth_url = build_authorize_url(
        req.kind,
        &client_id,
        &redirect_uri,
        &code_challenge,
        &state_token,
    )?;

    let session = OAuthSession {
        kind: req.kind,
        mount_name: mount_name.to_string(),
        client_id,
        client_secret: req.client_secret.map(|v| v.trim().to_string()).filter(|v| !v.is_empty()),
        root_folder_id: req.root_folder_id.map(|v| v.trim().to_string()).filter(|v| !v.is_empty()),
        redirect_uri: redirect_uri.clone(),
        code_verifier,
        state: state_token,
        status: OAuthSessionStatus::Pending,
    };

    {
        let mut map = oauth_state
            .sessions
            .lock()
            .map_err(|_| "OAuth 상태 잠금 실패".to_string())?;
        map.insert(session_id.clone(), session);
    }

    if let Some(listener) = listener {
        spawn_loopback_waiter(
            Arc::clone(&oauth_state.sessions),
            session_id.clone(),
            listener,
        );
    }

    #[cfg(not(any(target_os = "android", target_os = "ios")))]
    {
        let _ = open::that(&auth_url);
    }

    Ok(DriveOAuthStartResponse {
        session_id,
        auth_url,
        redirect_uri,
    })
}

pub fn poll_oauth_flow(oauth_state: &DriveOAuthState, session_id: &str) -> Result<DriveOAuthPollResponse, String> {
    let map = oauth_state
        .sessions
        .lock()
        .map_err(|_| "OAuth 상태 잠금 실패".to_string())?;
    let session = map
        .get(session_id)
        .ok_or_else(|| "OAuth 인증 세션을 찾을 수 없습니다.".to_string())?;
    Ok(match &session.status {
        OAuthSessionStatus::Pending => DriveOAuthPollResponse::Pending,
        OAuthSessionStatus::CodeReceived(callback_url) => DriveOAuthPollResponse::CodeReceived {
            callback_url: callback_url.clone(),
        },
        OAuthSessionStatus::Completed(mount) => DriveOAuthPollResponse::Completed {
            mount: mount.clone(),
        },
        OAuthSessionStatus::Failed(message) => DriveOAuthPollResponse::Failed {
            message: message.clone(),
        },
        OAuthSessionStatus::Cancelled => DriveOAuthPollResponse::Cancelled,
    })
}

pub fn cancel_oauth_flow(oauth_state: &DriveOAuthState, session_id: &str) -> Result<(), String> {
    let mut map = oauth_state
        .sessions
        .lock()
        .map_err(|_| "OAuth 상태 잠금 실패".to_string())?;
    if let Some(session) = map.get_mut(session_id) {
        if matches!(
            session.status,
            OAuthSessionStatus::Pending | OAuthSessionStatus::CodeReceived(_)
        ) {
            session.status = OAuthSessionStatus::Cancelled;
        }
    }
    Ok(())
}

pub fn complete_oauth_from_callback_url(
    app: &AppHandle,
    oauth_state: &DriveOAuthState,
    session_id: &str,
    callback_url: &str,
) -> Result<DriveMountSummary, String> {
    let data_path = store_path(app)?;
    let session_snapshot = {
        let map = oauth_state
            .sessions
            .lock()
            .map_err(|_| "OAuth 상태 잠금 실패".to_string())?;
        map.get(session_id)
            .cloned()
            .ok_or_else(|| "OAuth 인증 세션을 찾을 수 없습니다.".to_string())?
    };

    let result = exchange_and_save_mount(&data_path, &session_snapshot, callback_url, None);
    if let Ok(mut map) = oauth_state.sessions.lock() {
        if let Some(slot) = map.get_mut(session_id) {
            match &result {
                Ok(summary) => slot.status = OAuthSessionStatus::Completed(summary.clone()),
                Err(msg) => slot.status = OAuthSessionStatus::Failed(msg.clone()),
            }
        }
    }
    result
}

fn spawn_loopback_waiter(
    sessions: Arc<Mutex<HashMap<String, OAuthSession>>>,
    session_id: String,
    listener: TcpListener,
) {
    thread::spawn(move || {
        let _ = listener.set_nonblocking(true);
        let deadline = Instant::now() + Duration::from_secs(300);
        while Instant::now() < deadline {
            let is_pending = sessions
                .lock()
                .ok()
                .and_then(|m| m.get(&session_id).map(|s| matches!(s.status, OAuthSessionStatus::Pending)))
                .unwrap_or(false);
            if !is_pending {
                return;
            }
            match listener.accept() {
                Ok((mut stream, _)) => {
                    let _ = stream.set_read_timeout(Some(Duration::from_secs(5)));
                    let mut buf = [0u8; 16 * 1024];
                    let n = stream.read(&mut buf).unwrap_or(0);
                    if n == 0 {
                        continue;
                    }
                    let req = String::from_utf8_lossy(&buf[..n]);
                    let target = req.lines().next().and_then(|l| l.split_whitespace().nth(1)).unwrap_or("");
                    if !target.starts_with("/oauth/callback") {
                        let _ = stream.write_all(b"HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n");
                        continue;
                    }
                    let full_cb = format!("http://127.0.0.1{target}");
                    let expected_state = sessions
                        .lock()
                        .ok()
                        .and_then(|m| m.get(&session_id).map(|s| s.state.clone()));
                    let validation = match expected_state {
                        Some(state) => parse_oauth_callback_params(&full_cb, &state),
                        None => Err("OAuth 세션이 만료되었습니다.".to_string()),
                    };
                    let html = if validation.is_ok() {
                        OAUTH_STATIC_SUCCESS_HTML
                    } else {
                        OAUTH_STATIC_ERROR_HTML
                    };
                    let resp = format!(
                        "HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{}",
                        html.len(),
                        html
                    );
                    let _ = stream.write_all(resp.as_bytes());
                    if let Ok(mut map) = sessions.lock() {
                        if let Some(slot) = map.get_mut(&session_id) {
                            match validation {
                                Ok(_) => slot.status = OAuthSessionStatus::CodeReceived(full_cb),
                                Err(msg) => slot.status = OAuthSessionStatus::Failed(msg),
                            }
                        }
                    }
                    return;
                }
                Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                    thread::sleep(Duration::from_millis(80));
                }
                Err(_) => break,
            }
        }
        if let Ok(mut map) = sessions.lock() {
            if let Some(slot) = map.get_mut(&session_id) {
                if matches!(slot.status, OAuthSessionStatus::Pending) {
                    slot.status = OAuthSessionStatus::Failed("OAuth 인증 시간이 초과되었습니다.".to_string());
                }
            }
        }
    });
}

pub fn parse_oauth_callback_params(callback_url: &str, expected_state: &str) -> Result<String, String> {
    let parsed = Url::parse(callback_url.trim())
        .map_err(|_| "올바른 콜백 URL 형식이 아닙니다.".to_string())?;
    let mut code: Option<String> = None;
    let mut state: Option<String> = None;
    let mut err: Option<String> = None;
    let mut err_desc: Option<String> = None;
    for (k, v) in parsed.query_pairs() {
        match k.as_ref() {
            "code" => code = Some(v.into_owned()),
            "state" => state = Some(v.into_owned()),
            "error" => err = Some(v.into_owned()),
            "error_description" => err_desc = Some(v.into_owned()),
            _ => {}
        }
    }
    if let Some(err_code) = err {
        let msg = err_desc.unwrap_or(err_code);
        return Err(sanitize_error_message(&format!("OAuth 인증 거부됨: {msg}")));
    }
    if state.as_deref() != Some(expected_state) {
        return Err("OAuth 상태(state) 검증에 실패했습니다.".to_string());
    }
    code.filter(|c| !c.trim().is_empty())
        .ok_or_else(|| "콜백 URL에 인증 코드(code)가 없습니다.".to_string())
}

pub fn exchange_and_save_mount(
    store_file: &Path,
    session: &OAuthSession,
    callback_url: &str,
    token_url_override: Option<&str>,
) -> Result<DriveMountSummary, String> {
    let code = parse_oauth_callback_params(callback_url, &session.state)?;
    let token_url = token_url_override.unwrap_or(match session.kind {
        DriveProviderKind::GoogleDrive => GOOGLE_TOKEN_URL,
        DriveProviderKind::OneDrive => ONEDRIVE_TOKEN_URL,
        DriveProviderKind::WebDav => return Err("지원되지 않는 OAuth 공급자입니다.".to_string()),
    });
    let mut params = url::form_urlencoded::Serializer::new(String::new());
    params
        .append_pair("grant_type", "authorization_code")
        .append_pair("code", &code)
        .append_pair("redirect_uri", &session.redirect_uri)
        .append_pair("client_id", &session.client_id)
        .append_pair("code_verifier", &session.code_verifier);
    if let Some(secret) = session.client_secret.as_deref().filter(|s| !s.is_empty()) {
        params.append_pair("client_secret", secret);
    }
    let body = params.finish();
    let tok = post_token_form(token_url, &body)?;
    let access_token = tok
        .access_token
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "토큰 응답에 access_token이 없습니다.".to_string())?;
    let token_expires_at = tok.expires_in.map(|sec| unix_now_secs().saturating_add(sec));

    let mut record = DriveMountRecord {
        id: Uuid::new_v4().to_string(),
        kind: session.kind,
        name: session.mount_name.clone(),
        account_label: None,
        base_url: None,
        root_folder_id: session.root_folder_id.clone().or_else(|| Some("root".to_string())),
        username: None,
        password: None,
        access_token: Some(access_token),
        refresh_token: tok.refresh_token.filter(|v| !v.is_empty()),
        token_expires_at,
        client_id: Some(session.client_id.clone()),
        client_secret: session.client_secret.clone(),
        created_at: now_rfc3339_secs(),
        last_used_at: Some(now_rfc3339_secs()),
    };

    if token_url_override.is_none() {
        record.account_label = match record.kind {
            DriveProviderKind::GoogleDrive => google_drive::test_connection(&record).ok().flatten(),
            DriveProviderKind::OneDrive => onedrive::test_connection(&record).ok().flatten(),
            DriveProviderKind::WebDav => None,
        };
    }

    upsert_record_at(store_file, record)
}

pub fn ensure_fresh_access_token(
    store_file: &Path,
    record: DriveMountRecord,
) -> Result<DriveMountRecord, String> {
    let should_refresh = match (record.token_expires_at, record.refresh_token.as_deref()) {
        (Some(exp), Some(rt)) if !rt.is_empty() => unix_now_secs().saturating_add(60) >= exp,
        _ => false,
    };
    if !should_refresh {
        return Ok(record);
    }
    refresh_access_token_with_url(store_file, record, None)
}

pub fn force_refresh_access_token(
    store_file: &Path,
    record: DriveMountRecord,
) -> Result<DriveMountRecord, String> {
    refresh_access_token_with_url(store_file, record, None)
}

pub fn refresh_access_token_with_url(
    store_file: &Path,
    record: DriveMountRecord,
    token_url_override: Option<&str>,
) -> Result<DriveMountRecord, String> {
    let refresh_token = record
        .refresh_token
        .as_deref()
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "갱신 토큰(refresh_token)이 없어 다시 로그인해야 합니다.".to_string())?;
    let client_id = record
        .client_id
        .as_deref()
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "OAuth Client ID가 없어 토큰을 갱신할 수 없습니다.".to_string())?;
    let token_url = token_url_override.unwrap_or(match record.kind {
        DriveProviderKind::GoogleDrive => GOOGLE_TOKEN_URL,
        DriveProviderKind::OneDrive => ONEDRIVE_TOKEN_URL,
        DriveProviderKind::WebDav => return Ok(record),
    });
    let mut params = url::form_urlencoded::Serializer::new(String::new());
    params
        .append_pair("grant_type", "refresh_token")
        .append_pair("refresh_token", refresh_token)
        .append_pair("client_id", client_id);
    if let Some(secret) = record.client_secret.as_deref().filter(|s| !s.is_empty()) {
        params.append_pair("client_secret", secret);
    }
    let body = params.finish();
    let tok = post_token_form(token_url, &body)?;
    let new_access = tok
        .access_token
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "토큰 갱신 응답에 access_token이 없습니다.".to_string())?;
    let expires_at = tok.expires_in.map(|sec| unix_now_secs().saturating_add(sec));
    update_tokens_at(store_file, &record.id, new_access, tok.refresh_token, expires_at)
}

fn is_retryable_token_transport_error(err: &ureq::Error) -> bool {
    matches!(
        err,
        ureq::Error::Io(_) | ureq::Error::HostNotFound | ureq::Error::ConnectionFailed
    )
}

fn post_token_form_with_delays(
    token_url: &str,
    form_body: &str,
    retry_delays: &[Duration],
) -> Result<TokenEndpointResponse, String> {
    let agent = build_http_agent();
    let mut attempt = 0usize;
    let mut resp = loop {
        match agent
            .post(token_url)
            .header("Content-Type", "application/x-www-form-urlencoded")
            .send(form_body.as_bytes())
        {
            Ok(resp) => break resp,
            Err(err) if is_retryable_token_transport_error(&err) && attempt < retry_delays.len() => {
                thread::sleep(retry_delays[attempt]);
                attempt += 1;
            }
            Err(err) => {
                return Err(sanitize_error_message(&format!(
                    "OAuth 토큰 요청 실패: {err}"
                )));
            }
        }
    };
    let status = resp.status().as_u16();
    let bytes = read_response_bytes(&mut resp, MAX_DRIVE_METADATA_BYTES)?;
    let parsed: TokenEndpointResponse =
        serde_json::from_slice(&bytes).map_err(|e| format!("토큰 JSON 파싱 실패: {e}"))?;
    if !(200..300).contains(&status) || parsed.error.is_some() {
        let msg = parsed
            .error_description
            .or(parsed.error)
            .unwrap_or_else(|| format!("HTTP {status}"));
        return Err(sanitize_error_message(&format!("OAuth 토큰 교환 오류: {msg}")));
    }
    Ok(parsed)
}

fn post_token_form(token_url: &str, form_body: &str) -> Result<TokenEndpointResponse, String> {
    post_token_form_with_delays(
        token_url,
        form_body,
        &[
            Duration::from_millis(300),
            Duration::from_millis(600),
            Duration::from_millis(1200),
        ],
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use tempfile::TempDir;

    #[test]
    fn generates_valid_pkce_s256_and_authorize_url() {
        let (verifier, challenge, state) = generate_pkce_pair();
        assert!(verifier.len() >= 43);
        let expected_challenge = URL_SAFE_NO_PAD.encode(Sha256::digest(verifier.as_bytes()));
        assert_eq!(challenge, expected_challenge);

        let auth_url = build_authorize_url(
            DriveProviderKind::GoogleDrive,
            "my-client-id",
            "http://127.0.0.1:4321/oauth/callback",
            &challenge,
            &state,
        )
        .unwrap();
        assert!(auth_url.contains("code_challenge_method=S256"));
        assert!(auth_url.contains("access_type=offline"));
        assert!(auth_url.contains("my-client-id"));
    }

    #[test]
    fn rejects_mismatched_state_and_exchanges_refresh_tokens() {
        let wrong = parse_oauth_callback_params("http://127.0.0.1:9/oauth/callback?code=c1&state=wrong", "right");
        assert!(wrong.is_err());
        let ok = parse_oauth_callback_params("net.golbin.hop://oauth/callback?code=c1&state=right", "right").unwrap();
        assert_eq!(ok, "c1");

        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let handle = thread::spawn(move || {
            for i in 0..2 {
                let (mut stream, _) = listener.accept().unwrap();
                let mut buf = [0u8; 4096];
                let _ = stream.read(&mut buf);
                let body = if i == 0 {
                    r#"{"access_token":"acc-1","refresh_token":"ref-1","expires_in":3600}"#
                } else {
                    r#"{"access_token":"acc-2","expires_in":3600}"#
                };
                let resp = format!(
                    "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{}",
                    body.len(),
                    body
                );
                stream.write_all(resp.as_bytes()).unwrap();
            }
        });

        let tmp = TempDir::new().unwrap();
        let store_file = tmp.path().join("drive-mounts.json");
        let session = OAuthSession {
            kind: DriveProviderKind::OneDrive,
            mount_name: "원드라이브".to_string(),
            client_id: "cid".to_string(),
            client_secret: None,
            root_folder_id: None,
            redirect_uri: "http://127.0.0.1:1234/oauth/callback".to_string(),
            code_verifier: "verifier123".to_string(),
            state: "st1".to_string(),
            status: OAuthSessionStatus::Pending,
        };
        let token_endpoint = format!("http://{addr}/token");
        let summary = exchange_and_save_mount(
            &store_file,
            &session,
            "http://127.0.0.1:1234/oauth/callback?code=authcode&state=st1",
            Some(&token_endpoint),
        )
        .unwrap();
        assert!(summary.connected);
        assert!(summary.has_refresh_token);

        let rec = crate::drive::store::get_record_at(&store_file, &summary.id).unwrap();
        let refreshed = refresh_access_token_with_url(&store_file, rec, Some(&token_endpoint)).unwrap();
        assert_eq!(refreshed.access_token.as_deref(), Some("acc-2"));
        assert_eq!(refreshed.refresh_token.as_deref(), Some("ref-1"));
        handle.join().unwrap();
    }

    #[test]
    fn forces_loopback_for_google_drive_even_when_custom_scheme_requested() {
        assert!(!should_use_custom_scheme(DriveProviderKind::GoogleDrive, true));
        assert!(!should_use_custom_scheme(DriveProviderKind::GoogleDrive, false));
        assert!(should_use_custom_scheme(DriveProviderKind::OneDrive, true));
        assert!(!should_use_custom_scheme(DriveProviderKind::OneDrive, false));
    }

    #[test]
    fn loopback_waiter_ignores_empty_preconnect_and_non_callback_paths() {
        use std::net::TcpStream;

        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let sessions = Arc::new(Mutex::new(HashMap::new()));
        sessions.lock().unwrap().insert(
            "sess-1".to_string(),
            OAuthSession {
                kind: DriveProviderKind::GoogleDrive,
                mount_name: "GDrive".to_string(),
                client_id: "cid".to_string(),
                client_secret: None,
                root_folder_id: None,
                redirect_uri: format!("http://127.0.0.1:{}/oauth/callback", addr.port()),
                code_verifier: "verifier123".to_string(),
                state: "st1".to_string(),
                status: OAuthSessionStatus::Pending,
            },
        );
        spawn_loopback_waiter(Arc::clone(&sessions), "sess-1".to_string(), listener);

        // 1) Empty speculative TCP preconnect (0 bytes)
        drop(TcpStream::connect(addr).unwrap());

        // 2) Non-callback request (e.g. /favicon.ico) -> 404, session remains Pending
        let mut fav = TcpStream::connect(addr).unwrap();
        fav.write_all(b"GET /favicon.ico HTTP/1.1\r\nHost: 127.0.0.1\r\n\r\n").unwrap();
        let mut fav_resp = String::new();
        fav.read_to_string(&mut fav_resp).unwrap();
        assert!(fav_resp.starts_with("HTTP/1.1 404 Not Found"));
        assert!(matches!(
            sessions.lock().unwrap().get("sess-1").unwrap().status,
            OAuthSessionStatus::Pending
        ));

        // 3) Actual /oauth/callback request -> 200 OK with return-to-app deep-link
        let mut cb = TcpStream::connect(addr).unwrap();
        cb.write_all(b"GET /oauth/callback?error=access_denied&state=st1 HTTP/1.1\r\nHost: 127.0.0.1\r\n\r\n").unwrap();
        let mut cb_resp = String::new();
        cb.read_to_string(&mut cb_resp).unwrap();
        assert!(cb_resp.starts_with("HTTP/1.1 200 OK"));
        assert!(cb_resp.contains("net.golbin.hop://oauth/callback?done=1"));

        let deadline = Instant::now() + Duration::from_secs(2);
        loop {
            let status = sessions.lock().unwrap().get("sess-1").unwrap().status.clone();
            if matches!(status, OAuthSessionStatus::Failed(_)) {
                break;
            }
            assert!(Instant::now() < deadline, "waiter did not transition session status");
            thread::sleep(Duration::from_millis(20));
        }
    }

    #[test]
    fn loopback_waiter_records_code_received_without_network_exchange() {
        use std::net::TcpStream;

        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let oauth_state = DriveOAuthState::default();
        oauth_state.sessions.lock().unwrap().insert(
            "sess-ok".to_string(),
            OAuthSession {
                kind: DriveProviderKind::GoogleDrive,
                mount_name: "GDrive".to_string(),
                client_id: "cid".to_string(),
                client_secret: None,
                root_folder_id: None,
                redirect_uri: format!("http://127.0.0.1:{}/oauth/callback", addr.port()),
                code_verifier: "verifier123".to_string(),
                state: "st1".to_string(),
                status: OAuthSessionStatus::Pending,
            },
        );
        spawn_loopback_waiter(Arc::clone(&oauth_state.sessions), "sess-ok".to_string(), listener);

        let mut cb = TcpStream::connect(addr).unwrap();
        cb.write_all(b"GET /oauth/callback?code=auth-xyz&state=st1 HTTP/1.1\r\nHost: 127.0.0.1\r\n\r\n").unwrap();
        let mut cb_resp = String::new();
        cb.read_to_string(&mut cb_resp).unwrap();
        assert!(cb_resp.starts_with("HTTP/1.1 200 OK"));
        assert!(cb_resp.contains("HOP 인증 완료"));
        assert!(cb_resp.contains("net.golbin.hop://oauth/callback?done=1"));

        let deadline = Instant::now() + Duration::from_secs(2);
        loop {
            match poll_oauth_flow(&oauth_state, "sess-ok").unwrap() {
                DriveOAuthPollResponse::CodeReceived { callback_url } => {
                    assert!(callback_url.contains("code=auth-xyz&state=st1"));
                    break;
                }
                DriveOAuthPollResponse::Pending if Instant::now() < deadline => {
                    thread::sleep(Duration::from_millis(20));
                }
                other => panic!("unexpected poll response: {other:?}"),
            }
        }
    }

    #[test]
    fn post_token_form_retries_transient_transport_error_then_succeeds() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let handle = thread::spawn(move || {
            let (first, _) = listener.accept().unwrap();
            drop(first);

            let (mut second, _) = listener.accept().unwrap();
            let mut buf = [0u8; 4096];
            let _ = second.read(&mut buf);
            let body = r#"{"access_token":"tok-ok","expires_in":3600}"#;
            let resp = format!(
                "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{}",
                body.len(),
                body
            );
            second.write_all(resp.as_bytes()).unwrap();
        });

        let url = format!("http://{addr}/token");
        let parsed = post_token_form_with_delays(
            &url,
            "grant_type=authorization_code",
            &[Duration::from_millis(10), Duration::from_millis(10)],
        )
        .unwrap();
        assert_eq!(parsed.access_token.as_deref(), Some("tok-ok"));
        handle.join().unwrap();
    }
}
