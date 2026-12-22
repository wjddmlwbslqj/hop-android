use crate::drive::store::DriveMountRecord;
use crate::drive::{
    build_http_agent, read_response_bytes, sanitize_error_message, sort_entries, validate_entry_name,
    validate_item_id, DriveEntry, MAX_DRIVE_FILE_BYTES, MAX_DRIVE_METADATA_BYTES,
};
use base64::engine::general_purpose::STANDARD as BASE64_STD;
use base64::Engine as _;
use ureq::http::{Method, Request};
use url::Url;

const PROPFIND_BODY: &str = concat!(
    r#"<?xml version="1.0" encoding="utf-8"?>"#,
    r#"<d:propfind xmlns:d="DAV:"><d:prop>"#,
    r#"<d:displayname/><d:resourcetype/><d:getcontentlength/>"#,
    r#"<d:getlastmodified/><d:getcontenttype/><d:getetag/>"#,
    r#"</d:prop></d:propfind>"#,
);

pub fn validate_webdav_base_url(raw: &str) -> Result<String, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err("WebDAV 서버 URL을 입력해 주세요.".to_string());
    }
    let parsed = Url::parse(trimmed).map_err(|_| "올바른 URL 형식이 아닙니다.".to_string())?;
    let scheme = parsed.scheme().to_ascii_lowercase();
    if scheme != "https" && scheme != "http" {
        return Err("http 또는 https WebDAV URL만 지원합니다.".to_string());
    }
    if parsed.host_str().is_none() {
        return Err("WebDAV 서버 호스트가 올바르지 않습니다.".to_string());
    }
    Ok(trimmed.trim_end_matches('/').to_string())
}

pub fn normalize_rel_path(raw: Option<&str>) -> Result<String, String> {
    let raw = raw.unwrap_or("/").trim();
    if raw.is_empty() || raw == "/" {
        return Ok("/".to_string());
    }
    validate_item_id(raw)?;
    let segments: Vec<&str> = raw.split('/').filter(|s| !s.is_empty()).collect();
    if segments.is_empty() {
        Ok("/".to_string())
    } else {
        Ok(format!("/{}", segments.join("/")))
    }
}

pub fn resolve_item_url(base_url: &str, rel_path: &str, as_dir: bool) -> Result<Url, String> {
    let clean_base = validate_webdav_base_url(base_url)?;
    let mut url = Url::parse(&clean_base).map_err(|_| "기본 URL 파싱 실패".to_string())?;
    let norm = normalize_rel_path(Some(rel_path))?;
    let base_segments: Vec<String> = url
        .path_segments()
        .map(|s| s.filter(|p| !p.is_empty()).map(str::to_string).collect())
        .unwrap_or_default();
    let rel_segments: Vec<&str> = norm.split('/').filter(|p| !p.is_empty()).collect();
    {
        let mut mutator = url
            .path_segments_mut()
            .map_err(|_| "URL 경로를 구성할 수 없습니다.".to_string())?;
        mutator.clear();
        for seg in &base_segments {
            mutator.push(seg);
        }
        for seg in &rel_segments {
            mutator.push(seg);
        }
        if as_dir && !rel_segments.is_empty() {
            mutator.push("");
        }
    }
    Ok(url)
}

fn auth_header(record: &DriveMountRecord) -> Option<String> {
    if let Some(user) = record.username.as_deref().filter(|v| !v.is_empty()) {
        let pass = record.password.as_deref().unwrap_or("");
        let encoded = BASE64_STD.encode(format!("{user}:{pass}").as_bytes());
        return Some(format!("Basic {encoded}"));
    }
    record
        .access_token
        .as_deref()
        .filter(|v| !v.is_empty())
        .map(|token| format!("Bearer {token}"))
}

fn base_url_for(record: &DriveMountRecord) -> Result<&str, String> {
    record
        .base_url
        .as_deref()
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "WebDAV 서버 URL이 설정되지 않았습니다.".to_string())
}

fn root_path_for(record: &DriveMountRecord) -> Result<String, String> {
    normalize_rel_path(record.root_folder_id.as_deref())
}

fn check_status(status: u16, ctx: &str) -> Result<(), String> {
    if (200..300).contains(&status) {
        return Ok(());
    }
    match status {
        401 | 403 => Err(format!("{ctx}: 인증에 실패했습니다 (HTTP {status}).")),
        404 => Err(format!("{ctx}: 대상 파일 또는 폴더를 찾을 수 없습니다 (HTTP 404).")),
        405 | 409 | 412 => Err(format!("{ctx}: 서버가 요청을 거부했습니다 (HTTP {status}).")),
        _ => Err(format!("{ctx}: WebDAV 오류 (HTTP {status}).")),
    }
}

type WebDavResponse = (u16, Vec<(String, String)>, Vec<u8>);

fn send_webdav(
    record: &DriveMountRecord,
    method_str: &str,
    url: &Url,
    headers: &[(&str, &str)],
    body: &[u8],
    max_resp: usize,
) -> Result<WebDavResponse, String> {
    let method = Method::from_bytes(method_str.as_bytes())
        .map_err(|e| format!("HTTP 메서드 오류: {e}"))?;
    let mut builder = Request::builder().method(method).uri(url.as_str());
    if let Some(auth) = auth_header(record) {
        builder = builder.header("Authorization", auth);
    }
    for (k, v) in headers {
        builder = builder.header(*k, *v);
    }
    let req = builder
        .body(body)
        .map_err(|e| sanitize_error_message(&format!("요청 구성 실패: {e}")))?;
    let agent = build_http_agent();
    let mut resp = agent
        .run(req)
        .map_err(|e| sanitize_error_message(&format!("WebDAV 연결 실패: {e}")))?;
    let status = resp.status().as_u16();
    let resp_headers = resp
        .headers()
        .iter()
        .filter_map(|(k, v)| v.to_str().ok().map(|s| (k.as_str().to_ascii_lowercase(), s.to_string())))
        .collect();
    let bytes = read_response_bytes(&mut resp, max_resp)?;
    Ok((status, resp_headers, bytes))
}

pub fn test_connection(record: &DriveMountRecord) -> Result<Option<String>, String> {
    let base = base_url_for(record)?;
    let root = root_path_for(record)?;
    let url = resolve_item_url(base, &root, true)?;
    let (status, _, _) = send_webdav(
        record,
        "PROPFIND",
        &url,
        &[("Depth", "0"), ("Content-Type", "application/xml; charset=utf-8")],
        PROPFIND_BODY.as_bytes(),
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "WebDAV 연결 확인")?;
    Ok(record.username.clone().or_else(|| Some(base.to_string())))
}

pub fn list_entries(
    record: &DriveMountRecord,
    folder_id: Option<&str>,
    query: Option<&str>,
) -> Result<(String, String, Vec<DriveEntry>), String> {
    let base = base_url_for(record)?;
    let root = root_path_for(record)?;
    let target_rel = normalize_rel_path(folder_id.or(Some(&root)))?;
    let url = resolve_item_url(base, &target_rel, true)?;
    let (status, _, bytes) = send_webdav(
        record,
        "PROPFIND",
        &url,
        &[("Depth", "1"), ("Content-Type", "application/xml; charset=utf-8")],
        PROPFIND_BODY.as_bytes(),
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "WebDAV 목록 조회")?;
    let xml = String::from_utf8_lossy(&bytes);
    let mut entries = parse_propfind_entries(base, &target_rel, &xml)?;
    if let Some(q) = query.map(str::trim).filter(|q| !q.is_empty()) {
        let lower = q.to_lowercase();
        entries.retain(|item| item.name.to_lowercase().contains(&lower));
    }
    sort_entries(&mut entries);
    let folder_name = target_rel
        .rsplit('/')
        .find(|s| !s.is_empty())
        .unwrap_or(&record.name)
        .to_string();
    Ok((target_rel, folder_name, entries))
}

pub fn read_file(record: &DriveMountRecord, item_id: &str) -> Result<(DriveEntry, Vec<u8>), String> {
    let base = base_url_for(record)?;
    let rel = normalize_rel_path(Some(item_id))?;
    let url = resolve_item_url(base, &rel, false)?;
    let (status, headers, bytes) =
        send_webdav(record, "GET", &url, &[], &[], MAX_DRIVE_FILE_BYTES)?;
    check_status(status, "WebDAV 파일 다운로드")?;
    let name = rel.rsplit('/').next().unwrap_or("document").to_string();
    let mime = header_value(&headers, "content-type")
        .map(|s| s.split(';').next().unwrap_or("").trim().to_string())
        .filter(|s| !s.is_empty());
    let etag = header_value(&headers, "etag").map(str::to_string);
    let modified = header_value(&headers, "last-modified").map(str::to_string);
    let entry = DriveEntry {
        id: rel.clone(),
        name,
        path: rel.clone(),
        is_folder: false,
        size: Some(bytes.len() as u64),
        modified_time: modified,
        mime_type: mime,
        etag,
        parent_id: parent_rel_path(&rel),
        read_only: false,
        export_extension: None,
    };
    Ok((entry, bytes))
}

pub fn write_file(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    item_id: Option<&str>,
    file_name: &str,
    mime_type: Option<&str>,
    bytes: &[u8],
) -> Result<DriveEntry, String> {
    if bytes.len() > MAX_DRIVE_FILE_BYTES {
        return Err("파일 크기가 최대 허용 한도(50 MiB)를 초과했습니다.".to_string());
    }
    let base = base_url_for(record)?;
    let target_rel = match item_id.filter(|v| !v.trim().is_empty()) {
        Some(existing) => normalize_rel_path(Some(existing))?,
        None => {
            let clean_name = validate_entry_name(file_name)?;
            let parent = normalize_rel_path(parent_id.or(record.root_folder_id.as_deref()))?;
            join_rel(&parent, &clean_name)
        }
    };
    let url = resolve_item_url(base, &target_rel, false)?;
    let ct = mime_type.unwrap_or("application/octet-stream");
    let (status, headers, _) = send_webdav(
        record,
        "PUT",
        &url,
        &[("Content-Type", ct)],
        bytes,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "WebDAV 파일 업로드")?;
    let name = target_rel.rsplit('/').next().unwrap_or(file_name).to_string();
    Ok(DriveEntry {
        id: target_rel.clone(),
        name,
        path: target_rel.clone(),
        is_folder: false,
        size: Some(bytes.len() as u64),
        modified_time: None,
        mime_type: Some(ct.to_string()),
        etag: header_value(&headers, "etag").map(str::to_string),
        parent_id: parent_rel_path(&target_rel),
        read_only: false,
        export_extension: None,
    })
}

pub fn create_folder(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    name: &str,
) -> Result<DriveEntry, String> {
    let clean_name = validate_entry_name(name)?;
    let base = base_url_for(record)?;
    let parent = normalize_rel_path(parent_id.or(record.root_folder_id.as_deref()))?;
    let folder_rel = join_rel(&parent, &clean_name);
    let url = resolve_item_url(base, &folder_rel, true)?;
    let (status, _, _) =
        send_webdav(record, "MKCOL", &url, &[], &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "WebDAV 폴더 생성")?;
    Ok(DriveEntry {
        id: folder_rel.clone(),
        name: clean_name,
        path: folder_rel,
        is_folder: true,
        size: None,
        modified_time: None,
        mime_type: None,
        etag: None,
        parent_id: Some(parent),
        read_only: false,
        export_extension: None,
    })
}

pub fn rename_entry(
    record: &DriveMountRecord,
    item_id: &str,
    new_name: &str,
) -> Result<DriveEntry, String> {
    let clean_name = validate_entry_name(new_name)?;
    let base = base_url_for(record)?;
    let old_rel = normalize_rel_path(Some(item_id))?;
    if old_rel == "/" {
        return Err("루트 폴더는 이름을 변경할 수 없습니다.".to_string());
    }
    let parent = parent_rel_path(&old_rel).unwrap_or_else(|| "/".to_string());
    let new_rel = join_rel(&parent, &clean_name);
    let src_url = resolve_item_url(base, &old_rel, false)?;
    let dst_url = resolve_item_url(base, &new_rel, false)?;
    let (status, _, _) = send_webdav(
        record,
        "MOVE",
        &src_url,
        &[("Destination", dst_url.as_str()), ("Overwrite", "F")],
        &[],
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "WebDAV 이름 변경")?;
    Ok(DriveEntry {
        id: new_rel.clone(),
        name: clean_name,
        path: new_rel,
        is_folder: false,
        size: None,
        modified_time: None,
        mime_type: None,
        etag: None,
        parent_id: Some(parent),
        read_only: false,
        export_extension: None,
    })
}

pub fn delete_entry(record: &DriveMountRecord, item_id: &str) -> Result<(), String> {
    let base = base_url_for(record)?;
    let rel = normalize_rel_path(Some(item_id))?;
    if rel == "/" {
        return Err("루트 폴더는 삭제할 수 없습니다.".to_string());
    }
    let url = resolve_item_url(base, &rel, false)?;
    let (status, _, _) =
        send_webdav(record, "DELETE", &url, &[], &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "WebDAV 삭제")
}

pub fn parse_propfind_entries(
    base_url: &str,
    requested_rel: &str,
    xml: &str,
) -> Result<Vec<DriveEntry>, String> {
    let doc = roxmltree::Document::parse(xml)
        .map_err(|e| format!("WebDAV XML 응답 파싱 실패: {e}"))?;
    let base = Url::parse(base_url).map_err(|_| "기본 URL 오류".to_string())?;
    let base_prefix = normalize_decoded_path(base.path());
    let norm_req = normalize_rel_path(Some(requested_rel))?;

    let mut entries = Vec::new();
    for resp_node in doc
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "response")
    {
        let href = child_text(resp_node, "href").unwrap_or_default();
        let entry_rel = href_to_rel_path(&base_prefix, &href);
        if entry_rel == norm_req {
            continue;
        }
        let prop = first_ok_prop(resp_node).unwrap_or(resp_node);
        let is_folder = prop
            .descendants()
            .any(|n| n.is_element() && n.tag_name().name() == "collection");
        let display_name = child_text_desc(prop, "displayname")
            .filter(|s| !s.is_empty())
            .unwrap_or_else(|| {
                entry_rel
                    .rsplit('/')
                    .find(|s| !s.is_empty())
                    .unwrap_or("unnamed")
                    .to_string()
            });
        let size = if is_folder {
            None
        } else {
            child_text_desc(prop, "getcontentlength").and_then(|s| s.parse::<u64>().ok())
        };
        entries.push(DriveEntry {
            id: entry_rel.clone(),
            name: display_name,
            path: entry_rel,
            is_folder,
            size,
            modified_time: child_text_desc(prop, "getlastmodified"),
            mime_type: child_text_desc(prop, "getcontenttype"),
            etag: child_text_desc(prop, "getetag"),
            parent_id: Some(norm_req.clone()),
            read_only: false,
            export_extension: None,
        });
    }
    Ok(entries)
}

fn first_ok_prop<'a>(resp: roxmltree::Node<'a, 'a>) -> Option<roxmltree::Node<'a, 'a>> {
    for stat in resp
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "propstat")
    {
        let status = child_text_desc(stat, "status").unwrap_or_default();
        if status.is_empty() || status.contains(" 200 ") {
            if let Some(prop) = stat.children().find(|n| n.is_element() && n.tag_name().name() == "prop") {
                return Some(prop);
            }
        }
    }
    resp.descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "prop")
}

fn child_text(node: roxmltree::Node<'_, '_>, name: &str) -> Option<String> {
    node.children()
        .find(|n| n.is_element() && n.tag_name().name() == name)
        .and_then(|n| n.text())
        .map(|s| s.trim().to_string())
}

fn child_text_desc(node: roxmltree::Node<'_, '_>, name: &str) -> Option<String> {
    node.descendants()
        .find(|n| n.is_element() && n.tag_name().name() == name)
        .and_then(|n| n.text())
        .map(|s| s.trim().to_string())
}

fn href_to_rel_path(base_prefix: &str, href: &str) -> String {
    let raw_path = if let Ok(url) = Url::parse(href) {
        url.path().to_string()
    } else {
        href.split('?').next().unwrap_or(href).to_string()
    };
    let decoded = normalize_decoded_path(&raw_path);
    let stripped = if base_prefix != "/" && decoded.starts_with(base_prefix) {
        &decoded[base_prefix.len()..]
    } else {
        decoded.as_str()
    };
    let segs: Vec<&str> = stripped.split('/').filter(|s| !s.is_empty()).collect();
    if segs.is_empty() {
        "/".to_string()
    } else {
        format!("/{}", segs.join("/"))
    }
}

fn normalize_decoded_path(raw: &str) -> String {
    let decoded = percent_decode_utf8(raw);
    let segs: Vec<&str> = decoded.split('/').filter(|s| !s.is_empty()).collect();
    if segs.is_empty() {
        "/".to_string()
    } else {
        format!("/{}", segs.join("/"))
    }
}

fn percent_decode_utf8(input: &str) -> String {
    let bytes = input.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let (Some(h), Some(l)) = (hex_val(bytes[i + 1]), hex_val(bytes[i + 2])) {
                out.push((h << 4) | l);
                i += 3;
                continue;
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

fn hex_val(b: u8) -> Option<u8> {
    match b {
        b'0'..=b'9' => Some(b - b'0'),
        b'a'..=b'f' => Some(b - b'a' + 10),
        b'A'..=b'F' => Some(b - b'A' + 10),
        _ => None,
    }
}

fn join_rel(parent: &str, name: &str) -> String {
    if parent == "/" {
        format!("/{name}")
    } else {
        format!("{parent}/{name}")
    }
}

fn parent_rel_path(rel: &str) -> Option<String> {
    let trimmed = rel.trim_end_matches('/');
    let idx = trimmed.rfind('/')?;
    if idx == 0 {
        Some("/".to_string())
    } else {
        Some(trimmed[..idx].to_string())
    }
}

fn header_value<'a>(headers: &'a [(String, String)], key: &str) -> Option<&'a str> {
    headers
        .iter()
        .find(|(k, _)| k == key)
        .map(|(_, v)| v.as_str())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::drive::DriveProviderKind;
    use std::io::{Read, Write};
    use std::net::TcpListener;
    use std::sync::{Arc, Mutex};
    use std::thread;

    fn test_record(base_url: String) -> DriveMountRecord {
        DriveMountRecord {
            id: "wd-1".to_string(),
            kind: DriveProviderKind::WebDav,
            name: "NAS".to_string(),
            account_label: None,
            base_url: Some(base_url),
            root_folder_id: Some("/".to_string()),
            username: Some("alice".to_string()),
            password: Some("pw".to_string()),
            access_token: None,
            refresh_token: None,
            token_expires_at: None,
            client_id: None,
            client_secret: None,
            created_at: "2026-12-16T00:00:00Z".to_string(),
            last_used_at: None,
        }
    }

    #[test]
    fn validates_base_url_and_blocks_traversal() {
        assert!(validate_webdav_base_url("file:///etc").is_err());
        assert!(validate_webdav_base_url("https://nas.example.com/dav/").is_ok());
        assert!(resolve_item_url("https://nas.example.com/dav", "../secret", false).is_err());
        let url = resolve_item_url("https://nas.example.com/dav", "/문서/회의록.hwpx", false).unwrap();
        assert!(url.as_str().starts_with("https://nas.example.com/dav/"));
        assert!(url.as_str().contains(".hwpx"));
    }

    #[test]
    fn parses_nextcloud_and_synology_propfind_xml() {
        let xml = r#"<?xml version="1.0" encoding="utf-8"?>
        <D:multistatus xmlns:D="DAV:">
          <D:response>
            <D:href>/dav/docs/</D:href>
            <D:propstat><D:prop><D:resourcetype><D:collection/></D:resourcetype></D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>
          </D:response>
          <D:response>
            <D:href>/dav/docs/%ED%9A%8C%EC%9D%98%EB%A1%9D.hwpx</D:href>
            <D:propstat><D:prop>
              <D:displayname>회의록.hwpx</D:displayname>
              <D:getcontentlength>4096</D:getcontentlength>
              <D:getcontenttype>application/vnd.hancom.hwpx</D:getcontenttype>
              <D:getetag>"abc"</D:getetag>
            </D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>
          </D:response>
          <D:response>
            <D:href>/dav/docs/%EC%97%85%EB%AC%B4</D:href>
            <D:propstat><D:prop><D:resourcetype><D:collection/></D:resourcetype></D:prop></D:propstat>
          </D:response>
        </D:multistatus>"#;
        let entries = parse_propfind_entries("https://nas.example.com/dav", "/docs", xml).unwrap();
        assert_eq!(entries.len(), 2);
        assert_eq!(entries[0].name, "회의록.hwpx");
        assert_eq!(entries[0].path, "/docs/회의록.hwpx");
        assert_eq!(entries[0].size, Some(4096));
        assert!(!entries[0].is_folder);
        assert_eq!(entries[1].name, "업무");
        assert!(entries[1].is_folder);
    }

    #[test]
    fn executes_full_crud_against_loopback_webdav_server() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let seen_methods = Arc::new(Mutex::new(Vec::<String>::new()));
        let seen_clone = Arc::clone(&seen_methods);

        let handle = thread::spawn(move || {
            for _ in 0..7 {
                let (mut stream, _) = listener.accept().unwrap();
                let mut raw = Vec::new();
                let mut chunk = [0u8; 4096];
                let header_end = loop {
                    let n = stream.read(&mut chunk).unwrap();
                    if n == 0 {
                        break raw.len();
                    }
                    raw.extend_from_slice(&chunk[..n]);
                    if let Some(pos) = raw.windows(4).position(|w| w == b"\r\n\r\n") {
                        break pos + 4;
                    }
                };
                let head_str = String::from_utf8_lossy(&raw[..header_end]).to_string();
                let content_len = head_str
                    .lines()
                    .find_map(|line| {
                        let (k, v) = line.split_once(':')?;
                        if k.trim().eq_ignore_ascii_case("content-length") {
                            v.trim().parse::<usize>().ok()
                        } else {
                            None
                        }
                    })
                    .unwrap_or(0);
                while raw.len() < header_end + content_len {
                    let n = stream.read(&mut chunk).unwrap();
                    if n == 0 {
                        break;
                    }
                    raw.extend_from_slice(&chunk[..n]);
                }
                let first_line = head_str.lines().next().unwrap_or("");
                let method = first_line.split_whitespace().next().unwrap_or("").to_string();
                let path = first_line.split_whitespace().nth(1).unwrap_or("/");
                seen_clone.lock().unwrap().push(format!("{method} {path}"));

                let (status, ct, body) = match method.as_str() {
                    "PROPFIND" => (
                        "207 Multi-Status",
                        "application/xml; charset=utf-8",
                        r#"<?xml version="1.0"?><d:multistatus xmlns:d="DAV:"><d:response><d:href>/dav/</d:href><d:propstat><d:prop><d:resourcetype><d:collection/></d:resourcetype></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response><d:response><d:href>/dav/hello.docx</d:href><d:propstat><d:prop><d:displayname>hello.docx</d:displayname><d:getcontentlength>5</d:getcontentlength></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response></d:multistatus>"#.as_bytes().to_vec(),
                    ),
                    "GET" => ("200 OK", "application/octet-stream", b"hello".to_vec()),
                    "PUT" | "MKCOL" | "MOVE" => ("201 Created", "text/plain", Vec::new()),
                    "DELETE" => ("204 No Content", "text/plain", Vec::new()),
                    _ => ("400 Bad Request", "text/plain", Vec::new()),
                };
                let head = format!(
                    "HTTP/1.1 {status}\r\nContent-Type: {ct}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body.len()
                );
                stream.write_all(head.as_bytes()).unwrap();
                stream.write_all(&body).unwrap();
            }
        });

        let rec = test_record(format!("http://{addr}/dav"));
        test_connection(&rec).unwrap();
        let (_, _, items) = list_entries(&rec, Some("/"), None).unwrap();
        assert_eq!(items.len(), 1);
        assert_eq!(items[0].name, "hello.docx");
        let (entry, bytes) = read_file(&rec, "/hello.docx").unwrap();
        assert_eq!(entry.name, "hello.docx");
        assert_eq!(bytes, b"hello");
        write_file(&rec, Some("/"), None, "new.hwpx", None, b"abc").unwrap();
        create_folder(&rec, Some("/"), "SubFolder").unwrap();
        rename_entry(&rec, "/new.hwpx", "renamed.hwpx").unwrap();
        delete_entry(&rec, "/renamed.hwpx").unwrap();
        handle.join().unwrap();

        let methods = seen_methods.lock().unwrap();
        assert_eq!(methods.len(), 7);
        assert!(methods[0].starts_with("PROPFIND"));
        assert!(methods[4].starts_with("MKCOL"));
        assert!(methods[5].starts_with("MOVE"));
        assert!(methods[6].starts_with("DELETE"));
    }
}
