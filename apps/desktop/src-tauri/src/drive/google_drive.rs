use crate::drive::store::DriveMountRecord;
use crate::drive::{
    build_http_agent, read_response_bytes, sanitize_error_message, sort_entries, validate_entry_name,
    validate_item_id, validate_opaque_id, DriveEntry, MAX_DRIVE_FILE_BYTES,
    MAX_DRIVE_METADATA_BYTES,
};
use serde::Deserialize;
use serde_json::json;
use ureq::http::{Method, Request};
use url::Url;
use uuid::Uuid;

const GOOGLE_API_BASE: &str = "https://www.googleapis.com";
const ENTRY_FIELDS: &str = "id,name,mimeType,size,modifiedTime,parents,capabilities(canEdit)";

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct AboutResponse {
    user: Option<AboutUser>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct AboutUser {
    email_address: Option<String>,
    display_name: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct FilesListResponse {
    #[serde(default)]
    files: Vec<GoogleFileItem>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct GoogleFileCapabilities {
    can_edit: Option<bool>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct GoogleFileItem {
    id: String,
    name: String,
    mime_type: Option<String>,
    size: Option<String>,
    modified_time: Option<String>,
    parents: Option<Vec<String>>,
    capabilities: Option<GoogleFileCapabilities>,
}

pub fn google_workspace_export_target(mime: &str) -> Option<(&'static str, &'static str)> {
    match mime {
        "application/vnd.google-apps.document" => Some((
            "docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )),
        "application/vnd.google-apps.spreadsheet" => Some((
            "xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )),
        "application/vnd.google-apps.presentation" => Some((
            "pptx",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )),
        _ => None,
    }
}

pub fn escape_drive_query(raw: &str) -> String {
    raw.replace('\\', "\\\\").replace('\'', "\\'")
}

fn bearer_token(record: &DriveMountRecord) -> Result<&str, String> {
    record
        .access_token
        .as_deref()
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "Google Drive 액세스 토큰이 없습니다. 다시 로그인해 주세요.".to_string())
}

fn check_status(status: u16, ctx: &str, body: &[u8]) -> Result<(), String> {
    if (200..300).contains(&status) {
        return Ok(());
    }
    if status == 401 {
        return Err(format!("{ctx}: 인증이 만료되었습니다 (HTTP 401)."));
    }
    let detail = serde_json::from_slice::<serde_json::Value>(body)
        .ok()
        .and_then(|v| v.get("error").and_then(|e| e.get("message")).and_then(|m| m.as_str()).map(str::to_string))
        .unwrap_or_else(|| format!("HTTP {status}"));
    Err(sanitize_error_message(&format!("{ctx}: {detail}")))
}

fn send_google(
    record: &DriveMountRecord,
    method: Method,
    url: &str,
    content_type: Option<&str>,
    body: &[u8],
    max_resp: usize,
) -> Result<(u16, Vec<u8>), String> {
    let token = bearer_token(record)?;
    let mut builder = Request::builder()
        .method(method)
        .uri(url)
        .header("Authorization", format!("Bearer {token}"));
    if let Some(ct) = content_type {
        builder = builder.header("Content-Type", ct);
    }
    let req = builder
        .body(body)
        .map_err(|e| sanitize_error_message(&format!("Google Drive 요청 구성 실패: {e}")))?;
    let agent = build_http_agent();
    let mut resp = agent
        .run(req)
        .map_err(|e| sanitize_error_message(&format!("Google Drive 연결 실패: {e}")))?;
    let status = resp.status().as_u16();
    let bytes = read_response_bytes(&mut resp, max_resp)?;
    Ok((status, bytes))
}

pub fn test_connection(record: &DriveMountRecord) -> Result<Option<String>, String> {
    test_connection_at(record, GOOGLE_API_BASE)
}

pub fn test_connection_at(record: &DriveMountRecord, api_base: &str) -> Result<Option<String>, String> {
    let url = format!("{}/drive/v3/about?fields=user(emailAddress,displayName)", api_base.trim_end_matches('/'));
    let (status, bytes) = send_google(record, Method::GET, &url, None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "Google Drive 연결 확인", &bytes)?;
    let parsed: AboutResponse =
        serde_json::from_slice(&bytes).map_err(|e| format!("사용자 정보 파싱 실패: {e}"))?;
    let label = parsed.user.and_then(|u| match (u.display_name, u.email_address) {
        (Some(d), Some(e)) if !d.is_empty() && !e.is_empty() => Some(format!("{d} ({e})")),
        (_, Some(e)) if !e.is_empty() => Some(e),
        (Some(d), _) if !d.is_empty() => Some(d),
        _ => None,
    });
    Ok(label)
}

pub fn list_entries(
    record: &DriveMountRecord,
    folder_id: Option<&str>,
    query: Option<&str>,
) -> Result<(String, String, Vec<DriveEntry>), String> {
    list_entries_at(record, folder_id, query, GOOGLE_API_BASE)
}

pub fn list_entries_at(
    record: &DriveMountRecord,
    folder_id: Option<&str>,
    query: Option<&str>,
    api_base: &str,
) -> Result<(String, String, Vec<DriveEntry>), String> {
    let resolved_folder = folder_id
        .or(record.root_folder_id.as_deref())
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .unwrap_or("root");
    validate_opaque_id(resolved_folder)?;

    let q_expr = if let Some(search) = query.map(str::trim).filter(|s| !s.is_empty()) {
        format!("name contains '{}' and trashed = false", escape_drive_query(search))
    } else {
        format!("'{}' in parents and trashed = false", escape_drive_query(resolved_folder))
    };

    let mut url = Url::parse(&format!("{}/drive/v3/files", api_base.trim_end_matches('/')))
        .map_err(|_| "Google Drive URL 구성 실패".to_string())?;
    url.query_pairs_mut()
        .append_pair("q", &q_expr)
        .append_pair("pageSize", "200")
        .append_pair("orderBy", "folder,name_natural")
        .append_pair("supportsAllDrives", "true")
        .append_pair("includeItemsFromAllDrives", "true")
        .append_pair("fields", &format!("files({ENTRY_FIELDS})"));

    let (status, bytes) = send_google(record, Method::GET, url.as_str(), None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "Google Drive 목록 조회", &bytes)?;
    let parsed: FilesListResponse =
        serde_json::from_slice(&bytes).map_err(|e| format!("Google Drive 목록 파싱 실패: {e}"))?;
    let mut entries: Vec<DriveEntry> = parsed
        .files
        .into_iter()
        .map(|item| map_google_entry(item, resolved_folder))
        .collect();
    sort_entries(&mut entries);
    let folder_name = if resolved_folder == "root" {
        record.name.clone()
    } else {
        resolved_folder.to_string()
    };
    Ok((resolved_folder.to_string(), folder_name, entries))
}

pub fn read_file(
    record: &DriveMountRecord,
    item_id: &str,
) -> Result<(DriveEntry, String, String, bool, Vec<u8>), String> {
    read_file_at(record, item_id, GOOGLE_API_BASE)
}

pub fn read_file_at(
    record: &DriveMountRecord,
    item_id: &str,
    api_base: &str,
) -> Result<(DriveEntry, String, String, bool, Vec<u8>), String> {
    let clean_id = validate_opaque_id(item_id)?;
    let meta = fetch_item_meta(record, clean_id, api_base)?;
    let mime = meta.mime_type.as_deref().unwrap_or("application/octet-stream");
    if let Some((ext, export_mime)) = google_workspace_export_target(mime) {
        let mut export_url = Url::parse(&format!(
            "{}/drive/v3/files/{}/export",
            api_base.trim_end_matches('/'),
            clean_id
        ))
        .map_err(|_| "내보내기 URL 구성 실패".to_string())?;
        export_url.query_pairs_mut().append_pair("mimeType", export_mime);
        let (status, bytes) = send_google(
            record,
            Method::GET,
            export_url.as_str(),
            None,
            &[],
            MAX_DRIVE_FILE_BYTES,
        )?;
        check_status(status, "Google 문서 내보내기", &bytes)?;
        let entry = map_google_entry(meta, "root");
        let file_name = ensure_extension(&entry.name, ext);
        return Ok((entry, file_name, export_mime.to_string(), true, bytes));
    }

    let media_url = format!(
        "{}/drive/v3/files/{}?alt=media&supportsAllDrives=true",
        api_base.trim_end_matches('/'),
        clean_id
    );
    let (status, bytes) = send_google(record, Method::GET, &media_url, None, &[], MAX_DRIVE_FILE_BYTES)?;
    check_status(status, "Google Drive 파일 다운로드", &bytes)?;
    let entry = map_google_entry(meta, "root");
    let file_name = entry.name.clone();
    let final_mime = entry
        .mime_type
        .clone()
        .unwrap_or_else(|| "application/octet-stream".to_string());
    Ok((entry, file_name, final_mime, false, bytes))
}

pub fn write_file(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    item_id: Option<&str>,
    file_name: &str,
    mime_type: Option<&str>,
    bytes: &[u8],
) -> Result<DriveEntry, String> {
    write_file_at(record, parent_id, item_id, file_name, mime_type, bytes, GOOGLE_API_BASE)
}

pub fn write_file_at(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    item_id: Option<&str>,
    file_name: &str,
    mime_type: Option<&str>,
    bytes: &[u8],
    upload_base: &str,
) -> Result<DriveEntry, String> {
    if bytes.len() > MAX_DRIVE_FILE_BYTES {
        return Err("파일 크기가 최대 허용 한도(50 MiB)를 초과했습니다.".to_string());
    }
    let clean_name = validate_entry_name(file_name)?;
    let ct = mime_type.unwrap_or("application/octet-stream");
    let base = upload_base.trim_end_matches('/');

    if let Some(existing_id) = item_id.map(str::trim).filter(|v| !v.is_empty()) {
        validate_opaque_id(existing_id)?;
        let mut url = Url::parse(&format!("{base}/upload/drive/v3/files/{existing_id}"))
            .map_err(|_| "업로드 URL 구성 실패".to_string())?;
        url.query_pairs_mut()
            .append_pair("uploadType", "media")
            .append_pair("supportsAllDrives", "true")
            .append_pair("fields", ENTRY_FIELDS);
        let (status, resp) = send_google(record, Method::PATCH, url.as_str(), Some(ct), bytes, MAX_DRIVE_METADATA_BYTES)?;
        check_status(status, "Google Drive 파일 덮어쓰기", &resp)?;
        let item: GoogleFileItem =
            serde_json::from_slice(&resp).map_err(|e| format!("업로드 응답 파싱 실패: {e}"))?;
        return Ok(map_google_entry(item, parent_id.unwrap_or("root")));
    }

    let parent = parent_id
        .or(record.root_folder_id.as_deref())
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .unwrap_or("root");
    validate_opaque_id(parent)?;
    let boundary = format!("hop_drive_{}", Uuid::new_v4().simple());
    let multipart_body = build_multipart_related_body(&boundary, &clean_name, parent, ct, bytes);
    let mut url = Url::parse(&format!("{base}/upload/drive/v3/files"))
        .map_err(|_| "업로드 URL 구성 실패".to_string())?;
    url.query_pairs_mut()
        .append_pair("uploadType", "multipart")
        .append_pair("supportsAllDrives", "true")
        .append_pair("fields", ENTRY_FIELDS);
    let content_type = format!("multipart/related; boundary={boundary}");
    let (status, resp) = send_google(
        record,
        Method::POST,
        url.as_str(),
        Some(&content_type),
        &multipart_body,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "Google Drive 파일 업로드", &resp)?;
    let item: GoogleFileItem =
        serde_json::from_slice(&resp).map_err(|e| format!("업로드 응답 파싱 실패: {e}"))?;
    Ok(map_google_entry(item, parent))
}

pub fn create_folder(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    name: &str,
) -> Result<DriveEntry, String> {
    create_folder_at(record, parent_id, name, GOOGLE_API_BASE)
}

pub fn create_folder_at(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    name: &str,
    api_base: &str,
) -> Result<DriveEntry, String> {
    let clean_name = validate_entry_name(name)?;
    let parent = parent_id
        .or(record.root_folder_id.as_deref())
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .unwrap_or("root");
    validate_item_id(parent)?;
    let payload = serde_json::to_vec(&json!({
        "name": clean_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent],
    }))
    .map_err(|e| format!("폴더 JSON 직렬화 실패: {e}"))?;
    let url = format!(
        "{}/drive/v3/files?supportsAllDrives=true&fields={ENTRY_FIELDS}",
        api_base.trim_end_matches('/')
    );
    let (status, resp) = send_google(
        record,
        Method::POST,
        &url,
        Some("application/json; charset=utf-8"),
        &payload,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "Google Drive 폴더 생성", &resp)?;
    let item: GoogleFileItem =
        serde_json::from_slice(&resp).map_err(|e| format!("폴더 응답 파싱 실패: {e}"))?;
    Ok(map_google_entry(item, parent))
}

pub fn rename_entry(
    record: &DriveMountRecord,
    item_id: &str,
    new_name: &str,
) -> Result<DriveEntry, String> {
    rename_entry_at(record, item_id, new_name, GOOGLE_API_BASE)
}

pub fn rename_entry_at(
    record: &DriveMountRecord,
    item_id: &str,
    new_name: &str,
    api_base: &str,
) -> Result<DriveEntry, String> {
    let clean_id = validate_item_id(item_id)?;
    let clean_name = validate_entry_name(new_name)?;
    let payload = serde_json::to_vec(&json!({ "name": clean_name }))
        .map_err(|e| format!("JSON 직렬화 실패: {e}"))?;
    let url = format!(
        "{}/drive/v3/files/{clean_id}?supportsAllDrives=true&fields={ENTRY_FIELDS}",
        api_base.trim_end_matches('/')
    );
    let (status, resp) = send_google(
        record,
        Method::PATCH,
        &url,
        Some("application/json; charset=utf-8"),
        &payload,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "Google Drive 이름 변경", &resp)?;
    let item: GoogleFileItem =
        serde_json::from_slice(&resp).map_err(|e| format!("이름 변경 응답 파싱 실패: {e}"))?;
    Ok(map_google_entry(item, "root"))
}

pub fn delete_entry(record: &DriveMountRecord, item_id: &str) -> Result<(), String> {
    delete_entry_at(record, item_id, GOOGLE_API_BASE)
}

pub fn delete_entry_at(
    record: &DriveMountRecord,
    item_id: &str,
    api_base: &str,
) -> Result<(), String> {
    let clean_id = validate_item_id(item_id)?;
    let payload = serde_json::to_vec(&json!({ "trashed": true }))
        .map_err(|e| format!("JSON 직렬화 실패: {e}"))?;
    let url = format!(
        "{}/drive/v3/files/{clean_id}?supportsAllDrives=true",
        api_base.trim_end_matches('/')
    );
    let (status, resp) = send_google(
        record,
        Method::PATCH,
        &url,
        Some("application/json; charset=utf-8"),
        &payload,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "Google Drive 휴지통 이동", &resp)
}

fn fetch_item_meta(
    record: &DriveMountRecord,
    item_id: &str,
    api_base: &str,
) -> Result<GoogleFileItem, String> {
    let url = format!(
        "{}/drive/v3/files/{item_id}?supportsAllDrives=true&fields={ENTRY_FIELDS}",
        api_base.trim_end_matches('/')
    );
    let (status, resp) = send_google(record, Method::GET, &url, None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "Google Drive 파일 정보 조회", &resp)?;
    serde_json::from_slice(&resp).map_err(|e| format!("파일 메타데이터 파싱 실패: {e}"))
}

fn map_google_entry(item: GoogleFileItem, fallback_parent: &str) -> DriveEntry {
    let mime = item.mime_type.clone().unwrap_or_default();
    let is_folder = mime == "application/vnd.google-apps.folder";
    let export_extension = google_workspace_export_target(&mime).map(|(ext, _)| ext.to_string());
    let parent_id = item
        .parents
        .and_then(|mut p| if p.is_empty() { None } else { Some(p.remove(0)) })
        .or_else(|| Some(fallback_parent.to_string()));
    let read_only = item
        .capabilities
        .and_then(|c| c.can_edit)
        .map(|can| !can)
        .unwrap_or(false);
    DriveEntry {
        path: item.id.clone(),
        id: item.id,
        name: item.name,
        is_folder,
        size: if is_folder {
            None
        } else {
            item.size.and_then(|s| s.parse::<u64>().ok())
        },
        modified_time: item.modified_time,
        mime_type: item.mime_type,
        etag: None,
        parent_id,
        read_only,
        export_extension,
    }
}

pub fn build_multipart_related_body(
    boundary: &str,
    name: &str,
    parent_id: &str,
    content_type: &str,
    bytes: &[u8],
) -> Vec<u8> {
    let meta = json!({
        "name": name,
        "parents": [parent_id],
    })
    .to_string();
    let mut out = Vec::with_capacity(meta.len() + bytes.len() + 256);
    out.extend_from_slice(
        format!(
            "--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n{meta}\r\n--{boundary}\r\nContent-Type: {content_type}\r\n\r\n"
        )
        .as_bytes(),
    );
    out.extend_from_slice(bytes);
    out.extend_from_slice(format!("\r\n--{boundary}--\r\n").as_bytes());
    out
}

fn ensure_extension(name: &str, ext: &str) -> String {
    let suffix = format!(".{ext}");
    if name.to_ascii_lowercase().ends_with(&suffix) {
        name.to_string()
    } else {
        format!("{name}{suffix}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::drive::DriveProviderKind;
    use std::io::{Read, Write};
    use std::net::TcpListener;
    use std::thread;

    fn test_record() -> DriveMountRecord {
        DriveMountRecord {
            id: "gd-1".to_string(),
            kind: DriveProviderKind::GoogleDrive,
            name: "구글 드라이브".to_string(),
            account_label: None,
            base_url: None,
            root_folder_id: Some("root".to_string()),
            username: None,
            password: None,
            access_token: Some("token-xyz".to_string()),
            refresh_token: None,
            token_expires_at: None,
            client_id: None,
            client_secret: None,
            created_at: "2026-12-16T00:00:00Z".to_string(),
            last_used_at: None,
        }
    }

    #[test]
    fn escapes_queries_and_maps_workspace_exports() {
        assert_eq!(escape_drive_query(r"a'b\c"), r"a\'b\\c");
        assert_eq!(
            google_workspace_export_target("application/vnd.google-apps.document").unwrap().0,
            "docx"
        );
        assert_eq!(
            google_workspace_export_target("application/vnd.google-apps.spreadsheet").unwrap().0,
            "xlsx"
        );
        assert_eq!(
            google_workspace_export_target("application/vnd.google-apps.presentation").unwrap().0,
            "pptx"
        );
        let mp = build_multipart_related_body("b1", "a.hwpx", "root", "application/octet-stream", b"zip");
        let text = String::from_utf8_lossy(&mp);
        assert!(text.contains("--b1\r\n"));
        assert!(text.contains(r#""name":"a.hwpx""#));
        assert!(text.ends_with("--b1--\r\n"));
    }

    #[test]
    fn executes_crud_and_export_against_mock_google_server() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let base = format!("http://{addr}");

        let handle = thread::spawn(move || {
            for _ in 0..8 {
                let (mut stream, _) = listener.accept().unwrap();
                let mut buf = [0u8; 8192];
                let n = stream.read(&mut buf).unwrap();
                let req = String::from_utf8_lossy(&buf[..n]).to_string();
                let first = req.lines().next().unwrap_or("");
                let method = first.split_whitespace().next().unwrap_or("");
                let target = first.split_whitespace().nth(1).unwrap_or("");

                let (status, ct, body): (&str, &str, Vec<u8>) = if target.starts_with("/drive/v3/about") {
                    ("200 OK", "application/json", br#"{"user":{"displayName":"Kim","emailAddress":"kim@example.com"}}"#.to_vec())
                } else if method == "GET" && target.starts_with("/drive/v3/files?") {
                    ("200 OK", "application/json", r#"{"files":[{"id":"doc1","name":"회의록","mimeType":"application/vnd.google-apps.document","parents":["root"]}]}"#.as_bytes().to_vec())
                } else if method == "GET" && target.starts_with("/drive/v3/files/doc1/export") {
                    ("200 OK", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", b"PK-DOCX".to_vec())
                } else if method == "GET" && target.starts_with("/drive/v3/files/doc1?") {
                    ("200 OK", "application/json", r#"{"id":"doc1","name":"회의록","mimeType":"application/vnd.google-apps.document","parents":["root"]}"#.as_bytes().to_vec())
                } else if target.starts_with("/upload/drive/v3/files") {
                    ("200 OK", "application/json", br#"{"id":"f2","name":"report.hwpx","mimeType":"application/vnd.hancom.hwpx","size":"4","parents":["root"]}"#.to_vec())
                } else if method == "POST" && target.starts_with("/drive/v3/files") {
                    ("200 OK", "application/json", br#"{"id":"dir1","name":"Projects","mimeType":"application/vnd.google-apps.folder","parents":["root"]}"#.to_vec())
                } else if method == "PATCH" && target.starts_with("/drive/v3/files/f2") {
                    ("200 OK", "application/json", br#"{"id":"f2","name":"final.hwpx","mimeType":"application/vnd.hancom.hwpx","parents":["root"]}"#.to_vec())
                } else {
                    ("404 Not Found", "application/json", br#"{"error":{"message":"not found"}}"#.to_vec())
                };
                let head = format!(
                    "HTTP/1.1 {status}\r\nContent-Type: {ct}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                    body.len()
                );
                stream.write_all(head.as_bytes()).unwrap();
                stream.write_all(&body).unwrap();
            }
        });

        let rec = test_record();
        assert_eq!(test_connection_at(&rec, &base).unwrap().as_deref(), Some("Kim (kim@example.com)"));
        let (_, _, listed) = list_entries_at(&rec, Some("root"), None, &base).unwrap();
        assert_eq!(listed[0].export_extension.as_deref(), Some("docx"));
        let (_, fname, _, exported, bytes) = read_file_at(&rec, "doc1", &base).unwrap();
        assert!(exported);
        assert_eq!(fname, "회의록.docx");
        assert_eq!(bytes, b"PK-DOCX");
        let uploaded = write_file_at(&rec, Some("root"), None, "report.hwpx", None, b"HWPX", &base).unwrap();
        assert_eq!(uploaded.id, "f2");
        let folder = create_folder_at(&rec, Some("root"), "Projects", &base).unwrap();
        assert!(folder.is_folder);
        let renamed = rename_entry_at(&rec, "f2", "final.hwpx", &base).unwrap();
        assert_eq!(renamed.name, "final.hwpx");
        delete_entry_at(&rec, "f2", &base).unwrap();
        handle.join().unwrap();
    }
}
