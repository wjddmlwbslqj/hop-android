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

const GRAPH_API_BASE: &str = "https://graph.microsoft.com/v1.0";

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct DriveInfoResponse {
    owner: Option<DriveOwner>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct DriveOwner {
    user: Option<GraphIdentity>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct GraphIdentity {
    display_name: Option<String>,
    email: Option<String>,
}

#[derive(Debug, Deserialize)]
struct DriveItemsResponse {
    #[serde(default)]
    value: Vec<GraphDriveItem>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct GraphDriveItem {
    id: String,
    name: String,
    size: Option<u64>,
    last_modified_date_time: Option<String>,
    e_tag: Option<String>,
    folder: Option<serde_json::Value>,
    file: Option<GraphFileFacet>,
    parent_reference: Option<GraphParentRef>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct GraphFileFacet {
    mime_type: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct GraphParentRef {
    id: Option<String>,
}

fn bearer_token(record: &DriveMountRecord) -> Result<&str, String> {
    record
        .access_token
        .as_deref()
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .ok_or_else(|| "OneDrive 액세스 토큰이 없습니다. 다시 로그인해 주세요.".to_string())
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

fn send_graph(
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
        .map_err(|e| sanitize_error_message(&format!("OneDrive 요청 구성 실패: {e}")))?;
    let agent = build_http_agent();
    let mut resp = agent
        .run(req)
        .map_err(|e| sanitize_error_message(&format!("OneDrive 연결 실패: {e}")))?;
    let status = resp.status().as_u16();
    let bytes = read_response_bytes(&mut resp, max_resp)?;
    Ok((status, bytes))
}

pub fn test_connection(record: &DriveMountRecord) -> Result<Option<String>, String> {
    test_connection_at(record, GRAPH_API_BASE)
}

pub fn test_connection_at(record: &DriveMountRecord, api_base: &str) -> Result<Option<String>, String> {
    let url = format!("{}/me/drive", api_base.trim_end_matches('/'));
    let (status, resp) = send_graph(record, Method::GET, &url, None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "OneDrive 연결 확인", &resp)?;
    let parsed: DriveInfoResponse =
        serde_json::from_slice(&resp).map_err(|e| format!("OneDrive 계정 정보 파싱 실패: {e}"))?;
    let label = parsed.owner.and_then(|o| o.user).and_then(|u| match (u.display_name, u.email) {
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
    list_entries_at(record, folder_id, query, GRAPH_API_BASE)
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

    let base = api_base.trim_end_matches('/');
    let url = if let Some(search) = query.map(str::trim).filter(|q| !q.is_empty()) {
        let escaped = search.replace('\'', "''");
        let mut parsed = Url::parse(&format!("{base}/me/drive/root"))
            .map_err(|_| "OneDrive 검색 URL 오류".to_string())?;
        parsed
            .path_segments_mut()
            .map_err(|_| "OneDrive 검색 URL 경로 오류".to_string())?
            .push(&format!("search(q='{escaped}')"));
        parsed.query_pairs_mut().append_pair("$top", "200");
        parsed.into()
    } else if resolved_folder == "root" {
        format!("{base}/me/drive/root/children?$top=200")
    } else {
        format!("{base}/me/drive/items/{resolved_folder}/children?$top=200")
    };

    let (status, resp) = send_graph(record, Method::GET, &url, None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "OneDrive 목록 조회", &resp)?;
    let parsed: DriveItemsResponse =
        serde_json::from_slice(&resp).map_err(|e| format!("OneDrive 목록 파싱 실패: {e}"))?;
    let mut entries: Vec<DriveEntry> = parsed
        .value
        .into_iter()
        .map(|item| map_graph_entry(item, resolved_folder))
        .collect();
    sort_entries(&mut entries);
    let folder_name = if resolved_folder == "root" {
        record.name.clone()
    } else {
        resolved_folder.to_string()
    };
    Ok((resolved_folder.to_string(), folder_name, entries))
}

pub fn read_file(record: &DriveMountRecord, item_id: &str) -> Result<(DriveEntry, Vec<u8>), String> {
    read_file_at(record, item_id, GRAPH_API_BASE)
}

pub fn read_file_at(
    record: &DriveMountRecord,
    item_id: &str,
    api_base: &str,
) -> Result<(DriveEntry, Vec<u8>), String> {
    let clean_id = validate_opaque_id(item_id)?;
    let base = api_base.trim_end_matches('/');
    let meta_url = format!("{base}/me/drive/items/{clean_id}");
    let (status, meta_bytes) =
        send_graph(record, Method::GET, &meta_url, None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "OneDrive 파일 정보 조회", &meta_bytes)?;
    let meta: GraphDriveItem =
        serde_json::from_slice(&meta_bytes).map_err(|e| format!("메타데이터 파싱 실패: {e}"))?;

    let content_url = format!("{base}/me/drive/items/{clean_id}/content");
    let (dl_status, bytes) =
        send_graph(record, Method::GET, &content_url, None, &[], MAX_DRIVE_FILE_BYTES)?;
    check_status(dl_status, "OneDrive 파일 다운로드", &bytes)?;
    Ok((map_graph_entry(meta, "root"), bytes))
}

pub fn write_file(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    item_id: Option<&str>,
    file_name: &str,
    mime_type: Option<&str>,
    bytes: &[u8],
) -> Result<DriveEntry, String> {
    write_file_at(record, parent_id, item_id, file_name, mime_type, bytes, GRAPH_API_BASE)
}

pub fn write_file_at(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    item_id: Option<&str>,
    file_name: &str,
    mime_type: Option<&str>,
    bytes: &[u8],
    api_base: &str,
) -> Result<DriveEntry, String> {
    if bytes.len() > MAX_DRIVE_FILE_BYTES {
        return Err("파일 크기가 최대 허용 한도(50 MiB)를 초과했습니다.".to_string());
    }
    let clean_name = validate_entry_name(file_name)?;
    let ct = mime_type.unwrap_or("application/octet-stream");
    let base = api_base.trim_end_matches('/');

    let url = if let Some(existing_id) = item_id.map(str::trim).filter(|v| !v.is_empty()) {
        validate_opaque_id(existing_id)?;
        format!("{base}/me/drive/items/{existing_id}/content")
    } else {
        let parent = parent_id
            .or(record.root_folder_id.as_deref())
            .map(str::trim)
            .filter(|v| !v.is_empty())
            .unwrap_or("root");
        validate_opaque_id(parent)?;
        let prefix = if parent == "root" {
            format!("{base}/me/drive/root:")
        } else {
            format!("{base}/me/drive/items/{parent}:")
        };
        let mut parsed = Url::parse(&prefix).map_err(|_| "OneDrive 업로드 URL 오류".to_string())?;
        {
            let mut segs = parsed
                .path_segments_mut()
                .map_err(|_| "OneDrive 업로드 URL 경로 오류".to_string())?;
            segs.push(&clean_name);
        }
        format!("{parsed}:/content")
    };

    let (status, resp) = send_graph(
        record,
        Method::PUT,
        &url,
        Some(ct),
        bytes,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "OneDrive 파일 업로드", &resp)?;
    let item: GraphDriveItem =
        serde_json::from_slice(&resp).map_err(|e| format!("OneDrive 업로드 응답 파싱 실패: {e}"))?;
    Ok(map_graph_entry(item, parent_id.unwrap_or("root")))
}

pub fn create_folder(
    record: &DriveMountRecord,
    parent_id: Option<&str>,
    name: &str,
) -> Result<DriveEntry, String> {
    create_folder_at(record, parent_id, name, GRAPH_API_BASE)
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
    let base = api_base.trim_end_matches('/');
    let url = if parent == "root" {
        format!("{base}/me/drive/root/children")
    } else {
        format!("{base}/me/drive/items/{parent}/children")
    };
    let payload = serde_json::to_vec(&json!({
        "name": clean_name,
        "folder": {},
        "@microsoft.graph.conflictBehavior": "fail",
    }))
    .map_err(|e| format!("JSON 직렬화 실패: {e}"))?;
    let (status, resp) = send_graph(
        record,
        Method::POST,
        &url,
        Some("application/json; charset=utf-8"),
        &payload,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "OneDrive 폴더 생성", &resp)?;
    let item: GraphDriveItem =
        serde_json::from_slice(&resp).map_err(|e| format!("폴더 응답 파싱 실패: {e}"))?;
    Ok(map_graph_entry(item, parent))
}

pub fn rename_entry(
    record: &DriveMountRecord,
    item_id: &str,
    new_name: &str,
) -> Result<DriveEntry, String> {
    rename_entry_at(record, item_id, new_name, GRAPH_API_BASE)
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
    let url = format!("{}/me/drive/items/{clean_id}", api_base.trim_end_matches('/'));
    let (status, resp) = send_graph(
        record,
        Method::PATCH,
        &url,
        Some("application/json; charset=utf-8"),
        &payload,
        MAX_DRIVE_METADATA_BYTES,
    )?;
    check_status(status, "OneDrive 이름 변경", &resp)?;
    let item: GraphDriveItem =
        serde_json::from_slice(&resp).map_err(|e| format!("이름 변경 응답 파싱 실패: {e}"))?;
    Ok(map_graph_entry(item, "root"))
}

pub fn delete_entry(record: &DriveMountRecord, item_id: &str) -> Result<(), String> {
    delete_entry_at(record, item_id, GRAPH_API_BASE)
}

pub fn delete_entry_at(
    record: &DriveMountRecord,
    item_id: &str,
    api_base: &str,
) -> Result<(), String> {
    let clean_id = validate_item_id(item_id)?;
    let url = format!("{}/me/drive/items/{clean_id}", api_base.trim_end_matches('/'));
    let (status, resp) =
        send_graph(record, Method::DELETE, &url, None, &[], MAX_DRIVE_METADATA_BYTES)?;
    check_status(status, "OneDrive 삭제", &resp)
}

fn map_graph_entry(item: GraphDriveItem, fallback_parent: &str) -> DriveEntry {
    let is_folder = item.folder.is_some();
    let mime_type = item.file.and_then(|f| f.mime_type);
    let parent_id = item
        .parent_reference
        .and_then(|p| p.id)
        .or_else(|| Some(fallback_parent.to_string()));
    DriveEntry {
        path: item.id.clone(),
        id: item.id,
        name: item.name,
        is_folder,
        size: if is_folder { None } else { item.size },
        modified_time: item.last_modified_date_time,
        mime_type,
        etag: item.e_tag,
        parent_id,
        read_only: false,
        export_extension: None,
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
            id: "od-1".to_string(),
            kind: DriveProviderKind::OneDrive,
            name: "OneDrive".to_string(),
            account_label: None,
            base_url: None,
            root_folder_id: Some("root".to_string()),
            username: None,
            password: None,
            access_token: Some("od-token".to_string()),
            refresh_token: None,
            token_expires_at: None,
            client_id: None,
            client_secret: None,
            created_at: "2026-12-16T00:00:00Z".to_string(),
            last_used_at: None,
        }
    }

    #[test]
    fn executes_crud_against_mock_onedrive_server() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = listener.local_addr().unwrap();
        let base = format!("http://{addr}/v1.0");

        let handle = thread::spawn(move || {
            for _ in 0..8 {
                let (mut stream, _) = listener.accept().unwrap();
                let mut buf = [0u8; 8192];
                let n = stream.read(&mut buf).unwrap();
                let req = String::from_utf8_lossy(&buf[..n]).to_string();
                let first = req.lines().next().unwrap_or("");
                let method = first.split_whitespace().next().unwrap_or("");
                let target = first.split_whitespace().nth(1).unwrap_or("");

                let (status, ct, body): (&str, &str, Vec<u8>) = if target == "/v1.0/me/drive" {
                    ("200 OK", "application/json", br#"{"owner":{"user":{"displayName":"Lee","email":"lee@example.com"}}}"#.to_vec())
                } else if method == "GET" && target.starts_with("/v1.0/me/drive/root/children") {
                    ("200 OK", "application/json", r#"{"value":[{"id":"od-item-1","name":"예산.xlsx","size":123,"file":{"mimeType":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},"parentReference":{"id":"root"}}]}"#.as_bytes().to_vec())
                } else if method == "GET" && target == "/v1.0/me/drive/items/od-item-1" {
                    ("200 OK", "application/json", r#"{"id":"od-item-1","name":"예산.xlsx","size":123,"file":{"mimeType":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},"parentReference":{"id":"root"}}"#.as_bytes().to_vec())
                } else if method == "GET" && target == "/v1.0/me/drive/items/od-item-1/content" {
                    ("200 OK", "application/octet-stream", b"XLSX".to_vec())
                } else if method == "PUT" && target.contains(":/content") {
                    ("201 Created", "application/json", br#"{"id":"od-item-2","name":"deck.pptx","size":4,"file":{"mimeType":"application/vnd.openxmlformats-officedocument.presentationml.presentation"},"parentReference":{"id":"root"}}"#.to_vec())
                } else if method == "POST" && target.ends_with("/children") {
                    ("201 Created", "application/json", br#"{"id":"od-dir-1","name":"Work","folder":{},"parentReference":{"id":"root"}}"#.to_vec())
                } else if method == "PATCH" && target == "/v1.0/me/drive/items/od-item-2" {
                    ("200 OK", "application/json", br#"{"id":"od-item-2","name":"final.pptx","size":4,"parentReference":{"id":"root"}}"#.to_vec())
                } else if method == "DELETE" && target == "/v1.0/me/drive/items/od-item-2" {
                    ("204 No Content", "text/plain", Vec::new())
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
        assert_eq!(test_connection_at(&rec, &base).unwrap().as_deref(), Some("Lee (lee@example.com)"));
        let (_, _, list) = list_entries_at(&rec, Some("root"), None, &base).unwrap();
        assert_eq!(list[0].name, "예산.xlsx");
        let (_, bytes) = read_file_at(&rec, "od-item-1", &base).unwrap();
        assert_eq!(bytes, b"XLSX");
        let saved = write_file_at(&rec, Some("root"), None, "deck.pptx", None, b"PPTX", &base).unwrap();
        assert_eq!(saved.id, "od-item-2");
        let dir = create_folder_at(&rec, Some("root"), "Work", &base).unwrap();
        assert!(dir.is_folder);
        let renamed = rename_entry_at(&rec, "od-item-2", "final.pptx", &base).unwrap();
        assert_eq!(renamed.name, "final.pptx");
        delete_entry_at(&rec, "od-item-2", &base).unwrap();
        handle.join().unwrap();
    }
}
