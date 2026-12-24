pub mod commands;
pub(crate) mod google_drive;
pub(crate) mod http_client;
pub(crate) mod oauth;
pub(crate) mod onedrive;
pub(crate) mod store;
pub(crate) mod webdav;

pub use http_client::build_http_agent;

use serde::{Deserialize, Serialize};
use std::time::{SystemTime, UNIX_EPOCH};

pub const MAX_DRIVE_FILE_BYTES: usize = 50 * 1024 * 1024;
pub const MAX_DRIVE_METADATA_BYTES: usize = 8 * 1024 * 1024;
pub const HTTP_TIMEOUT_SECS: u64 = 60;
pub const USER_AGENT: &str = concat!("HOP-Drive/", env!("CARGO_PKG_VERSION"));

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum DriveProviderKind {
    #[serde(rename = "google-drive")]
    GoogleDrive,
    #[serde(rename = "onedrive")]
    OneDrive,
    #[serde(rename = "webdav")]
    WebDav,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveMountSummary {
    pub id: String,
    pub kind: DriveProviderKind,
    pub name: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub account_label: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub base_url: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub root_folder_id: Option<String>,
    pub connected: bool,
    pub has_refresh_token: bool,
    pub created_at: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub last_used_at: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveEntry {
    pub id: String,
    pub name: String,
    pub path: String,
    pub is_folder: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub size: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub modified_time: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub mime_type: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub etag: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub parent_id: Option<String>,
    #[serde(default)]
    pub read_only: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub export_extension: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveListResult {
    pub mount_id: String,
    pub folder_id: String,
    pub folder_name: String,
    pub entries: Vec<DriveEntry>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveReadResult {
    pub entry: DriveEntry,
    pub file_name: String,
    pub mime_type: String,
    pub exported_from_google: bool,
    pub content_base64: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveWriteResult {
    pub entry: DriveEntry,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveTestResult {
    pub ok: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub account_label: Option<String>,
    pub message: String,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveCreateMountInput {
    pub kind: DriveProviderKind,
    pub name: String,
    #[serde(default)]
    pub base_url: Option<String>,
    #[serde(default)]
    pub root_folder_id: Option<String>,
    #[serde(default)]
    pub username: Option<String>,
    #[serde(default)]
    pub password: Option<String>,
    #[serde(default)]
    pub access_token: Option<String>,
    #[serde(default)]
    pub refresh_token: Option<String>,
    #[serde(default)]
    pub client_id: Option<String>,
    #[serde(default)]
    pub client_secret: Option<String>,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveOAuthStartRequest {
    pub kind: DriveProviderKind,
    pub name: String,
    #[serde(default)]
    pub client_id: Option<String>,
    #[serde(default)]
    pub client_secret: Option<String>,
    #[serde(default)]
    pub root_folder_id: Option<String>,
    #[serde(default)]
    pub use_custom_scheme: bool,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveOAuthStartResponse {
    pub session_id: String,
    pub auth_url: String,
    pub redirect_uri: String,
}

#[derive(Debug, Clone, Serialize)]
#[serde(tag = "status", rename_all = "camelCase")]
pub enum DriveOAuthPollResponse {
    #[serde(rename = "pending")]
    Pending,
    #[serde(rename = "codeReceived", rename_all = "camelCase")]
    CodeReceived { callback_url: String },
    #[serde(rename = "completed")]
    Completed { mount: DriveMountSummary },
    #[serde(rename = "failed")]
    Failed { message: String },
    #[serde(rename = "cancelled")]
    Cancelled,
}

pub fn read_response_bytes(
    resp: &mut ureq::http::Response<ureq::Body>,
    max_bytes: usize,
) -> Result<Vec<u8>, String> {
    if let Some(len) = resp
        .headers()
        .get("content-length")
        .and_then(|v| v.to_str().ok())
        .and_then(|s| s.trim().parse::<u64>().ok())
    {
        if len > max_bytes as u64 {
            return Err(format!(
                "응답 크기가 허용 한도({} MiB)를 초과했습니다.",
                max_bytes / (1024 * 1024)
            ));
        }
    }
    resp.body_mut()
        .with_config()
        .limit(max_bytes as u64)
        .read_to_vec()
        .map_err(|err| sanitize_error_message(&format!("응답 본문 읽기 실패: {err}")))
}

pub fn validate_item_id(raw: &str) -> Result<&str, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err("항목 ID가 비어 있습니다.".to_string());
    }
    if trimmed.chars().any(|c| c.is_control()) || trimmed.contains('\\') {
        return Err("잘못된 항목 경로 또는 ID입니다.".to_string());
    }
    for segment in trimmed.split('/') {
        if segment == "." || segment == ".." {
            return Err("상위 디렉터리 참조('..')는 허용되지 않습니다.".to_string());
        }
    }
    Ok(trimmed)
}

pub fn validate_opaque_id(raw: &str) -> Result<&str, String> {
    let clean = validate_item_id(raw)?;
    if clean.contains('/') {
        return Err("잘못된 항목 ID입니다.".to_string());
    }
    Ok(clean)
}

pub fn validate_entry_name(raw: &str) -> Result<String, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() || trimmed == "." || trimmed == ".." {
        return Err("이름이 비어 있거나 올바르지 않습니다.".to_string());
    }
    if trimmed.len() > 255 {
        return Err("이름이 너무 깁니다(최대 255바이트).".to_string());
    }
    if trimmed.contains('/') || trimmed.contains('\\') || trimmed.chars().any(|c| c.is_control()) {
        return Err("이름에 사용할 수 없는 문자가 포함되어 있습니다.".to_string());
    }
    Ok(trimmed.to_string())
}

pub fn unix_now_secs() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0)
}

pub fn now_rfc3339_secs() -> String {
    format_unix_rfc3339(unix_now_secs())
}

pub fn format_unix_rfc3339(secs: u64) -> String {
    let days = (secs / 86_400) as i64;
    let rem = secs % 86_400;
    let hour = rem / 3600;
    let min = (rem % 3600) / 60;
    let sec = rem % 60;
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = (yoe as i64) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = y + if m <= 2 { 1 } else { 0 };
    format!("{year:04}-{m:02}-{d:02}T{hour:02}:{min:02}:{sec:02}Z")
}

fn redact_after_marker(text: &mut String, marker: &str, stop_chars: &[char]) {
    let mut cursor = 0;
    while let Some(rel) = text[cursor..].find(marker) {
        let val_start = cursor + rel + marker.len();
        let tail = &text[val_start..];
        let val_len = tail
            .find(|c: char| c.is_whitespace() || stop_chars.contains(&c))
            .unwrap_or(tail.len());
        text.replace_range(val_start..val_start + val_len, "[REDACTED]");
        cursor = val_start + "[REDACTED]".len();
    }
}

pub fn sanitize_error_message(raw: &str) -> String {
    let mut out = raw.to_string();
    for prefix in ["Bearer ", "Basic "] {
        redact_after_marker(&mut out, prefix, &['"', '\'', ',', ';']);
    }
    for param in ["access_token=", "refresh_token=", "client_secret=", "password="] {
        redact_after_marker(&mut out, param, &['&', '"', '\'', '}']);
    }
    out
}

pub fn sort_entries(entries: &mut [DriveEntry]) {
    entries.sort_by(|a, b| {
        b.is_folder
            .cmp(&a.is_folder)
            .then_with(|| a.name.to_lowercase().cmp(&b.name.to_lowercase()))
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn validates_names_and_item_ids() {
        assert_eq!(validate_entry_name("  회의록.hwpx ").unwrap(), "회의록.hwpx");
        assert!(validate_entry_name("").is_err());
        assert!(validate_entry_name("..").is_err());
        assert!(validate_entry_name("a/b").is_err());
        assert!(validate_item_id("/docs/a.hwpx").is_ok());
        assert!(validate_item_id("../secret").is_err());
        assert!(validate_item_id("a/../b").is_err());
        assert_eq!(validate_opaque_id("abc123").unwrap(), "abc123");
        assert!(validate_opaque_id("abc/123").is_err());
    }

    #[test]
    fn formats_unix_epoch_cleanly() {
        assert_eq!(format_unix_rfc3339(0), "1970-01-01T00:00:00Z");
        assert_eq!(format_unix_rfc3339(1_700_000_000), "2023-11-14T22:13:20Z");
    }

    #[test]
    fn redacts_tokens_from_errors() {
        let leaked = "HTTP failed Bearer secret123 then Bearer secret456&access_token=abc999";
        let clean = sanitize_error_message(leaked);
        assert!(!clean.contains("secret123"));
        assert!(!clean.contains("secret456"));
        assert!(!clean.contains("abc999"));
        assert!(clean.contains("[REDACTED]"));
    }

    #[test]
    fn serializes_code_received_poll_response() {
        let val = serde_json::to_value(DriveOAuthPollResponse::CodeReceived {
            callback_url: "http://127.0.0.1:9/oauth/callback?code=abc&state=s1".to_string(),
        })
        .unwrap();
        assert_eq!(
            val,
            serde_json::json!({
                "status": "codeReceived",
                "callbackUrl": "http://127.0.0.1:9/oauth/callback?code=abc&state=s1"
            })
        );
    }
}
