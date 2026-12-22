use crate::drive::{now_rfc3339_secs, DriveMountSummary, DriveProviderKind};
use serde::{Deserialize, Serialize};
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::{Mutex, OnceLock};
use tauri::{AppHandle, Manager};
use uuid::Uuid;

const DRIVE_MOUNTS_FILE: &str = "drive-mounts.json";
static STORE_LOCK: OnceLock<Mutex<()>> = OnceLock::new();

fn store_lock() -> &'static Mutex<()> {
    STORE_LOCK.get_or_init(|| Mutex::new(()))
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DriveMountRecord {
    pub id: String,
    pub kind: DriveProviderKind,
    pub name: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub account_label: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub base_url: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub root_folder_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub username: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub password: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub access_token: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub refresh_token: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub token_expires_at: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub client_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub client_secret: Option<String>,
    pub created_at: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub last_used_at: Option<String>,
}

impl DriveMountRecord {
    pub fn to_summary(&self) -> DriveMountSummary {
        let has_auth = match self.kind {
            DriveProviderKind::WebDav => {
                self.password.as_deref().is_some_and(|v| !v.is_empty())
                    || self.access_token.as_deref().is_some_and(|v| !v.is_empty())
                    || self.username.as_deref().is_some_and(|v| !v.is_empty())
            }
            DriveProviderKind::GoogleDrive | DriveProviderKind::OneDrive => {
                self.access_token.as_deref().is_some_and(|v| !v.is_empty())
                    || self.refresh_token.as_deref().is_some_and(|v| !v.is_empty())
            }
        };
        DriveMountSummary {
            id: self.id.clone(),
            kind: self.kind,
            name: self.name.clone(),
            account_label: self.account_label.clone(),
            base_url: self.base_url.clone(),
            root_folder_id: self.root_folder_id.clone(),
            connected: has_auth,
            has_refresh_token: self.refresh_token.as_deref().is_some_and(|v| !v.is_empty()),
            created_at: self.created_at.clone(),
            last_used_at: self.last_used_at.clone(),
        }
    }
}

#[derive(Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
struct DriveMountStoreFile {
    mounts: Vec<DriveMountRecord>,
}

pub fn store_path(app: &AppHandle) -> Result<PathBuf, String> {
    let dir = app
        .path()
        .app_data_dir()
        .map_err(|e| format!("드라이브 설정 디렉터리를 찾지 못했습니다: {e}"))?;
    Ok(dir.join(DRIVE_MOUNTS_FILE))
}

pub fn list_summaries(app: &AppHandle) -> Result<Vec<DriveMountSummary>, String> {
    list_summaries_at(&store_path(app)?)
}

pub fn remove_record(app: &AppHandle, mount_id: &str) -> Result<bool, String> {
    remove_record_at(&store_path(app)?, mount_id)
}

pub fn list_summaries_at(path: &Path) -> Result<Vec<DriveMountSummary>, String> {
    let _guard = store_lock().lock().map_err(|_| "드라이브 저장소 잠금 실패".to_string())?;
    let store = read_store(path)?;
    Ok(store.mounts.iter().map(DriveMountRecord::to_summary).collect())
}

pub fn get_record_at(path: &Path, mount_id: &str) -> Result<DriveMountRecord, String> {
    let _guard = store_lock().lock().map_err(|_| "드라이브 저장소 잠금 실패".to_string())?;
    let store = read_store(path)?;
    store
        .mounts
        .into_iter()
        .find(|item| item.id == mount_id)
        .ok_or_else(|| "연결된 드라이브를 찾을 수 없습니다.".to_string())
}

pub fn upsert_record_at(path: &Path, record: DriveMountRecord) -> Result<DriveMountSummary, String> {
    let _guard = store_lock().lock().map_err(|_| "드라이브 저장소 잠금 실패".to_string())?;
    let mut store = read_store(path)?;
    let summary = record.to_summary();
    if let Some(slot) = store.mounts.iter_mut().find(|item| item.id == record.id) {
        *slot = record;
    } else {
        store.mounts.push(record);
    }
    write_store(path, &store)?;
    Ok(summary)
}

pub fn update_tokens_at(
    path: &Path,
    mount_id: &str,
    access_token: String,
    refresh_token: Option<String>,
    token_expires_at: Option<u64>,
) -> Result<DriveMountRecord, String> {
    let _guard = store_lock().lock().map_err(|_| "드라이브 저장소 잠금 실패".to_string())?;
    let mut store = read_store(path)?;
    let slot = store
        .mounts
        .iter_mut()
        .find(|item| item.id == mount_id)
        .ok_or_else(|| "연결된 드라이브를 찾을 수 없습니다.".to_string())?;
    slot.access_token = Some(access_token);
    if let Some(refresh) = refresh_token.filter(|v| !v.is_empty()) {
        slot.refresh_token = Some(refresh);
    }
    if token_expires_at.is_some() {
        slot.token_expires_at = token_expires_at;
    }
    slot.last_used_at = Some(now_rfc3339_secs());
    let updated = slot.clone();
    write_store(path, &store)?;
    Ok(updated)
}

pub fn touch_last_used_at(path: &Path, mount_id: &str, account_label: Option<String>) {
    if let Ok(_guard) = store_lock().lock() {
        if let Ok(mut store) = read_store(path) {
            if let Some(slot) = store.mounts.iter_mut().find(|item| item.id == mount_id) {
                slot.last_used_at = Some(now_rfc3339_secs());
                if let Some(label) = account_label.filter(|v| !v.trim().is_empty()) {
                    slot.account_label = Some(label);
                }
                let _ = write_store(path, &store);
            }
        }
    }
}

pub fn remove_record_at(path: &Path, mount_id: &str) -> Result<bool, String> {
    let _guard = store_lock().lock().map_err(|_| "드라이브 저장소 잠금 실패".to_string())?;
    let mut store = read_store(path)?;
    let before = store.mounts.len();
    store.mounts.retain(|item| item.id != mount_id);
    if store.mounts.len() == before {
        return Ok(false);
    }
    write_store(path, &store)?;
    Ok(true)
}

fn read_store(path: &Path) -> Result<DriveMountStoreFile, String> {
    if !path.exists() {
        return Ok(DriveMountStoreFile::default());
    }
    let raw = fs::read_to_string(path).map_err(|e| format!("드라이브 목록 읽기 실패: {e}"))?;
    if raw.trim().is_empty() {
        return Ok(DriveMountStoreFile::default());
    }
    serde_json::from_str(&raw).map_err(|e| format!("드라이브 설정 파일 파싱 실패: {e}"))
}

fn write_store(path: &Path, store: &DriveMountStoreFile) -> Result<(), String> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent).map_err(|e| format!("드라이브 설정 디렉터리 생성 실패: {e}"))?;
    }
    let json = serde_json::to_string_pretty(store)
        .map_err(|e| format!("드라이브 설정 직렬화 실패: {e}"))?;
    let file_name = path
        .file_name()
        .and_then(|v| v.to_str())
        .unwrap_or(DRIVE_MOUNTS_FILE);
    let tmp = path.with_file_name(format!("{file_name}.{}.tmp", Uuid::new_v4()));
    write_private_file(&tmp, json.as_bytes())?;
    fs::rename(&tmp, path).map_err(|e| {
        let _ = fs::remove_file(&tmp);
        format!("드라이브 설정 저장 실패: {e}")
    })?;
    enforce_private_permissions(path);
    Ok(())
}

fn write_private_file(path: &Path, bytes: &[u8]) -> Result<(), String> {
    fs::write(path, bytes).map_err(|e| format!("드라이브 임시 파일 기록 실패: {e}"))?;
    enforce_private_permissions(path);
    Ok(())
}

fn enforce_private_permissions(path: &Path) {
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let _ = fs::set_permissions(path, fs::Permissions::from_mode(0o600));
    }
    #[cfg(not(unix))]
    {
        let _ = path;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use tempfile::TempDir;

    fn sample_record() -> DriveMountRecord {
        DriveMountRecord {
            id: "mount-1".to_string(),
            kind: DriveProviderKind::GoogleDrive,
            name: "내 구글 드라이브".to_string(),
            account_label: Some("user@example.com".to_string()),
            base_url: None,
            root_folder_id: Some("root".to_string()),
            username: Some("alice".to_string()),
            password: Some("super-secret-password".to_string()),
            access_token: Some("ya29.super-secret-access".to_string()),
            refresh_token: Some("1//super-secret-refresh".to_string()),
            token_expires_at: Some(1_900_000_000),
            client_id: Some("client-123".to_string()),
            client_secret: Some("secret-xyz".to_string()),
            created_at: "2026-12-16T00:00:00Z".to_string(),
            last_used_at: None,
        }
    }

    #[test]
    fn roundtrips_mounts_and_strips_secrets_from_summaries() {
        let tmp = TempDir::new().unwrap();
        let path = tmp.path().join("drive-mounts.json");

        let summary = upsert_record_at(&path, sample_record()).unwrap();
        assert!(summary.connected);
        assert!(summary.has_refresh_token);

        let serialized_summary = serde_json::to_string(&summary).unwrap();
        for secret in [
            "super-secret-password",
            "ya29.super-secret-access",
            "1//super-secret-refresh",
            "secret-xyz",
        ] {
            assert!(!serialized_summary.contains(secret));
        }

        let listed = list_summaries_at(&path).unwrap();
        assert_eq!(listed, vec![summary]);

        let updated = update_tokens_at(
            &path,
            "mount-1",
            "new-access".to_string(),
            Some("new-refresh".to_string()),
            Some(2_000_000_000),
        )
        .unwrap();
        assert_eq!(updated.access_token.as_deref(), Some("new-access"));
        assert_eq!(updated.refresh_token.as_deref(), Some("new-refresh"));
        assert!(updated.last_used_at.is_some());

        assert!(remove_record_at(&path, "mount-1").unwrap());
        assert!(!remove_record_at(&path, "mount-1").unwrap());
        assert!(list_summaries_at(&path).unwrap().is_empty());
    }
}
