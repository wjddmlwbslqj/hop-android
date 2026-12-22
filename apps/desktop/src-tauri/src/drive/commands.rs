use crate::drive::oauth::{
    cancel_oauth_flow, complete_oauth_from_callback_url, ensure_fresh_access_token,
    force_refresh_access_token, poll_oauth_flow, start_oauth_flow, DriveOAuthState,
};
use crate::drive::store::{
    get_record_at, list_summaries, remove_record, store_path, touch_last_used_at, upsert_record_at,
    DriveMountRecord,
};
use crate::drive::{
    google_drive, now_rfc3339_secs, onedrive, webdav, DriveCreateMountInput, DriveEntry,
    DriveListResult, DriveMountSummary, DriveOAuthPollResponse, DriveOAuthStartRequest,
    DriveOAuthStartResponse, DriveProviderKind, DriveReadResult, DriveTestResult, DriveWriteResult,
    MAX_DRIVE_FILE_BYTES,
};
use base64::engine::general_purpose::STANDARD as BASE64_STD;
use base64::Engine as _;
use std::path::Path;
use tauri::{AppHandle, State};
use uuid::Uuid;

async fn run_blocking<T, F>(work: F) -> Result<T, String>
where
    T: Send + 'static,
    F: FnOnce() -> Result<T, String> + Send + 'static,
{
    tauri::async_runtime::spawn_blocking(work)
        .await
        .map_err(|e| format!("백그라운드 작업 실행 오류: {e}"))?
}

fn trim_opt(val: Option<String>) -> Option<String> {
    val.map(|v| v.trim().to_string()).filter(|v| !v.is_empty())
}

fn with_refreshed_retry<T, F>(store_file: &Path, mount_id: &str, op: F) -> Result<T, String>
where
    F: Fn(&DriveMountRecord) -> Result<T, String>,
{
    let initial = get_record_at(store_file, mount_id)?;
    let rec = match initial.kind {
        DriveProviderKind::GoogleDrive | DriveProviderKind::OneDrive => {
            ensure_fresh_access_token(store_file, initial)?
        }
        DriveProviderKind::WebDav => initial,
    };
    match op(&rec) {
        Ok(val) => Ok(val),
        Err(err)
            if err.contains("401")
                && rec.kind != DriveProviderKind::WebDav
                && rec.refresh_token.as_deref().is_some_and(|v| !v.is_empty())
                && rec.client_id.as_deref().is_some_and(|v| !v.is_empty()) =>
        {
            let refreshed = force_refresh_access_token(store_file, rec)?;
            op(&refreshed)
        }
        Err(err) => Err(err),
    }
}

fn test_record_connection(record: &DriveMountRecord) -> Result<Option<String>, String> {
    match record.kind {
        DriveProviderKind::WebDav => webdav::test_connection(record),
        DriveProviderKind::GoogleDrive => google_drive::test_connection(record),
        DriveProviderKind::OneDrive => onedrive::test_connection(record),
    }
}

#[tauri::command]
pub async fn drive_list_mounts(app: AppHandle) -> Result<Vec<DriveMountSummary>, String> {
    run_blocking(move || list_summaries(&app)).await
}

#[tauri::command]
pub async fn drive_add_mount(
    app: AppHandle,
    input: DriveCreateMountInput,
) -> Result<DriveMountSummary, String> {
    run_blocking(move || {
        let name = input.name.trim();
        if name.is_empty() {
            return Err("드라이브 이름을 입력해 주세요.".to_string());
        }
        let base_url = match input.kind {
            DriveProviderKind::WebDav => {
                let raw = input.base_url.as_deref().unwrap_or("");
                Some(webdav::validate_webdav_base_url(raw)?)
            }
            DriveProviderKind::GoogleDrive | DriveProviderKind::OneDrive => None,
        };
        let root_folder_id = match input.kind {
            DriveProviderKind::WebDav => Some(webdav::normalize_rel_path(input.root_folder_id.as_deref())?),
            DriveProviderKind::GoogleDrive | DriveProviderKind::OneDrive => {
                trim_opt(input.root_folder_id).or_else(|| Some("root".to_string()))
            }
        };
        let access_token = trim_opt(input.access_token);
        let refresh_token = trim_opt(input.refresh_token);
        if input.kind != DriveProviderKind::WebDav && access_token.is_none() && refresh_token.is_none() {
            return Err("액세스 토큰 또는 OAuth 로그인이 필요합니다.".to_string());
        }
        let mut record = DriveMountRecord {
            id: Uuid::new_v4().to_string(),
            kind: input.kind,
            name: name.to_string(),
            account_label: None,
            base_url,
            root_folder_id,
            username: trim_opt(input.username),
            password: input.password.filter(|p| !p.is_empty()),
            access_token,
            refresh_token,
            token_expires_at: None,
            client_id: trim_opt(input.client_id),
            client_secret: trim_opt(input.client_secret),
            created_at: now_rfc3339_secs(),
            last_used_at: Some(now_rfc3339_secs()),
        };
        record.account_label = test_record_connection(&record)?;
        let path = store_path(&app)?;
        upsert_record_at(&path, record)
    })
    .await
}

#[tauri::command]
pub async fn drive_remove_mount(app: AppHandle, mount_id: String) -> Result<bool, String> {
    run_blocking(move || remove_record(&app, &mount_id)).await
}

#[tauri::command]
pub async fn drive_test_mount(app: AppHandle, mount_id: String) -> Result<DriveTestResult, String> {
    run_blocking(move || {
        let store_file = store_path(&app)?;
        match with_refreshed_retry(&store_file, &mount_id, test_record_connection) {
            Ok(label) => {
                touch_last_used_at(&store_file, &mount_id, label.clone());
                Ok(DriveTestResult {
                    ok: true,
                    account_label: label,
                    message: "드라이브 연결이 정상입니다.".to_string(),
                })
            }
            Err(err) => Ok(DriveTestResult {
                ok: false,
                account_label: None,
                message: err,
            }),
        }
    })
    .await
}

#[tauri::command]
pub async fn drive_oauth_start(
    app: AppHandle,
    oauth_state: State<'_, DriveOAuthState>,
    request: DriveOAuthStartRequest,
) -> Result<DriveOAuthStartResponse, String> {
    start_oauth_flow(&app, &oauth_state, request)
}

#[tauri::command]
pub async fn drive_oauth_poll(
    oauth_state: State<'_, DriveOAuthState>,
    session_id: String,
) -> Result<DriveOAuthPollResponse, String> {
    poll_oauth_flow(&oauth_state, &session_id)
}

#[tauri::command]
pub async fn drive_oauth_complete_url(
    app: AppHandle,
    oauth_state: State<'_, DriveOAuthState>,
    session_id: String,
    callback_url: String,
) -> Result<DriveMountSummary, String> {
    let state = oauth_state.inner().clone();
    run_blocking(move || complete_oauth_from_callback_url(&app, &state, &session_id, &callback_url)).await
}

#[tauri::command]
pub async fn drive_oauth_cancel(
    oauth_state: State<'_, DriveOAuthState>,
    session_id: String,
) -> Result<(), String> {
    cancel_oauth_flow(&oauth_state, &session_id)
}

#[tauri::command]
pub async fn drive_list_entries(
    app: AppHandle,
    mount_id: String,
    folder_id: Option<String>,
    query: Option<String>,
) -> Result<DriveListResult, String> {
    run_blocking(move || {
        let store_file = store_path(&app)?;
        let (resolved_id, folder_name, entries) =
            with_refreshed_retry(&store_file, &mount_id, |rec| match rec.kind {
                DriveProviderKind::WebDav => {
                    webdav::list_entries(rec, folder_id.as_deref(), query.as_deref())
                }
                DriveProviderKind::GoogleDrive => {
                    google_drive::list_entries(rec, folder_id.as_deref(), query.as_deref())
                }
                DriveProviderKind::OneDrive => {
                    onedrive::list_entries(rec, folder_id.as_deref(), query.as_deref())
                }
            })?;
        touch_last_used_at(&store_file, &mount_id, None);
        Ok(DriveListResult {
            mount_id,
            folder_id: resolved_id,
            folder_name,
            entries,
        })
    })
    .await
}

#[tauri::command]
pub async fn drive_read_file(
    app: AppHandle,
    mount_id: String,
    item_id: String,
) -> Result<DriveReadResult, String> {
    run_blocking(move || {
        let store_file = store_path(&app)?;
        let result = with_refreshed_retry(&store_file, &mount_id, |rec| match rec.kind {
            DriveProviderKind::WebDav => {
                let (entry, bytes) = webdav::read_file(rec, &item_id)?;
                let mime = entry
                    .mime_type
                    .clone()
                    .unwrap_or_else(|| "application/octet-stream".to_string());
                let name = entry.name.clone();
                Ok((entry, name, mime, false, bytes))
            }
            DriveProviderKind::GoogleDrive => google_drive::read_file(rec, &item_id),
            DriveProviderKind::OneDrive => {
                let (entry, bytes) = onedrive::read_file(rec, &item_id)?;
                let mime = entry
                    .mime_type
                    .clone()
                    .unwrap_or_else(|| "application/octet-stream".to_string());
                let name = entry.name.clone();
                Ok((entry, name, mime, false, bytes))
            }
        })?;
        touch_last_used_at(&store_file, &mount_id, None);
        let (entry, file_name, mime_type, exported_from_google, bytes) = result;
        Ok(DriveReadResult {
            entry,
            file_name,
            mime_type,
            exported_from_google,
            content_base64: BASE64_STD.encode(&bytes),
        })
    })
    .await
}

#[tauri::command]
pub async fn drive_write_file(
    app: AppHandle,
    mount_id: String,
    parent_id: Option<String>,
    item_id: Option<String>,
    file_name: String,
    mime_type: Option<String>,
    content_base64: String,
) -> Result<DriveWriteResult, String> {
    run_blocking(move || {
        let bytes = BASE64_STD
            .decode(content_base64.trim())
            .map_err(|_| "업로드 데이터(Base64) 디코딩에 실패했습니다.".to_string())?;
        if bytes.len() > MAX_DRIVE_FILE_BYTES {
            return Err("업로드 파일이 최대 허용 크기(50 MiB)를 초과했습니다.".to_string());
        }
        let store_file = store_path(&app)?;
        let entry = with_refreshed_retry(&store_file, &mount_id, |rec| match rec.kind {
            DriveProviderKind::WebDav => webdav::write_file(
                rec,
                parent_id.as_deref(),
                item_id.as_deref(),
                &file_name,
                mime_type.as_deref(),
                &bytes,
            ),
            DriveProviderKind::GoogleDrive => google_drive::write_file(
                rec,
                parent_id.as_deref(),
                item_id.as_deref(),
                &file_name,
                mime_type.as_deref(),
                &bytes,
            ),
            DriveProviderKind::OneDrive => onedrive::write_file(
                rec,
                parent_id.as_deref(),
                item_id.as_deref(),
                &file_name,
                mime_type.as_deref(),
                &bytes,
            ),
        })?;
        touch_last_used_at(&store_file, &mount_id, None);
        Ok(DriveWriteResult { entry })
    })
    .await
}

#[tauri::command]
pub async fn drive_create_folder(
    app: AppHandle,
    mount_id: String,
    parent_id: Option<String>,
    name: String,
) -> Result<DriveEntry, String> {
    run_blocking(move || {
        let store_file = store_path(&app)?;
        let entry = with_refreshed_retry(&store_file, &mount_id, |rec| match rec.kind {
            DriveProviderKind::WebDav => webdav::create_folder(rec, parent_id.as_deref(), &name),
            DriveProviderKind::GoogleDrive => {
                google_drive::create_folder(rec, parent_id.as_deref(), &name)
            }
            DriveProviderKind::OneDrive => {
                onedrive::create_folder(rec, parent_id.as_deref(), &name)
            }
        })?;
        touch_last_used_at(&store_file, &mount_id, None);
        Ok(entry)
    })
    .await
}

#[tauri::command]
pub async fn drive_rename_entry(
    app: AppHandle,
    mount_id: String,
    item_id: String,
    new_name: String,
) -> Result<DriveEntry, String> {
    run_blocking(move || {
        let store_file = store_path(&app)?;
        let entry = with_refreshed_retry(&store_file, &mount_id, |rec| match rec.kind {
            DriveProviderKind::WebDav => webdav::rename_entry(rec, &item_id, &new_name),
            DriveProviderKind::GoogleDrive => google_drive::rename_entry(rec, &item_id, &new_name),
            DriveProviderKind::OneDrive => onedrive::rename_entry(rec, &item_id, &new_name),
        })?;
        touch_last_used_at(&store_file, &mount_id, None);
        Ok(entry)
    })
    .await
}

#[tauri::command]
pub async fn drive_delete_entry(
    app: AppHandle,
    mount_id: String,
    item_id: String,
) -> Result<(), String> {
    run_blocking(move || {
        let store_file = store_path(&app)?;
        with_refreshed_retry(&store_file, &mount_id, |rec| match rec.kind {
            DriveProviderKind::WebDav => webdav::delete_entry(rec, &item_id),
            DriveProviderKind::GoogleDrive => google_drive::delete_entry(rec, &item_id),
            DriveProviderKind::OneDrive => onedrive::delete_entry(rec, &item_id),
        })?;
        touch_last_used_at(&store_file, &mount_id, None);
        Ok(())
    })
    .await
}
