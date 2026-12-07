//! Staged DOCX saves.
//!
//! The webview converts the edited document to DOCX bytes and writes them to a
//! staged sibling file; this module validates the container and atomically
//! replaces the target. The native engine never parses DOCX, so the session
//! drops its native core after the save.

use crate::commands::{ensure_target_parent, prepare_staged_file, staged_sibling_path};
use crate::recent_documents;
use crate::state::{AppState, DocumentFormat, DocumentSessionManager, SaveResult};
use std::path::{Path, PathBuf};
use tauri::{AppHandle, State};

const ZIP_LOCAL_HEADER: &[u8] = b"PK\x03\x04";
const DOCX_MAIN_PART: &[u8] = b"word/document.xml";

#[tauri::command]
pub fn prepare_staged_docx_save(app: AppHandle, target_path: String) -> Result<String, String> {
    prepare_staged_file(
        &app,
        PathBuf::from(target_path),
        ensure_docx_target_path,
        staged_docx_save_path,
    )
}

#[tauri::command]
pub fn commit_staged_docx_save(
    app: AppHandle,
    doc_id: String,
    staged_path: String,
    target_path: String,
    expected_revision: Option<u64>,
    allow_external_overwrite: Option<bool>,
    state: State<'_, AppState>,
) -> Result<SaveResult, String> {
    let target_path = PathBuf::from(target_path);
    let result = state
        .sessions
        .lock()
        .map_err(|_| crate::ui_text::text("session.lockFailed").to_string())?
        .commit_staged_docx_save(
            &doc_id,
            PathBuf::from(staged_path),
            target_path.clone(),
            expected_revision,
            allow_external_overwrite.unwrap_or(false),
        )?;
    let _ = recent_documents::record_document(&app, &target_path);
    Ok(result)
}

impl DocumentSessionManager {
    pub fn commit_staged_docx_save(
        &mut self,
        doc_id: &str,
        staged_path: PathBuf,
        target_path: PathBuf,
        expected_revision: Option<u64>,
        allow_external_overwrite: bool,
    ) -> Result<SaveResult, String> {
        let session = self.session_mut(doc_id)?;
        session.check_revision(expected_revision)?;
        if !allow_external_overwrite {
            session.check_external_modification_for_path(&target_path)?;
        }
        ensure_docx_extension(&target_path)?;
        let bytes = std::fs::read(&staged_path).map_err(|e| {
            crate::ui_text::text_with("save.stagingReadFailed", &[&staged_path.display(), &e])
        })?;
        validate_docx_bytes(&bytes)?;
        session.finish_save(target_path, &bytes, DocumentFormat::Docx, None)?;
        session.core = None;
        let _ = std::fs::remove_file(&staged_path);
        Ok(session.save_result())
    }
}

fn ensure_docx_target_path(path: &Path) -> Result<(), String> {
    ensure_target_parent(path, crate::ui_text::text("path.saveContext"))?;
    ensure_docx_extension(path)
}

fn ensure_docx_extension(path: &Path) -> Result<(), String> {
    if DocumentFormat::from_path(path).ok() == Some(DocumentFormat::Docx) {
        return Ok(());
    }
    Err(crate::ui_text::text_with(
        "save.docxOnlyTarget",
        &[&path.display()],
    ))
}

fn staged_docx_save_path(target_path: &Path) -> Result<PathBuf, String> {
    staged_sibling_path(target_path, ".hop-save-", ".tmp")
}

/// Cheap structural check: a ZIP container that names the main document part.
/// Full OOXML validation belongs to the converter that produced the bytes.
fn validate_docx_bytes(bytes: &[u8]) -> Result<(), String> {
    let has_main_part = bytes
        .windows(DOCX_MAIN_PART.len())
        .any(|window| window == DOCX_MAIN_PART);
    if bytes.starts_with(ZIP_LOCAL_HEADER) && has_main_part {
        Ok(())
    } else {
        Err(crate::ui_text::text("save.docxInvalid").to_string())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn docx_bytes() -> Vec<u8> {
        let mut bytes = ZIP_LOCAL_HEADER.to_vec();
        bytes.extend_from_slice(b"\x14\x00\x00\x00word/document.xml<w:document/>");
        bytes
    }

    fn open_session(manager: &mut DocumentSessionManager, path: &Path) -> String {
        manager
            .open_document_tracking(path.to_path_buf(), None)
            .unwrap()
            .doc_id
    }

    #[test]
    fn validate_docx_bytes_requires_zip_with_main_part() {
        assert!(validate_docx_bytes(&docx_bytes()).is_ok());
        assert!(validate_docx_bytes(b"PK\x03\x04word/other.xml").is_err());
        assert!(validate_docx_bytes(&[0xD0, 0xCF, 0x11, 0xE0]).is_err());
        assert!(validate_docx_bytes(&[]).is_err());
    }

    #[test]
    fn docx_target_path_requires_docx_extension_and_parent() {
        let dir = tempfile::tempdir().unwrap();
        assert!(ensure_docx_target_path(&dir.path().join("report.DOCX")).is_ok());
        assert!(ensure_docx_target_path(&dir.path().join("report.hwp")).is_err());
        assert!(ensure_docx_target_path(&dir.path().join("missing/report.docx")).is_err());
    }

    #[test]
    fn hwp_save_target_rejects_docx_paths() {
        assert!(DocumentFormat::Hwp.ensure_hwp_save_target().is_ok());
        assert!(DocumentFormat::Docx.ensure_hwp_save_target().is_err());
        assert!(DocumentFormat::Hwpx.ensure_hwp_save_target().is_err());
    }

    #[test]
    fn commit_writes_target_and_updates_session() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("report.docx");
        std::fs::write(&source, docx_bytes()).unwrap();
        let mut manager = DocumentSessionManager::default();
        let doc_id = open_session(&mut manager, &source);
        manager.mark_document_dirty(&doc_id).unwrap();
        let staged = staged_docx_save_path(&source).unwrap();
        let mut saved = docx_bytes();
        saved.extend_from_slice(b"edited");
        std::fs::write(&staged, &saved).unwrap();

        let result = manager
            .commit_staged_docx_save(&doc_id, staged.clone(), source.clone(), Some(1), false)
            .unwrap();

        assert_eq!(std::fs::read(&source).unwrap(), saved);
        assert!(!staged.exists());
        assert_eq!(result.format, DocumentFormat::Docx);
        assert_eq!(result.revision, 2);
        assert!(!result.dirty);
        assert!(manager.session(&doc_id).unwrap().core.is_none());
        assert!(
            !manager
                .external_modification_status(&doc_id, None)
                .unwrap()
                .changed
        );
    }

    #[test]
    fn commit_rejects_invalid_bytes_without_touching_target() {
        let dir = tempfile::tempdir().unwrap();
        let target = dir.path().join("report.docx");
        std::fs::write(&target, docx_bytes()).unwrap();
        let mut manager = DocumentSessionManager::default();
        let doc_id = open_session(&mut manager, &target);
        let staged = staged_docx_save_path(&target).unwrap();
        std::fs::write(&staged, [0xD0, 0xCF, 0x11, 0xE0]).unwrap();

        let error = manager
            .commit_staged_docx_save(&doc_id, staged, target.clone(), Some(1), false)
            .unwrap_err();

        assert_eq!(error, crate::ui_text::text("save.docxInvalid"));
        assert_eq!(std::fs::read(&target).unwrap(), docx_bytes());
        assert_eq!(manager.session(&doc_id).unwrap().revision, 1);
    }

    #[test]
    fn commit_rejects_stale_revision_and_non_docx_targets() {
        let dir = tempfile::tempdir().unwrap();
        let target = dir.path().join("report.docx");
        let mut manager = DocumentSessionManager::default();
        let doc_id = open_session(&mut manager, &target);
        let staged = dir.path().join("staged.tmp");
        std::fs::write(&staged, docx_bytes()).unwrap();

        assert!(manager
            .commit_staged_docx_save(&doc_id, staged.clone(), target, Some(9), false)
            .is_err());
        assert!(manager
            .commit_staged_docx_save(&doc_id, staged, dir.path().join("x.hwp"), Some(1), false)
            .is_err());
    }
}
