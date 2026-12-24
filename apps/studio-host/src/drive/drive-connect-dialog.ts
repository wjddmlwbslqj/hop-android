import {
  openExternalUrlOnAndroid,
  subscribeAndroidOAuthCallback,
  takePendingAndroidOAuthCallback,
} from '../core/android-bridge';
import { detectDesktopPlatform } from '../core/platform';
import { t } from '../hop-i18n';
import type { DriveClient } from './drive-client';
import type { DriveMountSummary, DriveProviderKind } from './drive-types';

type CloudAuthMode = 'oauth' | 'token';

function createLabeledField(
  labelText: string,
  opts: { type?: string; value?: string; placeholder?: string } = {},
): { wrap: HTMLElement; input: HTMLInputElement } {
  const wrap = document.createElement('label');
  wrap.className = 'hop-drive-field';
  const span = document.createElement('span');
  span.className = 'hop-drive-field-label';
  span.textContent = labelText;
  const input = document.createElement('input');
  input.type = opts.type ?? 'text';
  input.className = 'hop-drive-input';
  if (opts.value) input.value = opts.value;
  if (opts.placeholder) input.placeholder = opts.placeholder;
  wrap.append(span, input);
  return { wrap, input };
}

export function openDriveConnectDialog(client: DriveClient): Promise<DriveMountSummary | null> {
  return new Promise((resolve) => {
    document.getElementById('hop-drive-connect-backdrop')?.remove();

    let kind: DriveProviderKind = 'google-drive';
    let authMode: CloudAuthMode = 'oauth';
    let activeSessionId: string | null = null;
    let pollTimer: number | null = null;
    let unsubAndroidCb: (() => void) | null = null;
    let busy = false;
    let closed = false;

    const backdrop = document.createElement('div');
    backdrop.id = 'hop-drive-connect-backdrop';
    backdrop.className = 'hop-drive-backdrop';
    const dialog = document.createElement('div');
    dialog.className = 'hop-drive-dialog hop-drive-connect-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.tabIndex = -1;

    const header = document.createElement('div');
    header.className = 'hop-drive-dialog-header';
    const title = document.createElement('h2');
    title.className = 'hop-drive-dialog-title';
    title.textContent = t('hop.drive.connectDialogTitle');
    const closeX = document.createElement('button');
    closeX.type = 'button';
    closeX.className = 'hop-drive-icon-btn';
    closeX.textContent = '×';
    closeX.setAttribute('aria-label', t('hop.drive.closeBtn'));
    header.append(title, closeX);

    const tabs = document.createElement('div');
    tabs.className = 'hop-drive-tabs';
    tabs.setAttribute('role', 'tablist');
    const providerTabs: Array<{ id: DriveProviderKind; label: string }> = [
      { id: 'google-drive', label: t('hop.drive.tabGoogle') },
      { id: 'onedrive', label: t('hop.drive.tabOneDrive') },
      { id: 'webdav', label: t('hop.drive.tabWebDav') },
    ];
    const tabButtons = new Map<DriveProviderKind, HTMLButtonElement>();
    for (const item of providerTabs) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'hop-drive-tab';
      btn.textContent = item.label;
      btn.addEventListener('click', () => {
        if (busy) return;
        kind = item.id;
        syncVisibility();
      });
      tabButtons.set(item.id, btn);
      tabs.appendChild(btn);
    }

    const body = document.createElement('div');
    body.className = 'hop-drive-connect-body';
    const nameField = createLabeledField(t('hop.drive.fieldName'), { value: t('hop.drive.tabGoogle') });

    const authSwitch = document.createElement('div');
    authSwitch.className = 'hop-drive-auth-switch';
    const oauthRadioBtn = document.createElement('button');
    oauthRadioBtn.type = 'button';
    oauthRadioBtn.className = 'hop-drive-pill-btn';
    oauthRadioBtn.textContent = t('hop.drive.authModeOAuth');
    const tokenRadioBtn = document.createElement('button');
    tokenRadioBtn.type = 'button';
    tokenRadioBtn.className = 'hop-drive-pill-btn';
    tokenRadioBtn.textContent = t('hop.drive.authModeToken');
    authSwitch.append(oauthRadioBtn, tokenRadioBtn);

    const oauthSection = document.createElement('div');
    oauthSection.className = 'hop-drive-section';
    const clientIdField = createLabeledField(t('hop.drive.fieldClientId'));
    const clientSecretField = createLabeledField(t('hop.drive.fieldClientSecret'), { type: 'password' });
    const oauthHint = document.createElement('p');
    oauthHint.className = 'hop-drive-hint';
    oauthHint.textContent = t('hop.drive.oauthHint');
    const oauthActions = document.createElement('div');
    oauthActions.className = 'hop-drive-inline-actions';
    const startOAuthBtn = document.createElement('button');
    startOAuthBtn.type = 'button';
    startOAuthBtn.className = 'hop-drive-btn hop-drive-btn-primary';
    startOAuthBtn.textContent = t('hop.drive.oauthBrowserBtn');
    const cancelOAuthBtn = document.createElement('button');
    cancelOAuthBtn.type = 'button';
    cancelOAuthBtn.className = 'hop-drive-btn';
    cancelOAuthBtn.textContent = t('hop.drive.oauthCancelBtn');
    cancelOAuthBtn.hidden = true;
    oauthActions.append(startOAuthBtn, cancelOAuthBtn);

    const pasteWrap = document.createElement('div');
    pasteWrap.className = 'hop-drive-oauth-paste';
    pasteWrap.hidden = true;
    const pasteField = createLabeledField(t('hop.drive.oauthPasteLabel'), { placeholder: 'http://127.0.0.1:.../oauth/callback?code=...' });
    const completePasteBtn = document.createElement('button');
    completePasteBtn.type = 'button';
    completePasteBtn.className = 'hop-drive-btn';
    completePasteBtn.textContent = t('hop.drive.oauthCompleteBtn');
    pasteWrap.append(pasteField.wrap, completePasteBtn);
    oauthSection.append(clientIdField.wrap, clientSecretField.wrap, oauthHint, oauthActions, pasteWrap);

    const tokenSection = document.createElement('div');
    tokenSection.className = 'hop-drive-section';
    const accessTokenField = createLabeledField(t('hop.drive.fieldAccessToken'), { type: 'password' });
    const refreshTokenField = createLabeledField(t('hop.drive.fieldRefreshToken'), { type: 'password' });
    tokenSection.append(accessTokenField.wrap, refreshTokenField.wrap);

    const webdavSection = document.createElement('div');
    webdavSection.className = 'hop-drive-section';
    const serverUrlField = createLabeledField(t('hop.drive.fieldServerUrl'), { placeholder: 'https://nas.example.com/dav' });
    const usernameField = createLabeledField(t('hop.drive.fieldUsername'));
    const passwordField = createLabeledField(t('hop.drive.fieldPassword'), { type: 'password' });
    webdavSection.append(serverUrlField.wrap, usernameField.wrap, passwordField.wrap);

    const rootFolderField = createLabeledField(t('hop.drive.fieldRootPath'), { placeholder: 'root / /Documents' });
    const statusBox = document.createElement('div');
    statusBox.className = 'hop-drive-status-msg';
    statusBox.hidden = true;

    body.append(nameField.wrap, authSwitch, oauthSection, tokenSection, webdavSection, rootFolderField.wrap, statusBox);

    const footer = document.createElement('div');
    footer.className = 'hop-drive-dialog-footer';
    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'hop-drive-btn';
    cancelBtn.textContent = t('hop.drive.closeBtn');
    const submitBtn = document.createElement('button');
    submitBtn.type = 'button';
    submitBtn.className = 'hop-drive-btn hop-drive-btn-primary';
    submitBtn.textContent = t('hop.drive.connectBtn');
    footer.append(cancelBtn, submitBtn);

    dialog.append(header, tabs, body, footer);
    backdrop.appendChild(dialog);
    document.body.appendChild(backdrop);

    let removeReturnListeners: (() => void) | null = null;
    let polling = false;
    let completing = false;
    let activeUseCustomScheme = false;

    const stopOAuthPolling = () => {
      if (pollTimer !== null) {
        window.clearInterval(pollTimer);
        pollTimer = null;
      }
      unsubAndroidCb?.();
      unsubAndroidCb = null;
      removeReturnListeners?.();
      removeReturnListeners = null;
      polling = false;
    };

    const cleanupSession = () => {
      stopOAuthPolling();
      completing = false;
      if (activeSessionId) {
        void client.cancelOAuth(activeSessionId).catch(() => undefined);
        activeSessionId = null;
      }
    };

    const finish = (mount: DriveMountSummary | null) => {
      if (closed) return;
      closed = true;
      cleanupSession();
      window.removeEventListener('keydown', onKeyDown, true);
      backdrop.remove();
      resolve(mount);
    };

    const setStatus = (msg: string | null, isError = false) => {
      statusBox.hidden = !msg;
      statusBox.textContent = msg ?? '';
      statusBox.classList.toggle('is-error', isError);
    };

    const syncVisibility = () => {
      for (const [id, btn] of tabButtons.entries()) {
        btn.classList.toggle('is-active', kind === id);
      }
      const isCloud = kind !== 'webdav';
      authSwitch.hidden = !isCloud;
      oauthSection.hidden = !isCloud || authMode !== 'oauth';
      tokenSection.hidden = !isCloud || authMode !== 'token';
      webdavSection.hidden = isCloud;
      oauthRadioBtn.classList.toggle('is-active', authMode === 'oauth');
      tokenRadioBtn.classList.toggle('is-active', authMode === 'token');
      submitBtn.hidden = isCloud && authMode === 'oauth';
      oauthHint.textContent =
        kind === 'google-drive' ? t('hop.drive.oauthHintGoogle') : t('hop.drive.oauthHint');
      pasteField.input.placeholder =
        detectDesktopPlatform() === 'android' && kind !== 'google-drive'
          ? 'net.golbin.hop://oauth/callback?code=...'
          : 'http://127.0.0.1:.../oauth/callback?code=...';
      const defaultLabels = new Set([t('hop.drive.tabGoogle'), t('hop.drive.tabOneDrive'), t('hop.drive.tabWebDav')]);
      if (!nameField.input.value.trim() || defaultLabels.has(nameField.input.value.trim())) {
        nameField.input.value = t(kind === 'google-drive' ? 'hop.drive.tabGoogle' : kind === 'onedrive' ? 'hop.drive.tabOneDrive' : 'hop.drive.tabWebDav');
      }
      setStatus(null);
    };

    const resetOAuthControls = () => {
      busy = false;
      completing = false;
      startOAuthBtn.disabled = false;
      cancelOAuthBtn.hidden = true;
    };

    const pollOnce = async () => {
      if (!activeSessionId || closed || polling || completing) return;
      polling = true;
      try {
        if (activeUseCustomScheme) {
          const pendingUrl = takePendingAndroidOAuthCallback();
          if (pendingUrl) {
            polling = false;
            await completeFromUrl(pendingUrl);
            return;
          }
        }
        const res = await client.pollOAuth(activeSessionId);
        if (res.status === 'codeReceived') {
          if (document.hidden) return;
          polling = false;
          await completeFromUrl(res.callbackUrl);
          return;
        }
        if (res.status === 'completed') {
          activeSessionId = null;
          finish(res.mount);
        } else if (res.status === 'failed') {
          stopOAuthPolling();
          activeSessionId = null;
          resetOAuthControls();
          setStatus(res.message, true);
        } else if (res.status === 'cancelled') {
          stopOAuthPolling();
          activeSessionId = null;
          resetOAuthControls();
        }
      } catch {
        // Keep polling until cancelled or completed
      } finally {
        polling = false;
      }
    };

    const completeFromUrl = async (url: string) => {
      const trimmed = url.trim();
      if (!activeSessionId || !trimmed) return;
      if (/[?&]done=1(?:&|$)/.test(trimmed) && !/[?&](?:code|error)=/.test(trimmed)) {
        void pollOnce();
        return;
      }
      if (completing) return;
      completing = true;
      const sessionId = activeSessionId;
      stopOAuthPolling();
      setStatus(t('hop.drive.connecting'));
      try {
        if (detectDesktopPlatform() === 'android') {
          await new Promise<void>((r) => setTimeout(r, 250));
          if (closed || activeSessionId !== sessionId) return;
        }
        const mount = await client.completeOAuthUrl(sessionId, trimmed);
        if (closed || activeSessionId !== sessionId) return;
        activeSessionId = null;
        finish(mount);
      } catch (err) {
        if (closed || activeSessionId !== sessionId) return;
        activeSessionId = null;
        resetOAuthControls();
        setStatus(err instanceof Error ? err.message : String(err), true);
      }
    };

    oauthRadioBtn.addEventListener('click', () => {
      if (busy) return;
      authMode = 'oauth';
      syncVisibility();
    });
    tokenRadioBtn.addEventListener('click', () => {
      if (busy) return;
      authMode = 'token';
      syncVisibility();
    });

    startOAuthBtn.addEventListener('click', async () => {
      if (!client.isAvailable()) {
        setStatus(t('hop.drive.desktopRequired'), true);
        return;
      }
      if (busy) return;
      busy = true;
      setStatus(t('hop.drive.oauthWaiting'));
      startOAuthBtn.disabled = true;
      try {
        const isAndroid = detectDesktopPlatform() === 'android';
        const useCustomScheme = isAndroid && kind !== 'google-drive';
        const started = await client.startOAuth({
          kind,
          name: nameField.input.value.trim(),
          clientId: clientIdField.input.value.trim() || undefined,
          clientSecret: clientSecretField.input.value.trim() || undefined,
          rootFolderId: rootFolderField.input.value.trim() || undefined,
          useCustomScheme,
        });
        activeSessionId = started.sessionId;
        activeUseCustomScheme = useCustomScheme;
        pasteWrap.hidden = false;
        cancelOAuthBtn.hidden = false;
        if (isAndroid) {
          openExternalUrlOnAndroid(started.authUrl, false);
        }
        if (useCustomScheme) {
          unsubAndroidCb = subscribeAndroidOAuthCallback((url) => void completeFromUrl(url));
        }
        const onReturn = () => void pollOnce();
        const onVisibility = () => {
          if (!document.hidden) void pollOnce();
        };
        window.addEventListener('focus', onReturn);
        document.addEventListener('visibilitychange', onVisibility);
        removeReturnListeners = () => {
          window.removeEventListener('focus', onReturn);
          document.removeEventListener('visibilitychange', onVisibility);
        };
        pollTimer = window.setInterval(() => void pollOnce(), 1200);
      } catch (err) {
        resetOAuthControls();
        setStatus(err instanceof Error ? err.message : String(err), true);
      }
    });

    cancelOAuthBtn.addEventListener('click', () => {
      cleanupSession();
      busy = false;
      startOAuthBtn.disabled = false;
      cancelOAuthBtn.hidden = true;
      setStatus(null);
    });
    completePasteBtn.addEventListener('click', () => void completeFromUrl(pasteField.input.value));

    submitBtn.addEventListener('click', async () => {
      if (!client.isAvailable()) {
        setStatus(t('hop.drive.desktopRequired'), true);
        return;
      }
      if (busy) return;
      busy = true;
      submitBtn.disabled = true;
      setStatus(t('hop.drive.connecting'));
      try {
        const mount = await client.addMount({
          kind,
          name: nameField.input.value.trim(),
          baseUrl: kind === 'webdav' ? serverUrlField.input.value.trim() : undefined,
          rootFolderId: rootFolderField.input.value.trim() || undefined,
          username: kind === 'webdav' ? usernameField.input.value.trim() || undefined : undefined,
          password: kind === 'webdav' ? passwordField.input.value || undefined : undefined,
          accessToken: kind !== 'webdav' ? accessTokenField.input.value.trim() || undefined : undefined,
          refreshToken: kind !== 'webdav' ? refreshTokenField.input.value.trim() || undefined : undefined,
        });
        finish(mount);
      } catch (err) {
        setStatus(err instanceof Error ? err.message : String(err), true);
      } finally {
        busy = false;
        submitBtn.disabled = false;
      }
    });

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        finish(null);
      }
    };
    closeX.addEventListener('click', () => finish(null));
    cancelBtn.addEventListener('click', () => finish(null));
    backdrop.addEventListener('click', (event) => {
      if (event.target === backdrop) finish(null);
    });
    window.addEventListener('keydown', onKeyDown, true);
    syncVisibility();
    dialog.focus();
  });
}
