import { hasTauriRuntime } from '../core/platform';
import type {
  DriveCreateMountInput,
  DriveEntry,
  DriveListResult,
  DriveMountSummary,
  DriveOAuthPollResponse,
  DriveOAuthStartRequest,
  DriveOAuthStartResponse,
  DriveReadResult,
  DriveTestResult,
  DriveWriteResult,
} from './drive-types';

export interface DriveWritePayload {
  mountId: string;
  parentId?: string;
  itemId?: string;
  fileName: string;
  mimeType?: string;
  bytes: Uint8Array;
}

export interface DriveClient {
  isAvailable(): boolean;
  listMounts(): Promise<DriveMountSummary[]>;
  addMount(input: DriveCreateMountInput): Promise<DriveMountSummary>;
  removeMount(mountId: string): Promise<boolean>;
  testMount(mountId: string): Promise<DriveTestResult>;
  startOAuth(request: DriveOAuthStartRequest): Promise<DriveOAuthStartResponse>;
  pollOAuth(sessionId: string): Promise<DriveOAuthPollResponse>;
  completeOAuthUrl(sessionId: string, callbackUrl: string): Promise<DriveMountSummary>;
  cancelOAuth(sessionId: string): Promise<void>;
  listEntries(mountId: string, folderId?: string, query?: string): Promise<DriveListResult>;
  readFile(mountId: string, itemId: string): Promise<{ result: DriveReadResult; bytes: Uint8Array }>;
  writeFile(payload: DriveWritePayload): Promise<DriveWriteResult>;
  createFolder(mountId: string, parentId: string | undefined, name: string): Promise<DriveEntry>;
  renameEntry(mountId: string, itemId: string, newName: string): Promise<DriveEntry>;
  deleteEntry(mountId: string, itemId: string): Promise<void>;
}

export function isDriveRuntimeAvailable(): boolean {
  return hasTauriRuntime();
}

export function bytesToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    const chunk = bytes.subarray(offset, offset + chunkSize);
    parts.push(String.fromCharCode(...chunk));
  }
  return btoa(parts.join(''));
}

export function base64ToBytes(base64: string): Uint8Array {
  const bin = atob(base64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

async function invokeDrive<T>(command: string, args: Record<string, unknown> = {}): Promise<T> {
  const { invoke } = await import('@tauri-apps/api/core');
  return invoke<T>(command, args);
}

export function createTauriDriveClient(): DriveClient {
  return {
    isAvailable: isDriveRuntimeAvailable,
    listMounts: () => invokeDrive<DriveMountSummary[]>('drive_list_mounts'),
    addMount: (input) => invokeDrive<DriveMountSummary>('drive_add_mount', { input }),
    removeMount: (mountId) => invokeDrive<boolean>('drive_remove_mount', { mountId }),
    testMount: (mountId) => invokeDrive<DriveTestResult>('drive_test_mount', { mountId }),
    startOAuth: (request) => invokeDrive<DriveOAuthStartResponse>('drive_oauth_start', { request }),
    pollOAuth: (sessionId) => invokeDrive<DriveOAuthPollResponse>('drive_oauth_poll', { sessionId }),
    completeOAuthUrl: (sessionId, callbackUrl) =>
      invokeDrive<DriveMountSummary>('drive_oauth_complete_url', { sessionId, callbackUrl }),
    cancelOAuth: (sessionId) => invokeDrive<void>('drive_oauth_cancel', { sessionId }),
    listEntries: (mountId, folderId, query) =>
      invokeDrive<DriveListResult>('drive_list_entries', { mountId, folderId, query }),
    async readFile(mountId, itemId) {
      const result = await invokeDrive<DriveReadResult>('drive_read_file', { mountId, itemId });
      return { result, bytes: base64ToBytes(result.contentBase64) };
    },
    writeFile: (payload) =>
      invokeDrive<DriveWriteResult>('drive_write_file', {
        mountId: payload.mountId,
        parentId: payload.parentId,
        itemId: payload.itemId,
        fileName: payload.fileName,
        mimeType: payload.mimeType,
        contentBase64: bytesToBase64(payload.bytes),
      }),
    createFolder: (mountId, parentId, name) =>
      invokeDrive<DriveEntry>('drive_create_folder', { mountId, parentId, name }),
    renameEntry: (mountId, itemId, newName) =>
      invokeDrive<DriveEntry>('drive_rename_entry', { mountId, itemId, newName }),
    deleteEntry: (mountId, itemId) =>
      invokeDrive<void>('drive_delete_entry', { mountId, itemId }),
  };
}
