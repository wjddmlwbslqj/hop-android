import { describe, expect, it, vi } from 'vitest';
import type { DriveClient, DriveWritePayload } from './drive-client';
import { DriveSaveBridge, type WorkspaceSerializer } from './drive-save-bridge';
import type { DriveEntry } from './drive-types';
import { RemoteBindingStore } from './remote-binding';

function makeEntry(overrides: Partial<DriveEntry> = {}): DriveEntry {
  return {
    id: 'saved-1',
    name: 'doc.hwpx',
    path: '/doc.hwpx',
    isFolder: false,
    parentId: 'parent-1',
    etag: 'etag-next',
    readOnly: false,
    ...overrides,
  };
}

function makeHarness() {
  const writeCalls: DriveWritePayload[] = [];
  const client = {
    writeFile: vi.fn(async (payload: DriveWritePayload) => {
      writeCalls.push(payload);
      return {
        entry: makeEntry({
          id: payload.itemId ?? 'new-ooxml-id',
          name: payload.fileName,
          parentId: payload.parentId ?? 'root',
        }),
      };
    }),
  } as unknown as DriveClient;

  const serializer: WorkspaceSerializer = {
    serializeDocument: vi.fn(async (format = 'hwpx') => ({
      bytes: new Uint8Array([1, 2, 3]),
      format,
    })),
    markDocumentSaved: vi.fn(),
    serializeSheet: vi.fn(async () => new Uint8Array([4, 5])),
    markSheetSaved: vi.fn(),
    serializePresentation: vi.fn(async () => new Uint8Array([6, 7])),
    markPresentationSaved: vi.fn(),
    notifyToast: vi.fn(),
    setStatus: vi.fn(),
  };

  const bindings = new RemoteBindingStore();
  const bridge = new DriveSaveBridge(client, bindings, serializer);
  return { writeCalls, client, serializer, bindings, bridge };
}

describe('DriveSaveBridge', () => {
  it('returns null when no binding exists for the workspace', async () => {
    const { bridge } = makeHarness();
    expect(await bridge.trySaveBound('document')).toBeNull();
  });

  it('overwrites regular bound documents in place', async () => {
    const { bindings, bridge, serializer, writeCalls } = makeHarness();
    bindings.set('document', {
      workspace: 'document',
      mountId: 'm1',
      mountName: 'NAS',
      providerKind: 'webdav',
      itemId: '/docs/plan.hwpx',
      parentId: '/docs',
      fileName: 'plan.hwpx',
      mimeType: 'application/vnd.hancom.hwpx',
      exportedFromGoogle: false,
    });

    const next = await bridge.trySaveBound('document');
    expect(writeCalls).toHaveLength(1);
    expect(writeCalls[0]?.itemId).toBe('/docs/plan.hwpx');
    expect(next?.exportedFromGoogle).toBe(false);
    expect(serializer.markDocumentSaved).toHaveBeenCalledWith('plan.hwpx', 'hwpx');
    expect(serializer.notifyToast).toHaveBeenCalledTimes(1);
  });

  it('saves Google Workspace exported docs as an OOXML copy first, then binds the new itemId', async () => {
    const { bindings, bridge, serializer, writeCalls } = makeHarness();
    bindings.set('document', {
      workspace: 'document',
      mountId: 'g1',
      mountName: 'Google',
      providerKind: 'google-drive',
      itemId: 'gdoc-123',
      parentId: 'folder-9',
      fileName: 'Meeting Notes.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      exportedFromGoogle: true,
    });

    const next = await bridge.trySaveBound('document');
    expect(writeCalls[0]?.itemId).toBeUndefined();
    expect(next?.itemId).toBe('new-ooxml-id');
    expect(next?.exportedFromGoogle).toBe(false);
    expect(bindings.get('document')?.itemId).toBe('new-ooxml-id');
    expect(serializer.markDocumentSaved).toHaveBeenCalledWith('Meeting Notes.docx', 'docx');
  });

  it('writes bound spreadsheet/presentation bytes directly and handles csv bindings', async () => {
    const { bindings, bridge, serializer, writeCalls } = makeHarness();
    expect(await bridge.saveBoundBytes('presentation', new Uint8Array([9]), 'd.pptx', 'pptx')).toBe(false);

    bindings.set('presentation', {
      workspace: 'presentation',
      mountId: 'od1',
      mountName: 'OneDrive',
      providerKind: 'onedrive',
      itemId: 'deck-1',
      parentId: 'root',
      fileName: 'pitch.pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      exportedFromGoogle: false,
    });
    expect(await bridge.saveBoundBytes('presentation', new Uint8Array([9, 8]), 'pitch.pptx', 'pptx')).toBe(true);
    expect(serializer.markPresentationSaved).toHaveBeenCalledTimes(1);

    bindings.set('spreadsheet', {
      workspace: 'spreadsheet',
      mountId: 'od1',
      mountName: 'OneDrive',
      providerKind: 'onedrive',
      itemId: 'csv-1',
      parentId: 'root',
      fileName: 'data.csv',
      mimeType: 'text/csv;charset=utf-8',
      exportedFromGoogle: false,
    });
    expect(await bridge.saveBoundBytes('spreadsheet', new Uint8Array([1]), 'data.xlsx', 'xlsx')).toBe(true);
    expect(serializer.serializeSheet).toHaveBeenCalledWith('csv');
    expect(writeCalls.at(-1)?.fileName).toBe('data.csv');
  });

  it('saves a new file to a target folder and updates workspace binding', async () => {
    const { bindings, bridge, serializer, writeCalls } = makeHarness();
    const bound = await bridge.saveToFolder('spreadsheet', {
      mountId: 'm1',
      mountName: 'Work',
      providerKind: 'google-drive',
      parentId: 'dir-2',
      fileName: 'Q1 Budget',
      format: 'xlsx',
    });

    expect(writeCalls[0]?.itemId).toBeUndefined();
    expect(writeCalls[0]?.fileName).toBe('Q1 Budget.xlsx');
    expect(bound.fileName).toBe('Q1 Budget.xlsx');
    expect(bindings.get('spreadsheet')?.itemId).toBe('new-ooxml-id');
    expect(serializer.markSheetSaved).toHaveBeenCalledTimes(1);
    expect(serializer.setStatus).toHaveBeenCalledTimes(1);
  });
});
