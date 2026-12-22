import { describe, expect, it, vi } from 'vitest';
import type { RemoteFileBinding } from './drive-types';
import { RemoteBindingStore, resolveWriteTarget } from './remote-binding';

function makeBinding(overrides: Partial<RemoteFileBinding> = {}): RemoteFileBinding {
  return {
    workspace: 'document',
    mountId: 'm-1',
    mountName: 'Work Drive',
    providerKind: 'google-drive',
    itemId: 'item-1',
    parentId: 'folder-1',
    fileName: 'report.hwpx',
    mimeType: 'application/vnd.hancom.hwpx',
    etag: 'etag-1',
    exportedFromGoogle: false,
    ...overrides,
  };
}

describe('remote-binding', () => {
  it('keeps itemId for regular remote files and clears itemId for exported Google Workspace files', () => {
    const regular = resolveWriteTarget(makeBinding());
    expect(regular.itemId).toBe('item-1');
    expect(regular.parentId).toBe('folder-1');

    const exported = resolveWriteTarget(
      makeBinding({ parentId: '', exportedFromGoogle: true, fileName: 'Draft.docx' }),
    );
    expect(exported.itemId).toBeUndefined();
    expect(exported.parentId).toBe('root');
    expect(exported.fileName).toBe('Draft.docx');
  });

  it('tracks per-workspace bindings, clears by mount, and notifies subscribers', () => {
    const store = new RemoteBindingStore();
    const listener = vi.fn();
    const unsubscribe = store.onChange(listener);

    const docBinding = makeBinding({ workspace: 'document', mountId: 'm-1' });
    const sheetBinding = makeBinding({
      workspace: 'spreadsheet',
      mountId: 'm-1',
      itemId: 'sheet-1',
      fileName: 'data.xlsx',
    });
    const slideBinding = makeBinding({
      workspace: 'presentation',
      mountId: 'm-2',
      itemId: 'deck-1',
      fileName: 'deck.pptx',
    });

    store.set('document', docBinding);
    store.set('spreadsheet', sheetBinding);
    store.set('presentation', slideBinding);

    expect(store.get('document')).toEqual(docBinding);
    expect(listener).toHaveBeenCalledTimes(3);

    store.clearMount('m-1');
    expect(store.get('document')).toBeNull();
    expect(store.get('spreadsheet')).toBeNull();
    expect(store.get('presentation')).toEqual(slideBinding);

    store.clear('document'); // no-op when already empty
    expect(listener).toHaveBeenCalledTimes(5);

    unsubscribe();
    store.clear('presentation');
    expect(store.get('presentation')).toBeNull();
    expect(listener).toHaveBeenCalledTimes(5);
  });
});
