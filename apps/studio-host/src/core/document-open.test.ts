import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { isDocxSource, loadDocumentForOpen, withConversionNotice } from './document-open';

const prompt = vi.hoisted(() => vi.fn());
vi.mock('@/upstream/ui', () => ({ showHwpPasswordDialog: prompt }));

const docx = vi.hoisted(() => ({
  convertDocxToHwpx: vi.fn(),
  isDocxBytes: vi.fn((bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x44),
  isDocxFileName: vi.fn((name: string) => /\.docx$/i.test(name)),
}));
vi.mock('./docx', () => docx);

const info: DocumentInfo = { pageCount: 1, fontsUsed: [], version: '5.0.3.0', sectionCount: 1, encrypted: true, fallbackFont: '' };
const bytes = new Uint8Array([1, 2]);
function encryptedLoader() {
  return {
    loadDocument: vi.fn((): DocumentInfo => { throw new Error('비밀번호가 필요한 암호 문서'); }),
    loadDocumentWithPassword: vi.fn(),
    getDocumentInfo: vi.fn(() => info),
  };
}

describe('document password opening', () => {
  beforeEach(() => prompt.mockReset());

  it('opens ordinary documents without prompting and preserves parse failures', async () => {
    const wasm = encryptedLoader();
    wasm.loadDocument.mockReturnValueOnce(info);
    expect(await loadDocumentForOpen(wasm, bytes, 'plain.hwp')).toEqual(info);
    wasm.loadDocument.mockImplementationOnce(() => { throw new Error('invalid file'); });
    await expect(loadDocumentForOpen(wasm, bytes, 'bad.hwp')).rejects.toThrow('invalid file');
    expect(prompt).not.toHaveBeenCalled();
  });

  it('retries an incorrect password and returns the decrypted document info', async () => {
    const wasm = encryptedLoader();
    prompt.mockResolvedValueOnce('wrong').mockResolvedValueOnce('correct');
    wasm.loadDocumentWithPassword.mockImplementationOnce(() => {
      throw new Error('비밀번호가 일치하지 않거나 암호화 데이터가 손상되었습니다');
    });
    expect(await loadDocumentForOpen(wasm, bytes, 'locked.hwp')).toEqual(info);
    expect(prompt).toHaveBeenLastCalledWith('locked.hwp', expect.stringContaining('다시 입력'));
    expect(wasm.loadDocumentWithPassword).toHaveBeenLastCalledWith(bytes, 'correct', 'locked.hwp');
  });

  it('cancels without replacing the document', async () => {
    const wasm = encryptedLoader();
    prompt.mockResolvedValue(null);
    expect(await loadDocumentForOpen(wasm, bytes, 'locked.hwp')).toBeNull();
    expect(wasm.loadDocumentWithPassword).not.toHaveBeenCalled();
  });

  it.each(['지원하지 않는 암호화 방식', 'DRM', 'unexpected private details'])
  ('does not retry unsupported or non-password failures: %s', async (error) => {
    const wasm = encryptedLoader();
    prompt.mockResolvedValue('secret');
    wasm.loadDocumentWithPassword.mockImplementation(() => { throw new Error(error); });
    await expect(loadDocumentForOpen(wasm, bytes, 'locked.hwp')).rejects.toThrow(/지원하지 않|손상/);
    expect(prompt).toHaveBeenCalledTimes(1);
  });
});

describe('DOCX opening', () => {
  const docxBytes = new Uint8Array([0x50, 0x4b, 0x44, 0x01]);
  const hwpxBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 9]);
  const hwpSnapshot = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1]);

  beforeEach(() => {
    prompt.mockReset();
    docx.convertDocxToHwpx.mockReset();
  });

  it('converts DOCX bytes to HWPX before the engine sees them and keeps the DOCX name', async () => {
    const wasm = encryptedLoader();
    wasm.loadDocument.mockReturnValueOnce(info);
    docx.convertDocxToHwpx.mockReturnValueOnce({ bytes: hwpxBytes, warnings: [] });

    expect(await loadDocumentForOpen(wasm, docxBytes, 'report.docx')).toEqual(info);
    expect(docx.convertDocxToHwpx).toHaveBeenCalledWith(docxBytes);
    expect(wasm.loadDocument).toHaveBeenCalledWith(hwpxBytes, 'report.docx');
    expect(prompt).not.toHaveBeenCalled();
  });

  it('sniffs DOCX bytes even when the name does not say DOCX', async () => {
    const wasm = encryptedLoader();
    wasm.loadDocument.mockReturnValueOnce(info);
    docx.convertDocxToHwpx.mockReturnValueOnce({ bytes: hwpxBytes, warnings: [] });

    await loadDocumentForOpen(wasm, docxBytes, 'content-download');
    expect(wasm.loadDocument).toHaveBeenCalledWith(hwpxBytes, 'content-download');
  });

  it('loads engine snapshot bytes of a DOCX tab without converting them again', async () => {
    const wasm = encryptedLoader();
    wasm.loadDocument.mockReturnValueOnce(info);

    expect(isDocxSource(hwpSnapshot, 'report.docx')).toBe(false);
    expect(isDocxSource(new Uint8Array([1, 2, 3]), 'report.docx')).toBe(true);
    expect(isDocxSource(hwpSnapshot, 'report.hwp')).toBe(false);
    await loadDocumentForOpen(wasm, hwpSnapshot, 'report.docx');
    expect(docx.convertDocxToHwpx).not.toHaveBeenCalled();
    expect(wasm.loadDocument).toHaveBeenCalledWith(hwpSnapshot, 'report.docx');
  });

  it('reports converter warnings as content-free status notices', async () => {
    const wasm = encryptedLoader();
    wasm.loadDocument.mockReturnValueOnce(info);
    docx.convertDocxToHwpx.mockReturnValueOnce({
      bytes: hwpxBytes,
      warnings: ['docx:footnotes-dropped', 'docx:charts-dropped'],
    });

    const opened = await loadDocumentForOpen(wasm, docxBytes, 'report.docx');
    expect(opened?.conversionWarnings).toEqual(['docx:footnotes-dropped', 'docx:charts-dropped']);
    const message = withConversionNotice('report.docx — 1페이지', opened);
    expect(message).toContain('report.docx — 1페이지');
    expect(message).toContain('docx:footnotes-dropped, docx:charts-dropped');
    expect(withConversionNotice('plain', info)).toBe('plain');
  });

  it('wraps converter failures without loading anything into the engine', async () => {
    const wasm = encryptedLoader();
    docx.convertDocxToHwpx.mockImplementationOnce(() => { throw new Error('DOCX_INVALID'); });

    await expect(loadDocumentForOpen(wasm, docxBytes, 'broken.docx')).rejects.toThrow(/DOCX.*DOCX_INVALID/);
    expect(wasm.loadDocument).not.toHaveBeenCalled();
  });
});
