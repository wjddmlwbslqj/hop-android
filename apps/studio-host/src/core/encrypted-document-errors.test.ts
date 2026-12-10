import { describe, expect, it } from 'vitest';
import { isDrmError, isPasswordMismatchError, isPasswordRequiredError, isUnsupportedEncryptionError } from './encrypted-document-errors';

describe('encrypted document errors', () => {
  it('recognises the Korean and English engine messages', () => {
    expect(isPasswordRequiredError('비밀번호가 필요한 암호 문서입니다')).toBe(true);
    expect(isPasswordRequiredError(new Error('Password required to open this document'))).toBe(true);
    expect(isPasswordMismatchError('비밀번호가 일치하지 않거나 암호화 데이터가 손상되었습니다')).toBe(true);
    expect(isPasswordMismatchError('Invalid password')).toBe(true);
    expect(isPasswordMismatchError('wrong password')).toBe(true);
    expect(isPasswordMismatchError('password mismatch')).toBe(true);
    expect(isUnsupportedEncryptionError('Unsupported encryption method')).toBe(true);
    expect(isUnsupportedEncryptionError('지원하지 않는 암호화 방식')).toBe(true);
    expect(isDrmError('DRM protected')).toBe(true);
  });

  it('leaves unrelated errors alone', () => {
    const error = new Error('Invalid ZIP archive');
    expect(isPasswordRequiredError(error)).toBe(false);
    expect(isPasswordMismatchError(error)).toBe(false);
    expect(isUnsupportedEncryptionError(error)).toBe(false);
    expect(isDrmError(error)).toBe(false);
  });
});
