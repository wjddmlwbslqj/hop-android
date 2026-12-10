const PASSWORD_REQUIRED = [/비밀번호가 필요한 암호 문서/, /password (is )?required/i];
const PASSWORD_MISMATCH = [/비밀번호가 일치하지 않거나 암호화 데이터가 손상되었습니다/, /(invalid|wrong|incorrect|mismatch(ed)?) password/i, /password mismatch/i];
const UNSUPPORTED_ENCRYPTION = [/지원하지 않는 암호화 방식/, /unsupported encryption/i];
const DRM = [/DRM/];

function matchesAny(error: unknown, patterns: readonly RegExp[]): boolean {
  const message = String(error);
  return patterns.some((pattern) => pattern.test(message));
}

export const isPasswordRequiredError = (error: unknown) => matchesAny(error, PASSWORD_REQUIRED);
export const isPasswordMismatchError = (error: unknown) => matchesAny(error, PASSWORD_MISMATCH);
export const isUnsupportedEncryptionError = (error: unknown) => matchesAny(error, UNSUPPORTED_ENCRYPTION);
export const isDrmError = (error: unknown) => matchesAny(error, DRM);
