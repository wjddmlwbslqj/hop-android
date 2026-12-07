// Canonical prefixes for the OWPML (HWPX) namespaces, so the reader can match
// plain names such as 'hp:p' however a producer spelled its prefixes.

export const HWPX_CANONICAL_PREFIXES: Readonly<Record<string, string>> = Object.freeze({
  'http://www.hancom.co.kr/hwpml/2011/paragraph': 'hp',
  'http://www.hancom.co.kr/hwpml/2016/paragraph': 'hp10',
  'http://www.hancom.co.kr/hwpml/2011/section': 'hs',
  'http://www.hancom.co.kr/hwpml/2011/core': 'hc',
  'http://www.hancom.co.kr/hwpml/2011/head': 'hh',
  'http://www.idpf.org/2007/opf/': 'opf',
  'http://www.idpf.org/2007/opf': 'opf',
});
