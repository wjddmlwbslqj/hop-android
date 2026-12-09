/**
 * 기능별 카탈로그 한 벌(ko/en)을 정의한다.
 *
 * 두 객체의 키가 다르면 컴파일 단계에서 막힌다. 키 이름은 파일 이름에서 정해지는 접두어
 * (`features/find-replace.ts` → `hop.findReplace.`)로 시작해야 하며, 이는 features.test.ts 가 검사한다.
 */
export function defineFeatureCatalog<const K extends string>(
  ko: Record<K, string>,
  en: Record<K, string>,
): { ko: Record<K, string>; en: Record<K, string> } {
  return { ko, en };
}
