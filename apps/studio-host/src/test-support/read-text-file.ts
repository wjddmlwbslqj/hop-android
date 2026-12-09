/**
 * Test-only: reads a source file (CSS, markup) as text through node's fs without pulling Node typings
 * into the browser type-check. Vitest strips CSS imports (even `?raw`), so tests that pin a stylesheet
 * to code read it from disk instead. The app bundle never imports this file.
 */
interface DirEntry {
  name: string;
  isDirectory(): boolean;
}

interface FsModule {
  readFileSync(path: URL, encoding: 'utf8'): string;
  readdirSync(path: URL, options: { withFileTypes: true }): DirEntry[];
}

const fs = (await import(/* @vite-ignore */ 'node:fs' as string)) as FsModule;

/** `readTextFile(new URL('../styles/x.css', import.meta.url))` */
export const readTextFile = (url: URL): string => fs.readFileSync(url, 'utf8');

/** Every file below `dir` whose name ends with one of `extensions` (e.g. `['.ts', '.css']`), as URLs, sorted. */
export function listFilesRecursive(dir: URL, extensions: readonly string[]): URL[] {
  const out: URL[] = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (entry.isDirectory()) out.push(...listFilesRecursive(new URL(`${entry.name}/`, dir), extensions));
    else if (extensions.some((ext) => entry.name.endsWith(ext))) out.push(new URL(entry.name, dir));
  }
  return out.sort((a, b) => a.href.localeCompare(b.href));
}
