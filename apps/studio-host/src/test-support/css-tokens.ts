/**
 * Test-only: a tiny CSS custom-property resolver, enough to evaluate the HOP token layer from the
 * stylesheets on disk (light theme, app dark theme, per-workspace dark scope) without a browser.
 *
 * Model: one HTML-level element (`html`) and optionally one workspace element below it. A custom
 * property declared on the workspace is substituted against the workspace first; a property that is
 * only declared on `html` is inherited as its already-substituted computed value.
 */

export interface CssDeclaration {
  name: string;
  value: string;
}

export interface CssRule {
  selectors: string[];
  declarations: CssDeclaration[];
  order: number;
}

/** Strips comments and parses flat `selector { decl; ... }` rules (also those inside `@media`, without their condition). */
export function parseCssRules(css: string): CssRule[] {
  const text = css.replace(/\/\*[\s\S]*?\*\//g, '');
  const rules: CssRule[] = [];
  const pattern = /([^{}]+)\{([^{}]*)\}/g;
  let match: RegExpExecArray | null;
  let order = 0;
  while ((match = pattern.exec(text))) {
    // A rule nested in `@media { ... }` is matched on its own: the engine restarts after the at-rule's `{`.
    const selectorText = match[1].trim();
    if (!selectorText || selectorText.startsWith('@')) continue;
    const declarations = match[2]
      .split(';')
      .map((part) => part.trim())
      .filter(Boolean)
      .map((part) => {
        const colon = part.indexOf(':');
        return { name: part.slice(0, colon).trim(), value: part.slice(colon + 1).trim() };
      })
      .filter((d) => d.name && d.value !== undefined);
    rules.push({ selectors: selectorText.split(',').map((s) => s.trim()).filter(Boolean), declarations, order: order++ });
  }
  return rules;
}

/** Specificity score (ids, then classes/attributes/pseudo-classes, then elements) as one number. */
export function specificity(selector: string): number {
  const ids = (selector.match(/#[\w-]+/g) ?? []).length;
  const classes = (selector.match(/\.[\w-]+|\[[^\]]*\]|:(?!:)[\w-]+/g) ?? []).length;
  const stripped = selector.replace(/\[[^\]]*\]|#[\w-]+|\.[\w-]+|:+[\w-]+(\([^)]*\))?/g, ' ');
  const elements = (stripped.match(/(^|[\s>+~])[a-z][\w-]*/gi) ?? []).length;
  return ids * 10000 + classes * 100 + elements;
}

type Declared = Map<string, string>;

/** Declarations that apply to an element matched by any of `selectors`, cascade-ordered. */
export function declarationsFor(rules: readonly CssRule[], selectors: ReadonlySet<string>): Declared {
  const hits: Array<{ spec: number; order: number; declarations: CssDeclaration[] }> = [];
  for (const rule of rules) {
    const matching = rule.selectors.filter((s) => selectors.has(s));
    if (matching.length === 0) continue;
    hits.push({ spec: Math.max(...matching.map(specificity)), order: rule.order, declarations: rule.declarations });
  }
  hits.sort((a, b) => a.spec - b.spec || a.order - b.order);
  const out: Declared = new Map();
  for (const hit of hits) for (const d of hit.declarations) out.set(d.name, d.value);
  return out;
}

const VAR_PATTERN = /var\(\s*(--[\w-]+)\s*(?:,\s*((?:[^()]|\([^()]*\))*))?\)/;

/** Substitutes every `var(--x[, fallback])` using the layers (first layer that declares `--x` wins). */
export function substitute(value: string, layers: readonly Declared[], depth = 0): string {
  if (depth > 12) return value;
  let out = value;
  for (let guard = 0; guard < 40; guard++) {
    const match = VAR_PATTERN.exec(out);
    if (!match) break;
    const [whole, name, fallback] = match;
    const resolved = lookup(name, layers, depth + 1);
    const replacement = resolved ?? (fallback !== undefined ? substitute(fallback.trim(), layers, depth + 1) : '');
    out = out.replace(whole, replacement);
  }
  return out.trim();
}

function lookup(name: string, layers: readonly Declared[], depth: number): string | undefined {
  for (let i = 0; i < layers.length; i++) {
    const raw = layers[i].get(name);
    if (raw !== undefined) return substitute(raw, layers.slice(i), depth);
  }
  return undefined;
}

export interface TokenScope {
  /** Selectors (exactly as written) that match the `html` element in this scope. */
  html: ReadonlySet<string>;
  /** Selectors that match the workspace element below `html`; omit for a scope without a workspace. */
  workspace?: ReadonlySet<string>;
}

/** Evaluates `--name` in the scope (computed value on the workspace element, else on `html`). */
export function resolveToken(rules: readonly CssRule[], scope: TokenScope, name: string): string | undefined {
  const htmlDecls = declarationsFor(rules, scope.html);
  const layers: Declared[] = [];
  if (scope.workspace) layers.push(declarationsFor(rules, scope.workspace));
  layers.push(htmlDecls);
  return lookup(name, layers, 0);
}

/** `#rgb` / `#rrggbb` to a lowercase `#rrggbb`, or undefined for anything else. */
export function toHex6(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const v = value.trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(v)) return v;
  if (/^#[0-9a-f]{3}$/.test(v)) return `#${[...v.slice(1)].map((c) => c + c).join('')}`;
  return undefined;
}
