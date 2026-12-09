/**
 * Re-editable graphic carrier (decision D5).
 *
 * A chart/diagram authored in the side canvas is inserted into a document as a PNG picture. To make the
 * picture editable again, its spec is embedded in the picture's description (alt text), which is the
 * one picture property that survives HWP, HWPX and HOP's DOCX export/import (see
 * graphic-spec-carrier.wasm.test.ts for the evidence).
 *
 * Wire format of the description text:
 *
 *   <human readable summary>\n
 *   HOP-GRAPHIC/1:<base64url(raw-deflate(utf8(json)))>
 *
 * The summary line is optional and informational. Decoding looks for the marker anywhere in the text
 * (DOCX attribute normalisation may turn the newline into a space) and reads the base64url run behind
 * it, so trailing text added by a user does not break the carrier.
 *
 * `decodeGraphicSpec` never throws: anything that is not a well-formed, size-bounded, prototype-pollution
 * free spec yields `null`.
 */
import { clipToUtf16Units } from '../../core/text-units';
import { deflateRawSync, inflateRawSync } from './deflate-lite';

export const GRAPHIC_CARRIER_PREFIX = 'HOP-GRAPHIC/1:';

/** Largest carrier (marker + base64url payload) we write. HWP stores descriptions in 64K UTF-16 units. */
export const MAX_CARRIER_CHARS = 30000;
/** Largest summary line we keep. */
export const MAX_SUMMARY_CHARS = 240;
/** Inflate limit for the JSON text (zip-bomb guard). */
export const MAX_SPEC_JSON_BYTES = 262144;
export const MAX_SPEC_ELEMENTS = 2000;
const MAX_JSON_DEPTH = 24;
const MAX_JSON_NODES = 20000;
const MAX_STRING_CHARS = MAX_SPEC_JSON_BYTES;
const MAX_CANVAS_UNITS = 20000;

export type GraphicKind = 'diagram' | 'chart';

export interface GraphicCanvas {
  w: number;
  h: number;
  /** short label of the canvas preset, e.g. '16:9', '4:3', '1:1', '3:1' */
  ratio: string;
  /** canvas background; absent means white */
  bg?: 'white' | 'transparent';
}

export interface GraphicSpec {
  v: 1;
  kind: GraphicKind;
  canvas: GraphicCanvas;
  /** opaque JSON of slide-model elements */
  elements: unknown[];
  createdBy: 'hop';
}

export type EncodeFailure = 'invalid-spec' | 'too-large';
export type EncodeResult = { ok: true; text: string } | { ok: false; reason: EncodeFailure };

const FORBIDDEN_KEYS = new Set(['__proto__', 'constructor', 'prototype']);
const SPEC_KEYS = new Set(['v', 'kind', 'canvas', 'elements', 'createdBy']);
const CANVAS_KEYS = new Set(['w', 'h', 'ratio', 'bg']);
const RATIO_RE = /^[A-Za-z0-9:._-]{1,16}$/;

const B64URL = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
const B64URL_LOOKUP = (() => {
  const table = new Int16Array(128).fill(-1);
  for (let i = 0; i < B64URL.length; i += 1) table[B64URL.charCodeAt(i)] = i;
  return table;
})();

export function base64UrlEncode(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const n = (bytes[i] << 16) | ((bytes[i + 1] ?? 0) << 8) | (bytes[i + 2] ?? 0);
    out += B64URL[(n >>> 18) & 63] + B64URL[(n >>> 12) & 63];
    if (i + 1 < bytes.length) out += B64URL[(n >>> 6) & 63];
    if (i + 2 < bytes.length) out += B64URL[n & 63];
  }
  return out;
}

/** Strict decoder: unpadded base64url only; returns null for any other character or an impossible length. */
export function base64UrlDecode(text: string): Uint8Array | null {
  if (text.length % 4 === 1) return null;
  const out = new Uint8Array(Math.floor((text.length * 3) / 4));
  let o = 0;
  let acc = 0;
  let bits = 0;
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    const v = code < 128 ? B64URL_LOOKUP[code] : -1;
    if (v < 0) return null;
    acc = (acc << 6) | v;
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      out[o++] = (acc >>> bits) & 0xff;
      acc &= (1 << bits) - 1;
    }
  }
  return out.subarray(0, o);
}

interface WalkBudget {
  nodes: number;
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

/** Rejects hostile keys, over-deep/over-wide trees, huge strings. JSON.parse output only (no functions/symbols). */
function isSafeJson(value: unknown, depth: number, budget: WalkBudget): boolean {
  budget.nodes += 1;
  if (budget.nodes > MAX_JSON_NODES || depth > MAX_JSON_DEPTH) return false;
  if (value === null || typeof value === 'boolean') return true;
  if (typeof value === 'number') return Number.isFinite(value);
  if (typeof value === 'string') return value.length <= MAX_STRING_CHARS;
  if (Array.isArray(value)) return value.every((item) => isSafeJson(item, depth + 1, budget));
  if (!isPlainObject(value)) return false;
  for (const key of Object.keys(value)) {
    if (FORBIDDEN_KEYS.has(key)) return false;
    if (!isSafeJson(value[key], depth + 1, budget)) return false;
  }
  return true;
}

function isCanvasUnit(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 1 && value <= MAX_CANVAS_UNITS;
}

function onlyKeys(obj: Record<string, unknown>, allowed: Set<string>): boolean {
  return Object.keys(obj).every((key) => allowed.has(key));
}

/** Structural validation; returns a clean copy (own, null-free plain objects) or null. */
export function validateGraphicSpec(input: unknown): GraphicSpec | null {
  if (!isPlainObject(input) || !onlyKeys(input, SPEC_KEYS)) return null;
  const { v, kind, canvas, elements, createdBy } = input;
  if (v !== 1 || (kind !== 'diagram' && kind !== 'chart') || createdBy !== 'hop') return null;
  if (!isPlainObject(canvas) || !onlyKeys(canvas, CANVAS_KEYS)) return null;
  if (!isCanvasUnit(canvas.w) || !isCanvasUnit(canvas.h)) return null;
  if (typeof canvas.ratio !== 'string' || !RATIO_RE.test(canvas.ratio)) return null;
  if (canvas.bg !== undefined && canvas.bg !== 'white' && canvas.bg !== 'transparent') return null;
  if (!Array.isArray(elements) || elements.length > MAX_SPEC_ELEMENTS) return null;
  if (!elements.every((el) => isPlainObject(el))) return null;
  if (!isSafeJson(elements, 0, { nodes: 0 })) return null;
  return {
    v: 1,
    kind,
    canvas: { w: canvas.w, h: canvas.h, ratio: canvas.ratio, ...(canvas.bg ? { bg: canvas.bg } : {}) },
    // JSON round trip drops undefined/NaN-like leftovers and detaches from caller-owned objects.
    elements: JSON.parse(JSON.stringify(elements)) as unknown[],
    createdBy: 'hop',
  };
}

function sanitizeSummary(summary: string | undefined): string {
  if (!summary) return '';
  const flat = summary
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u001f\u007f]+/g, ' ')
    .split(GRAPHIC_CARRIER_PREFIX)
    .join('')
    .trim();
  // never cut an emoji in half: a lone surrogate is invalid in the XML of a saved DOCX (doc-10)
  return flat.length > MAX_SUMMARY_CHARS ? `${clipToUtf16Units(flat, MAX_SUMMARY_CHARS - 1)}…` : flat;
}

export function encodeGraphicSpecResult(spec: GraphicSpec, summary?: string): EncodeResult {
  const clean = validateGraphicSpec(spec);
  if (!clean) return { ok: false, reason: 'invalid-spec' };
  const json = new TextEncoder().encode(JSON.stringify(clean));
  if (json.length > MAX_SPEC_JSON_BYTES) return { ok: false, reason: 'too-large' };
  const carrier = GRAPHIC_CARRIER_PREFIX + base64UrlEncode(deflateRawSync(json));
  if (carrier.length > MAX_CARRIER_CHARS) return { ok: false, reason: 'too-large' };
  const line = sanitizeSummary(summary);
  return { ok: true, text: line ? `${line}\n${carrier}` : carrier };
}

/** Description text for a picture ("summary line + carrier"), or null when the spec is invalid/too large. */
export function encodeGraphicSpec(spec: GraphicSpec, summary?: string): string | null {
  const result = encodeGraphicSpecResult(spec, summary);
  return result.ok ? result.text : null;
}

export function hasGraphicCarrier(text: unknown): boolean {
  return typeof text === 'string' && text.includes(GRAPHIC_CARRIER_PREFIX);
}

export function decodeGraphicSpec(text: unknown): GraphicSpec | null {
  try {
    if (typeof text !== 'string' || text.length > 4 * MAX_CARRIER_CHARS) return null;
    const start = text.indexOf(GRAPHIC_CARRIER_PREFIX);
    if (start < 0) return null;
    let end = start + GRAPHIC_CARRIER_PREFIX.length;
    const payloadStart = end;
    while (end < text.length) {
      const code = text.charCodeAt(end);
      if (code >= 128 || B64URL_LOOKUP[code] < 0) break;
      end += 1;
    }
    if (end - payloadStart === 0 || end - start > MAX_CARRIER_CHARS) return null;
    const packed = base64UrlDecode(text.slice(payloadStart, end));
    if (!packed) return null;
    const json = inflateRawSync(packed, MAX_SPEC_JSON_BYTES);
    if (!json) return null;
    return validateGraphicSpec(JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(json)));
  } catch {
    return null;
  }
}

/** The human-readable lines of a description (everything except the carrier run). */
export function stripGraphicCarrier(text: string): string {
  const start = text.indexOf(GRAPHIC_CARRIER_PREFIX);
  if (start < 0) return text;
  let end = start + GRAPHIC_CARRIER_PREFIX.length;
  while (end < text.length) {
    const code = text.charCodeAt(end);
    if (code >= 128 || B64URL_LOOKUP[code] < 0) break;
    end += 1;
  }
  return `${text.slice(0, start)}${text.slice(end)}`.trim();
}
