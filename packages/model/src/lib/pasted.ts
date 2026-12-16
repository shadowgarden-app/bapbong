/**
 * The data-* JSON a pasted element carries, read as the shape its attr has.
 *
 * The values are ours when the copy came from bapbong and anyone's when it
 * came from a web page; they end up as numbers the layout counts with and
 * strings the exporter writes into XML. So each is rebuilt from the parts that
 * have the right type, and the rest is left behind.
 */
import { hexColor } from '@shadow-garden/bapbong-contracts';

type Bag = Record<string, unknown>;
const bag = (v: unknown): Bag | null =>
  v && typeof v === 'object' && !Array.isArray(v) ? (v as Bag) : null;

/** No length in a document, px or EMU, comes near this. */
const MAX = 1e9;
export const pastedNumber = (v: unknown): number | null =>
  typeof v === 'number' && Math.abs(v) <= MAX ? v : null;

/** "#RRGGBB" for what names a colour; hex already so written stays as is
 *  (the exporter knows its own default border grey by its spelling). */
const color = (v: unknown): string | undefined =>
  typeof v !== 'string'
    ? undefined
    : /^#[0-9a-f]{6}$/i.test(v)
      ? v
      : hexColor(v);

export const pastedColor = (v: string | null | undefined): string | null =>
  color(v) ?? null;

/** Numbers under the given keys; null when there are none. */
export function pastedNumbers(
  v: unknown,
  keys: readonly string[],
  all = false,
): Record<string, number> | null {
  const from = bag(v);
  if (!from) return null;
  const out: Record<string, number> = {};
  for (const key of keys) {
    const n = pastedNumber(from[key]);
    if (n !== null) out[key] = n;
    else if (all) return null;
  }
  return Object.keys(out).length > 0 ? out : null;
}

const STYLES = new Set(['solid', 'dashed', 'dotted', 'double']);

/** A BorderSide, or undefined. */
export function pastedSide(v: unknown): Bag | undefined {
  const from = bag(v);
  const width = pastedNumber(from?.['width']);
  const paint = color(from?.['color']);
  if (!from || width === null || width < 0 || !paint) return undefined;
  const space = pastedNumber(from['space']);
  return {
    width,
    style: STYLES.has(from['style'] as string) ? from['style'] : 'solid',
    color: paint,
    ...(space !== null && { space }),
  };
}

/** Borders by side: a BorderSide, or `false` for an explicit "none". */
export function pastedSides(v: unknown, sides: readonly string[]): Bag | null {
  const from = bag(v);
  if (!from) return null;
  const out: Bag = {};
  for (const s of sides) {
    const side = from[s] === false ? false : pastedSide(from[s]);
    if (side !== undefined) out[s] = side;
  }
  return Object.keys(out).length > 0 ? out : null;
}

/** Column widths: all of them numbers, or none of them used. */
export function pastedWidths(v: unknown): number[] | null {
  return Array.isArray(v) &&
    v.length > 0 &&
    v.length <= MAX_COLSPAN &&
    v.every((w) => pastedNumber(w) !== null && w >= 0)
    ? (v as number[])
    : null;
}

/** HTML's own ceilings for the two span attributes. A list is built for every
 *  column a table has. */
export const MAX_COLSPAN = 1000;
export const MAX_ROWSPAN = 65_534;
export function pastedSpan(raw: string | null, max: number): number {
  const n = parseInt(raw ?? '1', 10);
  return n > 0 ? Math.min(n, max) : 1;
}

/** A row's `{ value, exact }` height. */
export function pastedHeight(v: unknown): Bag | null {
  const from = bag(v);
  const value = pastedNumber(from?.['value']);
  return value !== null && value >= 0
    ? { value, exact: from?.['exact'] === true }
    : null;
}

const GATES = ['firstRow', 'lastRow', 'firstCol', 'lastCol', 'hBand', 'vBand'];

/** The six table-look gates. */
export function pastedLook(v: unknown): Bag | null {
  const from = bag(v);
  return from && GATES.every((g) => typeof from[g] === 'boolean')
    ? Object.fromEntries(GATES.map((g) => [g, from[g]]))
    : null;
}

/** The paragraph mark's font. */
export function pastedMarkFont(v: unknown): Bag | null {
  const from = bag(v);
  if (!from) return null;
  const out: Bag = {};
  if (typeof from['family'] === 'string') out['family'] = from['family'];
  const sizePt = pastedNumber(from['sizePt']);
  if (sizePt !== null && sizePt > 0) out['sizePt'] = sizePt;
  for (const k of ['bold', 'italic'])
    if (typeof from[k] === 'boolean') out[k] = from[k];
  const paint = from['color'] === 'auto' ? 'auto' : color(from['color']);
  if (paint) out['color'] = paint;
  return Object.keys(out).length > 0 ? out : null;
}
