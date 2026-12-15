/**
 * Carried OOXML coming back in from the clipboard.
 *
 * Properties the model does not represent ride a node as raw XML (`carry`,
 * `carryRPr`) and the exporter writes them into the file as they are. They
 * also ride the clipboard as data-* attributes, so a copy between two bapbong
 * windows keeps them — and any web page can put the same attributes on what it
 * offers to copy. Nothing in the HTML proves who wrote it, so what comes back
 * is held to what the importer itself can carry: well-formed property
 * elements, each where its schema puts it, with no content, no field code and
 * no relationship. That much changes how the pasted text is formatted and
 * nothing else.
 */

const names = (list: string): string[] =>
  list
    .trim()
    .split(/\s+/)
    .map((n) => `w:${n}`);

/** CT_RPr children the run reader leaves to the carry. */
const RUN = names(`
  bCs iCs caps outline shadow emboss imprint noProof snapToGrid vanish
  webHidden szCs effect bdr fitText rtl cs em lang eastAsianLayout specVanish
  oMath`);
/** The paragraph mark's: all of CT_RPr but what `markFont` holds, and the
 *  note that the mark itself was inserted, deleted or moved. */
const MARK = [
  ...RUN,
  ...names(`
    rStyle u strike dstrike smallCaps spacing w kern position highlight shd
    vertAlign ins del moveFrom moveTo`),
];
const RPR = [...MARK, ...names('rFonts b i color sz')];

/** What each carried fragment may hold at its top level. */
const SLOTS = {
  rPr: RUN,
  markRPr: MARK,
  pPr: names(`
    framePr suppressLineNumbers suppressAutoHyphens kinsoku wordWrap
    overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd
    snapToGrid mirrorIndents suppressOverlap textDirection textAlignment
    textboxTightWrap divId cnfStyle`),
  tblPr: names(`
    tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize
    tblStyleColBandSize tblW tblCellSpacing tblInd shd tblLayout tblLook
    tblCaption tblDescription`),
  tblPrEx: names(
    'tblW jc tblCellSpacing tblInd shd tblLayout tblCellMar tblLook',
  ),
  trPr: names(`
    cnfStyle divId gridBefore gridAfter wBefore wAfter tblCellSpacing jc
    hidden ins del`),
  tcPr: names(`
    cnfStyle hMerge noWrap textDirection tcFitText hideMark headers cellIns
    cellDel cellMerge`),
  sdtPr: names(`
    rPr alias tag id lock placeholder temporary showingPlcHdr dataBinding label
    tabIndex equation comboBox date docPartObj docPartList dropDownList picture
    richText text citation group bibliography`),
  sdtEndPr: names('rPr'),
} as const;
export type CarrySlot = keyof typeof SLOTS;

/** The few carried elements that hold others; the rest are leaves. */
const INSIDE: Record<string, readonly string[]> = {
  'w:rPr': RPR,
  'w:tblCellMar': names('top left start bottom right end'),
  'w:headers': names('header'),
  'w:placeholder': names('docPart'),
  'w:comboBox': names('listItem'),
  'w:dropDownList': names('listItem'),
  'w:date': names('dateFormat lid storeMappedDataAs calendar'),
  'w:docPartObj': names('docPartGallery docPartCategory docPartUnique'),
  'w:docPartList': names('docPartGallery docPartCategory docPartUnique'),
};

const TAG =
  /<(\/?)([A-Za-z][\w.:-]*)((?:\s+[A-Za-z][\w.:-]*="[^"<]*")*)\s*(\/?)>/y;
const ATTR = /\s+([A-Za-z][\w.:-]*)="([^"<]*)"/g;
/** The prefix every generated part declares, and what needs none. */
const ATTR_NAME = /^(?:w:[A-Za-z]\w*|xml:space|(?!xmlns$)[A-Za-z]\w*)$/;
/** An `&` that starts none of the escapes the importer writes, or a character
 *  XML has no place for. */
const BAD_TEXT =
  /&(?!(?:amp|lt|gt|quot|apos);)|(?![\t\n\r])\p{Cc}|[\ufffe\uffff]/u;

/**
 * `xml` reduced to the elements `slot` may carry, or null when nothing is
 * left. Text that is not well-formed is dropped whole; an element that does
 * not belong is dropped alone, its neighbours kept.
 */
export function safeCarry(slot: CarrySlot, xml: unknown): string | null {
  if (typeof xml !== 'string' || BAD_TEXT.test(xml)) return null;
  let out = '';
  const open: string[] = [];
  let start = 0;
  let keep = true;
  let at = 0;
  while (at < xml.length) {
    if (xml[at] !== '<') {
      // Property bags hold no text; indentation between elements is fine.
      const next = xml.indexOf('<', at);
      const end = next < 0 ? xml.length : next;
      if (xml.slice(at, end).trim()) return null;
      at = end;
      continue;
    }
    TAG.lastIndex = at;
    const tag = TAG.exec(xml);
    if (!tag) return null;
    const [whole, closing, name, attrs, empty] = tag;
    if (closing) {
      if (attrs || empty || open.pop() !== name) return null;
    } else {
      const parent = open[open.length - 1];
      if (!parent) {
        start = at;
        keep = true;
      }
      const allowed: readonly string[] | undefined = parent
        ? INSIDE[parent]
        : SLOTS[slot];
      if (!allowed?.includes(name)) keep = false;
      const seen = new Set<string>();
      for (const [, attr] of attrs.matchAll(ATTR)) {
        if (seen.has(attr)) return null;
        seen.add(attr);
        if (!ATTR_NAME.test(attr)) keep = false;
      }
      if (!empty) open.push(name);
    }
    at += whole.length;
    if (open.length === 0 && keep) out += xml.slice(start, at);
  }
  return open.length === 0 && out ? out : null;
}

/** A pasted `carry` attr with only the fragments its node type has (`slots`),
 *  each through {@link safeCarry}; `sdt` for the blocks that may open or close
 *  a content control. Null when nothing is left. */
export function pastedCarry(
  value: unknown,
  slots: readonly Exclude<CarrySlot, 'rPr' | 'sdtPr' | 'sdtEndPr'>[],
  sdt = false,
): Record<string, unknown> | null {
  if (!value || typeof value !== 'object') return null;
  const from = value as Record<string, unknown>;
  const out: Record<string, unknown> = {};
  for (const slot of slots) {
    const xml = safeCarry(slot, from[slot]);
    if (xml) out[slot] = xml;
  }
  if (sdt) {
    const start = from['sdtStart'] as
      | { pr?: unknown; endPr?: unknown }
      | null
      | undefined;
    if (start && typeof start === 'object') {
      const pr = safeCarry('sdtPr', start.pr);
      const endPr = safeCarry('sdtEndPr', start.endPr);
      if (pr || endPr) out['sdtStart'] = { pr, endPr };
    }
    if (from['sdtEnd'] === true) out['sdtEnd'] = true;
  }
  return Object.keys(out).length > 0 ? out : null;
}
