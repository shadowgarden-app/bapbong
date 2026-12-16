import JSZip from 'jszip';
import type { Mark, Node as PMNode } from 'prosemirror-model';
import {
  hexColor,
  bigLimits,
  perf,
  radShowDeg,
  scrSlots,
} from '@shadow-garden/bapbong-contracts';
import { commentSchema } from '@shadow-garden/bapbong-model';
import type {
  BorderSide,
  BorderStyle,
  ColumnConfig,
  ImageCrop,
  CommentNode,
  PageConfig,
  SectionChromeOverrides,
  SectionConfig,
  ShapeSpec,
  TableBorders,
} from '@shadow-garden/bapbong-contracts';
import { audit } from './audit.js';
import { catalogStyleXml } from './table-style-catalog.js';
import { parsePageGeometry } from './docx.js';
import { child, mergeRunProps, parseXml } from './ooxml.js';
import { buildStyleRegistry } from './styles.js';
import { buildThemeResolver } from './theme.js';
import {
  carriedVerbatim,
  parseRels,
  partSink,
  relativeTarget,
  writePartClosure,
  type CarriedPart,
  type CarriedRel,
  type PartSink,
} from './package-parts.js';
import { readEntry } from './zip-limits.js';

/**
 * DOCX export (round-trip). Phases:
 *  E1 ✅ paragraphs + runs + common character marks + pPr + hard breaks.
 *  E2 ✅ lists (numPr), tables, inline images (+ media + rels), hyperlinks (+ rels).
 *  E3 ⬜ comments (ranges + comments.xml + commentsExtended.xml).
 *  E4 ⬜ carry the original imported parts (styles/numbering/headers/media).
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP_NS =
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const WPS_NS =
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PR_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Deterministic 8-hex w14:paraId for a comment id (links replies in w15). */
const paraId = (id: number) => (0x10000000 + id).toString(16).toUpperCase();

/** px → twips (1px @96dpi = 15 twips); inverse of the importer's twipsToPx. */
const pxToTwips = (px: number) => Math.round(px * 15);
/** px → EMU (9525 EMU/px); inverse of emuToPx. */
const pxToEmu = (px: number) => Math.round(px * 9525);

/** Accumulates document.xml.rels + media parts emitted during serialization. */
interface ExportCtx {
  rels: string[];
  /** Paragraph style ids the output styles.xml defines beyond STYLE_DEFS —
   *  the carried package's own, which a w:pStyle may name. */
  paragraphStyles: Set<string>;
  media: { path: string; base64: string }[];
  exts: Set<string>; // image extensions → content-type defaults
  nextId: number; // shared rId / media / drawing counter
  /** Doc numId → output w:numId. Editor-authored ids (`bb-*`) are remapped to
   *  fresh integers backed by generated numbering.xml defs; carried ids pass
   *  through. */
  numIdMap: Map<string, string>;
  // Comment ranges (E3): the doc's known comment ids, the last inline-node index
  // each id covers (so we can close the range), the currently-open ids, and a
  // running inline-node index aligned with the precompute.
  knownComments: Set<number>;
  lastRun: Map<number, number>;
  openComments: Set<number>;
  runIdx: number;
  /** Package parts carried drawings bring along (a chart's part, workbook,
   *  theme override…), written beside the body. Shared by every story. */
  parts: PartSink;
  /** Body only: which carried relationships the source package still holds
   *  verbatim, so the drawing keeps its original id (see planPartReuse).
   *  Null in a story written as a new part — its rels start empty. */
  reuse: PartReuse | null;
  /** Does the paragraph style a paragraph is WRITTEN with (its w:pStyle, or
   *  the default paragraph style) colour its text in the carried styles
   *  part? Null when nothing carried can (a package built from scratch). */
  coloursText: ((styleId: string | null) => boolean) | null;
  /** The paragraph being written takes a colour from its style that the
   *  model does not show: its runs without a colour write Automatic. */
  autoColor: boolean;
}

/** A carried drawing's attr: its XML plus what the XML references. */
interface RawDrawing {
  xml: string;
  float?: Record<string, unknown> | null;
  rels?: CarriedRel[];
  parts?: CarriedPart[];
}

interface PartReuse {
  /** Per drawing attr: the ids of its rels the carried package holds with
   *  exactly the same parts. */
  verbatim: WeakMap<RawDrawing, Set<string>>;
  /** Ids already taken by a drawing: a second copy of the same chart (a
   *  paste) must not share the first one's parts, so it writes its own. */
  claimed: Set<string>;
}

const commentIdsOf = (node: PMNode): number[] =>
  (node.marks.find((m) => m.type.name === 'comment')?.attrs['ids'] as
    | number[]
    | undefined) ?? [];

/** Is this an inline leaf the comment-range index counts (text / image / break)? */
const isInlineLeaf = (node: PMNode): boolean =>
  node.isText ||
  node.type.name === 'image' ||
  node.type.name === 'equation' ||
  node.type.name === 'hard_break' ||
  node.type.name === 'column_break' ||
  // Without this, inlineContent skips page_field entirely and PAGE/NUMPAGES
  // vanish from the body on export. Both the comment-range precompute and the
  // writer use this predicate, so they stay in step.
  node.type.name === 'page_field';

function esc(s: string): string {
  return s.replace(
    /[&<>"]/g,
    (c) =>
      ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string,
  );
}

// Every MIME the importer accepts (docx.ts mimeOf) must map here — an
// unmapped type would fall back to a .png extension around foreign bytes,
// and Word shows a missing-image box for the mislabelled part.
const MIME_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpeg',
  'image/jpg': 'jpeg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/webp': 'webp',
  'image/svg+xml': 'svg',
  'image/tiff': 'tiff',
  'image/avif': 'avif',
  // Metafiles keep their bytes through import (equation previews) — without
  // these they exported as .png-named WMF bytes Word shows as broken.
  'image/wmf': 'wmf',
  'image/emf': 'emf',
};

/** [Content_Types].xml Default per media extension (inverse of MIME_EXT). */
const EXT_MIME: Record<string, string> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  tiff: 'image/tiff',
  avif: 'image/avif',
  // Word's own content types for metafiles are the x- forms.
  wmf: 'image/x-wmf',
  emf: 'image/x-emf',
};

// ── runs ────────────────────────────────────────────────────────────

// Every mark the serializer handles — the character marks written by runProps
// below plus the wrapper marks handled elsewhere (link → w:hyperlink,
// footnote → w:footnoteReference, comment → comment ranges). Anything else on
// a run is silently dropped; the XML audit flags it when the flag is on.
const KNOWN_MARKS = new Set([
  'fontFamily',
  'strong',
  'em',
  'underline',
  'strike',
  'dstrike',
  'smallCaps',
  'textColor',
  'fontSize',
  'highlight',
  'vertAlign',
  'position',
  'letterSpacing',
  'charScale',
  'kern',
  'link',
  'comment',
  'math',
  'footnote',
  'carryRPr',
]);

/** A run's w:rPr from its marks (character marks only; link is a wrapper). */
/**
 * `autoColor`: the paragraph's style would colour this run in Word. Runs
 * carry their whole formatting as marks — the importer resolves the style
 * cascade into them — so a run with no colour mark IS Automatic (an explicit
 * `w:color="auto"`, or the Automatic command); written bare under that style
 * it would come back in the style's colour, so it says auto.
 */
function runProps(marks: readonly Mark[], autoColor = false): string {
  for (const m of marks)
    if (!KNOWN_MARKS.has(m.type.name))
      audit.exportUnhandled('mark', m.type.name);
  const byName = new Map(marks.map((m) => [m.type.name, m]));
  const out: string[] = [];
  const fam = byName.get('fontFamily')?.attrs['family'] as string | undefined;
  if (fam) out.push(`<w:rFonts w:ascii="${esc(fam)}" w:hAnsi="${esc(fam)}"/>`);
  if (byName.has('strong')) out.push('<w:b/>');
  if (byName.has('em')) out.push('<w:i/>');
  if (byName.has('underline')) out.push('<w:u w:val="single"/>');
  if (byName.has('strike')) out.push('<w:strike/>');
  if (byName.has('dstrike')) out.push('<w:dstrike/>');
  if (byName.has('smallCaps')) out.push('<w:smallCaps/>');
  // Only "#RRGGBB" is a w:color: a mark that came in as CSS (a paste's
  // `rgb(0, 0, 0)`) is written as the hex it means, never verbatim.
  const color = hexColor(
    byName.get('textColor')?.attrs['color'] as string | undefined,
  );
  if (color) out.push(`<w:color w:val="${color.slice(1)}"/>`);
  else if (autoColor) out.push('<w:color w:val="auto"/>');
  const size = byName.get('fontSize')?.attrs['size'] as number | undefined;
  if (size != null) out.push(`<w:sz w:val="${Math.round(size * 2)}"/>`);
  const hl = hexColor(
    byName.get('highlight')?.attrs['color'] as string | undefined,
  );
  if (hl)
    out.push(`<w:shd w:val="clear" w:color="auto" w:fill="${hl.slice(1)}"/>`);
  const va = byName.get('vertAlign')?.attrs['value'] as string | undefined;
  if (va)
    out.push(
      `<w:vertAlign w:val="${va === 'sub' ? 'subscript' : 'superscript'}"/>`,
    );
  const raise = byName.get('position')?.attrs['halfPoints'] as
    | number
    | undefined;
  if (raise != null) out.push(`<w:position w:val="${Math.round(raise)}"/>`);
  // Character tracking. paraProps writes its own w:spacing (before/after/line)
  // into w:pPr — same tag name, different element, different function.
  const track = byName.get('letterSpacing')?.attrs['twips'] as
    | number
    | undefined;
  if (track != null) out.push(`<w:spacing w:val="${Math.round(track)}"/>`);
  const scale = byName.get('charScale')?.attrs['percent'] as number | undefined;
  if (scale != null) out.push(`<w:w w:val="${Math.round(scale)}"/>`);
  // w:kern keeps its declared THRESHOLD, not the yes/no the layout derived
  // from it, so a file that only kerns its headings still says so on the way
  // out.
  const kern = byName.get('kern')?.attrs['halfPoints'] as number | undefined;
  if (kern != null) out.push(`<w:kern w:val="${Math.round(kern)}"/>`);
  // Carry-through fidelity: unmodelled rPr children preserved by the importer
  // (w:rtl, w:szCs, …), already escaped/filtered there. Appended after
  // the modelled props — Word tolerates rPr child order; revisit with a full
  // CT_RPr order table if a strict consumer ever complains.
  const carry = byName.get('carryRPr')?.attrs['xml'] as string | undefined;
  if (carry) out.push(carry);
  return out.length ? `<w:rPr>${out.join('')}</w:rPr>` : '';
}

/**
 * The wp:effectExtent to write for a drawing: the importer's verbatim value
 * when the node carries one; else, for a picture border, twice the line
 * width on every side — what Word itself writes for its default 0.75pt
 * border (19050 EMU, on every framed picture across the corpus); else
 * nothing, or zeros where the element is expected (anchors). Word clips an
 * inline picture to extent + effectExtent, so a framed photo written without
 * it lost the outer half of its top edge in Word.
 */
function effectExtentXml(node: PMNode, always: boolean): string {
  const ee = node.attrs['effectExtent'] as {
    l: number;
    t: number;
    r: number;
    b: number;
  } | null;
  if (ee)
    return `<wp:effectExtent l="${ee.l}" t="${ee.t}" r="${ee.r}" b="${ee.b}"/>`;
  const outline = node.attrs['outline'] as { width: number } | null;
  if (outline) {
    const v = 2 * pxToEmu(outline.width);
    return `<wp:effectExtent l="${v}" t="${v}" r="${v}" b="${v}"/>`;
  }
  return always ? '<wp:effectExtent l="0" t="0" r="0" b="0"/>' : '';
}

/** Float attrs → the wp:anchor wrapper (position + wrap) around a graphic. */
function anchorXml(
  float: Record<string, unknown>,
  cx: number,
  cy: number,
  n: number,
  graphic: string,
  docPr: string | undefined,
  effectExtent: string,
): string {
  const dist = (k: string) => pxToEmu((float[k] as number) ?? 0);
  const hRel = float['hRel'] === 'page' ? 'page' : 'column';
  const vRel =
    float['vRel'] === 'page'
      ? 'page'
      : float['vRel'] === 'margin'
        ? 'margin'
        : 'paragraph';
  const posH = float['hAlign']
    ? `<wp:align>${esc(String(float['hAlign']))}</wp:align>`
    : `<wp:posOffset>${pxToEmu((float['hOffset'] as number) ?? 0)}</wp:posOffset>`;
  const posV = `<wp:posOffset>${pxToEmu((float['vOffset'] as number) ?? 0)}</wp:posOffset>`;
  const wrap =
    float['wrap'] === 'topAndBottom'
      ? '<wp:wrapTopAndBottom/>'
      : float['wrap'] === 'none'
        ? '<wp:wrapNone/>'
        : '<wp:wrapSquare wrapText="bothSides"/>';
  return (
    `<wp:anchor distT="${dist('distT')}" distB="${dist('distB')}" distL="${dist('distL')}" distR="${dist('distR')}" ` +
    `simplePos="0" relativeHeight="251658240" behindDoc="${float['behind'] ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="${hRel}">${posH}</wp:positionH>` +
    `<wp:positionV relativeFrom="${vRel}">${posV}</wp:positionV>` +
    `<wp:extent cx="${cx}" cy="${cy}"/>${effectExtent}` +
    wrap +
    (docPr ?? `<wp:docPr id="${n}" name="Shape ${n}"/>`) +
    `<wp:cNvGraphicFramePr/>` +
    graphic +
    `</wp:anchor>`
  );
}

/** ` rot="..."` for a:xfrm from the node's rotation attr (1/60000 deg), or ''. */
function rotAttr(node: PMNode): string {
  const deg = Number(node.attrs['rotation']) || 0;
  return deg ? ` rot="${Math.round(deg * 60000)}"` : '';
}

/** A drawn shape (rect/line) → wps drawing; inline or anchored per `float`. */
/** [d0, sp0, d1, sp1, …] → [[d0, sp0], [d1, sp1], …]. An odd trailing value
 *  (a dash with no stated gap) pairs with a zero space. */
function pairs(flat: readonly number[]): [number, number][] {
  const out: [number, number][] = [];
  for (let i = 0; i < flat.length; i += 2)
    out.push([flat[i], flat[i + 1] ?? 0]);
  return out;
}

function shapeXml(node: PMNode, ctx: ExportCtx): string {
  const s = node.attrs['shape'] as ShapeSpec;
  const rot = rotAttr(node);
  const n = ctx.nextId++;
  const cx = pxToEmu((node.attrs['width'] as number) ?? 0);
  const cy = pxToEmu((node.attrs['height'] as number) ?? 0);
  const fill = s.gradient
    ? `<a:gradFill><a:gsLst>${s.gradient.stops
        .map(
          (st) =>
            `<a:gs pos="${Math.round(st.pos * 100000)}"><a:srgbClr val="${st.color.replace(/^#/, '')}"/></a:gs>`,
        )
        .join(
          '',
        )}</a:gsLst><a:lin ang="${Math.round(s.gradient.angle * 60000)}" scaled="0"/></a:gradFill>`
    : s.fill
      ? `<a:solidFill><a:srgbClr val="${s.fill.replace(/^#/, '')}"/></a:solidFill>`
      : '<a:noFill/>';
  // Dash stops: d/sp are ST_Percentage against the line width (100000 = one
  // stroke width), which is exactly the model's unit — so the pattern writes
  // out losslessly, with no preset-name guessing. Child order inside a:ln is
  // schema-fixed: fill, then dash, then cap rides as an attribute.
  const custDash = s.dash?.length
    ? `<a:custDash>${pairs(s.dash)
        .map(
          ([d, sp]) =>
            `<a:ds d="${Math.round(d * 100000)}" sp="${Math.round(sp * 100000)}"/>`,
        )
        .join('')}</a:custDash>`
    : '';
  // cap is written even when flat: ECMA says an omitted cap means SQUARE, so
  // staying silent would hand a reader the wrong ends for our flat default.
  const capAttr = ` cap="${s.cap === 'round' ? 'rnd' : s.cap === 'square' ? 'sq' : 'flat'}"`;
  // Arrowheads. The model only says whether there IS one, so it writes the
  // triangle Word itself uses for a "block" arrow; size attrs are left off,
  // which the reader takes as medium. headEnd is the START of the line.
  const ends =
    (s.arrowStart ? '<a:headEnd type="triangle"/>' : '') +
    (s.arrowEnd ? '<a:tailEnd type="triangle"/>' : '');
  // CT_LineProperties order is fixed: fill, dash, join, then the two ends.
  const ln = s.stroke
    ? `<a:ln w="${pxToEmu(s.strokeWidth ?? 1)}"${capAttr}><a:solidFill><a:srgbClr val="${s.stroke.replace(/^#/, '')}"/></a:solidFill>${custDash}${ends}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  // Preset geometry adjust — roundRect's corner ratio, back in adj units
  // (adj/100000 of the shorter side). Other presets carry no modelled adjust,
  // so their avLst stays empty rather than inheriting a meaning we don't have.
  const avLst =
    s.kind === 'roundRect' && s.cornerRatio != null
      ? `<a:avLst><a:gd name="adj" fmla="val ${Math.round(s.cornerRatio * 100000)}"/></a:avLst>`
      : '<a:avLst/>';
  // Textbox content rides the node as PM JSON; re-emit it as txbxContent so
  // the story survives the round-trip — through `blockXml`, because a textbox
  // may hold tables as well as paragraphs and emitting only the paragraphs
  // would delete a table on the first save.
  const tb = node.attrs['textbox'] as {
    blocks: unknown[];
    inset?: { l: number; t: number; r: number; b: number };
    anchor?: 'ctr' | 'b';
    autofit?: boolean;
    autoWidth?: boolean;
    compatLnSpc?: boolean;
  } | null;
  const txbx = tb
    ? `<wps:txbx><w:txbxContent>${tb.blocks
        .map((json) => blockXml(node.type.schema.nodeFromJSON(json), ctx))
        .join('')}</w:txbxContent></wps:txbx>`
    : '';
  // Every bodyPr field the importer reads must be re-emitted here, or the
  // document silently reverts on the first save — anchor="ctr" used to
  // import and render centred, then come back top-anchored.
  const bodyPrAttrs = [
    tb?.inset
      ? ` lIns="${pxToEmu(tb.inset.l)}" tIns="${pxToEmu(tb.inset.t)}" rIns="${pxToEmu(tb.inset.r)}" bIns="${pxToEmu(tb.inset.b)}"`
      : '',
    tb?.anchor ? ` anchor="${tb.anchor}"` : '',
    tb?.autoWidth ? ' wrap="none"' : '',
    tb?.compatLnSpc ? ' compatLnSpc="1"' : '',
  ].join('');
  const bodyPr = tb?.autofit
    ? `<wps:bodyPr${bodyPrAttrs}><a:spAutoFit/></wps:bodyPr>`
    : `<wps:bodyPr${bodyPrAttrs}/>`;
  const graphic =
    `<a:graphic><a:graphicData uri="${WPS_NS}"><wps:wsp><wps:cNvSpPr${tb ? ' txBox="1"' : ''}/>` +
    `<wps:spPr><a:xfrm${rot}${s.flipV ? ' flipV="1"' : ''}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="${s.kind}">${avLst}</a:prstGeom>${fill}${ln}</wps:spPr>` +
    `${txbx}${bodyPr}</wps:wsp></a:graphicData></a:graphic>`;
  // A shape's alt text had nowhere to go: its docPr carried only id + name,
  // so anything the document said about the shape was dropped on save.
  const alt = (node.attrs['alt'] as string | null) ?? '';
  const title = (node.attrs['title'] as string | null) ?? '';
  const docPr = `<wp:docPr id="${n}" name="Shape ${n}"${alt ? ` descr="${esc(alt)}"` : ''}${title ? ` title="${esc(title)}"` : ''}/>`;
  const float = node.attrs['float'] as Record<string, unknown> | null;
  const body = float
    ? anchorXml(float, cx, cy, n, graphic, docPr, effectExtentXml(node, true))
    : `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>` +
      `${docPr}${graphic}</wp:inline>`;
  return `<w:r><w:drawing>${body}</w:drawing></w:r>`;
}

/**
 * A drawing imported verbatim (a group of freeform shapes — see the
 * importer's parseCarriedGroup) goes back as it came. Two things are ours
 * to fix on the way: every wp:docPr gets an id from this package's counter
 * (the source's ids collide with the drawings we number ourselves, and Word
 * calls a file with duplicate drawing ids damaged), and if the reader moved
 * the float, the DrawingML anchor's offsets move with it.
 *
 * Not moved: the VML Fallback twin's position (style margins). Word reads
 * the Choice; only a pre-2010 consumer would see the old spot.
 */
function rawDrawingXml(node: PMNode, raw: RawDrawing, ctx: ExportCtx): string {
  let xml = carriedRelIds(raw, ctx).replace(
    /(<wp:docPr\b[^>]*?\bid=")\d+(")/g,
    (_m, a: string, b: string) => `${a}${ctx.nextId++}${b}`,
  );
  const now = node.attrs['float'] as Record<string, unknown> | null;
  const was = raw.float ?? null;
  const moved = (axis: 'hOffset' | 'vOffset') =>
    now && was && typeof now[axis] === 'number' && now[axis] !== was[axis];
  const setOffset = (tag: 'wp:positionH' | 'wp:positionV', px: number) => {
    xml = xml.replace(
      new RegExp(
        `(<${tag}\\b[^>]*>\\s*<wp:posOffset>)-?\\d+(</wp:posOffset>)`,
        'g',
      ),
      (_m, a: string, b: string) => `${a}${pxToEmu(px)}${b}`,
    );
  };
  if (moved('hOffset')) setOffset('wp:positionH', now!['hOffset'] as number);
  if (moved('vOffset')) setOffset('wp:positionV', now!['vOffset'] as number);
  return `<w:r>${xml}</w:r>`;
}

/**
 * The drawing's XML with each relationship it references re-established in
 * the package being written: kept as-is where the carried source still holds
 * that relationship and its parts verbatim, else pointed at a copy of the
 * parts written under fresh names (a chart pasted in from another document,
 * a second copy of one, a header written as a new part).
 */
function carriedRelIds(raw: RawDrawing, ctx: ExportCtx): string {
  const ids = new Map<string, string>();
  for (const rel of raw.rels ?? []) {
    if (
      !rel.external &&
      ctx.reuse?.verbatim.get(raw)?.has(rel.id) &&
      !ctx.reuse.claimed.has(rel.id)
    ) {
      ctx.reuse.claimed.add(rel.id);
      continue;
    }
    const target = rel.external
      ? rel.target
      : writePartClosure(rel.target, raw.parts ?? [], ctx.parts);
    // Parts the import could not load stay referenced as they were.
    if (target === null) continue;
    const id = `rId${ctx.nextId++}`;
    ctx.rels.push(
      `<Relationship Id="${id}" Type="${esc(rel.type)}" Target="${esc(
        rel.external ? target : relativeTarget('word/document.xml', target),
      )}"${rel.external ? ' TargetMode="External"' : ''}/>`,
    );
    ids.set(rel.id, id);
  }
  if (ids.size === 0) return raw.xml;
  return raw.xml.replace(
    /(\sr:[A-Za-z]+=")([^"]*)(")/g,
    (m, a: string, id: string, b: string) =>
      ids.has(id) ? `${a}${ids.get(id)}${b}` : m,
  );
}

/**
 * Which paragraph styles colour their text, read from the carried styles
 * part through the importer's own cascade (docDefaults → basedOn chain;
 * theme colours resolved, so a style naming only a theme slot counts).
 */
function coloursTextIn(
  stylesXml: string,
  themeXml: string | undefined,
  settingsXml: string | undefined,
): (styleId: string | null) => boolean {
  const theme = themeXml ? parseXml(themeXml) : undefined;
  const settings = settingsXml
    ? child(parseXml(settingsXml), 'w:settings')
    : undefined;
  const registry = buildStyleRegistry(
    parseXml(stylesXml),
    buildThemeResolver(theme, child(settings, 'w:clrSchemeMapping')),
  );
  const memo = new Map<string, boolean>();
  return (styleId) => {
    const id = styleId ?? registry.defaultStyleIdFor('paragraph') ?? '';
    let hit = memo.get(id);
    if (hit === undefined) {
      const color = mergeRunProps(
        registry.docDefaults,
        registry.resolveStyle(id || undefined),
      ).color;
      hit = color !== undefined && color !== 'auto';
      memo.set(id, hit);
    }
    return hit;
  };
}

/**
 * Before the body is written: for each carried drawing, which of its
 * relationships the carried source package still holds exactly — same id,
 * same target, same parts byte for byte. Those keep their ids; the parts are
 * in the package already. Anything else (a drawing pasted from another
 * document whose ids mean something else here) is written fresh.
 */
async function planPartReuse(doc: PMNode, carry: JSZip): Promise<PartReuse> {
  const verbatim = new WeakMap<RawDrawing, Set<string>>();
  const drawings: RawDrawing[] = [];
  doc.descendants((n) => {
    const raw = n.attrs['rawDrawing'] as RawDrawing | null | undefined;
    if (n.type.name === 'image' && raw?.rels?.length) drawings.push(raw);
  });
  if (drawings.length > 0) {
    const source = new Map(
      parseRels(
        'word/document.xml',
        await carry.file('word/_rels/document.xml.rels')?.async('string'),
      ).map((r) => [r.id, r]),
    );
    for (const raw of drawings) {
      const ok = new Set<string>();
      for (const rel of raw.rels ?? []) {
        const had = source.get(rel.id);
        if (
          !rel.external &&
          had &&
          !had.external &&
          had.type === rel.type &&
          had.target === rel.target &&
          (await carriedVerbatim(rel.target, raw.parts ?? [], carry))
        )
          ok.add(rel.id);
      }
      verbatim.set(raw, ok);
    }
  }
  return { verbatim, claimed: new Set() };
}

function imageXml(node: PMNode, ctx: ExportCtx): string {
  const raw = node.attrs['rawDrawing'] as RawDrawing | null;
  if (raw?.xml) return rawDrawingXml(node, raw, ctx);
  if (node.attrs['shape']) return shapeXml(node, ctx);
  const src = String(node.attrs['src'] ?? '');
  const m = /^data:([^;]+);base64,(.+)$/.exec(src);
  let n: number;
  let name: string;
  let blip: string;
  if (m) {
    const ext = MIME_EXT[m[1].toLowerCase()] ?? 'png';
    ctx.exts.add(ext);
    n = ctx.nextId++;
    name = `image${n}.${ext}`;
    // Carried parts (a VML group's pictures) are named from the same pool.
    for (let k = 1; ctx.parts.taken.has(`word/media/${name}`); k++)
      name = `image${n}_${k}.${ext}`;
    ctx.parts.taken.add(`word/media/${name}`);
    ctx.media.push({ path: `word/media/${name}`, base64: m[2] });
    ctx.rels.push(
      `<Relationship Id="rId${n}" Type="${R_NS}/image" Target="media/${name}"/>`,
    );
    blip = `<a:blip r:embed="rId${n}"/>`;
  } else if (/^https?:\/\//i.test(src)) {
    // "Insert image from URL": no bytes on hand — write an externally-linked
    // picture rather than silently dropping the node.
    n = ctx.nextId++;
    name = `image${n}`;
    ctx.rels.push(
      `<Relationship Id="rId${n}" Type="${R_NS}/image" Target="${esc(src)}" TargetMode="External"/>`,
    );
    blip = `<a:blip r:link="rId${n}"/>`;
  } else {
    return ''; // blob:/object URL — its bytes are unreachable at export time
  }
  const cx = pxToEmu((node.attrs['width'] as number) ?? 96);
  const cy = pxToEmu((node.attrs['height'] as number) ?? 96);
  // descr is where Word keeps alt text. Dropping it is silent — the image
  // still renders, so nothing looks wrong; only screen readers lose it.
  const alt = (node.attrs['alt'] as string | null) ?? '';
  const title = (node.attrs['title'] as string | null) ?? '';
  const descr =
    (alt ? ` descr="${esc(alt)}"` : '') +
    (title ? ` title="${esc(title)}"` : '');
  // a:srcRect precedes a:stretch in CT_BlipFillProperties. Ratios go back as
  // ST_Percentage (thousandths of a percent), sign intact — a negative is
  // Word's outset, not an error.
  const crop = node.attrs['crop'] as ImageCrop | null;
  const pct = (v: number) => Math.round(v * 100000);
  const srcRect = crop
    ? `<a:srcRect l="${pct(crop.l)}" t="${pct(crop.t)}" r="${pct(crop.r)}" b="${pct(crop.b)}"/>`
    : '';
  // The picture border the importer read off pic:spPr/a:ln goes back out the
  // same way — without this a framed photo rendered framed, then lost its
  // frame on the first save.
  const outline = node.attrs['outline'] as {
    width: number;
    style: string;
    color: string;
  } | null;
  const ln = outline
    ? `<a:ln w="${pxToEmu(outline.width)}"><a:solidFill><a:srgbClr val="${esc(outline.color.replace('#', ''))}"/></a:solidFill>` +
      `${outline.style === 'dashed' ? '<a:prstDash val="dash"/>' : ''}</a:ln>`
    : '';
  const background = node.attrs['background'] as string | null;
  const bgFill = background
    ? `<a:solidFill><a:srgbClr val="${esc(background.replace('#', ''))}"/></a:solidFill>`
    : '';
  const graphic =
    `<a:graphic><a:graphicData uri="${PIC_NS}"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="${n}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill>${blip}${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm${rotAttr(node)}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${bgFill}${ln}</pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic>`;
  const docPr = `<wp:docPr id="${n}" name="Picture ${n}"${descr}/>`;
  // A floating BITMAP goes out as wp:anchor like the drawn shapes always did —
  // the unconditional wp:inline here flattened every floating picture to
  // inline on save (shapes were fine; they take the shapeXml path).
  const float = node.attrs['float'] as Record<string, unknown> | null;
  const body = float
    ? anchorXml(float, cx, cy, n, graphic, docPr, effectExtentXml(node, true))
    : `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cx}" cy="${cy}"/>${effectExtentXml(node, false)}${docPr}${graphic}</wp:inline>`;
  // Baseline shift (`raise`, px positive UP) rides the RUN as w:position in
  // half-points — the same place MathType puts it, so a re-import (ours or
  // Word's) seats the object exactly where the user left it.
  const raise = Number(node.attrs['raise']) || 0;
  const rPr = raise
    ? `<w:rPr><w:position w:val="${Math.round((raise * 72) / 96 / 0.5)}"/></w:rPr>`
    : '';
  return `<w:r>${rPr}<w:drawing>${body}</w:drawing></w:r>`;
}

/** One inline node → its run XML (excluding the link wrapper). */
/** An equation AST row → structured OMML children. Chars coalesce into one
 *  m:r; structures map onto their m:* elements, so Word round-trips them as
 *  native equations. */
function astOmml(
  row: import('@shadow-garden/bapbong-contracts').EqNode[],
): string {
  let out = '';
  let pending = '';
  const flush = (): void => {
    if (!pending) return;
    out += `<m:r><m:t xml:space="preserve">${esc(pending)}</m:t></m:r>`;
    pending = '';
  };
  for (const n of row) {
    if (n.t === 'chr') {
      pending += n.ch;
      continue;
    }
    flush();
    if (n.t === 'frac')
      out += `<m:f><m:num>${astOmml(n.num)}</m:num><m:den>${astOmml(n.den)}</m:den></m:f>`;
    else if (n.t === 'scr') {
      const e = `<m:e>${astOmml(n.base)}</m:e>`;
      const kind = scrSlots(n);
      if (kind === 'both')
        out += `<m:sSubSup>${e}<m:sub>${astOmml(n.sub)}</m:sub><m:sup>${astOmml(n.sup)}</m:sup></m:sSubSup>`;
      else if (kind === 'sup')
        out += `<m:sSup>${e}<m:sup>${astOmml(n.sup)}</m:sup></m:sSup>`;
      else out += `<m:sSub>${e}<m:sub>${astOmml(n.sub)}</m:sub></m:sSub>`;
    } else if (n.t === 'rad')
      out +=
        `<m:rad>` +
        (radShowDeg(n)
          ? `<m:deg>${astOmml(n.deg)}</m:deg>`
          : `<m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>`) +
        `<m:e>${astOmml(n.body)}</m:e></m:rad>`;
    else if (n.t === 'fence')
      out +=
        `<m:d><m:dPr><m:begChr m:val="${esc(n.l)}"/><m:endChr m:val="${esc(n.r)}"/></m:dPr>` +
        `<m:e>${astOmml(n.body)}</m:e></m:d>`;
    else if (n.t === 'big')
      out +=
        `<m:nary><m:naryPr><m:chr m:val="${esc(n.op)}"/>` +
        (bigLimits(n).lo ? '' : '<m:subHide m:val="1"/>') +
        (bigLimits(n).hi ? '' : '<m:supHide m:val="1"/>') +
        `</m:naryPr>` +
        `<m:sub>${astOmml(n.lo)}</m:sub><m:sup>${astOmml(n.hi)}</m:sup>` +
        `<m:e>${astOmml(n.body)}</m:e></m:nary>`;
    else if (n.t === 'func')
      out +=
        `<m:func><m:fName>${astOmml(n.name)}</m:fName>` +
        `<m:e>${astOmml(n.body)}</m:e></m:func>`;
    else if (n.t === 'acc')
      out +=
        `<m:acc><m:accPr><m:chr m:val="${esc(n.chr)}"/></m:accPr>` +
        `<m:e>${astOmml(n.body)}</m:e></m:acc>`;
    else if (n.t === 'mat') {
      let rows = '';
      for (let i = 0; i < n.cells.length; i += n.cols)
        rows +=
          '<m:mr>' +
          n.cells
            .slice(i, i + n.cols)
            .map((c) => `<m:e>${astOmml(c)}</m:e>`)
            .join('') +
          '</m:mr>';
      out += `<m:m>${rows}</m:m>`;
    } else if (n.t === 'lim') {
      const tag = n.below ? 'm:limLow' : 'm:limUpp';
      out +=
        `<${tag}><m:e>${astOmml(n.base)}</m:e>` +
        `<m:lim>${astOmml(n.lim)}</m:lim></${tag}>`;
    }
  }
  flush();
  return out;
}

function inlineXml(node: PMNode, ctx: ExportCtx): string {
  if (node.type.name === 'hard_break') return '<w:r><w:br/></w:r>';
  if (node.type.name === 'equation') {
    const ast = node.attrs['ast'];
    return Array.isArray(ast)
      ? `<m:oMath>${astOmml(ast as never)}</m:oMath>`
      : '';
  }
  // Back out where it sits, not at the paragraph's head: the run order is
  // what decides which column the content before it stays in.
  if (node.type.name === 'column_break')
    return '<w:r><w:br w:type="column"/></w:r>';
  if (node.type.name === 'image') return imageXml(node, ctx);
  // w:fldSimple, not the three-part w:fldChar dance: it is the form the
  // importer already reads back, and Word recomputes the result on open — the
  // run we emit is only a placeholder that carries the formatting.
  if (node.type.name === 'page_field') {
    const instr = node.attrs['kind'] === 'pages' ? ' NUMPAGES ' : ' PAGE ';
    return `<w:fldSimple w:instr="${instr}"><w:r>${runProps(node.marks, ctx.autoColor)}<w:t>1</w:t></w:r></w:fldSimple>`;
  }
  if (node.isText) {
    const fn = node.marks.find((m) => m.type.name === 'footnote');
    if (fn)
      // footnotes.xml rides the carry package byte-for-byte, so the
      // reference must name the ORIGINAL w:id — the display number only
      // coincides with it when the source ids happen to be 1..N.
      return `<w:r>${runProps(node.marks, ctx.autoColor)}<w:footnoteReference w:id="${esc(String(fn.attrs['id'] ?? NEW_NOTE_IDS.get(ctx)?.get(Number(fn.attrs['num'])) ?? fn.attrs['num']))}"/></w:r>`;
    return `<w:r>${runProps(node.marks, ctx.autoColor)}<w:t xml:space="preserve">${esc(node.text ?? '')}</w:t></w:r>`;
  }
  return '';
}

const linkHref = (node: PMNode): string | null =>
  (node.marks.find((m) => m.type.name === 'link')?.attrs['href'] as
    | string
    | undefined) ?? null;

/** Inline content of a paragraph/cell, grouping consecutive link runs into one
 *  w:hyperlink (external → rel + r:id; "#anchor" → w:anchor). */
/** A single inline node wrapped in its hyperlink, if it carries a link mark. */
function inlineUnit(node: PMNode, ctx: ExportCtx): string {
  const inner = inlineXml(node, ctx);
  const href = linkHref(node);
  if (!href || !inner) return inner;
  // The frame the link asked for. Nothing here navigates, so this is
  // preservation, not behaviour.
  const frame = node.marks.find((m) => m.type.name === 'link')?.attrs[
    'targetFrame'
  ] as string | null | undefined;
  const tgt = frame ? ` w:tgtFrame="${esc(frame)}"` : '';
  if (href.startsWith('#'))
    return `<w:hyperlink w:anchor="${esc(href.slice(1))}"${tgt}>${inner}</w:hyperlink>`;
  const n = ctx.nextId++;
  ctx.rels.push(
    `<Relationship Id="rId${n}" Type="${R_NS}/hyperlink" Target="${esc(href)}" TargetMode="External"/>`,
  );
  return `<w:hyperlink r:id="rId${n}"${tgt}>${inner}</w:hyperlink>`;
}

/** Inline content with comment-range markers (w:commentRangeStart/End +
 *  w:commentReference) emitted as runs transition across comment ids. */
function inlineContent(node: PMNode, ctx: ExportCtx): string {
  let out = '';
  const kids: PMNode[] = [];
  node.forEach((child) => kids.push(child));
  const isMathText = (c: PMNode): boolean =>
    c.isText && c.marks.some((m) => m.type.name === 'math');
  const openStarts = (child: PMNode): string => {
    let s = '';
    const ids = commentIdsOf(child).filter((id) => ctx.knownComments.has(id));
    for (const id of ids) {
      if (!ctx.openComments.has(id)) {
        s += `<w:commentRangeStart w:id="${id}"/>`;
        ctx.openComments.add(id);
      }
    }
    return s;
  };
  const closeEnds = (here: number): string => {
    let s = '';
    for (const id of [...ctx.openComments]) {
      if (ctx.lastRun.get(id) === here) {
        s += `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
        ctx.openComments.delete(id);
      }
    }
    return s;
  };
  let i = 0;
  while (i < kids.length) {
    const child = kids[i];
    if (!isInlineLeaf(child)) {
      // An inline type the writer has no branch for — dropped from the body.
      audit.exportUnhandled('node', child.type.name);
      i++;
      continue;
    }
    if (isMathText(child)) {
      // A maximal run of math-marked text becomes ONE m:oMath: comment range
      // markers may not sit between m:* children, so starts go before the
      // equation and ends after it — the range wraps the whole group.
      let j = i;
      while (j < kids.length && isMathText(kids[j])) j++;
      for (let k = i; k < j; k++) out += openStarts(kids[k]);
      out += '<m:oMath>';
      for (let k = i; k < j; k++)
        out +=
          `<m:r>${runProps(kids[k].marks, ctx.autoColor)}` +
          `<m:t xml:space="preserve">${esc(kids[k].text ?? '')}</m:t></m:r>`;
      out += '</m:oMath>';
      for (let k = i; k < j; k++) out += closeEnds(ctx.runIdx++);
      i = j;
      continue;
    }
    out += openStarts(child);
    out += inlineUnit(child, ctx);
    out += closeEnds(ctx.runIdx++);
    i++;
  }
  return out;
}

// ── paragraphs ──────────────────────────────────────────────────────

/** A section break's w:sectPr (column flow + break type + page geometry).
 *  Every sectPr is self-contained in OOXML — one without w:pgSz gets the
 *  READER's default (Word: Letter/A4 by locale; our importer: A4), not the
 *  body sectPr's values — so the geometry is always emitted: the section's
 *  own override when present, the document default otherwise. Child order
 *  (type < pgSz < pgMar < cols) is schema-fixed. */
function sectionSectPr(
  s: SectionConfig,
  docPage: PageConfig,
  carried?: { refs: string; titlePg: string; pgNumType: string },
): string {
  const type = `<w:type w:val="${s.newPage ? 'nextPage' : 'continuous'}"/>`;
  const p = s.page ?? docPage;
  const geom = pgSzXml(p) + pgMarXml(p.margin);
  // Page numbering: the original tag verbatim when the carry is aligned (it
  // may hold attrs the model doesn't, e.g. chapStyle); rebuilt from the model
  // otherwise. Schema slot: after pgMar, before cols.
  const pgNumType = carried?.pgNumType || pgNumTypeXml(s.pageNumbers);
  const cols = colsXml(s.columns);
  // Carried header/footer references + titlePg re-attach in their schema
  // slots (refs first, titlePg after cols) — their parts and rels survive via
  // the carry package, so the old rIds stay valid.
  return `<w:sectPr>${carried?.refs ?? ''}${type}${geom}${pgNumType}${cols}${carried?.titlePg ?? ''}</w:sectPr>`;
}

/** w:cols for one section.
 *
 *  Uneven columns (`cols`) are Word's `@w:equalWidth="0"` form: every column
 *  declares its own width and the gap that FOLLOWS it, and `@w:space` on the
 *  parent is then disregarded (it is still written — Word writes it too, and
 *  a reader that ignores the children falls back to something sane). The
 *  last column's `space` is unused, so a zero is left out the way Word does.
 *  Dropping the children here would turn a 6-column section with declared
 *  widths into 6 EQUAL columns on the next open, moving every line in it. */
function colsXml(c: ColumnConfig): string {
  const space = ` w:space="${pxToTwips(c.gap)}"`;
  // @w:num is Word's own shape: written from 2 columns up, absent (= 1) below.
  const num = c.count > 1 ? ` w:num="${c.count}"` : '';
  if (!c.cols?.length) return `<w:cols${num}${space}/>`;
  const children = c.cols
    .map(
      (col) =>
        `<w:col w:w="${pxToTwips(col.width)}"${
          col.space ? ` w:space="${pxToTwips(col.space)}"` : ''
        }/>`,
    )
    .join('');
  return `<w:cols${num}${space} w:equalWidth="0">${children}</w:cols>`;
}

/** w:pgNumType from the model (empty string when the section declares none). */
function pgNumTypeXml(pn: SectionConfig['pageNumbers']): string {
  if (!pn || (pn.fmt == null && pn.start == null)) return '';
  const fmt = pn.fmt != null ? ` w:fmt="${esc(pn.fmt)}"` : '';
  const start = pn.start != null ? ` w:start="${pn.start}"` : '';
  return `<w:pgNumType${fmt}${start}/>`;
}

/** The header/footer references, titlePg and pgNumType of a carried sectPr,
 *  verbatim. */
function chromeRefsOf(sectPr: string): {
  refs: string;
  titlePg: string;
  pgNumType: string;
} {
  const refs = (
    sectPr.match(/<w:(?:header|footer)Reference\b[^>]*\/>/g) ?? []
  ).join('');
  const titlePg =
    /<w:titlePg\b[^>]*\/>|<w:titlePg\b(?:[^>]*[^/>])?><\/w:titlePg>/.exec(
      sectPr,
    )?.[0] ?? '';
  const pgNumType = /<w:pgNumType\b[^>]*\/>/.exec(sectPr)?.[0] ?? '';
  return { refs, titlePg, pgNumType };
}

/** A paragraph's w:pPr children (no wrapper). */
type ExportSpacing = {
  before?: number;
  after?: number;
  line?: number;
  lineRule?: string;
  beforeAuto?: boolean;
  afterAuto?: boolean;
};

/** A paragraph-spacing value as a `w:spacing` element, or '' when it says
 *  nothing. Shared by the paragraph's own pPr and the docDefaults floor. */
function spacingXml(sp: ExportSpacing | null): string {
  if (!sp) return '';
  const at: string[] = [];
  if (sp.before != null) at.push(`w:before="${pxToTwips(sp.before)}"`);
  // The flag goes back out next to the resolved number, which is what Word
  // itself writes: a consumer that implements auto spacing recomputes it and
  // ignores w:before, one that does not still has a usable gap. Dropping the
  // flag instead would silently turn "let Word decide" into a fixed value.
  if (sp.beforeAuto) at.push('w:beforeAutospacing="1"');
  if (sp.after != null) at.push(`w:after="${pxToTwips(sp.after)}"`);
  if (sp.afterAuto) at.push('w:afterAutospacing="1"');
  if (sp.line != null) {
    const auto = sp.lineRule === 'auto' || sp.lineRule == null;
    at.push(
      `w:line="${auto ? Math.round(sp.line * 240) : pxToTwips(sp.line)}"`,
    );
    at.push(`w:lineRule="${esc(sp.lineRule ?? 'auto')}"`);
  }
  return at.length ? `<w:spacing ${at.join(' ')}/>` : '';
}

/** The w:pStyle a paragraph is written with, or null for none (Word then
 *  applies the default paragraph style). */
function writtenStyleId(node: PMNode): string | null {
  const heading = node.attrs['heading'] as number | null;
  const styleId = node.attrs['styleId'] as string | null;
  if (heading) return `Heading${heading}`;
  if (styleId === 'Title' || styleId === 'Subtitle') return styleId;
  return null;
}

function paraProps(node: PMNode, ctx: ExportCtx): string {
  const a = node.attrs;
  const out: string[] = [];
  // w:pStyle is the first pPr child. ensureStyleDefs() guarantees the
  // referenced style exists in styles.xml (generated from scratch, or merged
  // into a carried package that lacks it).
  const pStyle = writtenStyleId(node) ?? ownStyleId(node, ctx);
  if (pStyle) out.push(`<w:pStyle w:val="${esc(pStyle)}"/>`);
  // CT_PPr schema order: keepNext, keepLines, pageBreakBefore, widowControl.
  if (a['keepNext']) out.push('<w:keepNext/>');
  if (a['keepLines']) out.push('<w:keepLines/>');
  if (a['pageBreakBefore']) out.push('<w:pageBreakBefore/>');
  if (a['widowControl'] === false) out.push('<w:widowControl w:val="0"/>');
  const list = a['list'] as { numId: string; level: number } | null;
  if (list) {
    const outId = ctx.numIdMap.get(list.numId) ?? list.numId;
    out.push(
      `<w:numPr><w:ilvl w:val="${list.level}"/><w:numId w:val="${esc(outId)}"/></w:numPr>`,
    );
  }
  // w:pBdr sits between numPr and spacing in the pPr sequence.
  const pBdr = a['borders'] as TableBorders | null;
  if (pBdr) {
    const box = bordersXml('w:pBdr', pBdr, CELL_SIDES);
    if (box) out.push(box);
  }
  // w:shd follows w:pBdr in the CT_PPr sequence. The model keeps only the
  // RESOLVED fill, so a themed or patterned shd comes back as its flat
  // colour — the same trade the run and cell paths already make.
  const shading = a['shading'] as string | null;
  if (shading)
    out.push(
      `<w:shd w:val="clear" w:color="auto" w:fill="${esc(shading.replace(/^#/, ''))}"/>`,
    );
  // w:tabs sits between pBdr and spacing in the pPr sequence. The importer
  // resolves these through the style cascade into px; they go back as twips.
  const tabs = a['tabs'] as
    | { pos: number; val: string; leader?: string }[]
    | null;
  if (tabs?.length) {
    const stops = tabs
      .map(
        (t) =>
          `<w:tab w:val="${esc(t.val)}" w:pos="${pxToTwips(t.pos)}"${
            t.leader ? ` w:leader="${esc(t.leader)}"` : ''
          }/>`,
      )
      .join('');
    out.push(`<w:tabs>${stops}</w:tabs>`);
  }
  const spacingEl = spacingXml(a['spacing'] as ExportSpacing | null);
  if (spacingEl) out.push(spacingEl);
  const ind = a['indent'] as {
    left?: number;
    right?: number;
    firstLine?: number;
    hanging?: number;
  } | null;
  if (ind) {
    const at: string[] = [];
    if (ind.left != null) at.push(`w:left="${pxToTwips(ind.left)}"`);
    if (ind.right != null) at.push(`w:right="${pxToTwips(ind.right)}"`);
    if (ind.hanging != null) at.push(`w:hanging="${pxToTwips(ind.hanging)}"`);
    else if (ind.firstLine != null)
      at.push(`w:firstLine="${pxToTwips(ind.firstLine)}"`);
    if (at.length) out.push(`<w:ind ${at.join(' ')}/>`);
  }
  // CT_PPr puts contextualSpacing between w:ind and w:jc. The model stores
  // which SIDES collapsed, but the file only records that the flag is on —
  // the sides are re-derived from neighbours on the next import.
  if (a['contextualSpacing']) out.push('<w:contextualSpacing/>');
  const align = a['align'] as string | null;
  if (align)
    out.push(`<w:jc w:val="${align === 'justify' ? 'both' : esc(align)}"/>`);
  // Carry-through fidelity: unmodelled pPr children, then the paragraph
  // mark's w:rPr — its font from `markFont` (the model's reading, which the
  // font commands edit the way Word re-sizes a selected ¶), the rest of it
  // preserved verbatim by the importer. The mark rPr goes LAST — in CT_PPr it
  // sits at the end of the property run (only sectPr, appended by the
  // caller, may follow).
  const carry = a['carry'] as { pPr?: string; markRPr?: string } | null;
  if (carry?.pPr) out.push(carry.pPr);
  const markRPr = markProps(
    a['markFont'] as {
      family?: string;
      sizePt?: number;
      bold?: boolean;
      italic?: boolean;
      color?: string;
    } | null,
    carry?.markRPr,
    ctx.autoColor,
  );
  if (markRPr) out.push(`<w:rPr>${markRPr}</w:rPr>`);
  return out.join('');
}

/** The paragraph mark's rPr children: `markFont` written the way runProps
 *  writes the same properties from marks (Automatic under a colouring style
 *  included — the list label is drawn in this colour), followed by the
 *  carried rest. */
function markProps(
  mf: {
    family?: string;
    sizePt?: number;
    bold?: boolean;
    italic?: boolean;
    color?: string;
  } | null,
  carry: string | undefined,
  autoColor: boolean,
): string {
  const out: string[] = [];
  if (mf?.family)
    out.push(
      `<w:rFonts w:ascii="${esc(mf.family)}" w:hAnsi="${esc(mf.family)}"/>`,
    );
  if (mf?.bold) out.push('<w:b/>');
  if (mf?.italic) out.push('<w:i/>');
  const markColor = hexColor(mf?.color);
  if (markColor) out.push(`<w:color w:val="${markColor.slice(1)}"/>`);
  else if (autoColor) out.push('<w:color w:val="auto"/>');
  if (mf?.sizePt != null)
    out.push(`<w:sz w:val="${Math.round(mf.sizePt * 2)}"/>`);
  if (carry) out.push(carry);
  return out.join('');
}

/** `sectPr` (a section break) appends inside this paragraph's pPr, last. */
function paragraphXml(node: PMNode, ctx: ExportCtx, sectPr = ''): string {
  // Paragraphs nest (a table cell's, a textbox's): restore the outer one's.
  const outerAuto = ctx.autoColor;
  ctx.autoColor = ctx.coloursText?.(writtenStyleId(node)) ?? false;
  try {
    return paragraphBody(node, ctx, sectPr);
  } finally {
    ctx.autoColor = outerAuto;
  }
}

function paragraphBody(node: PMNode, ctx: ExportCtx, sectPr: string): string {
  const props = paraProps(node, ctx) + sectPr;
  const pPr = props ? `<w:pPr>${props}</w:pPr>` : '';
  // Named anchors wrap the paragraph's content: dropping them would break
  // every "#name" hyperlink pointing here — a saved TOC whose entries no
  // longer jump anywhere. Ids are local to the part and regenerated.
  const names = (node.attrs['bookmarks'] as string[] | null) ?? [];
  let open = '';
  let close = '';
  for (const name of names) {
    const id = ctx.nextId++;
    open += `<w:bookmarkStart w:id="${id}" w:name="${esc(name)}"/>`;
    close += `<w:bookmarkEnd w:id="${id}"/>`;
  }
  // A table of contents is a field spanning its entry paragraphs: it opens
  // before the first one's text and closes after the last one's.
  const toc = TOC_SPANS.get(node);
  const begin = toc?.begin ? fieldBeginXml(toc.begin) : '';
  const end = toc?.end ? FIELD_END_XML : '';
  return `<w:p>${pPr}${open}${begin}${inlineContent(node, ctx)}${end}${close}</w:p>`;
}

// ── fields ──────────────────────────────────────────────────────────
// Only the table of contents is modelled: every entry paragraph carries the
// same `field` ({ kind: 'toc', instr }). Written back as the complex field
// Word itself writes — begin + instruction + separate before the first
// entry, end after the last — so the file keeps a real, updatable TOC
// rather than a list of links. `dirty` asks Word to recompute it on open
// (a TOC whose page numbers bapbong could not lay out).

const TOC_SPANS = new WeakMap<
  PMNode,
  { begin?: { instr: string; dirty: boolean }; end?: true }
>();

interface TocField {
  kind: string;
  instr: string;
  dirty?: boolean;
}

const tocFieldOf = (n: PMNode | undefined): TocField | null => {
  const f =
    n?.type.name === 'paragraph' ? (n.attrs['field'] as TocField | null) : null;
  return f?.kind === 'toc' && f.instr ? f : null;
};

const sameField = (a: TocField | null, b: TocField | null): boolean =>
  !!a && !!b && (a === b || a.instr === b.instr);

/** Mark the paragraphs that open and close each TOC among the body's
 *  top-level blocks (a span is consecutive paragraphs with one field). */
function planTocFields(blocks: readonly PMNode[]): void {
  blocks.forEach((b, i) => {
    const f = tocFieldOf(b);
    if (!f) return;
    const opens = !sameField(tocFieldOf(blocks[i - 1]), f);
    const closes = !sameField(tocFieldOf(blocks[i + 1]), f);
    if (opens || closes) {
      TOC_SPANS.set(b, {
        ...(opens ? { begin: { instr: f.instr, dirty: !!f.dirty } } : {}),
        ...(closes ? { end: true as const } : {}),
      });
    }
  });
}

function fieldBeginXml(f: { instr: string; dirty: boolean }): string {
  return (
    `<w:r><w:fldChar w:fldCharType="begin"${f.dirty ? ' w:dirty="true"' : ''}/></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> ${esc(f.instr)} </w:instrText></w:r>` +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
  );
}

const FIELD_END_XML = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

// ── footnotes written in bapbong ────────────────────────────────────
// An imported footnote's body rides the carried footnotes.xml untouched; a
// new one (a footnote mark with no id, its body in doc.attrs.footnoteBodies)
// gets a fresh w:id above every id the carried part uses, and its body is
// appended to that part — or to a new part, with the separators Word
// expects, when the source had none.

/** num → minted w:id, for the references the body export writes. */
const NEW_NOTE_IDS = new WeakMap<ExportCtx, Map<number, string>>();

const FOOTNOTES_CT =
  '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>';

interface NewNote {
  num: number;
  id: string;
  json: unknown;
}

async function planNewFootnotes(
  doc: PMNode,
  ctx: ExportCtx,
  carry: JSZip | undefined,
): Promise<{ notes: NewNote[]; carriedXml: string | null } | null> {
  const bodies = doc.attrs['footnoteBodies'] as Record<string, unknown> | null;
  if (!bodies || Object.keys(bodies).length === 0) return null;
  const wanted: number[] = [];
  doc.descendants((n) => {
    const fn = n.isText
      ? n.marks.find((m) => m.type.name === 'footnote')
      : null;
    const num = fn ? Number(fn.attrs['num']) : NaN;
    if (
      fn &&
      fn.attrs['id'] == null &&
      bodies[String(num)] != null &&
      !wanted.includes(num)
    )
      wanted.push(num);
    return true;
  });
  if (wanted.length === 0) return null;
  const carriedXml =
    (await carry?.file('word/footnotes.xml')?.async('string')) ?? null;
  let next = 1;
  for (const m of carriedXml?.matchAll(/\bw:id="(-?\d+)"/g) ?? [])
    next = Math.max(next, Number(m[1]) + 1);
  const ids = new Map<number, string>();
  const notes = wanted.map((num) => {
    const id = String(next++);
    ids.set(num, id);
    return { num, id, json: bodies[String(num)] };
  });
  NEW_NOTE_IDS.set(ctx, ids);
  if (!carriedXml)
    ctx.rels.push(
      `<Relationship Id="rIdFootnotesB" Type="${R_NS}/footnotes" Target="footnotes.xml"/>`,
    );
  return { notes, carriedXml };
}

/** One new footnote: its paragraphs, the first opening with the reference
 *  mark Word numbers. */
function footnoteXml(note: NewNote, doc: PMNode, ctx: ExportCtx): string {
  let story: PMNode;
  try {
    story = doc.type.schema.nodeFromJSON(note.json);
  } catch {
    return ''; // malformed attr data must not take the export down
  }
  const mark =
    '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' +
    '<w:r><w:t xml:space="preserve"> </w:t></w:r>';
  let body = '';
  story.forEach((block, _o, i) => {
    if (block.type.name !== 'paragraph') return;
    const xml = paragraphXml(block, ctx);
    body +=
      i === 0
        ? xml.replace(/^<w:p>(<w:pPr>[\s\S]*?<\/w:pPr>)?/, `$&${mark}`)
        : xml;
  });
  return `<w:footnote w:id="${note.id}">${body || `<w:p>${mark}</w:p>`}</w:footnote>`;
}

function freshFootnotesXml(notes: string): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:footnotes xmlns:w="${W_NS}" xmlns:r="${R_NS}">` +
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
    `${notes}</w:footnotes>`
  );
}

// ── tables ──────────────────────────────────────────────────────────

const TABLE_SIDES = [
  'top',
  'bottom',
  'left',
  'right',
  'insideH',
  'insideV',
] as const;
const CELL_SIDES = ['top', 'bottom', 'left', 'right'] as const;
/** The corner rules that ride inside w:tcBorders beside the four sides. */
const DIAGONAL_SIDES = ['tl2br', 'br2tl'] as const;

const BORDER_STYLE_OUT: Record<BorderStyle, string> = {
  solid: 'single',
  dashed: 'dashed',
  dotted: 'dotted',
  double: 'double',
};

function bordersXml(
  tag: string,
  borders: TableBorders,
  sides: readonly string[],
): string {
  const inner = sides
    .filter((s) => s in borders)
    .map((s) => {
      const side = borders[s as keyof TableBorders];
      if (!side) return `<w:${s} w:val="nil"/>`;
      const sz = Math.max(2, Math.round(side.width * 6)); // px → eighths of a point
      const color =
        side.color === '#b0b0b0' ? 'auto' : side.color.replace(/^#/, '');
      // w:space is points; the model keeps px (see parseBorderSide).
      const space = side.space ? Math.round(side.space * (72 / 96)) : 0;
      return `<w:${s} w:val="${BORDER_STYLE_OUT[side.style] ?? 'single'}" w:sz="${sz}" w:space="${space}" w:color="${esc(color)}"/>`;
    })
    .join('');
  return inner ? `<${tag}>${inner}</${tag}>` : '';
}

function cellXml(cell: PMNode, ctx: ExportCtx): string {
  const a = cell.attrs;
  const pr: string[] = [];
  const colwidth = a['colwidth'] as number[] | null;
  if (colwidth?.length)
    pr.push(
      `<w:tcW w:w="${pxToTwips(colwidth.reduce((x, y) => x + y, 0))}" w:type="dxa"/>`,
    );
  if ((a['colspan'] as number) > 1)
    pr.push(`<w:gridSpan w:val="${a['colspan']}"/>`);
  // A vertical merge starts here; the rows it covers get their placeholder
  // cells from rowXml. Without this the merge is lost on export — the model
  // carries it as `rowspan`, but OOXML expresses it as a `w:vMerge` on the
  // first cell plus a real `w:tc` in every covered row.
  if ((a['rowspan'] as number) > 1) pr.push('<w:vMerge w:val="restart"/>');
  // The four sides and the two corner-to-corner rules share one w:tcBorders,
  // so they are emitted together — bordersXml takes the diagonals as extra
  // "sides" because their attributes are the same CT_Border.
  const borders = a['borders'] as TableBorders | null;
  const diagonals = a['diagonals'] as Record<string, BorderSide> | null;
  if (borders || diagonals)
    pr.push(
      bordersXml(
        'w:tcBorders',
        { ...(borders ?? {}), ...(diagonals ?? {}) } as TableBorders,
        diagonals
          ? [...CELL_SIDES, ...DIAGONAL_SIDES.filter((d) => d in diagonals)]
          : CELL_SIDES,
      ),
    );
  const bg = a['background'] as string | false | null;
  // `false` is the live path's explicit clear (shd fill="auto" beating the
  // table style) — written back as exactly that, so Word keeps blocking the
  // style's fill too. Same for vAlign's reset, whose spelling is "top".
  if (bg)
    pr.push(
      `<w:shd w:val="clear" w:color="auto" w:fill="${esc(bg.replace(/^#/, ''))}"/>`,
    );
  else if (bg === false)
    pr.push('<w:shd w:val="clear" w:color="auto" w:fill="auto"/>');
  const vAlign = a['vAlign'] as string | false | null;
  if (vAlign) pr.push(`<w:vAlign w:val="${esc(vAlign)}"/>`);
  else if (vAlign === false) pr.push('<w:vAlign w:val="top"/>');
  const padding = a['padding'] as {
    left?: number;
    right?: number;
    top?: number;
    bottom?: number;
  } | null;
  if (padding) {
    const sides = (['top', 'left', 'bottom', 'right'] as const)
      .filter((s) => padding[s] != null)
      .map(
        (s) =>
          `<w:${s} w:type="dxa" w:w="${pxToTwips(padding[s] as number)}"/>`,
      )
      .join('');
    if (sides) pr.push(`<w:tcMar>${sides}</w:tcMar>`);
  }
  // Carried tcPr extras (textDirection, noWrap, tcFitText, …).
  const cellCarry = a['carry'] as { tcPr?: string } | null;
  if (cellCarry?.tcPr) pr.push(cellCarry.tcPr);
  let content = '';
  cell.forEach((b) => (content += blockXml(b, ctx)));
  if (!content) content = '<w:p/>'; // a cell must contain at least one block
  return `<w:tc><w:tcPr>${pr.join('')}</w:tcPr>${content}</w:tc>`;
}

/** A vertical merge still open below the row that started it. */
interface PendingMerge {
  /** Rows it still has to cover, not counting the one it started in. */
  rowsLeft: number;
  colspan: number;
  colwidth: number[] | null;
}

/** The placeholder a covered row needs. OOXML has no "this row is shorter"
 *  concept: a merged-away slot is still a real `w:tc`, just one carrying an
 *  empty `w:vMerge`. Omitting it leaves the row with fewer cells than
 *  `w:tblGrid` declares, which is what made Word draw the table ragged. */
function mergeContinuationXml(p: PendingMerge): string {
  const pr: string[] = [];
  if (p.colwidth?.length)
    pr.push(
      `<w:tcW w:w="${pxToTwips(p.colwidth.reduce((x, y) => x + y, 0))}" w:type="dxa"/>`,
    );
  if (p.colspan > 1) pr.push(`<w:gridSpan w:val="${p.colspan}"/>`);
  pr.push('<w:vMerge/>');
  return `<w:tc><w:tcPr>${pr.join('')}</w:tcPr><w:p/></w:tc>`;
}

/** `pending` is carried across rows by the caller — the model absorbs merged
 *  cells into a `rowspan` on the cell above (see the importer's logical grid),
 *  so the rows below have no node for that slot and we have to put one back. */
function rowXml(
  row: PMNode,
  ctx: ExportCtx,
  pending: Map<number, PendingMerge>,
): string {
  const pr: string[] = [];
  if (row.attrs['header']) pr.push('<w:tblHeader/>');
  if (row.attrs['cantSplit']) pr.push('<w:cantSplit/>');
  const h = row.attrs['height'] as { value: number; exact: boolean } | null;
  if (h)
    pr.push(
      `<w:trHeight w:val="${pxToTwips(h.value)}" w:hRule="${h.exact ? 'exact' : 'atLeast'}"/>`,
    );
  // Carried trPr extras (gridBefore/wBefore, cnfStyle, …).
  const rowCarry = row.attrs['carry'] as {
    trPr?: string;
    tblPrEx?: string;
  } | null;
  if (rowCarry?.trPr) pr.push(rowCarry.trPr);
  const trPr = pr.length ? `<w:trPr>${pr.join('')}</w:trPr>` : '';
  // CT_Row puts w:tblPrEx BEFORE w:trPr. Its w:tblBorders is not here — the
  // importer resolved that into the cells, which emit it as w:tcBorders.
  const tblPrEx = rowCarry?.tblPrEx
    ? `<w:tblPrEx>${rowCarry.tblPrEx}</w:tblPrEx>`
    : '';

  const nodes: PMNode[] = [];
  row.forEach((c) => nodes.push(c));
  let cells = '';
  let col = 0;
  let i = 0;
  // Walk grid columns, not nodes: a covered slot has no node, so the two
  // indices drift apart exactly where the merge is.
  while (i < nodes.length || pending.size) {
    const open = pending.get(col);
    if (open) {
      cells += mergeContinuationXml(open);
      const at = col;
      col += open.colspan;
      if (--open.rowsLeft <= 0) pending.delete(at);
      continue;
    }
    if (i < nodes.length) {
      const c = nodes[i++];
      cells += cellXml(c, ctx);
      const colspan = (c.attrs['colspan'] as number) || 1;
      const rowspan = (c.attrs['rowspan'] as number) || 1;
      if (rowspan > 1)
        pending.set(col, {
          rowsLeft: rowspan - 1,
          colspan,
          colwidth: c.attrs['colwidth'] as number[] | null,
        });
      col += colspan;
      continue;
    }
    // Out of nodes but merges are still open further right — skip the gap
    // rather than invent cells for it.
    const next = [...pending.keys()]
      .filter((k) => k > col)
      .sort((x, y) => x - y)[0];
    if (next === undefined) break;
    col = next;
  }
  return `<w:tr>${tblPrEx}${trPr}${cells}</w:tr>`;
}

function tableXml(node: PMNode, ctx: ExportCtx): string {
  const a = node.attrs;
  const pr: string[] = [];
  // Modelled w:tblStyle heads the sequence (CT_TblPr requires it first);
  // the carry — which holds it only for tables off the live path — follows.
  const styleId = a['styleId'] as string | null;
  if (styleId) pr.push(`<w:tblStyle w:val="${esc(styleId)}"/>`);
  // Carried tblPr extras go FIRST among the rest: they may hold w:tblStyle,
  // which CT_TblPr requires at the head. The modelled props that follow
  // (jc/borders/margins) are tolerated slightly out of strict sequence, same
  // policy as rPr.
  const carry = a['carry'] as { tblPr?: string } | null;
  if (carry?.tblPr) pr.push(carry.tblPr);
  if (a['align']) pr.push(`<w:jc w:val="${esc(String(a['align']))}"/>`);
  const borders = a['borders'] as TableBorders | null;
  if (borders) pr.push(bordersXml('w:tblBorders', borders, TABLE_SIDES));
  const pad = a['cellPadding'] as {
    left?: number;
    right?: number;
    top?: number;
    bottom?: number;
  } | null;
  if (pad) {
    const m = (['top', 'left', 'bottom', 'right'] as const)
      .filter((s) => pad[s] != null)
      .map((s) => `<w:${s} w:w="${pxToTwips(pad[s] as number)}" w:type="dxa"/>`)
      .join('');
    if (m) pr.push(`<w:tblCellMar>${m}</w:tblCellMar>`);
  }
  // Grid columns from the first row's cell widths (flattened across spans).
  const firstRow = node.firstChild;
  const grid: number[] = [];
  firstRow?.forEach((c) =>
    (c.attrs['colwidth'] as number[] | null)?.forEach((w) => grid.push(w)),
  );
  const gridXml = grid.length
    ? `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${pxToTwips(w)}"/>`).join('')}</w:tblGrid>`
    : '';
  // Modelled w:tblLook closes the sequence (CT_TblPr puts it last). The six
  // booleans and the legacy bitmask are written in agreement, as Word does.
  const look = a['look'] as {
    firstRow: boolean;
    lastRow: boolean;
    firstCol: boolean;
    lastCol: boolean;
    hBand: boolean;
    vBand: boolean;
  } | null;
  if (look) {
    const bits =
      (look.firstRow ? 0x20 : 0) |
      (look.lastRow ? 0x40 : 0) |
      (look.firstCol ? 0x80 : 0) |
      (look.lastCol ? 0x100 : 0) |
      (look.hBand ? 0 : 0x200) |
      (look.vBand ? 0 : 0x400);
    const b = (v: boolean) => (v ? '1' : '0');
    pr.push(
      `<w:tblLook w:val="${bits.toString(16).toUpperCase().padStart(4, '0')}" ` +
        `w:firstRow="${b(look.firstRow)}" w:lastRow="${b(look.lastRow)}" ` +
        `w:firstColumn="${b(look.firstCol)}" w:lastColumn="${b(look.lastCol)}" ` +
        `w:noHBand="${b(!look.hBand)}" w:noVBand="${b(!look.vBand)}"/>`,
    );
  }
  let rows = '';
  // One map per table, threaded through the rows: a merge opened in row N has
  // to be closed out by rows N+1… — state that cannot live inside rowXml.
  const pending = new Map<number, PendingMerge>();
  node.forEach((r) => (rows += rowXml(r, ctx, pending)));
  return `<w:tbl><w:tblPr>${pr.join('')}</w:tblPr>${gridXml}${rows}</w:tbl>`;
}

/** A top-level block → its OOXML. A `sectPr` marks a section break ending at
 *  this block: it goes inside a paragraph's pPr, or in a trailing empty
 *  paragraph after a table. */
/** Balance-checked SDT re-wrapping plan for one story's block sequence. A
 *  block whose carry holds `sdtStart` opens a wrapper, `sdtEnd` closes it;
 *  orphans (a deleted boundary block) are DROPPED rather than emitted, so
 *  the XML stays well-formed and the wrapper degrades to plain content —
 *  exactly what the importer did for every sdt before this existed. */
function sdtPlan(
  blocks: PMNode[],
): Map<number, { open?: string; close?: boolean }> {
  const plan = new Map<number, { open?: string; close?: boolean }>();
  let pending: { i: number; xml: string } | null = null;
  blocks.forEach((b, i) => {
    const carry = b.attrs['carry'] as {
      sdtStart?: { pr: string | null; endPr: string | null };
      sdtEnd?: boolean;
    } | null;
    if (carry?.sdtStart && !pending) {
      const pr = carry.sdtStart.pr
        ? `<w:sdtPr>${carry.sdtStart.pr}</w:sdtPr>`
        : '';
      const endPr = carry.sdtStart.endPr
        ? `<w:sdtEndPr>${carry.sdtStart.endPr}</w:sdtEndPr>`
        : '';
      pending = { i, xml: `<w:sdt>${pr}${endPr}<w:sdtContent>` };
    }
    if (carry?.sdtEnd && pending) {
      plan.set(pending.i, {
        ...(plan.get(pending.i) ?? {}),
        open: pending.xml,
      });
      plan.set(i, { ...(plan.get(i) ?? {}), close: true });
      pending = null;
    }
  });
  return plan;
}

function blockXml(node: PMNode, ctx: ExportCtx, sectPr = ''): string {
  if (node.type.name === 'paragraph') return paragraphXml(node, ctx, sectPr);
  if (node.type.name !== 'table') audit.exportUnhandled('node', node.type.name);
  let out = node.type.name === 'table' ? tableXml(node, ctx) : '';
  if (sectPr) out += `<w:p><w:pPr>${sectPr}</w:pPr></w:p>`;
  return out;
}

/** Block index → section-break sectPr, for every section but the last (whose
 *  properties live in the body sectPr). */
function sectionBoundaries(
  doc: PMNode,
  origSectPrs: string[],
  refPatch?: ChromePlan['refPatch'],
): Map<number, string> {
  const sections = doc.attrs['sections'] as SectionConfig[] | null;
  const out = new Map<number, string>();
  if (!sections || sections.length < 2) return out;
  const docPage = (doc.attrs['page'] as PageConfig | null) ?? A4_PAGE;
  // Per-section chrome refs survive the round-trip only via the original
  // sectPrs — the model doesn't hold rIds. Reattached positionally, so only
  // when the section count still matches (an edited section map would
  // misalign them; refs are then dropped, the pre-existing behavior).
  const aligned = origSectPrs.length === sections.length;
  let acc = 0;
  for (let i = 0; i < sections.length - 1; i++) {
    acc += sections[i].blockCount;
    const carried = aligned ? chromeRefsOf(origSectPrs[i]) : undefined;
    let sectPr = sectionSectPr(sections[i], docPage, carried);
    const patch = refPatch?.get(i);
    if (patch?.length) sectPr = applyChromeRefs(sectPr, patch);
    out.set(acc - 1, sectPr); // last block of section i
  }
  return out;
}

// ── packaging ───────────────────────────────────────────────────────

// ── comments (E3) ───────────────────────────────────────────────────

/** A comment body (commentSchema doc JSON) → w:p runs; the first paragraph
 *  carries `firstParaId`. Mentions serialize as plain "@label" text. */
function commentBodyXml(body: unknown, firstParaId: string): string {
  let doc: PMNode | null = null;
  try {
    doc = commentSchema.nodeFromJSON(body);
  } catch {
    doc = null;
  }
  if (!doc) return `<w:p w14:paraId="${firstParaId}"/>`;
  const ps: string[] = [];
  doc.forEach((p, _o, i) => {
    let runs = '';
    p.forEach((inline) => {
      if (inline.isText)
        runs += `<w:r><w:t xml:space="preserve">${esc(inline.text ?? '')}</w:t></w:r>`;
      else if (inline.type.name === 'mention')
        runs += `<w:r><w:t xml:space="preserve">@${esc(String(inline.attrs['label'] ?? ''))}</w:t></w:r>`;
    });
    ps.push(
      `<w:p${i === 0 ? ` w14:paraId="${firstParaId}"` : ''}>${runs}</w:p>`,
    );
  });
  return ps.join('') || `<w:p w14:paraId="${firstParaId}"/>`;
}

const initialsOf = (name: string): string =>
  name
    .trim()
    .split(/\s+/)
    .map((w) => w[0] ?? '')
    .join('')
    .slice(0, 3)
    .toUpperCase();

function commentsXml(comments: CommentNode[]): string {
  const body = comments
    .map(
      (c) =>
        `<w:comment w:id="${c.id}" w:author="${esc(c.user.name)}" w:date="${esc(c.date)}" w:initials="${esc(initialsOf(c.user.name))}">` +
        `${commentBodyXml(c.body, paraId(c.id))}</w:comment>`,
    )
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="${W_NS}" xmlns:w14="${W14_NS}">${body}</w:comments>`;
}

function commentsExtendedXml(comments: CommentNode[]): string {
  const body = comments
    .map((c) => {
      const parent =
        c.parentId != null ? ` w15:paraIdParent="${paraId(c.parentId)}"` : '';
      return `<w15:commentEx w15:paraId="${paraId(c.id)}"${parent} w15:done="${c.resolved ? 1 : 0}"/>`;
    })
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w15:commentsEx xmlns:w15="${W15_NS}">${body}</w15:commentsEx>`;
}

// ── packaging ───────────────────────────────────────────────────────

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${PR_NS}"><Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`;

// ── styles.xml ──────────────────────────────────────────────────────
// Definitions for every style id a w:pStyle can reference. Sizes are
// half-points and mirror the layout engine's defaults (HEADING_PT + the
// Title/Subtitle run bases), so Word renders what the canvas showed.

const STYLE_DEFS: Record<string, string> = (() => {
  const toc = (level: number) =>
    `<w:style w:type="paragraph" w:styleId="TOC${level}"><w:name w:val="toc ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/>` +
    `<w:pPr><w:spacing w:after="100"/>${level > 1 ? `<w:ind w:left="${(level - 1) * 220}"/>` : ''}</w:pPr></w:style>`;
  const heading = (level: number, halfPt: number) =>
    `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
    `<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
    `<w:rPr><w:b/><w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/></w:rPr></w:style>`;
  return {
    Heading1: heading(1, 48),
    Heading2: heading(2, 36),
    Heading3: heading(3, 28),
    Heading4: heading(4, 24),
    Heading5: heading(5, 22),
    Heading6: heading(6, 22),
    Title:
      `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
      `<w:pPr><w:spacing w:after="80"/></w:pPr><w:rPr><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style>`,
    Subtitle:
      `<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
      `<w:rPr><w:i/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>`,
    // A table of contents' entry levels (Word's latent "toc N" styles).
    TOC1: toc(1),
    TOC2: toc(2),
    TOC3: toc(3),
  };
})();

/** Every style id the document references and we can DEFINE: paragraph
 *  styles via w:pStyle (STYLE_DEFS), table styles via the styleId attr (the
 *  built-in catalog). An id with no definition anywhere is left alone — the
 *  reference still round-trips, it just styles nothing new. */
function usedStyleIds(doc: PMNode): Set<string> {
  const used = new Set<string>();
  doc.descendants((n) => {
    if (n.type.name === 'table') {
      const id = n.attrs['styleId'] as string | null;
      if (id && catalogStyleXml(id)) used.add(id);
      return;
    }
    if (n.type.name !== 'paragraph') return;
    const heading = n.attrs['heading'] as number | null;
    const styleId = n.attrs['styleId'] as string | null;
    if (heading) used.add(`Heading${heading}`);
    else if (styleId && STYLE_DEFS[styleId]) used.add(styleId);
  });
  return used;
}

/** The definition for one used id — paragraph defs first, then the table
 *  catalog. usedStyleIds only admits ids one of the two can answer. */
function styleDefXml(id: string): string {
  return STYLE_DEFS[id] ?? catalogStyleXml(id) ?? '';
}

/** A from-scratch word/styles.xml: docDefaults + Normal + the used defs.
 *  The paragraph defaults are the doc's floor (doc.attrs.paragraphDefaults):
 *  the importer takes docDefaults spacing OUT of every paragraph, so a
 *  package written without the original styles part must put it back here
 *  or every paragraph would lose its default gap in Word. */
function stylesXml(
  used: Set<string>,
  paragraphDefaults: { spacing?: ExportSpacing } | null,
): string {
  const defs = [...used].map(styleDefXml).join('');
  const floor = spacingXml(paragraphDefaults?.spacing ?? null);
  const pPrDefault = floor
    ? `<w:pPrDefault><w:pPr>${floor}</w:pPr></w:pPrDefault>`
    : '<w:pPrDefault/>';
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="${W_NS}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>${pPrDefault}</w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    defs +
    `</w:styles>`
  );
}

/** Append any used-but-missing style defs to a carried styles.xml, so
 *  headings/Title/Subtitle authored in bapbong render styled in Word even
 *  when the source document never defined them. */
/** The paragraph style ids a carried styles.xml defines. */
async function carriedParagraphStyles(
  carry: JSZip | undefined,
): Promise<Set<string>> {
  const xml = await carry?.file('word/styles.xml')?.async('string');
  const out = new Set<string>();
  for (const m of xml?.matchAll(/<w:style\b[^>]*>/g) ?? []) {
    const tag = m[0];
    const type = /\bw:type="([^"]*)"/.exec(tag)?.[1] ?? 'paragraph';
    const id = /\bw:styleId="([^"]*)"/.exec(tag)?.[1];
    if (id && type === 'paragraph') out.add(id);
  }
  return out;
}

/** A paragraph's own style (not Heading/Title/Subtitle), when the package
 *  going out defines it. A new document has only STYLE_DEFS, where an
 *  unknown name would mean Normal anyway. */
function ownStyleId(node: PMNode, ctx: ExportCtx): string | null {
  const styleId = node.attrs['styleId'] as string | null;
  return styleId &&
    !node.attrs['heading'] &&
    (ctx.paragraphStyles.has(styleId) || STYLE_DEFS[styleId])
    ? styleId
    : null;
}

function mergeStyles(xml: string, used: Set<string>): string {
  const missing = [...used].filter((id) => !xml.includes(`w:styleId="${id}"`));
  if (!missing.length) return xml;
  return xml.replace(
    '</w:styles>',
    `${missing.map(styleDefXml).join('')}</w:styles>`,
  );
}

function contentTypes(
  exts: Set<string>,
  hasComments: boolean,
  hasNumbering = false,
  chromeOverrides: readonly string[] = [],
): string {
  const parts = [
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
  ];
  for (const ext of exts)
    parts.push(
      `<Default Extension="${ext}" ContentType="${EXT_MIME[ext] ?? `image/${ext}`}"/>`,
    );
  parts.push(
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
  );
  parts.push(
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
  );
  if (hasNumbering) parts.push(NUMBERING_OVERRIDE);
  parts.push(...chromeOverrides);
  if (hasComments) {
    parts.push(
      '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
    );
    parts.push(
      '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>',
    );
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="${CT_NS}">${parts.join('')}</Types>`;
}

/** Ensure image content-type defaults + comment overrides exist in an original
 *  [Content_Types].xml (E4 merge). */
function mergeContentTypes(
  xml: string,
  exts: Set<string>,
  hasComments: boolean,
  hasNewNumbering = false,
  chromeOverrides: readonly string[] = [],
): string {
  let out = xml;
  const add = (frag: string, key: string) => {
    if (!out.includes(`"${key}"`))
      out = out.replace('</Types>', `${frag}</Types>`);
  };
  if (hasNewNumbering) add(NUMBERING_OVERRIDE, '/word/numbering.xml');
  for (const frag of chromeOverrides) {
    const part = /PartName="([^"]*)"/.exec(frag)?.[1] ?? frag;
    add(frag, part);
  }
  for (const ext of exts)
    add(
      `<Default Extension="${ext}" ContentType="${EXT_MIME[ext] ?? `image/${ext}`}"/>`,
      ext,
    );
  if (hasComments) {
    add(
      '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
      '/word/comments.xml',
    );
    add(
      '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>',
      '/word/commentsExtended.xml',
    );
  }
  return out;
}

/** The body-level w:sectPr from the original document.xml (page geometry +
 *  header/footer references). It's the last sectPr in the file (after every
 *  paragraph + any section-break sectPr), so re-attaching it keeps page setup
 *  and headers/footers — whose parts + rels are carried — wired up. */
function extractBodySectPr(xml: string): string {
  const all = xml.match(
    /<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>|<w:sectPr\b[^>]*\/>/g,
  );
  return all ? all[all.length - 1] : '';
}

// ── Page geometry (w:pgSz / w:pgMar) ────────────────────────────────

/** A4 @96dpi with 1in margins — what layout shows when a doc carries no page
 *  attr, so export must emit the same (Word's own default is Letter). */
const A4_PAGE: PageConfig = {
  width: 794,
  height: 1123,
  margin: { top: 96, right: 96, bottom: 96, left: 96 },
};

const PGSZ_RX = /<w:pgSz\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/w:pgSz>)/;
const PGMAR_RX = /<w:pgMar\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/w:pgMar>)/;

/** Canonical twip dimensions for common paper sizes, keyed by portrait px
 *  size. Emitting the canonical value (not px×15, which lands a few twips off
 *  after import rounding) keeps Word's paper-size dropdown naming the size
 *  ("A4") instead of showing "Custom". */
const PAPER_TWIPS: Record<string, [number, number]> = {
  '794x1123': [11906, 16838], // A4
  '816x1056': [12240, 15840], // Letter
  '816x1344': [12240, 20160], // Legal
  '696x1008': [10440, 15120], // Executive
  '1123x1587': [16838, 23811], // A3
  '559x794': [8391, 11906], // A5
};

/** w:pgSz for the modelled page (px→twips); landscape swaps the emitted
 *  dimensions and rides w:orient, the shape Word itself writes. */
function pgSzXml(page: PageConfig): string {
  const landscape = page.width > page.height;
  const [pw, ph] = landscape
    ? [page.height, page.width]
    : [page.width, page.height];
  const [tw, th] = PAPER_TWIPS[`${pw}x${ph}`] ?? [pxToTwips(pw), pxToTwips(ph)];
  const [w, h] = landscape ? [th, tw] : [tw, th];
  return `<w:pgSz w:w="${w}" w:h="${h}"${landscape ? ' w:orient="landscape"' : ''}/>`;
}

/** w:pgMar for the modelled margins. `keep` preserves the original pgMar's
 *  header/footer/gutter distances (not modelled); Word defaults otherwise. */
function pgMarXml(
  m: PageConfig['margin'],
  keep?: { header?: string; footer?: string; gutter?: string },
): string {
  return (
    `<w:pgMar w:top="${pxToTwips(m.top)}" w:right="${pxToTwips(m.right)}"` +
    ` w:bottom="${pxToTwips(m.bottom)}" w:left="${pxToTwips(m.left)}"` +
    ` w:header="${keep?.header ?? '720'}" w:footer="${keep?.footer ?? '720'}"` +
    ` w:gutter="${keep?.gutter ?? '0'}"/>`
  );
}

/** True when the carried sectPr's geometry equals the modelled one — i.e. the
 *  user never touched page setup. Compared in px through the importer's own
 *  parser so px↔twips rounding can't produce a false "edited". */
function sectPrMatchesPage(sectPr: string, page: PageConfig): boolean {
  const parsed = parsePageGeometry(child(parseXml(sectPr), 'w:sectPr'));
  return (
    parsed.width === page.width &&
    parsed.height === page.height &&
    parsed.margin.top === page.margin.top &&
    parsed.margin.right === page.margin.right &&
    parsed.margin.bottom === page.margin.bottom &&
    parsed.margin.left === page.margin.left
  );
}

/** Replace the carried body sectPr's w:pgSz/w:pgMar with the modelled page
 *  geometry, in place (child order — headerReference, type, pgSz, pgMar,
 *  cols… — is schema-significant). Only called on a real page-setup edit; an
 *  untouched doc keeps its original bytes (px↔twips rounding would otherwise
 *  drift values on every save). */
function splicePageGeometry(sectPr: string, page: PageConfig): string {
  // A childless self-closing sectPr needs a slot to insert into.
  const self = /^<w:sectPr\b([^>]*)\/>\s*$/.exec(sectPr.trim());
  let out = self ? `<w:sectPr${self[1]}></w:sectPr>` : sectPr;
  const oldMar = PGMAR_RX.exec(out)?.[0] ?? '';
  const keepAttr = (name: string) =>
    new RegExp(`\\bw:${name}="([^"]*)"`).exec(oldMar)?.[1];
  const sz = pgSzXml(page);
  const mar = pgMarXml(page.margin, {
    header: keepAttr('header'),
    footer: keepAttr('footer'),
    gutter: keepAttr('gutter'),
  });
  out = PGSZ_RX.test(out)
    ? out.replace(PGSZ_RX, sz)
    : PGMAR_RX.test(out)
      ? out.replace(PGMAR_RX, (m) => sz + m)
      : out.replace('</w:sectPr>', `${sz}</w:sectPr>`);
  out = PGMAR_RX.test(out)
    ? out.replace(PGMAR_RX, mar)
    : out.replace(sz, sz + mar);
  return out;
}

/** Original document rels minus any comment(sExtended) rels (regenerated),
 *  plus the freshly-emitted rels (E4 merge). */
function mergeRels(xml: string | undefined, newRels: string[]): string {
  const base = (
    xml ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PR_NS}"></Relationships>`
  ).replace(
    /<Relationship\b[^>]*Target="comments(?:Extended)?\.xml"[^>]*\/>/g,
    '',
  );
  return base.replace(
    '</Relationships>',
    `${newRels.join('')}</Relationships>`,
  );
}

// ── Numbering export ─────────────────────────────────────────────────
// Editor-authored lists carry string numIds (`bb-bullet`, `bb-ordered-paren`)
// whose definitions live only on the doc node's `numbering` attr — invalid in
// OOXML (w:numId must be an integer) and undefined in Word. At export they are
// remapped to fresh integer ids and their defs regenerated into
// word/numbering.xml (merged into a carried part, or a new part from scratch),
// so the file opens in Word with the same markers bapbong paints.

type NumberingDefEntry = {
  key: string;
  levels: Record<
    number,
    { numFmt: string; lvlText: string; start?: number } | undefined
  >;
};

interface NumberingPlan {
  /** Doc numId → output w:numId (identity for ids the carried part covers). */
  map: Map<string, string>;
  /** Generated `<w:abstractNum>` / `<w:num>` fragments ('' when none). */
  abstractXml: string;
  numXml: string;
}

/** One abstractNum from a doc-attr definition. `w:suff="space"` matches the
 *  marker-space-text layout bapbong paints (Word's default suffix is a tab). */
function abstractNumXml(absId: number, def: NumberingDefEntry): string {
  const lvls = Object.keys(def.levels)
    .map(Number)
    .sort((a, b) => a - b)
    .map((ilvl) => {
      const l = def.levels[ilvl];
      if (!l) return '';
      return (
        `<w:lvl w:ilvl="${ilvl}"><w:start w:val="${l.start ?? 1}"/>` +
        `<w:numFmt w:val="${esc(l.numFmt)}"/><w:suff w:val="space"/>` +
        `<w:lvlText w:val="${esc(l.lvlText)}"/><w:lvlJc w:val="left"/></w:lvl>`
      );
    })
    .join('');
  return `<w:abstractNum w:abstractNumId="${absId}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls}</w:abstractNum>`;
}

/** Decide which numIds the output file must define, and mint their ids. */
function planNumbering(doc: PMNode, carried: string | null): NumberingPlan {
  const used = new Set<string>();
  doc.descendants((n) => {
    const list = n.attrs['list'] as { numId?: string } | null | undefined;
    if (list?.numId) used.add(list.numId);
  });
  const map = new Map<string, string>();
  if (used.size === 0) return { map, abstractXml: '', numXml: '' };

  const defs =
    (doc.attrs['numbering'] as Record<string, NumberingDefEntry> | null) ?? {};
  const inCarried = (id: string) =>
    carried != null && new RegExp(`<w:num w:numId="${id}"[ />]`).test(carried);

  const generate: string[] = [];
  for (const id of used) {
    if (inCarried(id) || !defs[id])
      map.set(id, id); // covered, or no def (degraded passthrough)
    else generate.push(id);
  }
  if (generate.length === 0) return { map, abstractXml: '', numXml: '' };

  // Mint ids above everything the carried part uses (numId and abstractNumId
  // share one counter for simplicity — the namespaces are independent, so
  // this only costs unused integers) and above kept integer ids.
  const taken = new Set<number>([0]);
  if (carried)
    for (const m of carried.matchAll(/w:(?:numId|abstractNumId)="(\d+)"/g))
      taken.add(Number(m[1]));
  for (const id of generate) if (/^\d+$/.test(id)) taken.add(Number(id));
  let next = Math.max(...taken) + 1;

  // Ids sharing an abstract definition (`key`) share one abstractNum, so
  // their counters keep advancing together, mirroring w:abstractNumId.
  const absIdByKey = new Map<string, number>();
  const abstracts: string[] = [];
  const nums: string[] = [];
  for (const id of generate) {
    const def = defs[id];
    const key = def.key || id;
    let absId = absIdByKey.get(key);
    if (absId == null) {
      absId = next++;
      absIdByKey.set(key, absId);
      abstracts.push(abstractNumXml(absId, def));
    }
    const outId = /^\d+$/.test(id) ? id : String(next++);
    map.set(id, outId);
    nums.push(
      `<w:num w:numId="${outId}"><w:abstractNumId w:val="${absId}"/></w:num>`,
    );
  }
  return { map, abstractXml: abstracts.join(''), numXml: nums.join('') };
}

/** The generated fragments merged into a carried numbering.xml (schema order:
 *  every abstractNum precedes the first w:num), or a fresh part. */
function numberingPartXml(plan: NumberingPlan, carried: string | null): string {
  if (carried && carried.includes('</w:numbering>')) {
    let out = carried;
    const firstNum = out.search(/<w:num[ >]/);
    if (firstNum >= 0)
      out = out.slice(0, firstNum) + plan.abstractXml + out.slice(firstNum);
    else
      out = out.replace('</w:numbering>', `${plan.abstractXml}</w:numbering>`);
    return out.replace('</w:numbering>', `${plan.numXml}</w:numbering>`);
  }
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:numbering xmlns:w="${W_NS}">${plan.abstractXml}${plan.numXml}</w:numbering>`
  );
}

const NUMBERING_OVERRIDE =
  '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>';

/**
 * Serialise a bapbong document back to `.docx` bytes.
 *
 * With `opts.carry` (the source package from `importDocx().raw`) the original
 * parts bapbong doesn't model yet — styles, numbering, headers/footers,
 * footnotes, settings, theme, media — are preserved; only document.xml and the
 * comment parts are regenerated. Without it, a minimal package is built from
 * scratch (E1–E3 content only).
 */
export async function exportDocx(
  doc: PMNode,
  opts?: { carry?: JSZip },
): Promise<Uint8Array> {
  // XML-audit session for the export side: unhandled model node/mark types
  // accumulate and log once at the end (no-op unless the flag is on).
  audit.beginExport(opts?.carry ? 'carry' : 'from-scratch');
  const comments = (doc.attrs['comments'] as CommentNode[] | null) ?? [];
  // Precompute the last inline-leaf index each comment id covers, in document
  // order, so inlineContent can close the range at the right run.
  const knownComments = new Set(comments.map((c) => c.id));
  const lastRun = new Map<number, number>();
  let idx = 0;
  doc.descendants((n) => {
    if (!isInlineLeaf(n)) return;
    for (const id of commentIdsOf(n))
      if (knownComments.has(id)) lastRun.set(id, idx);
    idx++;
  });

  // Numbering must be planned before the body serialises (numPr remapping).
  const carriedNumbering =
    (await opts?.carry?.file('word/numbering.xml')?.async('string')) ?? null;
  const numbering = planNumbering(doc, carriedNumbering);
  const carriedStylesXml =
    (await opts?.carry?.file('word/styles.xml')?.async('string')) ?? null;

  const ctx: ExportCtx = {
    rels: [],
    paragraphStyles: await carriedParagraphStyles(opts?.carry),
    media: [],
    exts: new Set(),
    nextId: 100,
    numIdMap: numbering.map,
    knownComments,
    lastRun,
    openComments: new Set(),
    runIdx: 0,
    parts: partSink(opts?.carry ? Object.keys(opts.carry.files) : []),
    reuse: opts?.carry ? await planPartReuse(doc, opts.carry) : null,
    coloursText: carriedStylesXml
      ? coloursTextIn(
          carriedStylesXml,
          await opts?.carry?.file('word/theme/theme1.xml')?.async('string'),
          await opts?.carry?.file('word/settings.xml')?.async('string'),
        )
      : null,
    autoColor: false,
  };
  const origDocXml = opts?.carry
    ? await opts.carry.file('word/document.xml')?.async('string')
    : undefined;
  const origSectPrs =
    origDocXml?.match(
      /<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>|<w:sectPr\b[^>]*\/>/g,
    ) ?? [];
  // Chrome overrides (the page-number toggle, an agent's header edit)
  // become real header/footer parts; their sectPr references are patched in
  // below. Their names and rel ids must be ones the carried package does not
  // use yet: a file bapbong saved before already has headerB1.xml under
  // rIdChromeB1, and minting those again points two references at one part.
  const carriedRels = opts?.carry
    ? await opts.carry.file('word/_rels/document.xml.rels')?.async('string')
    : undefined;
  const chromePlan = planChromeOverrides(doc, origSectPrs, ctx, {
    files: new Set(opts?.carry ? Object.keys(opts.carry.files) : []),
    relIds: new Set(
      [...(carriedRels ?? '').matchAll(/\bId="([^"]+)"/g)].map((m) => m[1]),
    ),
  });
  const boundaries = sectionBoundaries(doc, origSectPrs, chromePlan?.refPatch);
  const bodyBlocks: PMNode[] = [];
  doc.forEach((b) => bodyBlocks.push(b));
  planTocFields(bodyBlocks);
  // Footnotes written in bapbong get their w:ids before the body is written
  // (their references need them); the bodies are written further down.
  const newNotes = await planNewFootnotes(doc, ctx, opts?.carry);
  const sdt = sdtPlan(bodyBlocks);
  let body = '';
  perf.span('export.body', () =>
    doc.forEach((block, _offset, i) => {
      const s = sdt.get(i);
      body +=
        (s?.open ?? '') +
        blockXml(block, ctx, boundaries.get(i)) +
        (s?.close ? '</w:sdtContent></w:sdt>' : '');
    }),
  );

  const hasComments = comments.length > 0;
  if (hasComments) {
    ctx.rels.push(
      `<Relationship Id="rIdComments" Type="${R_NS}/comments" Target="comments.xml"/>`,
    );
    ctx.rels.push(
      `<Relationship Id="rIdCommentsExt" Type="${R_NS}/commentsExtended" Target="commentsExtended.xml"/>`,
    );
  }

  // Regenerated numbering: merged into the carried part, or a brand-new part
  // (which then needs its relationship + content-type override).
  const numberingPart = numbering.numXml
    ? numberingPartXml(numbering, carriedNumbering)
    : null;
  const newNumberingPart = numberingPart != null && carriedNumbering == null;
  if (newNumberingPart)
    ctx.rels.push(
      `<Relationship Id="rIdNumbering" Type="${R_NS}/numbering" Target="numbering.xml"/>`,
    );

  const zip = new JSZip();
  const chromeCt = [
    ...(chromePlan?.parts ?? []).map((p) => p.ctOverride),
    ...ctx.parts.overrides,
  ];
  const styleIds = usedStyleIds(doc);
  let sectPr = ''; // re-attached from the original (carry) for page setup + headers
  if (opts?.carry) {
    // E4: start from the original package so unmodelled parts survive.
    const carry = opts.carry;
    for (const [path, f] of Object.entries(carry.files)) {
      if (!f.dir) zip.file(path, await readEntry(f, 'uint8array'));
    }
    const ct = await carry.file('[Content_Types].xml')?.async('string');
    zip.file(
      '[Content_Types].xml',
      ct
        ? mergeContentTypes(
            ct,
            ctx.exts,
            hasComments,
            newNumberingPart,
            chromeCt,
          )
        : contentTypes(ctx.exts, hasComments, numberingPart != null, chromeCt),
    );
    // Styles referenced by pStyle but never defined by the source (headings /
    // Title / Subtitle authored in bapbong) get their defs appended.
    if (carriedStylesXml)
      zip.file('word/styles.xml', mergeStyles(carriedStylesXml, styleIds));
    const rels = await carry
      .file('word/_rels/document.xml.rels')
      ?.async('string');
    zip.file('word/_rels/document.xml.rels', mergeRels(rels, ctx.rels));
    if (origDocXml) sectPr = extractBodySectPr(origDocXml);
  } else {
    ctx.rels.push(
      `<Relationship Id="rIdStyles" Type="${R_NS}/styles" Target="styles.xml"/>`,
    );
    zip.file(
      'word/styles.xml',
      stylesXml(
        styleIds,
        doc.attrs['paragraphDefaults'] as { spacing?: ExportSpacing } | null,
      ),
    );
    zip.file(
      '[Content_Types].xml',
      contentTypes(ctx.exts, hasComments, numberingPart != null, chromeCt),
    );
    zip.file('_rels/.rels', ROOT_RELS);
    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PR_NS}">${ctx.rels.join('')}</Relationships>`,
    );
  }

  if (numberingPart) zip.file('word/numbering.xml', numberingPart);
  for (const part of chromePlan?.parts ?? []) {
    zip.file(part.path, part.xml);
    if (part.relsPath && part.relsXml) zip.file(part.relsPath, part.relsXml);
  }
  for (const f of ctx.parts.files)
    zip.file(f.path, f.data, f.base64 ? { base64: true } : undefined);

  // Page setup: the modelled geometry (doc.attrs.page) wins over the carried
  // sectPr — but only a real edit rewrites it (byte fidelity otherwise). No
  // sectPr at all (fresh doc, or a carry without one) → emit the modelled
  // geometry outright; omitting it would hand Word ITS default (Letter), not
  // the A4 bapbong displayed.
  const pageAttr = doc.attrs['page'] as PageConfig | null;
  if (sectPr && pageAttr && !sectPrMatchesPage(sectPr, pageAttr)) {
    sectPr = splicePageGeometry(sectPr, pageAttr);
  } else if (!sectPr) {
    const p = pageAttr ?? A4_PAGE;
    sectPr = `<w:sectPr>${pgSzXml(p)}${pgMarXml(p.margin)}</w:sectPr>`;
  }

  // The LAST section's chrome refs live on the body sectPr.
  const lastSection =
    ((doc.attrs['sections'] as SectionConfig[] | null)?.length ?? 1) - 1;
  const lastPatch = chromePlan?.refPatch.get(lastSection);
  if (lastPatch?.length) sectPr = applyChromeRefs(sectPr, lastPatch);

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}" xmlns:wps="${WPS_NS}" xmlns:m="${M_NS}">` +
    `<w:body>${body}${sectPr}</w:body></w:document>`;
  zip.file('word/document.xml', documentXml);
  if (hasComments) {
    zip.file('word/comments.xml', commentsXml(comments));
    zip.file('word/commentsExtended.xml', commentsExtendedXml(comments));
  }
  if (newNotes) {
    const notes = newNotes.notes.map((n) => footnoteXml(n, doc, ctx)).join('');
    zip.file(
      'word/footnotes.xml',
      newNotes.carriedXml
        ? newNotes.carriedXml.replace(
            '</w:footnotes>',
            `${notes}</w:footnotes>`,
          )
        : freshFootnotesXml(notes),
    );
    if (!newNotes.carriedXml) {
      const ct = await zip.file('[Content_Types].xml')?.async('string');
      if (ct && !ct.includes('PartName="/word/footnotes.xml"'))
        zip.file(
          '[Content_Types].xml',
          ct.replace('</Types>', `${FOOTNOTES_CT}</Types>`),
        );
    }
  }
  perf.span('export.media', () => {
    for (const { path, base64 } of ctx.media)
      zip.file(path, base64, { base64: true });
  });
  perf.bump('export.mediaCount', ctx.media.length);
  audit.endExport(); // body/parts serialized above; zip generation writes bytes
  // DEFLATE: JSZip's default is STORE, which wrote every part uncompressed —
  // a 98 KB Word file came back from a save at 760 KB. Word itself deflates
  // every part; level 6 is zlib's default speed/size balance. Entries carried
  // from the source package are recompressed the same way.
  return perf.spanAsync('export.generate', () =>
    zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    }),
  );
}

// ── Section chrome overrides (the page-number toggle) ───────────────

const HEADER_CT =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
const FOOTER_CT =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';

/** One header/footer part generated from `doc.attrs.sectionChromeOverrides`. */
interface ChromePart {
  path: string;
  xml: string;
  /** The part's own rels (hyperlinks/images inside the story), or null. */
  relsPath: string | null;
  relsXml: string | null;
  ctOverride: string;
}

interface ChromePlan {
  parts: ChromePart[];
  /** Section index → explicit references to install on its sectPr. */
  refPatch: Map<
    number,
    { story: 'header' | 'footer'; variant: string; rId: string }[]
  >;
}

const CHROME_REF_RX = /<w:(?:header|footer)Reference\b[^>]*\/>/g;

/** "story:variant" → rId for every reference a sectPr declares. */
function refsOf(sectPr: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const m of sectPr.match(CHROME_REF_RX) ?? []) {
    const story = /<w:(header|footer)Reference/.exec(m)?.[1];
    const variant = /w:type="([^"]*)"/.exec(m)?.[1] ?? 'default';
    const rId = /r:id="([^"]*)"/.exec(m)?.[1];
    if (story && rId) out.set(`${story}:${variant}`, rId);
  }
  return out;
}

/**
 * Plan the parts + reference rewiring for the model's chrome overrides. Each
 * overridden story becomes a REAL header/footer part (what Word itself writes
 * when a section unlinks from the previous one); the owning section's sectPr
 * gets an explicit reference to it. A following section that INHERITED the
 * overridden story is pinned to the original part — the override must change
 * exactly one section.
 */
function planChromeOverrides(
  doc: PMNode,
  origSectPrs: string[],
  ctx: ExportCtx,
  /** Part paths and document rel ids the carried package already uses. */
  taken: { files: Set<string>; relIds: Set<string> } = {
    files: new Set(),
    relIds: new Set(),
  },
): ChromePlan | null {
  const overrides = doc.attrs[
    'sectionChromeOverrides'
  ] as SectionChromeOverrides | null;
  if (!overrides || Object.keys(overrides).length === 0) return null;
  const nSections =
    (doc.attrs['sections'] as SectionConfig[] | null)?.length ?? 1;
  const aligned = origSectPrs.length === nSections;
  // Effective ORIGINAL refs per section, Link-to-Previous resolved.
  const effective: Map<string, string>[] = [];
  for (let i = 0; i < nSections; i++) {
    const prev = effective[i - 1] ?? new Map<string, string>();
    const own = aligned ? refsOf(origSectPrs[i]) : new Map<string, string>();
    effective.push(new Map([...prev, ...own]));
  }
  const plan: ChromePlan = { parts: [], refPatch: new Map() };
  const push = (
    si: number,
    e: { story: 'header' | 'footer'; variant: string; rId: string },
  ): void => {
    const list = plan.refPatch.get(si) ?? [];
    list.push(e);
    plan.refPatch.set(si, list);
  };
  let seq = 1;
  const entries = Object.entries(overrides).sort(
    ([a], [b]) => Number(a) - Number(b),
  );
  for (const [key, o] of entries) {
    const si = Number(key);
    if (!Number.isInteger(si) || si < 0 || si >= nSections) continue;
    for (const [storyKey, tag, relType, ct] of [
      ['headers', 'w:hdr', 'header', HEADER_CT],
      ['footers', 'w:ftr', 'footer', FOOTER_CT],
    ] as const) {
      const stories = o[storyKey] ?? {};
      for (const [variant, json] of Object.entries(stories)) {
        const part = chromeStoryPart(json, tag, doc, ctx);
        if (!part) continue;
        while (
          taken.files.has(`word/${relType}B${seq}.xml`) ||
          taken.relIds.has(`rIdChromeB${seq}`)
        )
          seq++;
        const name = `${relType}B${seq}.xml`;
        const rId = `rIdChromeB${seq}`;
        seq++;
        plan.parts.push({
          path: `word/${name}`,
          xml: part.xml,
          relsPath: part.rels ? `word/_rels/${name}.rels` : null,
          relsXml: part.rels,
          ctOverride: `<Override PartName="/word/${name}" ContentType="${ct}"/>`,
        });
        ctx.rels.push(
          `<Relationship Id="${rId}" Type="${R_NS}/${relType}" Target="${name}"/>`,
        );
        push(si, { story: relType, variant, rId });
        // Pin the FOLLOWING section to its original story when it inherited
        // this one (its sectPr has no own reference): the part it pointed at
        // implicitly just changed underneath it.
        const next = si + 1;
        if (
          aligned &&
          next < nSections &&
          !refsOf(origSectPrs[next]).has(`${relType}:${variant}`)
        ) {
          const orig = effective[si].get(`${relType}:${variant}`);
          if (orig) push(next, { story: relType, variant, rId: orig });
        }
      }
    }
  }
  return plan.parts.length > 0 ? plan : null;
}

/** Serialize one story doc (override JSON) into a header/footer part. */
function chromeStoryPart(
  json: unknown,
  tag: 'w:hdr' | 'w:ftr',
  doc: PMNode,
  ctx: ExportCtx,
): { xml: string; rels: string | null } | null {
  let node: PMNode;
  try {
    node = doc.type.schema.nodeFromJSON(json);
  } catch {
    return null; // malformed attr data must not take the export down
  }
  // Fresh comment state (chrome stories carry none) but SHARED media/ids —
  // image targets are "media/…", relative to word/ for headers too.
  const storyCtx: ExportCtx = {
    rels: [],
    paragraphStyles: ctx.paragraphStyles,
    media: ctx.media,
    exts: ctx.exts,
    nextId: ctx.nextId,
    numIdMap: ctx.numIdMap,
    knownComments: new Set(),
    lastRun: new Map(),
    openComments: new Set(),
    runIdx: 0,
    parts: ctx.parts,
    reuse: null,
    coloursText: ctx.coloursText,
    autoColor: false,
  };
  const storyBlocks: PMNode[] = [];
  node.forEach((b) => storyBlocks.push(b));
  const sdt = sdtPlan(storyBlocks);
  let body = '';
  node.forEach((b, _o, i) => {
    const s = sdt.get(i);
    body +=
      (s?.open ?? '') +
      blockXml(b, storyCtx) +
      (s?.close ? '</w:sdtContent></w:sdt>' : '');
  });
  ctx.nextId = storyCtx.nextId;
  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<${tag} xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}" xmlns:wps="${WPS_NS}" xmlns:m="${M_NS}">${body}</${tag}>`;
  const rels =
    storyCtx.rels.length > 0
      ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PR_NS}">${storyCtx.rels.join('')}</Relationships>`
      : null;
  return { xml, rels };
}

/** Install explicit header/footer references on a sectPr, replacing any
 *  existing reference of the same story+variant (an absent w:type counts as
 *  "default"). References sit first inside sectPr — schema order. */
function applyChromeRefs(
  sectPr: string,
  patch: { story: 'header' | 'footer'; variant: string; rId: string }[],
): string {
  const self = /^<w:sectPr\b([^>]*)\/>\s*$/.exec(sectPr.trim());
  let out = self ? `<w:sectPr${self[1]}></w:sectPr>` : sectPr;
  for (const p of patch) {
    const rx =
      p.variant === 'default'
        ? new RegExp(
            `<w:${p.story}Reference\\b(?![^>]*w:type="(?:first|even)")[^>]*/>`,
            'g',
          )
        : new RegExp(
            `<w:${p.story}Reference\\b(?=[^>]*w:type="${p.variant}")[^>]*/>`,
            'g',
          );
    out = out.replace(rx, '');
  }
  const refs = patch
    .map(
      (p) => `<w:${p.story}Reference w:type="${p.variant}" r:id="${p.rId}"/>`,
    )
    .join('');
  return out.replace(/<w:sectPr\b[^>]*>/, (m) => m + refs);
}
