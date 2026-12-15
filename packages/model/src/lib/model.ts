import { Schema } from 'prosemirror-model';
import {
  astToLinear,
  hexColor,
  isEqRow,
  isSafeHref,
} from '@shadow-garden/bapbong-contracts';
import { pastedCarry, safeCarry } from './carry.js';
import {
  MAX_COLSPAN,
  MAX_ROWSPAN,
  pastedColor,
  pastedHeight,
  pastedLook,
  pastedMarkFont,
  pastedNumber,
  pastedNumbers,
  pastedSide,
  pastedSides,
  pastedSpan,
  pastedWidths,
} from './pasted.js';

/** Structural view of a DOM element — this package has no DOM lib, so parseDOM
 *  getAttrs callbacks narrow structurally (same idiom as the footnote mark). */
interface DomEl {
  getAttribute(name: string): string | null;
}

/** Complex attrs ride the DOM as data-* JSON so an internal copy/paste
 *  (ProseMirror's clipboard is a toDOM → parseDOM round-trip) keeps them.
 *  External HTML usually lacks the attribute → schema default — but a page may
 *  set it to anything, so every value goes through the reader for its shape
 *  (pasted.ts, carry.ts). */
function dataJson(el: unknown, name: string): unknown {
  const raw = (el as DomEl).getAttribute(name);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch {
    return null;
  }
}

const BOX = ['top', 'bottom', 'left', 'right'];

/** getAttrs for pasted <p>/<h1>–<h6>: heading level from the tag, alignment
 *  from inline style. Everything else keeps its schema default. */
function pastedParagraphAttrs(el: unknown, heading: number | null) {
  const style = (el as DomEl).getAttribute('style') ?? '';
  const m = /(?:^|;)\s*text-align\s*:\s*(center|right|justify)/i.exec(style);
  return {
    heading,
    align: m ? m[1].toLowerCase() : null,
    borders: pastedSides(dataJson(el, 'data-borders'), BOX),
    markFont: pastedMarkFont(dataJson(el, 'data-mark-font')),
    carry: pastedCarry(dataJson(el, 'data-carry'), ['pPr', 'markRPr'], true),
  };
}

const LTRB = ['l', 't', 'r', 'b'];

/** Pasted <img>: only embedded bitmaps survive. Remote URLs are rejected —
 *  the canvas painter can't reliably fetch them (CORS) and DOCX export embeds
 *  media bytes; the paste layer converts blobs to data URLs before insert. */
function pastedImageAttrs(el: unknown) {
  const e = el as DomEl;
  const src = e.getAttribute('src') ?? '';
  if (!/^data:image\//i.test(src)) return false as const;
  const dim = (v: string | null) => {
    const n = parseFloat(v ?? '');
    return Number.isFinite(n) && n > 0 ? Math.round(n) : null;
  };
  return {
    src,
    alt: e.getAttribute('alt') ?? '',
    title: e.getAttribute('title'),
    width: dim(e.getAttribute('width')),
    height: dim(e.getAttribute('height')),
    crop: pastedNumbers(dataJson(el, 'data-crop'), LTRB, true),
    outline: pastedSide(dataJson(el, 'data-outline')) ?? null,
    effectExtent: pastedNumbers(dataJson(el, 'data-effect-extent'), LTRB, true),
  };
}

/** Pasted <a href>: allow web/mail/anchor protocols only (blocks javascript:
 *  and friends). A rejected rule drops the mark but keeps the text. */
function pastedLinkAttrs(el: unknown) {
  const e = el as DomEl;
  const href = (e.getAttribute('href') ?? '').trim();
  return /^(https?:|mailto:|#)/i.test(href)
    ? { href, targetFrame: e.getAttribute('data-target-frame') }
    : (false as const);
}

/** An attribute that says one of `values`, or null. */
const oneOf = (v: string | null, values: readonly string[]): string | null =>
  v !== null && values.includes(v) ? v : null;

/** getAttrs for <td>/<th>: spans from standard attributes, the rich cell
 *  attrs from their data-* JSON carriers, the fill from inline style. */
function pastedCellAttrs(el: unknown) {
  const e = el as DomEl;
  const style = e.getAttribute('style') ?? '';
  const bg = /(?:^|;)\s*background-color\s*:\s*([^;]+)/i.exec(style);
  return {
    colspan: pastedSpan(e.getAttribute('colspan'), MAX_COLSPAN),
    rowspan: pastedSpan(e.getAttribute('rowspan'), MAX_ROWSPAN),
    colwidth: pastedWidths(dataJson(el, 'data-colwidth')),
    background: bg
      ? pastedColor(bg[1])
      : e.getAttribute('data-background') === 'none'
        ? false
        : null,
    vAlign:
      e.getAttribute('data-valign') === 'none'
        ? false
        : oneOf(e.getAttribute('data-valign'), ['center', 'bottom']),
    borders: pastedSides(dataJson(el, 'data-borders'), BOX),
    diagonals: pastedSides(dataJson(el, 'data-diagonals'), ['tl2br', 'br2tl']),
    padding: pastedNumbers(dataJson(el, 'data-padding'), BOX),
    carry: pastedCarry(dataJson(el, 'data-carry'), ['tcPr']),
  };
}

/**
 * bapbong's ProseMirror document schema.
 *
 * Deliberately minimal for M1 (DOCX import vertical slice): block paragraphs
 * of inline text with the four common character toggles. Lists, tables,
 * headings, images, etc. are added in later milestones — when they land they
 * extend THIS schema so the importer, layout engine, and (canvas) painter all
 * agree on one document model.
 */
export const schema = new Schema({
  nodes: {
    doc: {
      content: 'block+',
      attrs: {
        // NumberingDefs (numbering.ts) — list markers are recomputed from
        // these at layout time, so edits renumber live. Importer-set.
        numbering: { default: null },
        // SectionConfig[] (contracts) — per-section column flow, delimited by
        // w:sectPr breaks. null/absent → one implicit single-column section.
        sections: { default: null },
        // PageConfig (contracts) — page size + margins in CSS px, from the
        // body w:sectPr. Edited via setDocAttribute (page-setup commands) so
        // orientation/paper-size changes undo cleanly. null → A4 default.
        page: { default: null },
        // DocCompat (contracts) — the Word compatibility profile settings.xml
        // declares (compatibilityMode + the compat flags), resolved to the
        // answers layout rules ask. Importer-set on every story doc; null
        // (an editor-authored doc) reads as current Word.
        compat: { default: null },
        // FontSubstitutes (contracts) — word/fontTable.xml's altName/family
        // per font name: what the layout draws a MISSING font in. Runs keep
        // their own family, so export writes the names unchanged.
        // Importer-set on every story doc; null → no substitution.
        fontSubstitutes: { default: null },
        // CommentNode[] (contracts) — comment threads keyed to `comment` marks.
        // Edited via setDocAttribute so add/reply/resolve/delete undo cleanly.
        comments: { default: null },
        // TableStyleSheet (contracts) — every table style the document's
        // tables name, fully resolved (basedOn rolled up, theme colours hex).
        // LIVE data, not a bake: tables carry styleId/look attrs and the
        // layout applies the sheet per cell, so flipping a tblLook gate or
        // switching styles is one small attr transaction. Importer-set;
        // extended when the editor applies a style the sheet lacks.
        tableStyles: { default: null },
        // { spacing?: ParagraphSpacing } | null — the document's default
        // paragraph properties (w:docDefaults/w:pPrDefault), the FLOOR of
        // every paragraph's cascade. Live data like the sheet: a paragraph's
        // `spacing` attr carries only what sits ABOVE the table-style slot
        // (its style, numbering, direct formatting), and the layout stacks
        // floor → table-style cell layer → attr. Importer-set; null for an
        // editor-authored doc (whose paragraphs then carry everything).
        paragraphDefaults: { default: null },
        // Per-section header/footer story OVERRIDES, keyed by section index →
        // story ('headers'|'footers') → variant ('default'|'first'|'even') →
        // the full story doc as JSON. The first chrome EDIT the model supports
        // (the section marker's page-number toggle): an override replaces the
        // section's inherited story (Word's "unlink from previous"), rides the
        // doc so it undoes cleanly, and exports as a real header/footer part.
        sectionChromeOverrides: { default: null },
        // Footnote BODIES written in bapbong, keyed by their reference's
        // `num` (the footnote mark) → the story doc as JSON. An imported
        // footnote's body lives beside the doc (DocxImport.footnotes); a new
        // one has nowhere else to live, so it rides the doc and undoes with
        // it. The exporter writes these into word/footnotes.xml.
        footnoteBodies: { default: null },
      },
    },

    paragraph: {
      group: 'block',
      content: 'inline*',
      // `list` is null for normal paragraphs, or ListInfo for list items.
      // DOCX stores lists flat (each w:p carries w:numPr), so we keep them
      // flat and let the marker be computed by the numbering counter.
      //
      // `align` mirrors w:jc ('left'|'center'|'right'|'justify'), null = default.
      // `indent` mirrors w:ind, all measured in CSS px (Indent | null):
      //   { left, right, firstLine, hanging }. firstLine and hanging are
      //   mutually exclusive in OOXML; hanging wins if both appear.
      attrs: {
        list: { default: null },
        align: { default: null },
        indent: { default: null },
        // Heading level 1–6 (maps to a Word "Heading N" style on export, and to
        // an <h1>–<h6> in toDOM so the a11y mirror is semantic), or null for a
        // body paragraph.
        heading: { default: null },
        // Named Word paragraph style with no outline level: 'Title' |
        // 'Subtitle', or null. Mutually exclusive with `heading` — the
        // setParagraphStyle command is the only writer and keeps the
        // invariant (styleId set ⇒ heading null).
        styleId: { default: null },
        // w:tabs — [{ pos, val: 'left'|'right'|'center'|'decimal', leader? }]
        // in px from the paragraph's content left edge, or null. Importer-set.
        tabs: { default: null },
        // w:spacing — { before?, after?, line?, lineRule?, beforeAuto?,
        // afterAuto? }, or null. The two *Auto flags record that Word computes
        // the gap itself; before/after hold what it works out to here.
        // Carries the cascade ABOVE the table-style slot only (paragraph
        // style, numbering, direct): the document defaults live in
        // doc.attrs.paragraphDefaults and a table style's pPr in the sheet,
        // and the layout stacks floor → cell layer → this attr.
        spacing: { default: null },
        // w:bookmarkStart names anchored in this paragraph (["_Toc89595219"]),
        // or null. Link hrefs of the form "#name" resolve against these —
        // paragraph-level is the right altitude: Word's TOC bookmarks wrap a
        // heading's text, and jumping to the heading is what a reader wants.
        bookmarks: { default: null },
        // The generated field this paragraph belongs to ({ kind: 'toc',
        // instr } for a TOC entry), or null for ordinary content. Word paints
        // such content with field shading and regenerates it on update.
        field: { default: null },
        // w:pageBreakBefore — start this paragraph on a new page.
        pageBreakBefore: { default: false },
        // w:contextualSpacing — "ignore spacing above and below when using
        // identical styles". Present ⇒ the flag is on; the two booleans say
        // which side actually borders a paragraph of the SAME style, which is
        // resolved at import (only there is both sides of a boundary visible).
        contextualSpacing: { default: null },
        // w:keepNext — stay on the same page as the next block's first line.
        keepNext: { default: false },
        // w:keepLines — never split this paragraph across pages.
        keepLines: { default: false },
        // w:widowControl — Word's default is ON; false only when the document
        // explicitly disables widow/orphan control for this paragraph.
        widowControl: { default: true },
        // w:pBdr — { top?, bottom?, left?, right? } of BorderSide, or null.
        // Importer-set; painted as a box around the paragraph's lines.
        borders: { default: null },
        // w:shd at the paragraph layer, resolved to a fill "#RRGGBB" (or
        // null). Painted behind the paragraph's lines, in the same box the
        // borders use.
        shading: { default: null },
        // The paragraph MARK's own font ({ family?, sizePt?, bold?, italic?,
        // color? } or null) — w:pPr/w:rPr resolved through the same cascade a
        // run gets. The mark is a glyph on the paragraph's LAST line (the only
        // glyph when the paragraph is empty), so it takes part in that line's
        // height; and a list label is drawn in it (the level's own w:rPr on
        // top) — Word formats the number like the ¶. Importer-set on every paragraph; the font commands edit it
        // when the selection takes the mark in (Word: a ¶ inside the
        // selection is re-sized with the text); the exporter writes it back
        // into w:pPr/w:rPr ahead of `carry.markRPr` (the rest of that rPr).
        markFont: { default: null },
        // Carry-through fidelity (docx round-trip): OOXML paragraph
        // properties the model does NOT represent, preserved verbatim so a
        // customer's save never drops them. { pPr?: string, markRPr?: string }
        // — raw XML fragments (pPr extras / the paragraph-mark w:rPr), or
        // null. Importer-set; the exporter splices them back into w:pPr.
        carry: { default: null },
      },
      // HTML paste path: recover heading level from h1–h6 and alignment from
      // inline style. Other attrs (list/indent/tabs/spacing) stay importer-only
      // — pasted HTML rarely carries them faithfully.
      parseDOM: [
        { tag: 'p', getAttrs: (el) => pastedParagraphAttrs(el, null) },
        ...[1, 2, 3, 4, 5, 6].map((level) => ({
          tag: `h${level}`,
          getAttrs: (el: unknown) => pastedParagraphAttrs(el, level),
        })),
      ],
      toDOM(node) {
        const attrs = node.attrs as ParagraphAttrs;
        const style = paragraphStyle(attrs);
        const tag = attrs.heading ? `h${attrs.heading}` : 'p';
        const dom: Record<string, string> = style ? { style } : {};
        if (attrs.styleId) dom['data-style'] = attrs.styleId;
        if (node.attrs['borders'])
          dom['data-borders'] = JSON.stringify(node.attrs['borders']);
        if (node.attrs['shading'])
          dom['data-shading'] = String(node.attrs['shading']);
        // Round-trip fidelity survives in-app copy/paste (PM's clipboard is
        // DOM-serialized); external HTML paste simply has no such attribute.
        if (node.attrs['markFont'])
          dom['data-mark-font'] = JSON.stringify(node.attrs['markFont']);
        if (node.attrs['carry'])
          dom['data-carry'] = JSON.stringify(node.attrs['carry']);
        return [tag, dom, 0];
      },
    },

    text: { group: 'inline' },

    // A soft line break inside a paragraph (w:br) — forces a new line without
    // ending the paragraph. Occupies one PM position, like an image atom.
    hard_break: {
      inline: true,
      group: 'inline',
      selectable: false,
      parseDOM: [{ tag: 'br' }],
      toDOM: () => ['br'],
    },

    // A column break (w:br w:type="column"). Inline, not a paragraph flag:
    // ST_BrType `column` restarts "the next character in the document … in a
    // new text column", so it cuts WHERE IT SITS. A factsheet in the corpus
    // proves the difference — its break has a floating table anchored in the
    // run BEFORE it, which belongs to the column being left behind.
    column_break: {
      inline: true,
      group: 'inline',
      selectable: false,
      parseDOM: [{ tag: 'br.column-break' }],
      toDOM: () => ['br', { class: 'column-break' }],
    },

    // An equation with 2D structure — the AST (EqNode[], contracts) rides
    // `ast`. An inline ATOM: the layout engine typesets it into a vector box
    // sized by `sizePt`; editing goes through the equation plugin's slot
    // editor, never the hidden text editor. toDOM carries the linear
    // spelling as text, so the a11y mirror and copy read the math.
    equation: {
      inline: true,
      group: 'inline',
      atom: true,
      attrs: { ast: {}, sizePt: { default: 12 } },
      parseDOM: [
        {
          tag: 'span[data-eq]',
          getAttrs: (el) => {
            const ast = dataJson(el, 'data-eq');
            if (!isEqRow(ast)) return false;
            const size = Number((el as DomEl).getAttribute('data-eq-size'));
            return {
              ast,
              sizePt: Number.isFinite(size) && size > 0 ? size : 12,
            };
          },
        },
      ],
      toDOM(node) {
        const ast = node.attrs['ast'];
        return [
          'span',
          {
            'data-eq': JSON.stringify(ast),
            'data-eq-size': String(node.attrs['sizePt']),
          },
          astToLinear(isEqRow(ast) ? ast : []),
        ];
      },
    },

    // Inline image. `src` is typically a data URL (the importer inlines the
    // embedded media); width/height are CSS pixels, null if unspecified.
    image: {
      inline: true,
      group: 'inline',
      draggable: true,
      attrs: {
        src: {},
        alt: { default: '' },
        // wp:docPr @title — the "Title" field of Word's alt-text pane, kept
        // separate from `alt` (@descr) so both round-trip verbatim.
        title: { default: null },
        width: { default: null },
        height: { default: null },
        // wp:anchor (floating image): { wrap: 'square'|'topAndBottom'|'none',
        // hAlign?, hOffset?, hRel?, vOffset?, vRel?, distL?, distR?, distT?,
        // distB?, behind? } in px (behind = behindDoc: paint under the text),
        // or null for inline images. Importer-set.
        float: { default: null },
        // Drawn vector shape (wps rect / straight connector) riding this box:
        // { kind: 'rect'|'line', stroke?, strokeWidth?, fill?, flipV? } — src
        // is then '' and the box paints as vector. Null for real bitmaps.
        shape: { default: null },
        // Replayed metafile (VectorImageSpec) — how MathType/OLE equation
        // previews (vector WMF) paint. `src` keeps the original metafile
        // data URL for export; the painter draws the ops instead. Null for
        // bitmaps and preset shapes.
        vector: { default: null },
        // A drawing we paint but do not model (a wpg group of freeform
        // shapes): { xml, float } — the run's original mc:AlternateContent /
        // w:drawing with its own namespace declarations, and the float it
        // was imported at. The exporter writes the XML back as it came
        // (moving the anchor if the float moved), so a save never loses it.
        rawDrawing: { default: null },
        // A chart's data and resolved look (ChartSpec — contracts) when the
        // drawing is a DrawingML chart: the layout engine draws it in place
        // of `vector` (which stays the placeholder for a chart it cannot
        // draw). Read-only: the save writes `rawDrawing`, not this.
        chart: { default: null },
        // The equation's LINEAR text recovered from the metafile's embedded
        // MTEF (MathType semantics) — what "Convert to editable equation"
        // replaces the picture with. Null when the picture carries none.
        equation: { default: null },
        // The same equation as an AST (EqNode[]) — what conversion turns
        // into a real 2D equation node. Null when undecodable.
        equationAst: { default: null },
        // `o:OLEObject/@ProgID` when this box is an EMBEDDED OBJECT rather
        // than a picture ("Equation.DSMT4" for MathType). The bitmap is only
        // the object's preview, so the editor offers object tools, not the
        // picture toolkit. Null for real pictures.
        oleProgId: { default: null },
        // w:position on the run holding a legacy object — baseline shift in
        // px, positive UP (same convention as InlineRun.raise). MathType
        // lowers every equation so its baseline meets the text line's.
        raise: { default: 0 },
        // Textbox (wps:txbx) content riding a shape: { paragraphs: <paragraph
        // node JSON>[], inset?: {l,t,r,b} px }. The layout engine flows the
        // paragraphs inside the shape's box (paint-only, not editable v1).
        textbox: { default: null },
        // Further text boxes placed inside the box — a VML group's frames:
        // { x, y, width, height (box-local px), blocks, inset? }[]. Laid out
        // and painted like `textbox`; read-only (the save writes the group's
        // carried XML).
        frames: { default: null },
        // Clockwise rotation in degrees around the box center (a:xfrm@rot).
        // Paint-only: the layout box stays axis-aligned.
        rotation: { default: 0 },
        // a:srcRect — { l, t, r, b } ratios of the BITMAP, inward from each
        // edge, or null for the whole image. Negative values outset. The box
        // keeps its size; the selected region scales to fill it.
        crop: { default: null },
        // a:ln on pic:spPr — Word's picture border, as a BorderSide, or null.
        outline: { default: null },
        // wp:effectExtent — { l, t, r, b } in EMU, verbatim from the file, or
        // null. The room Word keeps around the extent for what paints
        // outside it (a picture border sits centred on the edge). Word CLIPS
        // an inline picture to extent + effectExtent, so this has to survive
        // a save or a framed photo loses the outer half of its top edge.
        effectExtent: { default: null },
        // a:solidFill on pic:spPr — "#RRGGBB" painted behind the bitmap
        // (shows through transparency), or null.
        background: { default: null },
      },
      parseDOM: [{ tag: 'img[src]', getAttrs: pastedImageAttrs }],
      toDOM(node) {
        const a = node.attrs;
        const attrs: Record<string, string> = {
          src: a['src'] as string,
          alt: a['alt'] as string,
        };
        if (a['title']) attrs['title'] = a['title'] as string;
        if (a['width'] != null) attrs['width'] = String(a['width']);
        if (a['height'] != null) attrs['height'] = String(a['height']);
        if (a['crop']) attrs['data-crop'] = JSON.stringify(a['crop']);
        if (a['outline']) attrs['data-outline'] = JSON.stringify(a['outline']);
        if (a['effectExtent'])
          attrs['data-effect-extent'] = JSON.stringify(a['effectExtent']);
        if (a['background'])
          attrs['data-background'] = a['background'] as string;
        return ['img', attrs];
      },
    },

    // PAGE / NUMPAGES fields: atoms whose text is computed per page at paint
    // time. `kind` is 'page' (current page number) or 'pages' (total count).
    page_field: {
      inline: true,
      group: 'inline',
      atom: true,
      attrs: { kind: {} },
      parseDOM: [
        {
          tag: 'span[data-page-field]',
          getAttrs: (el) => ({
            kind:
              (el as DomEl).getAttribute('data-page-field') === 'pages'
                ? 'pages'
                : 'page',
          }),
        },
      ],
      toDOM: (node) => [
        'span',
        { 'data-page-field': String(node.attrs['kind']) },
        node.attrs['kind'] === 'pages' ? '##' : '#',
      ],
    },

    // Tables: kept structural (table → row → cell → block+). Horizontal spans
    // map to colspan; vertical merges aren't collapsed yet (rowspan default 1).
    table: {
      group: 'block',
      content: 'table_row+',
      isolating: true,
      attrs: {
        // w:tblCellMar overrides (px: {left,right,top,bottom}), or null for
        // Word defaults. Importer-set (same rationale as paragraph attrs).
        cellPadding: { default: null },
        // w:tblBorders visibility { top, bottom, left, right, insideH,
        // insideV }, or null — OOXML tables are borderless unless declared.
        borders: { default: null },
        // w:tblPr/w:jc — 'center' | 'right' table alignment, or null (left).
        align: { default: null },
        // w:tblInd resolved to px: where a left-aligned table's leading
        // border sits relative to the text margin (compat-mode aware — see
        // the importer). null = Word's implicit outdent by the left cell
        // margin. Importer-set; the element itself rides carry for export.
        indent: { default: null },
        // w:tblStyle — the table style this table names, or null. The style's
        // definition lives in doc.attrs.tableStyles; the LAYOUT applies it,
        // so this attr (with `look`) is the whole apply-a-style transaction.
        styleId: { default: null },
        // w:tblLook — the six conditional-formatting gates (TableLook,
        // contracts), or null for Word's default 04A0 (firstRow + firstCol +
        // hBand on).
        look: { default: null },
        // Carry-through fidelity: unmodelled w:tblPr children (tblStyle,
        // tblLayout, tblLook, tblInd, floating tblpPr, …) as one raw XML
        // string ({ tblPr: string }), or null. Importer-set; the exporter
        // splices it back so a save never drops them.
        carry: { default: null },
      },
      // Complex attrs round-trip as data-* JSON — ProseMirror's clipboard is
      // a toDOM → parseDOM pass, so without this an internal copy/paste
      // dropped borders / cell padding / alignment.
      parseDOM: [
        {
          tag: 'table',
          getAttrs: (el) => ({
            borders: pastedSides(dataJson(el, 'data-borders'), [
              ...BOX,
              'insideH',
              'insideV',
            ]),
            cellPadding: pastedNumbers(dataJson(el, 'data-cell-padding'), BOX),
            align: oneOf((el as DomEl).getAttribute('data-align'), [
              'center',
              'right',
            ]),
            indent: pastedNumber(dataJson(el, 'data-indent')),
            styleId: (el as DomEl).getAttribute('data-style-id'),
            look: pastedLook(dataJson(el, 'data-look')),
            carry: pastedCarry(dataJson(el, 'data-carry'), ['tblPr'], true),
          }),
        },
      ],
      toDOM: (node) => {
        const a = node.attrs;
        const dom: Record<string, string> = {};
        if (a['borders']) dom['data-borders'] = JSON.stringify(a['borders']);
        if (a['cellPadding'])
          dom['data-cell-padding'] = JSON.stringify(a['cellPadding']);
        if (a['align']) dom['data-align'] = String(a['align']);
        if (a['indent'] != null) dom['data-indent'] = String(a['indent']);
        if (a['styleId']) dom['data-style-id'] = String(a['styleId']);
        if (a['look']) dom['data-look'] = JSON.stringify(a['look']);
        if (a['carry']) dom['data-carry'] = JSON.stringify(a['carry']);
        return ['table', dom, ['tbody', 0]];
      },
    },
    table_row: {
      content: 'table_cell+',
      attrs: {
        header: { default: false }, // w:trPr/w:tblHeader — repeat on every page
        // w:trPr/w:cantSplit — the row must not break across pages. Absent
        // (Word's default) means the paginator may split the row mid-content.
        cantSplit: { default: false },
        // w:trHeight — { value: px, exact: boolean } or null (auto).
        height: { default: null },
        // Carry-through fidelity: unmodelled w:trPr children ({ trPr: string
        // } — gridBefore/wBefore, cnfStyle, …), or null. Importer-set.
        carry: { default: null },
      },
      parseDOM: [
        {
          tag: 'tr',
          getAttrs: (el) => ({
            header: (el as DomEl).getAttribute('data-header') === 'true',
            cantSplit: (el as DomEl).getAttribute('data-cant-split') === 'true',
            height: pastedHeight(dataJson(el, 'data-height')),
            carry: pastedCarry(dataJson(el, 'data-carry'), ['trPr', 'tblPrEx']),
          }),
        },
      ],
      toDOM: (node) => {
        const dom: Record<string, string> = {};
        if (node.attrs['header']) dom['data-header'] = 'true';
        if (node.attrs['cantSplit']) dom['data-cant-split'] = 'true';
        if (node.attrs['height'])
          dom['data-height'] = JSON.stringify(node.attrs['height']);
        if (node.attrs['carry'])
          dom['data-carry'] = JSON.stringify(node.attrs['carry']);
        return ['tr', dom, 0];
      },
    },
    table_cell: {
      content: 'block+',
      isolating: true,
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null }, // px widths of the spanned columns, or null
        // w:shd w:fill — cell fill "#RRGGBB". `false` is an EXPLICIT no-fill
        // (w:fill="auto"), which must beat a table style's fill; null means
        // the cell says nothing and the style layer may paint.
        background: { default: null },
        // w:vAlign — 'center' | 'bottom' (top is Word's default). `false` is
        // an explicit reset ("top"/"both" declared), beating a style's.
        vAlign: { default: null },
        borders: { default: null }, // w:tcBorders per-side visibility override
        // w:tcBorders/w:tl2br + w:br2tl — rules across the cell's corners
        diagonals: { default: null },
        padding: { default: null }, // w:tcMar per-side margin override (px)
        // Carry-through fidelity: unmodelled w:tcPr children ({ tcPr: string
        // } — textDirection, noWrap, tcFitText, …), or null. Importer-set.
        carry: { default: null },
      },
      parseDOM: [
        { tag: 'td', getAttrs: pastedCellAttrs },
        { tag: 'th', getAttrs: pastedCellAttrs },
      ],
      toDOM(node) {
        const attrs: Record<string, string> = {};
        if (node.attrs['colspan'] !== 1)
          attrs['colspan'] = String(node.attrs['colspan']);
        if (node.attrs['rowspan'] !== 1)
          attrs['rowspan'] = String(node.attrs['rowspan']);
        if (node.attrs['background'])
          attrs['style'] = `background-color: ${node.attrs['background']}`;
        else if (node.attrs['background'] === false)
          attrs['data-background'] = 'none';
        if (node.attrs['colwidth'])
          attrs['data-colwidth'] = JSON.stringify(node.attrs['colwidth']);
        if (node.attrs['vAlign'])
          attrs['data-valign'] = String(node.attrs['vAlign']);
        else if (node.attrs['vAlign'] === false) attrs['data-valign'] = 'none';
        if (node.attrs['borders'])
          attrs['data-borders'] = JSON.stringify(node.attrs['borders']);
        if (node.attrs['diagonals'])
          attrs['data-diagonals'] = JSON.stringify(node.attrs['diagonals']);
        if (node.attrs['padding'])
          attrs['data-padding'] = JSON.stringify(node.attrs['padding']);
        if (node.attrs['carry'])
          attrs['data-carry'] = JSON.stringify(node.attrs['carry']);
        return ['td', attrs, 0];
      },
    },
  },

  marks: {
    // w:b
    strong: {
      parseDOM: [{ tag: 'strong' }, { tag: 'b' }],
      toDOM: () => ['strong', 0],
    },
    // w:i
    em: {
      parseDOM: [{ tag: 'em' }, { tag: 'i' }],
      toDOM: () => ['em', 0],
    },
    // w:u
    underline: {
      parseDOM: [{ tag: 'u' }],
      toDOM: () => ['u', 0],
    },
    // w:strike
    strike: {
      parseDOM: [{ tag: 's' }, { tag: 'strike' }],
      toDOM: () => ['s', 0],
    },
    // w:dstrike — double strikethrough
    dstrike: {
      parseDOM: [
        {
          style: 'text-decoration-style=double',
          getAttrs: (value) => (value === 'double' ? {} : false),
        },
      ],
      toDOM: () => [
        'span',
        {
          style: 'text-decoration: line-through; text-decoration-style: double',
        },
        0,
      ],
    },
    // w:smallCaps
    smallCaps: {
      parseDOM: [
        {
          style: 'font-variant-caps',
          getAttrs: (value) => (value === 'small-caps' ? {} : false),
        },
      ],
      toDOM: () => ['span', { style: 'font-variant-caps: small-caps' }, 0],
    },

    // w:color — hex "#RRGGBB". A paste brings CSS (`rgb(0, 0, 0)`): kept
    // as the hex it names, dropped when it names none.
    textColor: {
      attrs: { color: {} },
      parseDOM: [
        {
          style: 'color',
          getAttrs: (value) => {
            const color = hexColor(value as string);
            return color ? { color } : false;
          },
        },
      ],
      toDOM(mark) {
        return [
          'span',
          { style: `color: ${mark.attrs['color'] as string}` },
          0,
        ];
      },
    },
    // w:sz — size in points
    fontSize: {
      attrs: { size: {} },
      parseDOM: [
        {
          style: 'font-size',
          getAttrs: (value) => {
            const pt = parseFloat(value as string);
            return Number.isFinite(pt) ? { size: pt } : false;
          },
        },
      ],
      toDOM(mark) {
        return [
          'span',
          { style: `font-size: ${mark.attrs['size'] as number}pt` },
          0,
        ];
      },
    },
    // w:vertAlign — superscript / subscript
    vertAlign: {
      attrs: { value: {} }, // 'super' | 'sub'
      parseDOM: [
        { tag: 'sup', getAttrs: () => ({ value: 'super' }) },
        { tag: 'sub', getAttrs: () => ({ value: 'sub' }) },
      ],
      toDOM: (mark) => [mark.attrs['value'] === 'sub' ? 'sub' : 'sup', 0],
    },
    // w:spacing (rPr) — tracking in twips, positive = expanded. Absolute:
    // unlike the font size it does not shrink for superscript or small caps.
    letterSpacing: {
      attrs: { twips: {} },
      parseDOM: [
        {
          style: 'letter-spacing',
          getAttrs: (value) => {
            const m = /^(-?[\d.]+)pt$/.exec(String(value));
            return m ? { twips: Math.round(Number(m[1]) * 20) } : false;
          },
        },
      ],
      toDOM: (mark) => [
        'span',
        { style: `letter-spacing: ${(mark.attrs['twips'] as number) / 20}pt` },
        0,
      ],
    },
    // w:kern — the smallest font size (HALF-POINTS) that gets pair kerning.
    // A threshold, not a switch: whether it bites depends on the run's own
    // size, so the declared number is what the model keeps and the layout
    // compares. No DOM representation — CSS font-kerning cannot express a
    // size threshold, so an external paste simply has no opinion.
    kern: {
      attrs: { halfPoints: {} },
      parseDOM: [
        {
          tag: 'span[data-kern]',
          getAttrs: (el) => {
            const raw = (el as DomEl).getAttribute('data-kern');
            const n = Number(raw);
            return Number.isFinite(n) ? { halfPoints: n } : false;
          },
        },
      ],
      toDOM: (mark) => [
        'span',
        { 'data-kern': String(mark.attrs['halfPoints']) },
        0,
      ],
    },
    // w:w — horizontal glyph scale as a PERCENT (100 = normal). Squeezes the
    // glyphs and their advances; independent of letterSpacing, which rides on
    // top at its absolute value.
    charScale: {
      attrs: { percent: {} },
      parseDOM: [
        {
          style: 'transform',
          getAttrs: (value) => {
            const m = /^scaleX\(([\d.]+)\)$/.exec(String(value).trim());
            return m ? { percent: Math.round(Number(m[1]) * 100) } : false;
          },
        },
      ],
      toDOM: (mark) => [
        'span',
        {
          style:
            `display: inline-block; transform: scaleX(` +
            `${(mark.attrs['percent'] as number) / 100})`,
        },
        0,
      ],
    },
    // w:position — baseline shift in half-points, positive up. Unlike
    // super/subscript this does NOT resize the glyphs; Word treats the two
    // as independent and documents combine them.
    position: {
      attrs: { halfPoints: {} },
      parseDOM: [
        {
          style: 'vertical-align',
          getAttrs: (value) => {
            const m = /^(-?[\d.]+)pt$/.exec(String(value));
            return m ? { halfPoints: Number(m[1]) * 2 } : false;
          },
        },
      ],
      toDOM: (mark) => [
        'span',
        {
          style: `vertical-align: ${
            (mark.attrs['halfPoints'] as number) / 2
          }pt`,
        },
        0,
      ],
    },
    // m:oMath — the run belongs to an equation. Linear v1: the letterforms
    // live in the TEXT as Unicode math alphanumerics (𝑥, 𝒫, ℝ — see
    // math.ts), so the mark is semantic, not visual: it scopes math
    // autocorrect, keeps the region addressable for the coming in-place
    // editor, and tells the exporter to wrap these runs back into m:oMath.
    math: {
      parseDOM: [{ tag: 'span[data-math]' }],
      toDOM: () => ['span', { 'data-math': '1' }, 0],
    },
    // w:highlight / w:shd w:fill — run background color ("#RRGGBB")
    highlight: {
      attrs: { color: {} },
      parseDOM: [
        {
          style: 'background-color',
          // A page's transparent background is no highlight.
          getAttrs: (value) => {
            const color = hexColor(value as string);
            return color ? { color } : false;
          },
        },
      ],
      toDOM(mark) {
        return [
          'span',
          { style: `background-color: ${mark.attrs['color'] as string}` },
          0,
        ];
      },
    },
    // w:rFonts — font family
    fontFamily: {
      attrs: { family: {} },
      parseDOM: [
        {
          style: 'font-family',
          getAttrs: (value) => ({ family: value as string }),
        },
      ],
      toDOM(mark) {
        return [
          'span',
          { style: `font-family: ${mark.attrs['family'] as string}` },
          0,
        ];
      },
    },
    // w:hyperlink — external URL or "#anchor"
    link: {
      // w:hyperlink @w:tgtFrame — the frame the link was meant to open in
      // ("_blank", "_top", or a frame name), from the HTML-frames era. There
      // is no frame here to obey it and nothing acts on it; it is modelled so
      // that saving the file gives the attribute back instead of dropping it.
      attrs: { href: {}, targetFrame: { default: null } },
      inclusive: false,
      parseDOM: [{ tag: 'a[href]', getAttrs: pastedLinkAttrs }],
      toDOM(mark) {
        const href = mark.attrs['href'] as string;
        return [
          'a',
          {
            // A file may link to anything, `javascript:` included; the mark
            // keeps it for the save, the page gets only what may be followed.
            ...(isSafeHref(href) ? { href } : {}),
            rel: 'noopener',
            target: '_blank',
            ...(mark.attrs['targetFrame']
              ? { 'data-target-frame': String(mark.attrs['targetFrame']) }
              : {}),
          },
          0,
        ];
      },
    },
    // w:footnoteReference — the carrier text is the superscript number; `num`
    // lets the layout engine match the reference to its page-bottom body.
    // `id` is the ORIGINAL w:id from footnotes.xml: that part is carried
    // byte-for-byte on save, so the exported reference must point at the
    // source id, not the display number (Word reserves -1/0 and reuses ids
    // freely — they rarely equal 1..N in document order).
    footnote: {
      attrs: { num: {}, id: { default: null } },
      inclusive: false,
      parseDOM: [
        {
          tag: 'sup[data-footnote]',
          // `el` is an HTMLElement at runtime; this package has no DOM lib, so
          // narrow structurally rather than naming the type.
          getAttrs: (el) => {
            const get = (n: string) =>
              (el as { getAttribute(n: string): string | null }).getAttribute(
                n,
              );
            const id = get('data-footnote-id');
            return {
              num: Number(get('data-footnote')) || 0,
              // A w:id is an integer, and is written back as it stands.
              id: id !== null && /^-?\d{1,10}$/.test(id) ? id : null,
            };
          },
        },
      ],
      toDOM(mark) {
        const id = mark.attrs['id'] as string | null;
        return [
          'sup',
          {
            'data-footnote': String(mark.attrs['num'] as number),
            ...(id != null ? { 'data-footnote-id': id } : {}),
          },
          0,
        ];
      },
    },
    // Carry-through fidelity (docx round-trip): run properties the model does
    // NOT represent (w:rtl, w:kern, w:szCs, …), preserved verbatim as one raw
    // XML fragment so saving a customer's file never drops them. Invisible —
    // no rendering; the docx exporter splices `xml` back into the run's rPr.
    // Typing inside/at the edge of a carried run extends the mark (inclusive
    // default), which is the faithful behavior for properties like w:rtl.
    carryRPr: {
      attrs: { xml: {} },
      toDOM(mark) {
        // Ride the clipboard (in-app copy/paste keeps fidelity); renders as
        // an unstyled span otherwise.
        return ['span', { 'data-carry-rpr': String(mark.attrs['xml']) }, 0];
      },
      parseDOM: [
        {
          tag: 'span[data-carry-rpr]',
          getAttrs: (el) => {
            const xml = safeCarry(
              'rPr',
              (el as DomEl).getAttribute('data-carry-rpr'),
            );
            return xml ? { xml } : false;
          },
        },
      ],
    },
    // The `comment` mark (w:commentRangeStart/End) is contributed by the comment
    // plugin (@shadow-garden/bapbong-comments) via the editor's schema
    // composition — it is NOT part of the base document schema, so a build
    // without comments stays free of comment marks. The `comments` doc attr
    // above is inert storage the plugin populates when present.
  },
});

/** Concrete schema type, handy for typing Node/Mark across packages. */
export type BapbongSchema = typeof schema;

/**
 * Minimal schema for composing a comment body (the comment sidebar's little
 * editors). Rich enough for paragraphs of text plus an inline `mention` atom
 * (@user). Comment bodies are stored as this schema's JSON on the comment
 * thread, kept separate from the document schema.
 */
export const commentSchema = new Schema({
  nodes: {
    doc: { content: 'block+' },
    paragraph: {
      group: 'block',
      content: 'inline*',
      parseDOM: [{ tag: 'p' }],
      toDOM: () => ['p', 0],
    },
    text: { group: 'inline' },
    // @mention: an inline atom carrying the mentioned user's id + display name.
    // `leafText` lets textContent include "@Name" (search / plain-text preview).
    mention: {
      group: 'inline',
      inline: true,
      atom: true,
      selectable: false,
      attrs: { id: {}, label: {} },
      leafText: (node) => `@${node.attrs['label']}`,
      toDOM: (node) => [
        'span',
        { class: 'mention', 'data-id': String(node.attrs['id']) },
        `@${node.attrs['label']}`,
      ],
      parseDOM: [
        {
          tag: 'span.mention',
          getAttrs: (el: unknown) => {
            const e = el as {
              getAttribute(n: string): string | null;
              textContent: string | null;
            };
            return {
              id: e.getAttribute('data-id'),
              label: (e.textContent ?? '').replace(/^@/, ''),
            };
          },
        },
      ],
    },
  },
  marks: {},
});

export type CommentSchema = typeof commentSchema;

/** Paragraph horizontal alignment (mirrors w:jc). */
export type Align = 'left' | 'center' | 'right' | 'justify';

/** Paragraph indentation in CSS px (mirrors w:ind). `firstLine` and `hanging`
 *  are mutually exclusive; if both are present, `hanging` takes precedence. */
export interface Indent {
  left?: number;
  right?: number;
  firstLine?: number;
  hanging?: number;
}

/** Shape of the paragraph node's attrs (for typed toDOM/serialization). */
export interface Spacing {
  before?: number;
  after?: number;
  line?: number;
  lineRule?: 'auto' | 'exact' | 'atLeast';
  /** w:beforeAutospacing / w:afterAutospacing — "determine the spacing
   *  automatically, matching an HTML document". `before`/`after` then hold the
   *  amount the importer resolved for this paragraph's position (0 where Word
   *  suppresses it), and these flags are what the exporter writes back. */
  beforeAuto?: boolean;
  afterAuto?: boolean;
}

export interface ParagraphAttrs {
  list: ListInfo | null;
  align: Align | null;
  indent: Indent | null;
  spacing?: Spacing | null;
  heading?: number | null;
  /** A paragraph style by id: Title / Subtitle (which the layout sizes), or
   *  one the document defines (its look is baked into the paragraph). */
  styleId?: string | null;
}

/** Build an inline CSS `style` string for a paragraph's align/indent/spacing,
 *  or '' when nothing applies. Used by toDOM (and the DOM preview). */
function paragraphStyle(attrs: ParagraphAttrs): string {
  const parts: string[] = [];
  if (attrs.align) parts.push(`text-align: ${attrs.align}`);
  const ind = attrs.indent;
  if (ind) {
    if (ind.left) parts.push(`margin-left: ${ind.left}px`);
    if (ind.right) parts.push(`margin-right: ${ind.right}px`);
    // hanging wins over firstLine; negative text-indent renders the hang.
    if (ind.hanging) parts.push(`text-indent: ${-ind.hanging}px`);
    else if (ind.firstLine) parts.push(`text-indent: ${ind.firstLine}px`);
  }
  const sp = attrs.spacing;
  if (sp) {
    if (sp.before) parts.push(`margin-top: ${sp.before}px`);
    if (sp.after) parts.push(`margin-bottom: ${sp.after}px`);
    if (sp.line && sp.lineRule === 'auto')
      parts.push(`line-height: ${sp.line}`);
    else if (sp.line) parts.push(`line-height: ${sp.line}px`);
  }
  return parts.join('; ');
}

/** Value of a list paragraph's `list` attribute. The marker string ("1.",
 *  "2.a", "•") is NOT stored — it's recomputed at layout time from the doc's
 *  numbering defs, so edits renumber live. `marker` remains only for legacy
 *  callers that pass pre-resolved markers straight to the layout engine. */
export interface ListInfo {
  numId: string;
  level: number;
  marker?: string;
}
