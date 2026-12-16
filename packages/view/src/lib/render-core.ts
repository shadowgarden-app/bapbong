import { Node as ProseMirrorNode, Schema } from 'prosemirror-model';
import {
  effectiveFootnotes,
  effectiveSectionChrome,
  schema as baseSchema,
} from '@shadow-garden/bapbong-model';
import {
  documentStyles,
  importDocx,
  exportDocx,
  styleFormatting,
  type DocumentStyle,
  type DocxImport,
  type SectionChrome,
  type StyleFormatting,
} from '@shadow-garden/bapbong-docx';
import {
  createLayoutCache,
  layout,
  substituteCandidates,
} from '@shadow-garden/bapbong-layout-engine';
import {
  createCanvasMeasurer,
  createCanvasMetrics,
  createFontAvailability,
  ensureFontsLoaded,
} from '@shadow-garden/bapbong-measuring';
import { CanvasPainter } from '@shadow-garden/bapbong-painter-canvas';
import {
  caretRect,
  glyphAtPoint,
  hitTest,
  selectionRects,
  verticalCaret,
} from '@shadow-garden/bapbong-selection';
import { A11yMirror } from '@shadow-garden/bapbong-a11y';
import { isExternalImage, perf } from '@shadow-garden/bapbong-contracts';
import { fitScale, planSnapshot } from './region-snapshot.js';
import type {
  CaretRect,
  FontAvailable,
  FontSubstitutes,
  MeasureMetrics,
  MeasureText,
  PageConfig,
  PagePoint,
  PaintDecoration,
  RangeDecoration,
  ResolvedLayout,
  SelectionRect,
} from '@shadow-garden/bapbong-contracts';

/** A4 at 96 dpi with 1in margins — fallback until a document is imported. */
const A4: PageConfig = {
  width: 794,
  height: 1123,
  margin: { top: 96, right: 96, bottom: 96, left: 96 },
};

export interface RenderCoreOptions {
  /** The scroll viewport the page stack lives in (used for virtualization and
   *  scroll-into-view). Defaults to `stack.closest('.canvas-wrap')`. */
  viewport?: HTMLElement;
  /** Initial zoom factor (1 = 100%). */
  zoom?: number;
  /** Vertical gap between pages in layout px (the painter's default when
   *  omitted). Hosts that draw chrome in the gap (section-break markers) can
   *  widen it — read the value back via {@link RenderCore.getPageGap}. */
  pageGap?: number;
  /** Build a visually-hidden ARIA mirror of the document for screen readers
   *  (the canvas is opaque to assistive tech). Default true; pass false to opt
   *  out. `a11yLabel` sets its `aria-label`. */
  a11y?: boolean;
  a11yLabel?: string;
  /** Text-width measurer. Defaults to a canvas-backed one (browser). Inject an
   *  engine-independent measurer (e.g. font-file metrics) to make wrapping and
   *  pagination deterministic across WebView engines / headless. */
  measureText?: MeasureText;
  /** Vertical-metrics provider, paired with {@link measureText}. Defaults to a
   *  canvas-backed one. */
  measureMetrics?: MeasureMetrics;
  /** Which font families can be drawn here, so a missing one is laid out and
   *  painted in its font-table substitute. Defaults to asking the canvas;
   *  hosts with a FontRegistry pass `createFontAvailability(registry)`. */
  fontAvailable?: FontAvailable;
  /** Pictures the document links to instead of carrying (an http URL).
   *  'block' (default): they paint as a placeholder until the host calls
   *  {@link RenderCore.loadExternalImages} — fetching one tells its server the
   *  file was opened, and can be aimed at the reader's own network. 'load':
   *  fetched as they are painted, for documents the host vouches for. The
   *  link itself always survives a save. */
  externalImages?: 'block' | 'load';
}

/** Caret + selection to paint on the overlay layer (page-local geometry). */
export interface Overlay {
  caret?: CaretRect | null;
  selection?: SelectionRect[];
}

/**
 * The render half of bapbong, with **no editing**: import → layout → paint →
 * scroll/zoom/virtualize, plus the geometry queries (`caretRect`, `hitTest`,
 * `pageToCanvas`, …) the editor and viewer both need.
 *
 * It holds a **read-only ProseMirror doc** (a `Node`, not an `EditorState`) and
 * knows nothing about the input-bridge / editing. The {@link BapbongView}
 * viewer uses it directly; `BapbongEditor` composes it and feeds it a fresh doc
 * (plus a caret/selection overlay) on every transaction — so layout/paint live
 * in exactly one place.
 */
export class RenderCore {
  readonly stack: HTMLElement;
  private readonly viewport: HTMLElement | null;
  private readonly painter: CanvasPainter;
  private readonly loadsExternal: boolean;
  /** Linked pictures the reader asked for, by exact address. */
  private readonly allowedImages = new Set<string>();
  /** One rule for the page and for every off-screen rendering of it. */
  private readonly painterDeps = {
    allowImage: (src: string): boolean =>
      this.loadsExternal ||
      !isExternalImage(src) ||
      this.allowedImages.has(src),
  };
  private readonly measureText: MeasureText;
  private readonly measureMetrics: MeasureMetrics;
  private readonly fontAvailable: FontAvailable;

  private resolved: ResolvedLayout | null = null;
  private doc: ProseMirrorNode | null = null;
  private zoomFactor: number;
  private readonly pageGapPx: number;

  // Page chrome from the imported docx, keyed by w:type (default/first/even).
  private chromeHeaders: Record<string, ProseMirrorNode> = {};
  private chromeFooters: Record<string, ProseMirrorNode> = {};
  private chromeTitlePg = false;
  private chromeEvenAndOdd = false;
  /** Per-section chrome (aligned with doc.attrs.sections), when it differs
   *  from the flat fields above. */
  private sectionChrome: SectionChrome[] | null = null;
  /** Parsed story docs from `doc.attrs.sectionChromeOverrides`, cached by the
   *  JSON object's identity (attrs are structurally shared across
   *  transactions, so an unchanged override never re-parses). */
  private readonly chromeOverrideCache = new WeakMap<object, ProseMirrorNode>();
  // Footnote bodies keyed by display number (laid out at the page bottom).
  private footnotes: Record<number, ProseMirrorNode> | undefined;
  /** Parsed bodies of footnotes written in bapbong, by their JSON object. */
  private readonly footnoteCache = new WeakMap<object, ProseMirrorNode>();
  // The imported source package — passed to exportDocx({ carry }) so styles /
  // numbering / headers / media survive a round-trip.
  private importedRaw: DocxImport['raw'] | null = null;
  // The document schema: model's base, or a caller-supplied extension.
  private docSchema: Schema = baseSchema;
  // Page geometry from the imported docx's sectPr (A4 until imported).
  private page: PageConfig = A4;
  /** Default tab interval from the imported settings (px), if declared. */
  private tabWidth: number | undefined;

  // Incremental re-layout: unchanged paragraphs skip measuring on each change.
  // Replaced wholesale when late-loading fonts invalidate every measurement.
  private layoutCache = createLayoutCache();

  // Last painted overlay — reused on scroll/zoom/font-relayout repaints.
  private lastOverlay: Required<Overlay> = { caret: null, selection: [] };
  // Doc-range decorations to paint (comment tint, find highlight…). The editor
  // sets this; the core resolves the ranges to page rects at paint time.
  private decorationProvider: (() => RangeDecoration[]) | null = null;

  // Scroll repaint throttle (page virtualization).
  private scrollRaf: number | null = null;
  // Cached viewport geometry (see currentViewport): the stack's constant offset
  // within the scroll content + the viewport height, so a scroll frame reads
  // only `scrollTop` instead of forcing a reflow with getBoundingClientRect.
  private viewportMetrics: { offset: number; height: number } | null = null;
  // Latest scroll offset, captured cheaply in the scroll event (see onScroll)
  // so paints never read scrollTop off the DOM and force a reflow.
  private lastScrollTop = 0;
  // Late-font re-layout coalescing: families the current doc actually uses
  // (set at load) + a debounce timer so a burst of loadingdone events (fonts
  // land face-by-face) costs ONE re-layout, not one per event.
  private docFamilies = new Set<string>();
  private fontRelayoutTimer: ReturnType<typeof setTimeout> | null = null;
  // Subscribers notified after a late-font relayout (rects moved).
  private readonly fontsListeners = new Set<() => void>();
  // Visually-hidden ARIA mirror of the doc (screen readers; canvas is opaque).
  private readonly a11y: A11yMirror | null;

  constructor(stack: HTMLElement, opts: RenderCoreOptions = {}) {
    this.stack = stack;
    this.viewport =
      opts.viewport ?? (stack.closest('.canvas-wrap') as HTMLElement | null);
    this.loadsExternal = opts.externalImages === 'load';
    this.painter = new CanvasPainter(stack, this.painterDeps);
    this.measureText = opts.measureText ?? createCanvasMeasurer();
    this.measureMetrics = opts.measureMetrics ?? createCanvasMetrics();
    this.fontAvailable = opts.fontAvailable ?? createFontAvailability();
    this.zoomFactor = opts.zoom ?? 1;
    this.pageGapPx = opts.pageGap ?? 24; // the painter's own default
    this.a11y =
      opts.a11y === false
        ? null
        : new A11yMirror(stack, { label: opts.a11yLabel });

    this.viewport?.addEventListener('scroll', this.onScroll);
    // A window resize can move the stack's offset or change the viewport height,
    // so drop the cached geometry. (Deliberately NOT a ResizeObserver on the
    // wrap: on some WebViews it fires spuriously mid-scroll, which would force a
    // getBoundingClientRect reflow on the giant stack every other frame — the
    // very cost currentViewport caches away. A stale offset from a rare non-
    // resize layout shift is harmless: it stays within the paint's page margin.)
    window.addEventListener('resize', this.invalidateViewportMetrics);
    // Fonts that finish loading later invalidate every measurement.
    document.fonts?.addEventListener?.('loadingdone', this.onFontsLoaded);
  }

  // ── State accessors ─────────────────────────────────────────────────

  /** The current read-only document, or null before the first load. */
  get document(): ProseMirrorNode | null {
    return this.doc;
  }

  /** The resolved layout for the current doc, or null. */
  get layout(): ResolvedLayout | null {
    return this.resolved;
  }

  /** Number of laid-out pages (0 before the first document). */
  get pageCount(): number {
    return this.resolved?.pages.length ?? 0;
  }

  /** 1-based index of the page the reader is currently looking at — the one
   *  occupying the upper part of the viewport — or 0 before the first layout.
   *  Cheap: reads the cached scroll offset (no reflow), so it is safe to call
   *  on every scroll frame for a "Page X of N" indicator. */
  currentPage(): number {
    const vp = this.currentViewport();
    const pages = this.resolved?.pages.length ?? 0;
    if (!vp || pages === 0) return 0;
    // Probe a little below the top edge so the number reflects the page filling
    // most of the view, not a sliver peeking in above it.
    const y = vp.top + Math.min(vp.height * 0.25, 120);
    const hit = this.painter.canvasToPage(0, y);
    return (hit ? hit.pageIndex : pages - 1) + 1;
  }

  /** The document schema in use (model's base, or a caller-supplied extension). */
  get schema(): Schema {
    return this.docSchema;
  }

  /** Resolve doc-range decorations to page rects on each content paint. */
  setDecorationProvider(fn: (() => RangeDecoration[]) | null): void {
    this.decorationProvider = fn;
  }

  // ── Load / export ───────────────────────────────────────────────────

  /**
   * Import a `.docx`, lay it out, and (by default) paint the first frame. Pass
   * `{ schema }` to import against an extended schema (e.g. plugin marks);
   * `{ paint: false }` to skip the initial paint (the editor paints with a caret
   * overlay itself). Resolves with the doc + imported page-chrome keys.
   */
  async loadDocx(
    bytes: ArrayBuffer,
    opts: {
      schema?: Schema;
      paint?: boolean;
      /** Lay out THIS doc instead of the one parsed from `bytes`. The page
       *  chrome, carry package and numbering still come from `bytes` (they are
       *  edit-invariant), but the laid-out/painted body is `layoutTarget` — used
       *  to re-open a document at an in-progress edit state without re-deriving
       *  it from disk. Must share the imported doc's schema. */
      layoutTarget?: ProseMirrorNode;
      /** Password for an encrypted document — forwarded to importDocx, which
       *  decrypts to the ordinary .docx before parsing. Never stored. */
      password?: string;
    } = {},
  ): Promise<{
    doc: ProseMirrorNode;
    headerKeys: string[];
    footerKeys: string[];
  }> {
    const {
      doc,
      headers,
      footers,
      footnotes,
      titlePg,
      evenAndOdd,
      page,
      tabWidth,
      raw,
      sectionChrome,
    } = await perf.spanAsync('importDocx', () =>
      importDocx(bytes, {
        ...(opts.schema ? { schema: opts.schema } : {}),
        ...(opts.password !== undefined ? { password: opts.password } : {}),
      }),
    );
    this.docSchema = opts.schema ?? baseSchema;
    this.importedRaw = raw; // carried on export so unmodelled parts survive
    this.chromeHeaders = headers;
    this.chromeFooters = footers;
    this.chromeTitlePg = titlePg;
    this.chromeEvenAndOdd = evenAndOdd;
    this.sectionChrome = sectionChrome ?? null;
    this.footnotes = footnotes;
    this.page = page;
    this.tabWidth = tabWidth;
    // Body to lay out: the caller's restored doc when given, else the freshly
    // imported one. Fonts are measured against whichever body will actually
    // render (an edit may have introduced a family the disk doc lacked).
    const body = opts.layoutTarget ?? doc;
    // Measure with the real fonts, not their fallbacks (per-section chrome
    // stories included — a chapter header may use its own family).
    const sectionChromeDocs = (sectionChrome ?? []).flatMap((s) => [
      ...Object.values(s.headers),
      ...Object.values(s.footers),
    ]);
    const families = withSubstitutes(
      collectFontFamilies(
        body,
        ...Object.values(headers),
        ...Object.values(footers),
        ...sectionChromeDocs,
      ),
      body.attrs['fontSubstitutes'] as FontSubstitutes | null,
    );
    this.docFamilies = new Set(families.map(normalizeFamily));
    await perf.spanAsync('ensureFontsLoaded', () =>
      ensureFontsLoaded(families),
    );
    // Opening a document can change the chrome above the stack (start screen →
    // editor), shifting the stack's offset — re-measure it on the next paint.
    this.invalidateViewportMetrics();
    this.layoutDoc(body);
    if (opts.paint !== false) this.paintContent();
    return {
      doc,
      headerKeys: Object.keys(headers),
      footerKeys: Object.keys(footers),
    };
  }

  /** Export the current document to .docx bytes, carrying the imported source
   *  package so unmodelled parts survive the round-trip. */
  async exportDocx(): Promise<Uint8Array> {
    if (!this.doc) throw new Error('RenderCore: no document loaded');
    return exportDocx(
      this.doc,
      this.importedRaw ? { carry: this.importedRaw } : undefined,
    );
  }

  // ── Layout / paint ──────────────────────────────────────────────────

  /** Lay out (or re-lay, incrementally) `doc` and store it. Does not paint. */
  layoutDoc(doc: ProseMirrorNode): void {
    this.doc = doc;
    // Page geometry rides the doc (doc.attrs.page) so page-setup edits flow
    // through dispatch/undo; the import-time `this.page` is the fallback for
    // docs that predate the attr.
    const page = (doc.attrs['page'] as PageConfig | null) ?? this.page;
    // Keep the accessible mirror in sync (debounced internally).
    perf.span('a11y.update', () => this.a11y?.update(doc));
    this.resolved = perf.span('layout', () =>
      layout(
        doc,
        {
          page,
          measureText: this.measureText,
          measureMetrics: this.measureMetrics,
          fontAvailable: this.fontAvailable,
          ...(this.tabWidth !== undefined && { tabWidth: this.tabWidth }),
        },
        this.layoutCache,
        {
          header: this.chromeHeaders['default'],
          footer: this.chromeFooters['default'],
          headerFirst: this.chromeHeaders['first'],
          footerFirst: this.chromeFooters['first'],
          headerEven: this.chromeHeaders['even'],
          footerEven: this.chromeFooters['even'],
          titlePg: this.chromeTitlePg,
          evenAndOdd: this.chromeEvenAndOdd,
          sections: (() => {
            const merged = this.effectiveSectionChrome(doc);
            return merged
              ? merged.map((s) => ({
                  header: s.headers['default'],
                  footer: s.footers['default'],
                  headerFirst: s.headers['first'],
                  footerFirst: s.footers['first'],
                  headerEven: s.headers['even'],
                  footerEven: s.footers['even'],
                  titlePg: s.titlePg,
                }))
              : undefined;
          })(),
        },
        effectiveFootnotes(doc, this.footnotes, this.footnoteCache),
      ),
    );
  }

  /** The per-section chrome the layout actually uses: the imported stories
   *  with `doc.attrs.sectionChromeOverrides` applied on top. Without
   *  overrides this is the imported `sectionChrome` verbatim; with them, a
   *  doc whose chrome was flat gets a synthesized per-section array first so
   *  the override can differ from its siblings. */
  effectiveSectionChrome(
    doc: ProseMirrorNode | null = this.doc,
  ): SectionChrome[] | null {
    return effectiveSectionChrome(
      doc,
      {
        sectionChrome: this.sectionChrome,
        headers: this.chromeHeaders,
        footers: this.chromeFooters,
        titlePg: this.chromeTitlePg,
      },
      (json) => this.parseChromeStory(json),
    );
  }

  /** Every footnote body `doc` shows, by its reference's num: the imported
   *  ones and the ones written in bapbong. */
  footnoteStories(
    doc: ProseMirrorNode | null = this.doc,
  ): Record<number, ProseMirrorNode> {
    return (
      (doc
        ? effectiveFootnotes(doc, this.footnotes, this.footnoteCache)
        : this.footnotes) ?? {}
    );
  }

  /** The pictures this document links to that are held back (see the
   *  `externalImages` option), as their addresses — what a host tells the
   *  reader before offering to load them. */
  blockedImages(): string[] {
    const doc = this.doc;
    if (!doc || this.loadsExternal) return [];
    const stories = this.effectiveSectionChrome(doc) ?? [this.flatChrome()];
    return collectExternalImages(
      doc,
      ...stories.flatMap((s) => [
        ...Object.values(s.headers),
        ...Object.values(s.footers),
      ]),
      ...Object.values(this.footnoteStories(doc)),
    ).filter((src) => !this.allowedImages.has(src));
  }

  /** Fetch linked pictures and paint them: these addresses, or all that the
   *  document holds back. The choice lasts as long as this view, by address. */
  loadExternalImages(srcs: readonly string[] = this.blockedImages()): void {
    for (const src of srcs) this.allowedImages.add(src);
    if (this.resolved) this.paintContent(this.lastOverlay);
  }

  /** The styles the loaded document's package defines (empty for a
   *  document that was not imported). */
  async documentStyles(): Promise<DocumentStyle[]> {
    const xml = await this.importedRaw
      ?.file('word/styles.xml')
      ?.async('string');
    return xml ? documentStyles(xml) : [];
  }

  /** What paragraph style `id` of the loaded document looks like on a
   *  paragraph, or null when the document has no such style. */
  paragraphStyleFormatting(id: string): Promise<StyleFormatting | null> {
    return this.importedRaw
      ? styleFormatting(this.importedRaw, id)
      : Promise.resolve(null);
  }

  /** Header/footer stories shared by every section (the imported flat set) —
   *  what a section without its own chrome inherits. */
  flatChrome(): {
    headers: Record<string, ProseMirrorNode>;
    footers: Record<string, ProseMirrorNode>;
  } {
    return { headers: this.chromeHeaders, footers: this.chromeFooters };
  }

  private parseChromeStory(json: unknown): ProseMirrorNode | null {
    if (json == null || typeof json !== 'object') return null;
    const cached = this.chromeOverrideCache.get(json);
    if (cached) return cached;
    try {
      const node = this.docSchema.nodeFromJSON(json);
      this.chromeOverrideCache.set(json, node);
      return node;
    } catch {
      return null; // malformed attr data must not take layout down
    }
  }

  /** Full content repaint, virtualized to the scroll viewport. Pass an overlay
   *  to update the caret/selection painted on top (kept for later repaints). */
  paintContent(overlay?: Overlay): void {
    if (!this.resolved) return;
    if (overlay) this.lastOverlay = normalizeOverlay(overlay);
    const decorations = perf.span('collectDecorations', () =>
      this.collectDecorations(),
    );
    const viewport = perf.span('currentViewport', () => this.currentViewport());
    perf.span('paintContent', () =>
      this.painter.paint(this.resolved!, {
        zoom: this.zoomFactor,
        pageGap: this.pageGapPx,
        caret: this.lastOverlay.caret,
        selection: this.lastOverlay.selection,
        viewport,
        decorations,
      }),
    );
  }

  /** Redraw only the caret/selection overlay (just the affected page canvases —
   *  used for caret blink, drag preview, selection-only changes). */
  paintOverlay(overlay: Overlay): void {
    if (!this.resolved) return;
    this.lastOverlay = normalizeOverlay(overlay);
    this.painter.paintOverlay({
      caret: this.lastOverlay.caret,
      selection: this.lastOverlay.selection,
    });
  }

  /** Set the zoom factor (1 = 100%) and repaint content at the new scale. */
  setZoom(zoom: number): void {
    this.zoomFactor = zoom;
    // Zoom rescales the stack, so its offset within the scroll content shifts.
    this.invalidateViewportMetrics();
    this.paintContent();
  }

  /** The current zoom factor. */
  getZoom(): number {
    return this.zoomFactor;
  }

  /** The inter-page gap in layout px (multiply by zoom for canvas px). */
  getPageGap(): number {
    return this.pageGapPx;
  }

  /**
   * Full-resolution snapshots of every page, in order. The live canvas is
   * virtualized (only visible pages exist), so this renders **every** page
   * with a throwaway painter, untouched by the live view. `width`/`height`
   * are CSS px (layout px at zoom 1); the PNG bitmap itself is
   * devicePixelRatio-scaled for crispness.
   */
  async pageSnapshots(): Promise<
    { png: string; width: number; height: number }[]
  > {
    const layout = this.resolved;
    if (!layout) return [];
    const holder = document.createElement('div');
    holder.style.cssText =
      'position:absolute;left:-99999px;top:0;pointer-events:none;';
    document.body.appendChild(holder);
    try {
      // No viewport → the painter mounts a canvas for every page at full size.
      const painter = new CanvasPainter(holder, this.painterDeps);
      painter.paint(layout, { zoom: 1 });
      // A fresh painter's image cache is empty; without this wait every
      // picture serializes as a blank (the repaint its onload triggers
      // would land on a canvas we already threw away).
      await painter.whenImagesSettled();
      const canvases = Array.from(holder.querySelectorAll('canvas')).sort(
        (a, b) =>
          parseFloat(a.style.top || '0') - parseFloat(b.style.top || '0'),
      );
      return canvases.map((c) => ({
        png: c.toDataURL('image/png'),
        width: parseFloat(c.style.width) || c.width,
        height: parseFloat(c.style.height) || c.height,
      }));
    } finally {
      holder.remove();
    }
  }

  /**
   * Snapshot of ONE page (0-based), same contract as `pageSnapshots` but
   * without paying for the whole document — the throwaway painter gets a
   * viewport clamped to that page's band, so on a 300-page file a feedback
   * screenshot renders one page, not three hundred. The painter mounts a
   * margin's worth of neighbours too; the target is picked back out by its
   * stack offset.
   */
  async pageSnapshot(
    index: number,
  ): Promise<{ png: string; width: number; height: number } | null> {
    const layout = this.resolved;
    const page = layout?.pages[index];
    if (!layout || !page) return null;
    let top = 0;
    for (let i = 0; i < index; i++)
      top += layout.pages[i].height + this.pageGapPx;
    const holder = document.createElement('div');
    holder.style.cssText =
      'position:absolute;left:-99999px;top:0;pointer-events:none;';
    document.body.appendChild(holder);
    try {
      // The gap must match the top computation above — the painter's own
      // default (24) may differ from this core's configured gap.
      const painter = new CanvasPainter(holder, this.painterDeps);
      painter.paint(layout, {
        zoom: 1,
        pageGap: this.pageGapPx,
        viewport: { top, height: page.height },
      });
      // Fresh painter, empty image cache — wait for pictures (see
      // pageSnapshots above) or they serialize as blanks.
      await painter.whenImagesSettled();
      const target = Array.from(holder.querySelectorAll('canvas')).find(
        (c) => Math.abs(parseFloat(c.style.top || '0') - top) < 1,
      );
      if (!target) return null;
      return {
        png: target.toDataURL('image/png'),
        width: parseFloat(target.style.width) || target.width,
        height: parseFloat(target.style.height) || target.height,
      };
    } finally {
      holder.remove();
    }
  }

  /**
   * A picture of part of the document: one band per page `rects` touch
   * (their bounding box plus `pad`), stacked with a thin grey seam, the
   * rects themselves tinted — filled for text, outlined for an object.
   * Rendered off screen like `pageSnapshot`, so pages scrolled out of view
   * come out whole. The long side is capped at `maxSide` px; a PNG over
   * `maxBytes` is re-encoded as JPEG. Null when nothing can be cut.
   */
  async regionSnapshot(
    rects: readonly SelectionRect[],
    opts: {
      pad?: number;
      maxSide?: number;
      maxBytes?: number;
      mark?: 'fill' | 'outline';
    } = {},
  ): Promise<{ blob: Blob; width: number; height: number } | null> {
    const layout = this.resolved;
    if (!layout) return null;
    const pieces = planSnapshot(
      rects,
      (i) => {
        const p = layout.pages[i];
        return p ? { width: p.width, height: p.height } : null;
      },
      opts.pad ?? 12,
    );
    if (!pieces.length) return null;
    const first = pieces[0].pageIndex;
    const last = pieces[pieces.length - 1].pageIndex;
    const tops: number[] = [];
    let acc = 0;
    for (let i = 0; i <= last; i++) {
      tops.push(acc);
      acc += layout.pages[i].height + this.pageGapPx;
    }
    const holder = document.createElement('div');
    holder.style.cssText =
      'position:absolute;left:-99999px;top:0;pointer-events:none;';
    document.body.appendChild(holder);
    try {
      const painter = new CanvasPainter(holder, this.painterDeps);
      painter.paint(layout, {
        zoom: 1,
        pageGap: this.pageGapPx,
        viewport: {
          top: tops[first],
          height: tops[last] + layout.pages[last].height - tops[first],
        },
      });
      await painter.whenImagesSettled();
      const canvases = Array.from(holder.querySelectorAll('canvas'));
      const sources = pieces.map((piece) => {
        const top = tops[piece.pageIndex];
        const canvas = canvases.find(
          (c) => Math.abs(parseFloat(c.style.top || '0') - top) < 1,
        );
        const cssWidth = layout.pages[piece.pageIndex].width;
        return canvas ? { canvas, density: canvas.width / cssWidth } : null;
      });
      if (sources.some((s) => s === null)) return null;
      const SEAM = 8;
      const width = Math.max(...pieces.map((p) => p.crop.width));
      const height =
        pieces.reduce((h, p) => h + p.crop.height, 0) +
        SEAM * (pieces.length - 1);
      const natural = Math.min(...sources.map((s) => s!.density));
      const scale = fitScale(width, height, opts.maxSide ?? 1200, natural);
      const out = document.createElement('canvas');
      out.width = Math.max(1, Math.round(width * scale));
      out.height = Math.max(1, Math.round(height * scale));
      const ctx = out.getContext('2d');
      if (!ctx) return null;
      ctx.fillStyle = '#e4e4e7';
      ctx.fillRect(0, 0, out.width, out.height);
      let y = 0;
      pieces.forEach((piece, i) => {
        const { canvas, density } = sources[i]!;
        const c = piece.crop;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, y * scale, c.width * scale, c.height * scale);
        ctx.drawImage(
          canvas,
          c.x * density,
          c.y * density,
          c.width * density,
          c.height * density,
          0,
          y * scale,
          c.width * scale,
          c.height * scale,
        );
        for (const m of piece.marks) {
          const x0 = m.x * scale;
          const y0 = (y + m.y) * scale;
          if (opts.mark === 'outline') {
            ctx.strokeStyle = 'rgba(59, 130, 246, 0.6)';
            ctx.lineWidth = Math.max(2, 3 * scale);
            ctx.strokeRect(x0, y0, m.width * scale, m.height * scale);
          } else {
            ctx.fillStyle = 'rgba(59, 130, 246, 0.2)';
            ctx.fillRect(x0, y0, m.width * scale, m.height * scale);
          }
        }
        y += c.height + SEAM;
      });
      const encode = (type: string, quality?: number) =>
        new Promise<Blob | null>((resolve) =>
          out.toBlob(resolve, type, quality),
        );
      const maxBytes = opts.maxBytes ?? 300_000;
      let blob = await encode('image/png');
      // Text crops stay small as PNG; a picture-heavy one is re-encoded.
      for (const q of [0.85, 0.7, 0.55]) {
        if (!blob || blob.size <= maxBytes) break;
        blob = await encode('image/jpeg', q);
      }
      return blob ? { blob, width: out.width, height: out.height } : null;
    } finally {
      holder.remove();
    }
  }

  /** Print the whole document — one page snapshot per sheet via a hidden
   *  iframe (clean pagination). Hosts whose webview lacks `window.print()`
   *  (WKWebView) print through their own channel instead — see the editor's
   *  `printFallback` option. */
  async print(): Promise<void> {
    const sources = (await this.pageSnapshots()).map((p) => p.png);
    await printImages(sources);
  }

  /** Gather decorations from the provider and resolve each doc range to
   *  page-local rects the painter can fill directly. */
  private collectDecorations(): PaintDecoration[] {
    if (!this.resolved || !this.decorationProvider) return [];
    const out: PaintDecoration[] = [];
    for (const d of this.decorationProvider()) {
      const rects = selectionRects(
        this.resolved,
        d.from,
        d.to,
        this.measureText,
      );
      if (rects.length) out.push({ rects, kind: d.kind, color: d.color });
    }
    return out;
  }

  // ── Geometry queries ────────────────────────────────────────────────

  /** Caret geometry at a doc position (page-local), or null. */
  caretRect(pos: number): CaretRect | null {
    if (!this.resolved) return null;
    return perf.span('caretRect', () =>
      caretRect(this.resolved!, pos, this.measureText),
    );
  }

  /** Selection highlight rects for a doc range (page-local). */
  selectionRects(from: number, to: number): SelectionRect[] {
    if (!this.resolved) return [];
    return perf.span('selectionRects', () =>
      selectionRects(this.resolved!, from, to, this.measureText),
    );
  }

  /** The doc position one line above/below `head` at horizontal `x`, or null. */
  verticalCaret(head: number, dir: -1 | 1, x: number): number | null {
    return this.resolved
      ? verticalCaret(this.resolved, head, dir, x, this.measureText)
      : null;
  }

  /** Map client (viewport) coords to a page-local point, or null. */
  clientToPage(clientX: number, clientY: number): PagePoint | null {
    // Page canvases have pointer-events:none, so events land on the container;
    // map client coords to container-relative CSS px (offsetX/Y would be
    // relative to whichever child the pointer happens to be over).
    const rect = this.stack.getBoundingClientRect();
    return this.painter.canvasToPage(clientX - rect.left, clientY - rect.top);
  }

  /** The doc position under a page-local point, or null. */
  /** Whether a page-local point lands on a drawn character. */
  glyphAtPoint(point: PagePoint): boolean {
    return this.resolved
      ? glyphAtPoint(this.resolved, point, this.measureText)
      : false;
  }

  posAtPoint(point: PagePoint): number | null {
    return this.resolved
      ? hitTest(this.resolved, point, this.measureText)
      : null;
  }

  /** The doc position under a pointer/mouse event, or null. */
  posAtEvent(ev: { clientX: number; clientY: number }): number | null {
    const pt = this.clientToPage(ev.clientX, ev.clientY);
    return pt ? this.posAtPoint(pt) : null;
  }

  /** Map a page-local point to container (canvas-stack) coordinates, or null. */
  pageToCanvas(p: PagePoint): { x: number; y: number } | null {
    return this.painter.pageToCanvas(p);
  }

  /** Scroll the viewport so the caret at `pos` sits `topMargin` px from the top. */
  scrollToPos(pos: number, topMargin = 80): void {
    const cr = this.caretRect(pos);
    const pt =
      cr &&
      this.painter.pageToCanvas({ pageIndex: cr.pageIndex, x: cr.x, y: cr.y });
    if (pt && this.viewport) {
      this.viewport.scrollTop = Math.max(0, pt.y - topMargin);
      // Keep the scroll cache in step with a programmatic scroll (the scroll
      // event that would refresh it fires only asynchronously).
      this.lastScrollTop = this.viewport.scrollTop;
    }
  }

  /**
   * The viewport's window onto the page stack, in container CSS px.
   *
   * `top` is the scroll offset of the viewport within the stack; measured
   * directly it is `wrapRect.top − stackRect.top`, but `getBoundingClientRect`
   * on the (page-tall) stack forces a full synchronous reflow — and this runs on
   * every scroll frame, so on a large document it dominated scroll latency.
   *
   * That expression is exactly `wrap.scrollTop + C`, where `C` (the stack's
   * fixed offset within the scroll content) is constant while scrolling. We
   * measure `C` and the viewport height once, cache them, and thereafter read
   * only `wrap.scrollTop` (a cheap scroll-position read) per frame. The cache is
   * invalidated on resize/zoom, where the offset can actually change.
   */
  private currentViewport(): { top: number; height: number } | undefined {
    const wrap = this.viewport;
    if (!wrap) return undefined;
    // A zero-height cache is a measurement taken while the viewport wasn't
    // laid out yet (display:none host, pre-load flex settling) — with it, the
    // mount window shrinks to the margins around the top edge and scrolling
    // reveals unmounted pages as void. Degenerate → drop and re-measure; if
    // the element is GENUINELY zero-height right now, the fresh measure says
    // so and we harmlessly re-measure again next call.
    if (this.viewportMetrics?.height === 0) this.viewportMetrics = null;
    if (!this.viewportMetrics) {
      // Rare path (first paint / resize / load): read live geometry once and
      // sync the scroll cache, so the constant offset is measured consistently.
      const wrapRect = wrap.getBoundingClientRect();
      const stackRect = this.stack.getBoundingClientRect();
      this.lastScrollTop = wrap.scrollTop;
      this.viewportMetrics = {
        offset: wrapRect.top - stackRect.top - this.lastScrollTop,
        height: wrap.clientHeight,
      };
    }
    return {
      top: this.lastScrollTop + this.viewportMetrics.offset,
      height: this.viewportMetrics.height,
    };
  }

  /** Drop the cached viewport geometry so the next paint re-measures it (after
   *  a resize/zoom/load where the stack's offset or viewport height can shift).
   *  Arrow so it can bind directly as a `resize` listener. */
  private invalidateViewportMetrics = (): void => {
    this.viewportMetrics = null;
  };

  // ── Lifecycle ───────────────────────────────────────────────────────

  /** Subscribe to late-font relayouts (page geometry changed → recompute any
   *  caret/selection rects you hold). Returns an unsubscribe fn. */
  onFontsReloaded(cb: () => void): () => void {
    this.fontsListeners.add(cb);
    return () => this.fontsListeners.delete(cb);
  }

  destroy(): void {
    if (this.scrollRaf != null) cancelAnimationFrame(this.scrollRaf);
    this.scrollRaf = null;
    if (this.fontRelayoutTimer != null) clearTimeout(this.fontRelayoutTimer);
    this.fontRelayoutTimer = null;
    this.viewport?.removeEventListener('scroll', this.onScroll);
    window.removeEventListener('resize', this.invalidateViewportMetrics);
    document.fonts?.removeEventListener?.('loadingdone', this.onFontsLoaded);
    this.fontsListeners.clear();
    this.a11y?.destroy();
  }

  /** Repaint newly visible pages while scrolling (rAF-throttled). */
  private onScroll = (): void => {
    // Read the scroll offset HERE, in the scroll event, and cache it. The event
    // fires from the compositor with the position already known, so the read is
    // cheap; reading it later inside the rAF paint would force a full reflow of
    // the page-tall stack (a canvas mounted on the prior frame left layout
    // dirty). currentViewport consumes this cache instead of touching the DOM.
    if (this.viewport)
      this.lastScrollTop = perf.span(
        'onScroll.read',
        () => this.viewport!.scrollTop,
      );
    if (this.scrollRaf != null) return;
    this.scrollRaf = requestAnimationFrame(() => {
      this.scrollRaf = null;
      this.paintContent();
      // Anchored host UI lives inside the scroll content → it scrolls natively;
      // no per-scroll repositioning needed.
    });
  };

  private onFontsLoaded = (ev: Event): void => {
    if (!this.doc) return;
    // Only faces the document actually uses invalidate measurements — UI
    // fonts and unused variants must not each trigger a full re-layout.
    // (Families set at loadDocx; a family added by later edits isn't tracked
    // yet — neither is its ensureFontsLoaded, a pre-existing gap.)
    const faces = (ev as { fontfaces?: { family: string }[] }).fontfaces ?? [];
    if (
      faces.length > 0 &&
      !faces.some((f) => this.docFamilies.has(normalizeFamily(f.family)))
    ) {
      return;
    }
    // Coalesce the burst: one re-layout after the last batch settles.
    if (this.fontRelayoutTimer != null) clearTimeout(this.fontRelayoutTimer);
    this.fontRelayoutTimer = setTimeout(() => {
      this.fontRelayoutTimer = null;
      if (!this.doc) return;
      this.layoutCache = createLayoutCache();
      this.layoutDoc(this.doc);
      this.paintContent(); // repaint content with the last overlay (rects may shift)
      // Subscribers (e.g. the editor) recompute caret/selection against the
      // new layout and repaint the overlay precisely.
      for (const cb of this.fontsListeners) cb();
    }, 150);
  };
}

/** Coalesce a partial overlay into a fully-specified one. */
function normalizeOverlay(overlay: Overlay): Required<Overlay> {
  return { caret: overlay.caret ?? null, selection: overlay.selection ?? [] };
}

/** Print page images (one per sheet) via a hidden same-origin iframe. */
function printImages(sources: string[]): Promise<void> {
  return new Promise((resolve) => {
    if (sources.length === 0) {
      resolve();
      return;
    }
    const iframe = document.createElement('iframe');
    iframe.setAttribute('aria-hidden', 'true');
    iframe.style.cssText =
      'position:fixed;right:0;bottom:0;width:0;height:0;border:0;';
    document.body.appendChild(iframe);
    const cw = iframe.contentWindow;
    const doc = iframe.contentDocument;
    if (!cw || !doc) {
      iframe.remove();
      resolve();
      return;
    }
    const body = sources.map((s) => `<img src="${s}" alt="" />`).join('');
    doc.open();
    doc.write(
      '<!doctype html><html><head><meta charset="utf-8"><style>' +
        '@page{margin:0}html,body{margin:0;padding:0}' +
        'img{display:block;width:100%;break-after:page;page-break-after:always}' +
        'img:last-child{break-after:auto;page-break-after:auto}' +
        `</style></head><body>${body}</body></html>`,
    );
    doc.close();
    let settled = false;
    const finish = () => {
      if (settled) return;
      settled = true;
      cw.focus();
      cw.print();
      // Leave the frame up briefly so the print job can spool before teardown.
      setTimeout(() => iframe.remove(), 1000);
      resolve();
    };
    const pending = Array.from(doc.images).filter((im) => !im.complete);
    if (pending.length === 0) {
      finish();
      return;
    }
    let left = pending.length;
    const onOne = () => {
      if (--left === 0) finish();
    };
    for (const im of pending) {
      im.addEventListener('load', onOne);
      im.addEventListener('error', onOne);
    }
    // Safety net if an image never fires (resolve + print what loaded).
    setTimeout(finish, 4000);
  });
}

/** Font-family names as `document.fonts` reports them: unquoted, lowercase. */
function normalizeFamily(family: string): string {
  return family
    .replace(/^["']|["']$/g, '')
    .trim()
    .toLowerCase();
}

/** `families` plus the font-table substitutes any of them may be drawn in —
 *  loaded up front with the rest, and a late arrival relays out like one. */
function withSubstitutes(
  families: string[],
  subs: FontSubstitutes | null,
): string[] {
  if (!subs) return families;
  const out = new Set(families);
  const byName = new Map(
    Object.entries(subs).map(([name, s]) => [name.toLowerCase(), s]),
  );
  for (const family of families) {
    const sub = byName.get(family.toLowerCase());
    if (sub) for (const c of substituteCandidates(sub)) out.add(c);
  }
  return [...out];
}

/** Every address the given documents link a picture to, text boxes and drawn
 *  groups included (their content rides the node as plain data). */
export function collectExternalImages(
  ...docs: (ProseMirrorNode | undefined)[]
): string[] {
  const found = new Set<string>();
  const walk = (value: unknown): void => {
    if (!value || typeof value !== 'object') return;
    for (const [key, v] of Object.entries(value)) {
      if (key === 'src' && typeof v === 'string') {
        if (isExternalImage(v)) found.add(v);
      } else walk(v);
    }
  };
  for (const doc of docs)
    doc?.descendants((node) => {
      if (node.type.name !== 'image') return;
      const { src, vector, textbox, frames } = node.attrs;
      walk({ src, vector, textbox, frames });
    });
  return [...found];
}

/** Every fontFamily mark in the given documents, plus the engine default. */
export function collectFontFamilies(
  ...docs: (ProseMirrorNode | undefined)[]
): string[] {
  const families = new Set<string>(['Arial']);
  for (const doc of docs) {
    doc?.descendants((node) => {
      for (const mark of node.marks) {
        if (mark.type.name === 'fontFamily' && mark.attrs['family']) {
          families.add(String(mark.attrs['family']));
        }
      }
    });
  }
  return [...families];
}
