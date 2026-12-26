/**
 * Pagination engine for creating a PDF.js-style paginated view from HTML output.
 *
 * This module provides client-side pagination that measures rendered content
 * and flows it across fixed-size page containers based on document dimensions.
 */

import { formatPageNumber } from "./page-number-format.js";
import { alignBaselinesToWord, alignExactLineBaselines, applyUnroundedNormalLineHeights, insetClipBounds, isMixedLineMetric, prepareMixedLineHeights, preserveExactLineInk } from "./line-metrics.js";
import {
  DEFAULT_MARGIN,
  DEFAULT_PAGE_HEIGHT,
  DEFAULT_PAGE_WIDTH,
  parseSectionDimensions,
  ptToPx,
  pxToPt,
  resolvePageBands,
} from "./page-geometry.js";
import type { PageBands, PageDimensions } from "./page-geometry.js";
import { EXACT_ROW_CELL } from "./exact-row-text.js";
import { omitPaintedBorderSide, PAINT as PAINTED_BORDER } from "./paragraph-borders.js";
import {
  layoutMarkupBalloons,
  marginNoteRegistry,
  readMarkupBalloonComments,
  scopeMarkupBalloons,
  MARKUP_MODES,
  type MarkupBalloonComment,
  type MarkupBalloonResult,
  type MarkupMode,
} from "./markup-balloons.js";
import { BalloonAppendix } from "./balloon-appendix.js";
import { isFitTextInlineBox, prepareSectionTextWidths } from "./word-text.js";
import { drawPageBorders } from "./page-borders.js";
import { resolveDocumentTabs, resolveTabStops, tabbedParagraph, tabbedParagraphs, unresolvedTabs } from "./tab-stops.js";
import { flowAroundDrawings, wrapsText, type DrawingFlow } from "./wrapped-drawings.js";

export type { PageBands, PageDimensions } from "./page-geometry.js";

/**
 * A continuous section can share paper dimensions while changing its text margins.
 * The existing page retains its vertical geometry; new pages adopt the new section.
 */
function samePageBox(a: PageDimensions, b: PageDimensions): boolean {
  return (
    a.pageWidth === b.pageWidth &&
    a.pageHeight === b.pageHeight
  );
}

/**
 * Headers and footers for a specific section.
 */
export interface SectionHeaderFooter {
  /** Default header (used for odd pages or all pages) */
  headerDefault?: HTMLElement;
  /** First page header */
  headerFirst?: HTMLElement;
  /** Even page header */
  headerEven?: HTMLElement;
  /** Default footer (used for odd pages or all pages) */
  footerDefault?: HTMLElement;
  /** First page footer */
  footerFirst?: HTMLElement;
  /** Even page footer */
  footerEven?: HTMLElement;

  // Pre-measured heights (populated during registry parsing for lazy-loading compatibility)
  /** Measured height of default header in points */
  headerDefaultHeight?: number;
  /** Measured height of first page header in points */
  headerFirstHeight?: number;
  /** Measured height of even page header in points */
  headerEvenHeight?: number;
  /** Measured height of default footer in points */
  footerDefaultHeight?: number;
  /** Measured height of first page footer in points */
  footerFirstHeight?: number;
  /** Measured height of even page footer in points */
  footerEvenHeight?: number;
}

/**
 * Registry of headers and footers by section index.
 */
export type HeaderFooterRegistry = Map<number, SectionHeaderFooter>;

interface StyleReferenceSource {
  id: string;
  style: string;
  text: string;
}

type RunningStyleContext = Map<string, { first: StyleReferenceSource; last: StyleReferenceSource }>;

interface PreparedRunningStories {
  header?: HTMLElement;
  footer?: HTMLElement;
  headerHeight: number;
  footerHeight: number;
}

interface TextLine { node: Node; offset: number; row: number; width: number; first: number }
type FrameExclusion = { top: number; bottom: number; left: number; right: number };

/**
 * A measured content block with metadata for pagination decisions.
 */
export interface MeasuredBlock {
  /** The DOM element */
  element: HTMLElement;
  /** Section whose body owns this block after a continuous section transition. */
  sectionIndex: number;
  /** Measured height in points (content + padding + border, excluding margins) */
  heightPt: number;
  /**
   * Extra leading in points that an auto line-spacing multiple adds below the last line's text.
   * Word lets it run past the bottom margin (issue #1571), so the block fits by `heightPt` less this.
   */
  trailingLeadingPt?: number;
  /** Inline frame paint's furthest bottom from this block's top, independent of its flow height. */
  frameExtentPt?: number;
  /** Extra source-flow gap imposed by preceding floats, after ordinary margin collapse. */
  clearancePt?: number;
  /** Top margin in points */
  marginTopPt: number;
  /** Bottom margin in points */
  marginBottomPt: number;
  /** Whether to keep this block with the next one */
  keepWithNext: boolean;
  /** Whether to keep all lines of this block together */
  keepLines: boolean;
  /** A fresh-page attempt could not honor this paragraph's keep-lines constraint. */
  relaxedKeepLines?: boolean;
  /** An oversized body paragraph could not honor keep-with-next on a fresh page. */
  relaxedKeepWithNext?: boolean;
  /** Whether to force a page break before this block */
  pageBreakBefore: boolean;
  /** Whether this is a page break marker */
  isPageBreak: boolean;
  /** Whether the block's top margin is Word paragraph space-before; see `hasParagraphSpacing` */
  isWordParagraph?: boolean;
}

/**
 * Information about a rendered page.
 */
export interface PageInfo {
  /** 1-based page number */
  pageNumber: number;
  /** Section index this page belongs to */
  sectionIndex: number;
  /** Page dimensions */
  dimensions: PageDimensions;
  /** The page container element */
  element: HTMLElement;
}

/** The balloon layout's result, with the pages its appendix added after the last (if any). */
export type MarkupBalloonLayout = MarkupBalloonResult & { appendedPages: PageInfo[] };

/**
 * Result of pagination operation.
 */
export interface PaginationResult {
  /** Total number of pages */
  totalPages: number;
  /** Array of page information */
  pages: PageInfo[];
  /** Present only when the caller supplied an exact layoutToken. */
  pageMap?: PageMap;
}

export type PageMapMode = "paginated" | "continuous";
export type PageMapAvailability = "available" | "unavailable";
export type PageMapStory = "body" | "header" | "footer" | "footnote" | "endnote" | "comment";

export interface PageMapRect {
  /** Page-relative points, independent of viewer zoom/transform. */
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PageMapPage {
  pageNumber: number;
  pageInSection: number;
  width: number;
  height: number;
  sectionIndex?: number;
  pageName: string;
}

export interface PageMapFragment {
  fragmentId: string;
  /** Canonical collision-safe `kind:scope:unid`, never the bare editor Unid. */
  anchorId: string;
  fragmentIndex: number;
  pageNumber: number;
  geometry: PageMapRect;
  story: PageMapStory;
  /** Table-cell ownership is orthogonal to story (e.g. a body or footnote table cell). */
  inTableCell: boolean;
}

/** Versioned portable layout contract consumed by DocxSession and remote agent surfaces. */
export interface PageMap {
  schemaVersion: 1;
  mode: PageMapMode;
  availability: PageMapAvailability;
  documentVersion: number;
  rendererFingerprint: string;
  pages: PageMapPage[];
  fragments: PageMapFragment[];
}

/** Explicit no-pages contract for a continuous viewer. It never estimates page numbers. */
export function createUnavailablePageMap(
  documentVersion: number,
  rendererFingerprint: string,
  mode: "continuous" = "continuous",
): PageMap {
  if (!rendererFingerprint) throw new Error("rendererFingerprint must be non-empty");
  return {
    schemaVersion: 1,
    mode,
    availability: "unavailable",
    documentVersion,
    rendererFingerprint,
    pages: [],
    fragments: [],
  };
}

export interface PageCitationNavigation {
  navigated: boolean;
  target?: HTMLElement;
  pageNumber?: number;
  fragmentId?: string;
  unavailableReason?: "citation_unavailable" | "fragment_not_found";
}

interface PageCitationHighlightState {
  target: HTMLElement;
  highlightClass?: string;
  addedClass?: boolean;
  inlineStyles?: Array<{ name: string; value: string; priority: string }>;
}

const activePageCitationHighlights = new WeakMap<ParentNode, PageCitationHighlightState>();

/** Remove the citation highlight previously applied within this paginated root. */
export function clearPageCitationHighlight(root: ParentNode): void {
  const active = activePageCitationHighlights.get(root);
  if (!active) return;
  if (active.highlightClass && active.addedClass) {
    active.target.classList.remove(active.highlightClass);
  }
  for (const style of active.inlineStyles ?? []) {
    if (style.value) {
      active.target.style.setProperty(style.name, style.value, style.priority);
    } else {
      active.target.style.removeProperty(style.name);
    }
  }
  activePageCitationHighlights.delete(root);
}

/**
 * Navigate an exact citation over an already-paginated DOM. The page-qualified fragment id is
 * authoritative; page + canonical source identity is a compatibility fallback for older v1 DOMs.
 */
export function navigateToPageCitation(
  root: ParentNode,
  citation: {
    availability: PageMapAvailability;
    anchorId: string;
    fragments: Array<{ fragmentId: string; pageNumber: number }>;
  },
  options: {
    highlightClass?: string;
    /** Apply a visible inline highlight when no class is supplied. Default true. */
    highlight?: boolean;
    behavior?: ScrollBehavior;
    block?: ScrollLogicalPosition;
  } = {},
): PageCitationNavigation {
  clearPageCitationHighlight(root);
  if (citation.availability !== "available" || citation.fragments.length === 0) {
    return { navigated: false, unavailableReason: "citation_unavailable" };
  }

  const byAttribute = (name: string, value: string, within: ParentNode = root): HTMLElement | null => {
    for (const node of Array.from(within.querySelectorAll<HTMLElement>(`[${name}]`))) {
      if (node.getAttribute(name) === value) return node;
    }
    return null;
  };

  const fragment = citation.fragments[0];
  let target = byAttribute("data-page-fragment-id", fragment.fragmentId);
  if (!target) {
    const page = byAttribute("data-page-number", String(fragment.pageNumber));
    if (page) target = byAttribute("data-source-anchor-id", citation.anchorId, page) ?? page;
  }
  if (!target) {
    return {
      navigated: false,
      pageNumber: fragment.pageNumber,
      fragmentId: fragment.fragmentId,
      unavailableReason: "fragment_not_found",
    };
  }

  if (options.highlightClass) {
    const addedClass = !target.classList.contains(options.highlightClass);
    target.classList.add(options.highlightClass);
    activePageCitationHighlights.set(root, {
      target,
      highlightClass: options.highlightClass,
      addedClass,
    });
  } else if (options.highlight !== false) {
    const names = ["outline", "outline-offset", "background-color"];
    const inlineStyles = names.map((name) => ({
      name,
      value: target.style.getPropertyValue(name),
      priority: target.style.getPropertyPriority(name),
    }));
    target.style.setProperty("outline", "3px solid #f4b400", "important");
    target.style.setProperty("outline-offset", "2px", "important");
    target.style.setProperty("background-color", "rgba(255, 235, 59, .18)", "important");
    activePageCitationHighlights.set(root, { target, inlineStyles });
  }
  target.scrollIntoView({
    behavior: options.behavior ?? "smooth",
    block: options.block ?? "center",
  });
  return {
    navigated: true,
    target,
    pageNumber: fragment.pageNumber,
    fragmentId: fragment.fragmentId,
  };
}

/**
 * Options for the pagination engine.
 */
export interface PaginationOptions {
  /** Scale factor for rendering (1.0 = 100%). Default: 1 */
  scale?: number;
  /** CSS class prefix used in the HTML. Default: "page-" */
  cssPrefix?: string;
  /** Whether to show page numbers. Default: true */
  showPageNumbers?: boolean;
  /** Gap between pages in pixels. Default: 20 */
  pageGap?: number;
  /**
   * Comment placement: physical margin for PaginationEngine, outside for paginateHtml, or
   * "balloons" for Word's All Markup print (issue #1300, markup-balloons.ts): pages shrink beside
   * a markup area holding comments and, with Word-presentation HTML, formatting changes. As with
   * "outside", comments then have no PageMap citations.
   */
  commentColumnPlacement?: "margin" | "outside" | "balloons";
  /** Physical-margin overflow: scroll in viewers (default), or append complete threads for print. */
  commentOverflow?: "scroll" | "appendix";
  /**
   * Under "balloons", what becomes of the rest of a comment whose balloon is cut short to fit beside
   * its page. "truncate" (the default) prints it nowhere, as Word's Save as PDF does. "appendix"
   * numbers each cut comment's box and prints the comments in full on pages added after the last,
   * as Word's Print to PDF does; those pages join the result and the PageMap.
   */
  balloonOverflow?: "truncate" | "appendix";
  /**
   * Under "balloons", Word's balloon setting that decides what they hold. "mixed" (the default) is
   * Word's own default, "Show Only Comments and Formatting in Balloons". "inline" is "Show All
   * Revisions Inline": comments only, so a document whose only markup is formatting changes prints
   * at full size, the changes keeping their change bars.
   */
  markupMode?: MarkupMode;
  /** Outside comment-column width in points. Default: 144 (2 inches). */
  commentColumnWidthPt?: number;
  /** Gap between the page and an outside comment column, in points. Default: 12. */
  commentColumnGapPt?: number;
  /**
   * Whether ordinary paragraphs may be fragmented across page boundaries.
   * Defaults to false for direct PaginationEngine callers; read-only viewer
   * entry points opt in explicitly.
   */
  fragmentParagraphs?: boolean;
  /**
   * Put each line's glyphs on Word's baseline once the pages are laid out (issue #942), moving
   * them with relative positioning so no line box changes. Defaults to false for direct
   * PaginationEngine callers; the read-only viewer entry points opt in. An editable surface
   * keeps it off (typed text would land in unmoved boxes), and the standalone export runs the
   * same pass itself after its clipping check.
   */
  alignBaselinesToWord?: boolean;
  /** Cooperative checkpoint for bounded non-yielding browser layout work. */
  checkCancellation?: () => void;
  /**
   * Skip fragment-identity stamping at the end of paginate(). Callers that mutate the page tree
   * afterwards (running-story placement) and then call normalizePageMapFragmentIdentities() would
   * otherwise pay the whole forced-layout pass twice and discard the first result. Default: false.
   */
  deferFragmentIdentities?: boolean;
  /**
   * Skip the "balloons" layout at the end of paginate(); the caller runs layoutMarkupBalloons()
   * itself once it has finished changing the page tree (the standalone export). Default: false.
   * Pages the balloon appendix adds then arrive only in that call's `appendedPages`; they are not
   * in the result paginate() returned, and a PageMap must be materialized after it.
   */
  deferMarkupBalloons?: boolean;
  /**
   * Points to withhold from the body height available to specific physical pages (1-based page
   * number → pt). Only the fitting budget shrinks; the page's rendered bands do not move. The
   * standalone export uses it for its bounded corrective pass: when a finished page still clips
   * its body — its layout ran a few points past what the placement model predicted — the export
   * lays the document out again from pristine HTML with that page's budget reduced by the
   * overflow, so the offending block moves or splits onto the next page (issue #848).
   */
  bodyBudgetReductionsPt?: Readonly<Record<number, number>>;
  /**
   * Incremental admission check invoked immediately before each physical page is allocated.
   * Export callers use this to enforce `finalPages` without constructing an over-limit DOM first.
   */
  checkPageCount?: (prospectivePageCount: number) => void;
  /** @internal Export-only table layout, applied to each clone before its fit is measured. */
  prepareTableFragment?: (table: HTMLTableElement) => void;
  /** @internal Export text preparation after body tables have their final column widths. */
  prepareTableText?: (section: HTMLElement) => void;
  /** @internal Export text preparation inside a measured running-story band. */
  prepareStoryText?: (story: HTMLElement) => void;
  /** @internal Whether the export can paint a paragraph's words around the outline beside it. */
  followsOutline?: DrawingFlow['followsOutline'];
  /** Prepare attached note clones before measurement, splitting and final placement. */
  prepareFootnoteText?: (note: HTMLElement) => void;
  /** Exact invalidation tokens used to materialize an authoritative PageMap with the result. */
  layoutToken?: { documentVersion: number; rendererFingerprint: string };
}

// The share of the body band the note area (separator included) may take while body text remains.
// Word reference PDFs show none held back (issue #1178): a note takes everything below the line
// that cites it, and a carried note that does not end on a page takes that whole page. The 60% this
// used to be reserved room for body text that Word does not reserve.
// The band never takes body text already placed on the page, before or after the last body block
// (LibreOffice 25.8.7.3 keeps a twentieth of the band for the body once it is placed; Word does
// not, docs/ooxml_corner_cases.md).
const MAX_FOOTNOTE_AREA_RATIO = 1;
// Hidden measurement and final absolutely-positioned note bands differ by sub-pixel border/margin
// rounding in Chromium. Reserve a small physical-unit guard so the last baseline stays visible.
const FOOTNOTE_MEASUREMENT_GUARD_PT = 2;
/** Note-band space below which the paginator does not try to start a note on the citing page. */
const MIN_FOOTNOTE_START_PT = 20;
/** Objects that can stand beside or push text above their own paragraph. */
const MOVES_EARLIER_TEXT = "[data-docx-frame-clearance],[data-docx-anchor-exclusion]";
/** Content that stays on one line where the paginator sets a paragraph's lines itself. */
const UNBROKEN_LINE_CONTENT = "[data-field],[data-list-marker],a[data-comment-id]";
/** Internal provenance retained only while a note element waits between pages. */
const FOOTNOTE_SOURCE_POSITION_ATTR = "data-pagination-footnote-source-position";
/** The MathML vocabulary `WmlToHtmlConverter.Math.cs` emits; such an inline equation moves as one box. */
const CONVERTER_MATHML_ELEMENTS = /^m(ath|row|[ino]|text|space|frac|sqrt|root|sub|sup|subsup|multiscripts|prescripts|under|over|underover|table|tr|td|phantom|padded)$/;

/**
 * Pagination engine that converts HTML with pagination metadata
 * into a paginated view with fixed-size page containers.
 */
/**
 * Registry of footnotes by ID for per-page distribution.
 */
export type FootnoteRegistry = Map<string, HTMLElement>;

/**
 * Tracks footnote content that needs to continue on the next page.
 */
interface FootnoteContinuation {
  /** The footnote ID being continued */
  footnoteId: string;
  /** Canonical fn:* definition identity from the registry wrapper. */
  sourceAnchorId?: string;
  /** Remaining paragraphs/elements that didn't fit */
  remainingElements: HTMLElement[];
}

/**
 * Tracks a partial footnote that was split on a page.
 */
interface PartialFootnote {
  /** The footnote ID */
  footnoteId: string;
  /** Elements that fit on this page */
  fittingElements: HTMLElement[];
}

/** Existing page payload that a newly split note must fit beside. */
/** Answers {@link PaginationEngine.notesCanStartOnPage} has given for one page payload. */
interface NoteStartMemo {
  packedHeights: Map<string, number>;
  startsFrom: Map<string, number>;
  failsUpTo: Map<string, number>;
}

interface FootnotePackingContext {
  footnoteIds: readonly string[];
  continuation?: FootnoteContinuation | null;
  partialFootnotes?: readonly PartialFootnote[];
}

type ParagraphSplitAttempt =
  | { kind: "split"; head: HTMLElement; tail: HTMLElement }
  | { kind: "no-fit" }
  | { kind: "indivisible" };

interface ParagraphFragmentEndpoint {
  node: Node;
  offset: number;
  /** A hard line break becomes the page boundary, rather than an empty line on the tail. */
  consumeBreak?: boolean;
  /** UTF-16 offset in the paragraph's flattened text. */
  textOffset: number;
  /** Prefer a hard-break or atomic-field boundary over a text-node boundary. */
  priority: number;
}

/**
 * A section's `w:pgNumType`, as stamped on its wrapper by the converter. Both fields are optional
 * because both attributes are: an absent `start` means the section continues the previous section's
 * numbering, and an absent `format` means Word's default `1, 2, 3`.
 */
interface SectionPageNumbering {
  start?: number;
  format?: string;
}

/**
 * The top and bottom margins a block occupies in its parent's flow, in CSS px, AFTER CSS margin
 * collapsing through its first and last in-flow children (CSS 2.1 §8.3.1). getBoundingClientRect()
 * excludes such a collapsed-through margin, and getComputedStyle() reports only the element's own:
 * the converter wraps a table in an unstyled `div`, so the table's own top margin collapses
 * through the wrapper and occupies page height that neither of those reads accounted for. The
 * paginator's budget then fell a few pixels to a line short of the laid-out page, and the export
 * refused the clipped page (issue #848).
 *
 * A margin collapses with a parent's while the parent is an ordinary block box (display block or
 * list-item, overflow visible, not floated or absolutely positioned — anything else establishes
 * its own formatting context) with no border or padding on that side, the child is the parent's
 * first (last) in-flow block-level child, and no line content precedes (follows) it. For the
 * bottom edge the parent must also have an automatic height. Positive margins combine by maximum
 * and negative ones by minimum, as CSS collapses them.
 */
export function collapsedBlockMarginsPx(view: Window, element: HTMLElement): { topPx: number; bottomPx: number } {
  return {
    topPx: collapseMarginChain(view, element, "top"),
    bottomPx: collapseMarginChain(view, element, "bottom"),
  };
}

function collapseMarginChain(view: Window, element: HTMLElement, edge: "top" | "bottom"): number {
  const margins: number[] = [];
  let current: HTMLElement | null = element;
  while (current) {
    const style = view.getComputedStyle(current);
    margins.push(parseFloat(edge === "top" ? style.marginTop : style.marginBottom) || 0);
    current = collapsesThroughTo(view, current, style, edge);
  }
  const positive = Math.max(0, ...margins);
  const negative = Math.min(0, ...margins);
  return positive + negative;
}

/** The child whose `edge` margin collapses through `parent`'s, or null when none does. */
function collapsesThroughTo(
  view: Window,
  parent: HTMLElement,
  style: CSSStyleDeclaration,
  edge: "top" | "bottom",
): HTMLElement | null {
  const ordinaryBlock = (style.display === "block" || style.display === "list-item")
    && style.overflowX === "visible" && style.overflowY === "visible"
    && style.float === "none" && style.position !== "absolute" && style.position !== "fixed";
  if (!ordinaryBlock) return null;
  // Column boxes establish a formatting context: child margins stay inside the multicol
  // box and are already included in its measured height (CSS Multi-column Layout §2).
  if (style.columnCount !== "auto" || style.columnWidth !== "auto") return null;
  const border = parseFloat(edge === "top" ? style.borderTopWidth : style.borderBottomWidth) || 0;
  const padding = parseFloat(edge === "top" ? style.paddingTop : style.paddingBottom) || 0;
  if (border !== 0 || padding !== 0) return null;
  if (edge === "bottom" && parent.style.height !== "") return null;

  const nodes = Array.from(parent.childNodes);
  if (edge === "bottom") nodes.reverse();
  for (const node of nodes) {
    if (node.nodeType === Node.TEXT_NODE) {
      if ((node.textContent ?? "").trim() !== "") return null; // line content comes first
      continue;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) continue;
    const child = node as HTMLElement;
    const childStyle = view.getComputedStyle(child);
    if (childStyle.display === "none") continue;
    if (childStyle.position === "absolute" || childStyle.position === "fixed" || childStyle.float !== "none") continue;
    const blockLevel = childStyle.display === "block" || childStyle.display === "list-item"
      || childStyle.display === "table" || childStyle.display === "flow-root"
      || childStyle.display === "flex" || childStyle.display === "grid";
    return blockLevel ? child : null; // an inline-level child starts a line box
  }
  return null;
}

/** A page-space box in client coordinates: left/top inclusive, right/bottom exclusive. */
export interface VisibleBox {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

/**
 * Set by the paginator on floating content it promotes into the page box; the value lists its
 * original source ancestors' `data-source-anchor-id` values, separated by spaces. It survives into the
 * standalone export, whose offline re-verification measures through the same function.
 */
export const DRAWING_HOST_ATTRIBUTE = "data-docx-anchor-host";

/**
 * Set on a source-anchored element a floating drawing was promoted out of, so
 * {@link measureRenderedSource} looks up promoted drawings only for elements that have them.
 */
export const HOSTS_PROMOTED_DRAWING_ATTRIBUTE = "data-docx-hosts-promoted-drawing";

/**
 * Marks a block taller than its page that the paginator placed alone on a page. Word starts an
 * oversized exact row on a new page and clips at the paper edge; a footnote band retains its own
 * protected boundary (issue #1202).
 */
export const OVERSIZED_BLOCK_ATTRIBUTE = "data-pagination-oversized";

/** An oversized exact row responsible for this element's intentional vertical overflow. */
export function findOversizedExactRow(element: Element): HTMLTableRowElement | null {
  const block = element.closest(`[${OVERSIZED_BLOCK_ATTRIBUTE}]`);
  const body = block?.parentElement;
  if (!block || !body) return null;
  const height = body.getBoundingClientRect().height;
  // Column boxes are siblings of rows, but their height includes every row in their table.
  const columnTable = element.matches("colgroup, col") ? element.closest("table") : null;
  for (const clip of Array.from(block.querySelectorAll(EXACT_ROW_CELL))) {
    const row = clip.closest<HTMLTableRowElement>("tr");
    if (row && clip.getBoundingClientRect().height > height + 1
      && (row.contains(element) || element.contains(row) || columnTable?.contains(row))) return row;
  }
  return null;
}

/**
 * Whether the document itself clips `element` away whole: its layout box (`rect`) lies entirely
 * outside the exact-height row cell it sits in, as Word hides whatever an exact row cannot hold
 * (issue #1168). Such content renders nowhere, so it has no fragment and is not missing either.
 * Only that clip counts: the body band and the paginator's own clips also hide overflow, but there
 * a hidden source is content the layout lost, which PageMap completeness exists to catch.
 */
function clippedAwayByExactRow(element: HTMLElement, rect: DOMRect): boolean {
  if (!(rect.width > 0 && rect.height > 0)) {
    // A row whose exact height is no more than its borders and padding, its cells, and a table
    // made only of such rows have no height of their own: they show nothing, and the rows' clip
    // boxes have no height either. Only the element's own cells and rows count, not a nested
    // table's.
    const zeroHeightClip = (cell: Element) => {
      const clip = cell.querySelector(`:scope > ${EXACT_ROW_CELL}`);
      return clip !== null && !(clip.getBoundingClientRect().height > 0);
    };
    const zeroHeightRow = (row: HTMLTableRowElement) => {
      const cells = Array.from(row.cells);
      return cells.length > 0 && cells.some(zeroHeightClip);
    };
    if (element.localName === "tr") return zeroHeightRow(element as HTMLTableRowElement);
    if (element.localName === "td" || element.localName === "th") return zeroHeightClip(element);
    if (element.localName === "table") {
      const rows = Array.from((element as HTMLTableElement).rows);
      return rows.length > 0 && rows.every(zeroHeightRow);
    }
    return false;
  }
  // An exact row taller than its page is clipped where the page ends (issue #1202).
  const body = element.closest(`[${OVERSIZED_BLOCK_ATTRIBUTE}]`)?.parentElement;
  if (body && findOversizedExactRow(element)) {
    const boundary = body.style.overflowY === "visible" && body.parentElement
      ? body.parentElement.getBoundingClientRect().bottom : body.getBoundingClientRect().bottom;
    if (rect.top >= boundary) return true;
  }
  // Every enclosing exact row clips: a nested table's row can itself lie below its outer row.
  for (let clip = element.parentElement?.closest<HTMLElement>(EXACT_ROW_CELL); clip;
    clip = clip.parentElement?.closest<HTMLElement>(EXACT_ROW_CELL)) {
    const box = clip.getBoundingClientRect();
    if (rect.bottom <= box.top || rect.top >= box.bottom || rect.right <= box.left || rect.left >= box.right) return true;
  }
  return false;
}

/**
 * Whether `element` (layout box `rect`) lies wholly outside the last frame of a linked text-box
 * story that cannot hold the story, where Word hides it too (issue #1558).
 */
function hiddenPastLinkedStoryEnd(element: HTMLElement, rect: DOMRect): boolean {
  const frame = element.parentElement?.closest('[data-docx-textbox-overflow="true"]')?.getBoundingClientRect();
  return frame !== undefined && (rect.top >= frame.bottom || rect.bottom <= frame.top
    || rect.left >= frame.right || rect.right <= frame.left);
}

/** A blank paragraph outside its fixed source text box's painted area has no line to map. */
function blankLineClippedByTextBox(view: Window, element: HTMLElement, rect: DOMRect, page: DOMRect): boolean {
  if (!rendersOnlyItsLine(element) || !(rect.height > 0) || rect.width < 0) return false;
  // A source indent can collapse an empty line to a point beyond the fixed clip. Keep the
  // ordinary zero-width guard unless the converter supplies the stronger fixed-box evidence.
  if (rect.width === 0) {
    const owner = element.parentElement?.closest<HTMLElement>('[data-docx-textbox-source-clip="true"]');
    if (!owner || !eligibleSourceTextBox(owner)) return false;
  }
  return clippedByTextBox(view, element, [rect], page) !== null;
}

/** A fixed member owns its clip; its enclosing DrawingML group owns page placement. */
function sourceTextBoxAnchor(box: HTMLElement): HTMLElement {
  if (box.dataset.docxDrawingAnchor === 'true' || box.dataset.docxTextboxSourceClip !== 'true') return box;
  if (box.parentElement?.dataset.docxDrawingMember !== 'true') return box;
  const view = box.ownerDocument.defaultView!;
  for (let node: HTMLElement | null = box; node; node = node.parentElement) {
    const style = view.getComputedStyle(node);
    if (node.dataset.docxShape === 'partial' || node.dataset.docxTextboxLinked === 'true'
      || ['transform', 'translate', 'rotate', 'scale'].some(name => style.getPropertyValue(name) !== 'none')) return box;
    if (node !== box && node.dataset.docxDrawingMember !== 'true' && node.dataset.docxDrawingGroup !== 'true') return box;
    if (node.dataset.docxDrawingAnchor === 'true') return node.dataset.docxDrawingGroup === 'true' ? node : box;
  }
  return box;
}

function eligibleSourceTextBox(box: HTMLElement, placement = false): boolean {
  if (box.dataset.docxTextboxLinked === 'true' || box.dataset.docxShape === 'partial') return false;
  const anchor = placement ? sourceTextBoxAnchor(box) : box;
  if (placement && anchor !== box && ['h', 'v'].some(axis =>
    anchor.hasAttribute(`data-docx-anchor-${axis}-align`)
    || !(anchor.getAttribute(`data-docx-anchor-${axis}-offset`) ?? '').trim()
    || !Number.isFinite(Number(anchor.getAttribute(`data-docx-anchor-${axis}-offset`))))) return false;
  if (placement && box.dataset.docxTextboxSourcePosition === 'page-offset') {
    return box.dataset.docxDrawingAnchor === 'true'
      && ['h', 'v'].every(axis => box.getAttribute(`data-docx-anchor-${axis}-relative`) === 'page'
        && !box.hasAttribute(`data-docx-anchor-${axis}-align`)
        && (box.getAttribute(`data-docx-anchor-${axis}-offset`) ?? '').trim() !== ''
        && Number.isFinite(Number(box.getAttribute(`data-docx-anchor-${axis}-offset`))))
      && ['width', 'height'].every(axis => {
        const percent = Number(box.getAttribute(`data-docx-anchor-${axis}-percent`) ?? 0);
        return Number.isFinite(percent) && percent >= 0
          && (percent === 0 || box.getAttribute(`data-docx-anchor-${axis}-relative`) === 'page');
      });
  }
  return box.dataset.docxTextboxClip === 'true'
    && (placement ? box.dataset.docxTextboxSourcePosition === 'true' || anchor !== box : box.dataset.docxTextboxSourceClip === 'true')
    && anchor.dataset.docxAnchorAutofit !== 'true'
    && ['width', 'height'].every(axis => {
      const percent = anchor.getAttribute(`data-docx-anchor-${axis}-percent`);
      return percent === null || (percent.trim() !== '' && Number(percent) === 0);
    })
    && (!placement || sourcePlacedDrawing(anchor));
}

/** A floating drawing placed from its source offsets against a page, margin, column or paragraph reference. */
function sourcePlacedDrawing(anchor: HTMLElement): boolean {
  const h = anchor.dataset.docxAnchorHRelative ?? '', v = anchor.dataset.docxAnchorVRelative ?? '';
  return anchor.dataset.docxDrawingAnchor === 'true'
    && ((['page', 'margin'].includes(h) && ['page', 'margin'].includes(v)) || (['column', 'margin'].includes(h) && v === 'paragraph'));
}

function outsidePaper(rect: DOMRect, paper: DOMRect): boolean {
  return rect.right <= paper.left || rect.left >= paper.right || rect.bottom <= paper.top || rect.top >= paper.bottom;
}

function sourcePlacementBounds(box: DOMRect, rects: DOMRect[], paper: DOMRect,
  scaleX = 1, scaleY = 1): number[] | undefined {
  if (!(box.width > 0 && box.height > 0) || !rects.length || !rects.every(rect => outsidePaper(rect, paper))) return;
  return textBounds(box, rects, paper, scaleX, scaleY);
}

function textBounds(box: DOMRect, rects: DOMRect[], origin: DOMRect, scaleX = 1, scaleY = 1): number[] {
  return [box, ...rects].flatMap(rect => [
    (rect.left - origin.left) / scaleX, (rect.top - origin.top) / scaleY, rect.width / scaleX, rect.height / scaleY,
  ]);
}

function sourceTextRects(view: Window & typeof globalThis, element: HTMLElement, checkpoint: () => void): DOMRect[] {
  const result: DOMRect[] = [];
  const walker = element.ownerDocument.createTreeWalker(element, view.NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    checkpoint();
    if (!(node.textContent ?? '').replace(/\s/g, '')) continue;
    const range = element.ownerDocument.createRange();
    range.selectNodeContents(node);
    result.push(...Array.from(range.getClientRects()).filter(rect => rect.width > 0 && rect.height > 0));
  }
  return result;
}

/** The authored box owns its clip; page clipping applies only to a placed source drawing. */
function clippedByTextBox(view: Window, element: HTMLElement, rects: DOMRect[], page?: DOMRect,
  provenSource = false): HTMLElement | null {
  if (!rects.length) return null;
  for (let clip = element.parentElement?.closest<HTMLElement>('[data-docx-textbox-clip="true"]'); clip;
    clip = clip.parentElement?.closest<HTMLElement>('[data-docx-textbox-clip="true"]')) {
    if (provenSource && !eligibleSourceTextBox(clip)) continue;
    const style = view.getComputedStyle(clip);
    const box = clip.getBoundingClientRect();
    if (provenSource && !(box.width > 0 && box.height > 0)) continue;
    // Source-positioned floating boxes are also bounded by the paper. Ordinary flow clips
    // still count as lost content: only an explicitly placed source drawing gets this bound.
    const paper = page && clip.dataset.docxDrawingAnchor === "true" && style.position === "absolute" ? page : box;
    const clipsX = style.overflowX === "hidden" || style.overflowX === "clip";
    const clipsY = style.overflowY === "hidden" || style.overflowY === "clip";
    const left = Math.max(box.left, paper.left), right = Math.min(box.right, paper.right);
    const top = Math.max(box.top, paper.top), bottom = Math.min(box.bottom, paper.bottom);
    if ((clipsX && right <= left) || (clipsY && bottom <= top)) return clip;
    if (rects.every(rect =>
      (clipsX && (rect.right <= left || rect.left >= right))
      || (clipsY && (rect.bottom <= top || rect.top >= bottom)))) return clip;
  }
  return null;
}

/** True when `element` shows no text (beyond white space) and no image, SVG or canvas. */
function rendersOnlyItsLine(element: HTMLElement): boolean {
  return (element.textContent ?? '').replace(/[\s\u00a0]/g, '') === ''
    && element.querySelector('img, svg, canvas, [data-docx-drawing-anchor]') === null;
}

/** True when `element` holds non-whitespace text outside every source anchor nested in it. */
function ownsText(element: HTMLElement): boolean {
  const walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode())
    if (/\S/.test(node.textContent ?? '') && node.parentElement?.closest('[data-source-anchor-id]') === element) return true;
  return false;
}

/** Self-contained closure for trusted host evaluation in the script-disabled print context. */
function createRenderedSourceMeasurer(
  clipInset: typeof insetClipBounds,
  drawingHostAttribute: string,
  hostsPromotedDrawingAttribute: string,
) {
  /**
   * Intersect a box with the page and with every ancestor that establishes an overflow clip before
   * the page root. getBoundingClientRect() reports layout outside those clips, which is not rendered
   * and therefore must not satisfy PageMap completeness or inflate portable geometry.
   */
  function visibleWithinPage(
    view: Window,
    element: HTMLElement,
    page: HTMLElement,
    pageRect: DOMRect,
    rect: DOMRect,
    includeSelf = false,
    paperClip?: HTMLElement,
  ): VisibleBox {
    let left = Math.max(rect.left, pageRect.left);
    let top = Math.max(rect.top, pageRect.top);
    let right = Math.min(rect.right, pageRect.right);
    let bottom = Math.min(rect.bottom, pageRect.bottom);
    const clips = (value: string) =>
      value === "hidden" || value === "clip" || value === "scroll" || value === "auto";

    for (let ancestor = includeSelf ? element : element.parentElement;
      ancestor && ancestor !== page;
      ancestor = ancestor.parentElement) {
      if (ancestor === paperClip) continue;
      const style = view.getComputedStyle(ancestor);
      const clipsX = clips(style.overflowX);
      const clipsY = clips(style.overflowY);
      if (!clipsX && !clipsY && style.clipPath === "none") continue;
      const ancestorRect = ancestor.getBoundingClientRect();
      const scale = ancestorRect.width / ancestor.offsetWidth || 1;
      const inset = clipInset(style.clipPath, ancestorRect, scale);
      if (inset) {
        left = Math.max(left, inset.left);
        top = Math.max(top, inset.top);
        right = Math.min(right, inset.right);
        bottom = Math.min(bottom, inset.bottom);
      }
      // The exact-row path keeps the original visible rectangle; its expanded overflow clip is
      // deliberately wider than the band, so only the path bounds constrain the map.
      const expanded = inset !== null && style.clipPath.startsWith("path(");
      if (clipsX && !expanded) {
        left = Math.max(left, ancestorRect.left);
        right = Math.min(right, ancestorRect.right);
      }
      if (clipsY && !expanded) {
        top = Math.max(top, ancestorRect.top);
        bottom = Math.min(bottom, ancestorRect.bottom);
      }
    }
    return { left, top, right, bottom };
  }

  return function measureRenderedSource(
    view: Window,
    element: HTMLElement,
    page: HTMLElement,
    pageRect: DOMRect = page.getBoundingClientRect(),
    textRect?: DOMRect,
    paperClip?: HTMLElement,
  ): { rect: DOMRect; visible: VisibleBox } {
    // A text Range also obeys its immediate parent's clip, unlike that parent's border box.
    if (textRect) return { rect: textRect, visible: visibleWithinPage(view, element, page, pageRect, textRect, true, paperClip) };
    const own = element.getBoundingClientRect();
    const ownResult = () => ({ rect: own, visible: visibleWithinPage(view, element, page, pageRect, own) });
    const ownMeasurable = own.width > 0 && own.height > 0;
    const hostsPromotedDrawing = element.hasAttribute(hostsPromotedDrawingAttribute);
    if (ownMeasurable && !hostsPromotedDrawing) return ownResult();

    const hostAnchorId = element.dataset.sourceAnchorId;
    const promoted = hostAnchorId
      ? Array.from(page.querySelectorAll<HTMLElement>(`[${drawingHostAttribute}]`))
        .filter((drawing) => drawing.getAttribute(drawingHostAttribute)?.split(" ").includes(hostAnchorId))
      : [];
    if (ownMeasurable && promoted.length === 0) return ownResult();
    const rendered = [
      ...(ownMeasurable ? [element] : Array.from(element.querySelectorAll<HTMLElement>("*"))),
      ...promoted.flatMap((drawing) => [drawing, ...Array.from(drawing.querySelectorAll<HTMLElement>("*"))]),
    ];

    let left = Infinity;
    let top = Infinity;
    let right = -Infinity;
    let bottom = -Infinity;
    for (const child of rendered) {
      const style = view.getComputedStyle(child);
      if (style.display === "none" || style.visibility === "hidden") continue;
      const childRect = child.getBoundingClientRect();
      if (childRect.width <= 0 || childRect.height <= 0) continue;
      const visible = visibleWithinPage(view, child, page, pageRect, childRect);
      if (visible.right <= visible.left || visible.bottom <= visible.top) continue;
      left = Math.min(left, visible.left);
      top = Math.min(top, visible.top);
      right = Math.max(right, visible.right);
      bottom = Math.max(bottom, visible.bottom);
    }
    if (!(left < right && top < bottom)) return ownResult();
    return { rect: new DOMRect(left, top, right - left, bottom - top), visible: { left, top, right, bottom } };
  };
}

/**
 * Where a source-anchored element renders on `page`: `rect` is its layout box and `visible` the
 * part of it the page shows. Normally that is the element's own border box. An element the
 * paginator promoted floating drawings out of measures as the union of what it renders — its own
 * box (or, when that is empty, its descendants) and the drawings promoted out of it (linked by
 * {@link DRAWING_HOST_ATTRIBUTE}) — each clipped along its OWN ancestor chain, since a promoted
 * drawing sits outside the text column that clips its host (issue #849). Such a paragraph keeps a
 * line of its own when the drawing was its only content (issue #880), and its fragment still
 * encloses the drawing. Returns the element's own degenerate box when none of that renders.
 *
 * Fragment-identity normalization, PageMap materialization and the standalone export's offline
 * re-verification all measure through this one function, so they agree on which elements are
 * measurable and where.
 */
export const measureRenderedSource = createRenderedSourceMeasurer(
  insetClipBounds, DRAWING_HOST_ATTRIBUTE, HOSTS_PROMOTED_DRAWING_ATTRIBUTE,
);

/** @internal Owned runtime code only; never inserts a script or enables document JavaScript. */
export function renderedSourceMeasurerExpression(): string {
  return `(${createRenderedSourceMeasurer.toString()})(${insetClipBounds.toString()},
    ${JSON.stringify(DRAWING_HOST_ATTRIBUTE)}, ${JSON.stringify(HOSTS_PROMOTED_DRAWING_ATTRIBUTE)})`;
}

/** Authored page coordinates, before viewer zoom or the balloon layout's shrink. */
interface SourcePageFrame { element: HTMLElement; paper: DOMRect; scaleX: number; scaleY: number; dimensions: PageDimensions }

export class PaginationEngine {
  private stagingElement: HTMLElement;
  private containerElement: HTMLElement;
  private document: Document;
  private view: Window & typeof globalThis;
  private scale: number;
  private cssPrefix: string;
  private showPageNumbers: boolean;
  private pageGap: number;
  private commentColumnPlacement: "margin" | "outside" | "balloons";
  private commentOverflow: "scroll" | "appendix";
  private deferMarkupBalloons: boolean;
  private balloonOverflow: "truncate" | "appendix";
  private markupMode: MarkupMode;
  private markupBalloons?: { comments: MarkupBalloonComment[]; commentPrefix: string; result?: MarkupBalloonLayout };
  private commentColumnWidthPt: number;
  private commentColumnGapPt: number;
  private fragmentParagraphs: boolean;
  private alignBaselines: boolean;
  private deferFragmentIdentities: boolean;
  private bodyBudgetReductionsPt: Readonly<Record<number, number>>;
  private cancellationCheckpoint?: () => void;
  private pageCountCheckpoint?: (prospectivePageCount: number) => void;
  private prepareTableFragment?: (table: HTMLTableElement) => void;
  private prepareTableText?: (section: HTMLElement) => void;
  private prepareStoryText?: (story: HTMLElement) => void;
  private followsOutline?: DrawingFlow['followsOutline'];
  private prepareFootnoteText: (note: HTMLElement) => void;
  private createdPageCount = 0;
  private layoutToken?: { documentVersion: number; rendererFingerprint: string };
  private hfRegistry: HeaderFooterRegistry;
  private footnoteRegistry: FootnoteRegistry;
  private footnoteSeparator: HTMLElement | null = null;
  private footnoteContinuationSeparator: HTMLElement | null = null;
  private readonly borderedSections = new Map<number, HTMLElement>();
  private commentMarginRegistry: Map<string, HTMLElement>;
  private commentReturnLinks: Array<{
    href: string;
    ariaDisabled: string | null;
    tabIndex: string | null;
  }> = [];
  private footnoteLayoutLikeWord8 = false;
  /** The document's `compatibilityMode` (`data-docx-compatibility-mode`); NaN when unstated. */
  private compatibilityMode = NaN;
  private pendingFootnoteContinuation: FootnoteContinuation | null = null;
  /** Per-section `w:pgNumType` (start / format), read off the section wrappers. */
  private pageNumbering: Map<number, SectionPageNumbering> = new Map();
  private bodySectionDimensions = new Map<number, PageDimensions>();
  private mirrorMargins = false;
  /** The section's own dimensions, for each page whose side margins traded places. */
  private readonly mirroredPages = new WeakMap<PageDimensions, PageDimensions>();
  private lastPages: PageInfo[] = [];
  private expectedPageMapAnchorIds: Set<string> = new Set();
  private sourceClipBoxes = new WeakSet<HTMLElement>();
  private inspectedSourceText = new WeakSet<HTMLElement>();
  private sourceClipBoxSequence = 0;
  private initiallyClippedText = new Map<string, { boxId: string; text: string; placement?: number[]; host?: { id: string; bounds: number[] } }>();
  private sourceTextPlacement = new Map<string, { identity: string; bounds: number[] }>();
  private lastClippedTextAnchors: string[] = [];
  private lastUnplacedAnchors: string[] = [];
  private lastClippedTableContentAnchors: string[] = [];
  private linkedTextBoxOverflowAnchors: string[] = [];
  private state: "ready" | "running" | "complete" | "failed" = "ready";
  private runningStyleSources: StyleReferenceSource[] = [];
  private runningStyleContexts = new Map<string, RunningStyleContext>();
  private runningStyleDefaults: RunningStyleContext = new Map();
  private preparedRunningStories = new Map<string, PreparedRunningStories>();
  private storyFrameExclusions = new WeakMap<HTMLElement, FrameExclusion[]>();
  /** The frames a paragraph's lines stand around, from the paragraph's top. */
  private frameAreas = new WeakMap<HTMLElement, FrameExclusion[]>();
  /** Where the body of a physical page starts, so that text can be measured beside objects placed from the page. */
  private bodyTops = new Map<number, number>();
  private runningStylePageCount = 1;

  /**
   * Creates a new pagination engine.
   *
   * @param staging - The staging element or its ID containing the content to paginate
   * @param container - The container element or its ID where pages will be rendered
   * @param options - Pagination options
   */
  constructor(
    staging: HTMLElement | string,
    container: HTMLElement | string,
    options: PaginationOptions = {}
  ) {
    const ownerDocument =
      typeof staging !== "string"
        ? staging.ownerDocument
        : typeof container !== "string"
          ? container.ownerDocument
          : globalThis.document;
    this.stagingElement =
      typeof staging === "string"
        ? (ownerDocument.getElementById(staging) as HTMLElement)
        : staging;
    this.containerElement =
      typeof container === "string"
        ? (ownerDocument.getElementById(container) as HTMLElement)
        : container;

    if (!this.stagingElement) {
      throw new Error("Staging element not found");
    }
    if (!this.containerElement) {
      throw new Error("Container element not found");
    }
    if (this.stagingElement.ownerDocument !== this.containerElement.ownerDocument) {
      throw new Error("Staging and container elements must belong to the same document");
    }
    const view = ownerDocument.defaultView;
    if (!view) {
      throw new Error("Pagination requires an attached document with a defaultView");
    }
    this.document = ownerDocument;
    this.view = view as Window & typeof globalThis;

    this.scale = options.scale ?? 1;
    this.cssPrefix = options.cssPrefix ?? "page-";
    this.showPageNumbers = options.showPageNumbers ?? true;
    this.pageGap = options.pageGap ?? 20;
    this.commentColumnPlacement = options.commentColumnPlacement ?? "margin";
    this.commentOverflow = options.commentOverflow ?? "scroll";
    if (!["scroll", "appendix"].includes(this.commentOverflow)) {
      throw new RangeError("commentOverflow must be scroll or appendix");
    }
    this.commentColumnWidthPt = options.commentColumnWidthPt ?? 144;
    this.commentColumnGapPt = options.commentColumnGapPt ?? 12;
    if (!["margin", "outside", "balloons"].includes(this.commentColumnPlacement)) {
      throw new RangeError("commentColumnPlacement must be one of margin, outside, balloons");
    }
    this.deferMarkupBalloons = options.deferMarkupBalloons ?? false;
    this.balloonOverflow = options.balloonOverflow ?? "truncate";
    if (this.balloonOverflow !== "truncate" && this.balloonOverflow !== "appendix") {
      throw new RangeError("balloonOverflow must be one of truncate, appendix");
    }
    this.markupMode = options.markupMode ?? "mixed";
    if (!MARKUP_MODES.includes(this.markupMode)) throw new RangeError(`markupMode must be one of ${MARKUP_MODES.join(", ")}`);
    if (!Number.isFinite(this.commentColumnWidthPt) || this.commentColumnWidthPt <= 0) {
      throw new RangeError("commentColumnWidthPt must be a finite positive number");
    }
    if (!Number.isFinite(this.commentColumnGapPt) || this.commentColumnGapPt < 0) {
      throw new RangeError("commentColumnGapPt must be a finite non-negative number");
    }
    this.fragmentParagraphs = options.fragmentParagraphs ?? false;
    this.alignBaselines = options.alignBaselinesToWord ?? false;
    this.deferFragmentIdentities = options.deferFragmentIdentities ?? false;
    this.bodyBudgetReductionsPt = options.bodyBudgetReductionsPt ?? {};
    this.cancellationCheckpoint = options.checkCancellation;
    this.pageCountCheckpoint = options.checkPageCount;
    this.prepareTableFragment = options.prepareTableFragment;
    this.prepareTableText = options.prepareTableText;
    this.prepareStoryText = options.prepareStoryText;
    this.followsOutline = options.followsOutline;
    this.prepareFootnoteText = note => {
      resolveTabStops(unresolvedTabs(note));
      options.prepareFootnoteText?.(note);
    };
    this.layoutToken = options.layoutToken;
    this.hfRegistry = new Map();
    this.footnoteRegistry = new Map();
    this.commentMarginRegistry = new Map();
  }

  /**
   * Runs the pagination process.
   *
   * @returns PaginationResult with page information
   */
  paginate(): PaginationResult {
    this.checkpoint();
    if (this.state !== "ready") {
      throw new Error(`PaginationEngine is one-shot and is already ${this.state}`);
    }
    if (!this.stagingElement.isConnected || !this.containerElement.isConnected) {
      throw new Error("Pagination requires staging and container elements attached to their document");
    }
    if (this.document.documentElement.getBoundingClientRect().width <= 0) {
      throw new Error("Pagination requires a browsing context with non-zero layout");
    }
    this.state = "running";

    try {
      this.initializeRunningStyles();
      const pristine = this.runningStyleSources.length > 0
        ? this.stagingElement.cloneNode(true) as HTMLElement : null;
      const seen = new Set<string>();
      let previous = "";
      let pages: PageInfo[];
      for (let pass = 0; ; pass++) {
        this.checkpoint();
        if (pass > 0 && pristine) {
          this.containerElement.replaceChildren();
          this.stagingElement.style.cssText = pristine.style.cssText;
          this.stagingElement.replaceChildren(...Array.from(pristine.childNodes, node => node.cloneNode(true)));
        }
        pages = this.paginatePass();
        if (!pristine) break;
        const signature = this.updateRunningStyleContexts(pages);
        if (signature === previous) break;
        if (seen.has(signature) || pass === 11) {
          throw new Error("Running style fields did not stabilize: pagination cycle or pass limit");
        }
        seen.add(signature);
        previous = signature;
      }

      // Only running-story variants selected by a real page are expected to materialize. Read IDs
      // from registry sources, not presentation clones, so a failed clone remains detectable.
      for (const page of pages) {
        this.checkpoint();
        if (page.element.dataset.sectionFiller === "true") continue;
        const pageInSection = parseInt(page.element.dataset.pageInSection || "1", 10);
        const displayedPageNumber = parseInt(
          page.element.dataset.displayedPageNumber || String(page.pageNumber),
          10,
        );
        const header = this.selectHeader(page.sectionIndex, pageInSection, displayedPageNumber);
        const footer = this.selectFooter(page.sectionIndex, pageInSection, displayedPageNumber);
        for (const story of [header, footer]) {
          if (!story) continue;
          this.collectExpectedSourceAnchors(story, this.expectedPageMapAnchorIds);
          // The story's margin comments materialize with it (issue #1310).
          for (const reference of Array.from(story.querySelectorAll<HTMLElement>("[data-comment-id]"))) {
            const source = this.commentMarginRegistry.get(reference.dataset.commentId ?? "");
            if (source) this.collectExpectedSourceAnchors(source, this.expectedPageMapAnchorIds);
          }
        }
      }

      // Establish one active editor anchor and page-qualify every presentation fragment.
      // Full canonical source identities remain on all clones, including table cells.
      this.qualifyPageFragments(pages);
      this.transferVisibleFragmentTargets();
      if (!this.deferFragmentIdentities) this.normalizeVisiblePageFragments(pages);
      // Glyph placement only: run once every page and running story is final.
      if (this.alignBaselines) alignBaselinesToWord(this.containerElement);
      this.activateCommentReturnLinks(pages);
      // A copy: pages the balloon appendix adds join this list, not the caller's result.
      this.lastPages = [...pages];
      if (!this.deferMarkupBalloons) pages.push(...(this.layoutMarkupBalloons()?.appendedPages ?? []));

      const result = {
        totalPages: pages.length,
        pages,
        pageMap: this.layoutToken
          ? this.materializePageMap(
              this.layoutToken.documentVersion,
              this.layoutToken.rendererFingerprint,
            )
          : undefined,
      };
      this.state = "complete";
      return result;
    } catch (error) {
      this.state = "failed";
      throw error;
    }
  }

  /** One flow pass; field-dependent running bands are fixed for this pass. */
  private paginatePass(): PageInfo[] {
    // Block rendering keeps the pieces of one editable paragraph together. Flow needs their
    // individual boundaries, including page markers, before inventory and column measurement.
    for (const wrapper of Array.from(this.stagingElement.querySelectorAll<HTMLElement>(
      'div[data-docx-break-paragraph]',
    )).reverse()) wrapper.replaceWith(...Array.from(wrapper.childNodes));
    this.createdPageCount = 0;
    this.commentReturnLinks = [];
    this.pendingFootnoteContinuation = null;
    this.markupBalloons = undefined;
    this.preparedRunningStories.clear();
    this.bodySectionDimensions.clear();
    const pages: PageInfo[] = [];
    let pageNumber = 1;

    // The balloon layout hides comment reference marks, which changes line breaks: before measuring.
    // Any other placement clears what an earlier balloon pagination left on these containers.
    const balloons = this.commentColumnPlacement === "balloons";
    if (balloons) {
      this.markupBalloons = readMarkupBalloonComments(marginNoteRegistry(this.stagingElement));
    }
    scopeMarkupBalloons(this.document, [this.stagingElement, this.containerElement], balloons,
      this.markupBalloons?.commentPrefix, this.cssPrefix);

    // Chromium rounds a `line-height: normal` line to a whole pixel, so single-spaced text
    // advanced 12.75pt where Word advances 12.65pt for 11pt Times New Roman, and the error
    // accumulated down every page (issues #850, #1151). Resolve each line height before
    // anything here is measured.
    const stagingStyle = this.stagingElement.style.cssText;
    try {
      Object.assign(this.stagingElement.style, { display: 'block', visibility: 'hidden', position: 'absolute', left: '-9999px' });
      prepareSectionTextWidths(this.stagingElement);
      prepareMixedLineHeights(this.stagingElement, () => this.checkpoint());
      applyUnroundedNormalLineHeights(this.stagingElement);
      resolveDocumentTabs(this.stagingElement, () => this.checkpoint());
    } finally { this.stagingElement.style.cssText = stagingStyle; }

    this.sourceClipBoxes = new WeakSet();
    this.inspectedSourceText = new WeakSet();
    this.sourceClipBoxSequence = 0;
    this.initiallyClippedText.clear();
    this.sourceTextPlacement.clear();
    this.lastClippedTextAnchors = [];
    this.lastClippedTableContentAnchors = [];
    this.linkedTextBoxOverflowAnchors = [];

    // Parse the header/footer registry if present
    this.mirrorMargins = this.stagingElement.dataset.docxMirrorMargins === "true";
    this.hfRegistry = this.parseHeaderFooterRegistry();

    // Parse the footnote registry if present
    this.footnoteRegistry = this.parseFootnoteRegistry();
    ({
      normal: this.footnoteSeparator,
      continuation: this.footnoteContinuationSeparator,
    } = this.parseFootnoteSeparators());

    // Parse the margin-comment registry if present. Its entries are cloned into
    // the side substrate of pages that contain the corresponding range marker.
    this.commentMarginRegistry = this.parseCommentMarginRegistry();
    if (this.commentColumnPlacement !== "margin") {
      // The PageMap describes physical page substrates. Outside review panels remain readable
      // UI, with an explicit source exclusion rather than invented in-page comment geometry.
      for (const source of this.commentMarginRegistry.values()) source.dataset.pageMapExclude = "true";
    }
    this.footnoteLayoutLikeWord8 =
      this.stagingElement.dataset.footnoteLayoutLikeWord8 === "true";
    this.compatibilityMode = Number(this.stagingElement.dataset.docxCompatibilityMode);

    // Find all section containers
    const sections = this.stagingElement.querySelectorAll<HTMLElement>(
      "[data-section-index]"
    );

    this.pageNumbering = this.parsePageNumbering(sections);

    // If no sections found, treat the entire staging content as one section
    const sectionsToProcess =
      sections.length > 0 ? Array.from(sections) : [this.stagingElement];

    // Snapshot the addressable SOURCE inventory before flow moves nodes out of staging. PageMap
    // completeness cannot be inferred from whatever survives into page boxes: that would let a
    // dropped block silently disappear from both the DOM and the supposedly authoritative map.
    // Running-story variants and cited notes are inventoried from their source registries.
    this.expectedPageMapAnchorIds = new Set();
    const referencedFootnoteIds = new Set<string>();
    const referencedCommentIds = new Set<string>();
    for (const section of sectionsToProcess) {
      this.checkpoint();
      if (section.dataset.pageBorders) this.borderedSections.set(Number(section.dataset.sectionIndex), section);
      this.prepareSourceTextBoxSizes(section, parseSectionDimensions(section));
      this.collectExpectedSourceAnchors(section, this.expectedPageMapAnchorIds, true);
      for (const reference of Array.from(section.querySelectorAll<HTMLElement>("[data-footnote-id]"))) {
        this.checkpoint();
        if (reference.closest("#pagination-footnote-registry, #pagination-hf-registry")) continue;
        const id = reference.dataset.footnoteId;
        if (id) referencedFootnoteIds.add(id);
      }
      for (const reference of Array.from(section.querySelectorAll<HTMLElement>("[data-comment-id]"))) {
        this.checkpoint();
        if (reference.closest(
          "#pagination-comment-margin-registry, #pagination-footnote-registry, #pagination-hf-registry",
        )) continue;
        const id = reference.dataset.commentId;
        if (id) referencedCommentIds.add(id);
      }
    }
    for (const id of referencedFootnoteIds) {
      this.checkpoint();
      const source = this.footnoteRegistry.get(id);
      if (!source) continue;
      this.collectExpectedSourceAnchors(source, this.expectedPageMapAnchorIds);
      // Margin comments are presentation stories selected by markers. Markers
      // inside a cited footnote are just as visible/addressable as body markers.
      for (const reference of Array.from(
        source.querySelectorAll<HTMLElement>("[data-comment-id]"),
      )) {
        this.checkpoint();
        const commentId = reference.dataset.commentId;
        if (commentId) referencedCommentIds.add(commentId);
      }
    }
    for (const id of referencedCommentIds) {
      this.checkpoint();
      const source = this.commentMarginRegistry.get(id);
      if (source) this.collectExpectedSourceAnchors(source, this.expectedPageMapAnchorIds);
    }

    // Group adjacent sections into page runs. A `w:type="continuous"` section keeps
    // filling the page its predecessor started rather than opening a fresh one, so it
    // joins the previous run when the paper dimensions agree. Pages of a
    // merged run begins under the leading section's running stories. Each measured block retains
    // its own section, though: once a continuous section spills to a later physical page, that
    // page must switch to the new section's headers, footers, and page-numbering state.
    interface PageRun {
      sections: HTMLElement[];
      sectionIndex: number;
      sectionType: string;
      dims: PageDimensions;
      sectionDimensions: Map<number, PageDimensions>;
    }
    const runs: PageRun[] = [];
    for (const section of sectionsToProcess) {
      this.checkpoint();
      const dims = parseSectionDimensions(section);
      this.bodySectionDimensions.set(parseInt(section.dataset.sectionIndex || "0", 10), dims);
      for (const id of this.extractFootnoteRefs(section)) {
        const note = this.footnoteRegistry.get(id);
        if (note) {
          // A note wraps to its citing section, capped by the physical page's band.
          // Whole, partial and continued notes clone this same presentation shell.
          note.style.width = `${dims.contentWidth}pt`;
          note.style.maxWidth = '100%';
        }
      }
      const previous = runs[runs.length - 1];
      if (
        previous &&
        section.dataset.sectionType === "continuous" &&
        samePageBox(previous.dims, dims)
      ) {
        previous.sections.push(section);
        previous.sectionDimensions.set(
          parseInt(section.dataset.sectionIndex || "0", 10),
          dims,
        );
      } else {
        const sectionIndex = parseInt(section.dataset.sectionIndex || "0", 10);
        runs.push({
          sections: [section],
          sectionIndex,
          sectionType: section.dataset.sectionType ?? "nextPage",
          dims,
          sectionDimensions: new Map([[sectionIndex, dims]]),
        });
      }
    }

    for (const run of runs) {
      this.checkpoint();
      // Odd/even section breaks begin the new section on the requested physical side. When the
      // following page has the opposite parity, Word inserts one intentionally blank filler page.
      // It belongs to the preceding section, advances physical/logical numbering, retains that
      // section's paper geometry, and carries no running story.
      const needsParityFiller = pages.length > 0
        && ((run.sectionType === "oddPage" && pageNumber % 2 === 0)
          || (run.sectionType === "evenPage" && pageNumber % 2 === 1));
      if (needsParityFiller) {
        const precedingPage = pages[pages.length - 1];
        const precedingPageInSection = parseInt(
          precedingPage.element.dataset.pageInSection ?? "1",
          10,
        );
        const precedingDisplayedPageNumber = parseInt(
          precedingPage.element.dataset.displayedPageNumber ?? String(precedingPage.pageNumber),
          10,
        );
        const filler = this.createPage(
          precedingPage.dimensions,
          pageNumber,
          precedingPage.sectionIndex,
          precedingDisplayedPageNumber + 1,
          [],
          precedingPageInSection + 1,
          [],
          0,
          null,
          undefined,
          true,
        );
        pages.push(filler);
        pageNumber++;
      }
      // Make staging visible for measurement
      this.stagingElement.style.visibility = "hidden";
      this.stagingElement.style.position = "absolute";
      this.stagingElement.style.left = "-9999px";
      this.stagingElement.style.display = "block";

      const blocks: MeasuredBlock[] = [];
      let pictureBodyHeight = 0;
      for (const section of run.sections) {
        this.checkpoint();
        const sectionIndex = parseInt(section.dataset.sectionIndex || "0", 10);
        const sectionDims = run.sectionDimensions.get(sectionIndex) ?? run.dims;
        pictureBodyHeight = Math.max(pictureBodyHeight,
          this.smallestEffectiveContentHeight(sectionDims, sectionIndex));
        // Set width for accurate line wrapping
        section.style.width = `${sectionDims.contentWidth}pt`;

        const columnCount = parseInt(section.dataset.cols || "1", 10);
        if (columnCount > 1) {
          const gap = parseFloat(section.dataset.colGap || "");
          blocks.push(...this.buildColumnBlocks(
            section,
            sectionDims,
            sectionIndex,
            columnCount,
            Number.isFinite(gap) ? gap : 36,
            section.dataset.sectionType === "continuous"
              && section === sectionsToProcess[sectionsToProcess.length - 1],
          ));
        } else {
          blocks.push(...this.measureBlocks(section, sectionDims, sectionIndex, pictureBodyHeight));
        }
      }

      // Word sets an empty section mark on the preceding paragraph's last line (#1572). After an
      // explicit page break that line ends the break's page, so the mark flows before the break.
      for (let b = 1; b < blocks.length; b++) {
        if (blocks[b].element.dataset.sectionMark === "true" && blocks[b - 1].isPageBreak)
          [blocks[b - 1], blocks[b]] = [blocks[b], blocks[b - 1]];
      }

      // Flow blocks into pages
      for (const block of blocks) block.element.dataset.paginationSection = String(block.sectionIndex);
      const sectionPages = this.flowToPages(
        blocks,
        run.dims,
        pageNumber,
        run.sectionIndex,
        run.sectionDimensions,
      );
      this.checkpoint();
      pages.push(...sectionPages);
      pageNumber += sectionPages.length;
    }

    this.flowLinkedTextBoxes();

    if (this.commentColumnPlacement === "margin" && this.commentOverflow === "appendix") {
      const bodyFragmentation = this.fragmentParagraphs;
      this.fragmentParagraphs = true;
      try { this.appendCommentOverflow(pages); }
      finally { this.fragmentParagraphs = bodyFragmentation; }
    }

    // Hide staging after measurement
    this.stagingElement.style.display = "none";

    // Every page box exists now, so NUMPAGES has an answer and each PAGE marker knows its page.
    this.substitutePageNumberFields(pages.length);

    return pages;
  }

  /** Move overflowing columns' complete threads into ordinary flow; each column keeps a pointer. */
  private appendCommentOverflow(pages: PageInfo[]): void {
    const columns = Array.from(this.containerElement.querySelectorAll<HTMLElement>(`.${this.cssPrefix}comment-margin`))
      .filter(column => column.scrollHeight > column.clientHeight + 1);
    const overflow = new Map<string, HTMLElement>();
    for (const column of columns) {
      for (const note of Array.from(column.children) as HTMLElement[]) {
        this.checkpoint();
        overflow.set(note.dataset.commentId!, note);
      }
    }
    if (overflow.size === 0) return;

    // A presentation-only section has the last paper geometry and no running stories. Reusing
    // ordinary flow gives its paragraphs the same split, page-limit and cancellation rules.
    const last = pages[pages.length - 1], dims = last.dimensions;
    const sectionIndex = Math.max(...this.bodySectionDimensions.keys()) + 1;
    const blocks: MeasuredBlock[] = [];
    for (const [id, note] of overflow) {
      const projected = this.measureCommentBlocks(note, dims, sectionIndex);
      const first = projected.find(block => block.heightPt > 0);
      if (!first) throw new Error(`Comment ${id} has no printable blocks`);
      first.element.id = `comment-appendix-${id}`;
      blocks.push(...projected);
    }
    for (const column of columns) {
      const pointer = this.document.createElement("a");
      pointer.href = `#comment-appendix-${(column.firstElementChild as HTMLElement).dataset.commentId}`;
      pointer.textContent = "Full comments after the document.";
      pointer.title = pointer.textContent;
      pointer.setAttribute("aria-label", pointer.textContent);
      column.replaceChildren(pointer);
      if (column.scrollHeight > column.clientHeight + 1) {
        pointer.textContent = "[+]";
        pointer.style.cssText = "font-size:9pt;line-height:1";
        if (column.scrollHeight > column.clientHeight + 1) pointer.remove();
      }
    }
    const appended = this.flowToPages(blocks, dims, last.pageNumber + 1, sectionIndex,
      new Map([[sectionIndex, dims]]));
    for (const page of appended) page.element.dataset.commentAppendix = "true";
    pages.push(...appended);
  }

  /** Project converter comment headers, paragraphs and replies without their indivisible wrappers. */
  private measureCommentBlocks(root: HTMLElement, dims: PageDimensions, sectionIndex: number): MeasuredBlock[] {
    const blocks: MeasuredBlock[] = [];
    const visit = (element: HTMLElement, owners: string[] = []) => {
      this.checkpoint();
      if (element.dataset.sourceAnchorId?.startsWith("cmt:")) owners = [...owners, element.dataset.sourceAnchorId];
      const header = Array.from(element.classList).some(name => name.endsWith("-header"));
      if (header || element.localName === "p") {
        const clone = element.cloneNode(true) as HTMLElement;
        const style = this.view.getComputedStyle(element);
        this.preserveInheritedPresentation(clone, style);
        for (const property of ["margin-top", "margin-bottom", "overflow-wrap"])
          clone.style.setProperty(property, style.getPropertyValue(property));
        if (header && owners.length > 0) {
          clone.dataset.sourceAnchorId = owners[owners.length - 1];
          clone.dataset.keepWithNext = "true";
        }
        if (!header) for (const id of [...owners].reverse()) {
          const owner = this.document.createElement("span");
          owner.dataset.sourceAnchorId = id;
          owner.style.whiteSpace = "inherit";
          while (clone.firstChild) owner.appendChild(clone.firstChild);
          clone.appendChild(owner);
        }
        if (element.localName === "p" && this.hasRangeFragmentSafeLayout(element))
          clone.dataset.paginationSafeEndnote = "true";
        let projected = clone;
        if (header) for (const id of owners.slice(0, -1).reverse()) {
          const owner = this.document.createElement("div");
          owner.dataset.sourceAnchorId = id;
          owner.dataset.keepWithNext = "true";
          owner.appendChild(projected);
          projected = owner;
        }
        blocks.push(this.measureElement(projected, dims, sectionIndex));
      } else {
        for (const child of Array.from(element.children) as HTMLElement[]) visit(child, owners);
      }
    };
    visit(root);
    return blocks;
  }

  private initializeRunningStyles(): void {
    if (!this.stagingElement.querySelector('#pagination-hf-registry [data-field="STYLEREF"]')) return;
    for (const paragraph of Array.from(this.stagingElement.querySelectorAll<HTMLElement>(
      '[data-paragraph-style][data-styleref-text]',
    ))) {
      if (paragraph.closest('#pagination-hf-registry, #pagination-footnote-registry, '
        + '#pagination-comment-margin-registry, [data-docx-textbox]')) continue;
      const source = {
        id: String(this.runningStyleSources.length),
        style: paragraph.dataset.paragraphStyle!,
        text: paragraph.dataset.stylerefText!,
      };
      paragraph.dataset.stylerefSource = source.id;
      this.runningStyleSources.push(source);
      if (!this.runningStyleDefaults.has(source.style)) {
        this.runningStyleDefaults.set(source.style, { first: source, last: source });
      }
    }
  }

  private runningStylePageKey(section: number, pageInSection: number, displayed: number): string {
    return `${section}:${pageInSection}:${displayed}`;
  }

  /** The next pass reads these page-owned sources, including full text on split paragraphs. */
  private updateRunningStyleContexts(pages: PageInfo[]): string {
    const preceding = new Map<string, StyleReferenceSource>();
    const contexts = new Map<string, RunningStyleContext>();
    const ownership: unknown[] = [];
    for (const page of pages) {
      this.checkpoint();
      const body = page.element.querySelector<HTMLElement>(`.${this.cssPrefix}content`)!;
      const onPage: RunningStyleContext = new Map();
      // Tables in the margins are in a layer of their own. The ids follow the document's order.
      const ids = new Set(Array.from(page.element.querySelectorAll<HTMLElement>(`.${this.cssPrefix}content [data-styleref-source]`),
        element => element.dataset.stylerefSource!).sort((a, b) => Number(a) - Number(b)));
      for (const id of ids) {
        const source = this.runningStyleSources[Number(id)];
        if (!source) continue;
        const match = onPage.get(source.style);
        onPage.set(source.style, { first: match?.first ?? source, last: source });
      }
      const context: RunningStyleContext = new Map();
      for (const [style, initial] of this.runningStyleDefaults) {
        const prior = preceding.get(style);
        context.set(style, onPage.get(style) ?? (prior ? { first: prior, last: prior } : initial));
      }
      for (const [style, match] of onPage) preceding.set(style, match.last);
      const key = this.runningStylePageKey(page.sectionIndex,
        Number(page.element.dataset.pageInSection), Number(page.element.dataset.displayedPageNumber));
      contexts.set(key, context);
      ownership.push([key, [...context].map(([style, match]) => [style, match.first.id, match.last.id]),
        [...ids], body.textContent, Array.from(body.querySelectorAll<HTMLElement>(
          '[data-source-anchor-id], [data-anchor]',
        ), element => element.dataset.sourceAnchorId ?? element.dataset.anchor)]);
    }
    this.runningStyleContexts = contexts;
    this.runningStylePageCount = pages.length;
    return JSON.stringify(ownership);
  }

  /** Measurement and page cloning share these exact resolved stories within a pass. */
  private prepareRunningStories(
    dims: PageDimensions, sectionIndex: number, pageInSection: number, displayed: number, physical = displayed,
  ): PreparedRunningStories | undefined {
    const headerSource = this.selectHeader(sectionIndex, pageInSection, displayed);
    const footerSource = this.selectFooter(sectionIndex, pageInSection, displayed);
    if (this.runningStyleSources.length === 0
      && ![headerSource, footerSource].some(source => source?.querySelector('[data-docx-frame-exclusion]'))) return undefined;
    const pageKey = this.runningStylePageKey(sectionIndex, pageInSection, displayed);
    const key = `${pageKey}:${dims.contentWidth}:${dims.marginLeft}:${physical}`;
    const cached = this.preparedRunningStories.get(key);
    if (cached) return cached;
    const context = this.runningStyleContexts.get(pageKey) ?? this.runningStyleDefaults;
    const prepare = (source: HTMLElement | undefined) => {
      if (!source) return undefined;
      const clone = source.cloneNode(true) as HTMLElement;
      for (const marker of Array.from(clone.querySelectorAll<HTMLElement>('[data-field]'))) {
        if (marker.dataset.field === 'STYLEREF') {
          const match = context.get(marker.dataset.fieldStyle ?? '');
          if (match) marker.textContent = (marker.dataset.fieldLast === 'true' ? match.last : match.first).text;
        }
      }
      this.substituteStoryPageNumbers(clone, sectionIndex, displayed, this.runningStylePageCount);
      return clone;
    };
    const header = prepare(headerSource);
    const footer = prepare(footerSource);
    const result = { header, footer,
      headerHeight: header ? this.measureHeaderFooterHeight(header, dims, physical) : 0,
      footerHeight: footer ? this.measureHeaderFooterHeight(footer, dims, physical) : 0 };
    this.preparedRunningStories.set(key, result);
    return result;
  }

  private checkpoint(): void {
    this.cancellationCheckpoint?.();
  }

  /**
   * With "balloons" placement, lays out Word's markup area and balloons on the finished pages
   * (once; later calls return the first result). Runs inside paginate() unless deferMarkupBalloons
   * is set. Returns what could not be printed in full; undefined under other placements.
   */
  layoutMarkupBalloons(): MarkupBalloonLayout | undefined {
    if (!this.markupBalloons || this.markupBalloons.result) return this.markupBalloons?.result;
    if (this.lastPages.length === 0) throw new Error("paginate() must complete before layoutMarkupBalloons()");
    const staging = this.stagingElement.dataset;
    const font = staging.balloonFontFamily && Number.parseFloat(staging.balloonFontSize ?? "") > 0
      ? { family: staging.balloonFontFamily, sizePt: Number.parseFloat(staging.balloonFontSize!), stack: staging.balloonFontStack }
      : undefined;
    const appendix = this.balloonOverflow === "appendix";
    const layout = layoutMarkupBalloons({
      document: this.document,
      pages: this.lastPages,
      comments: this.markupBalloons.comments,
      commentPrefix: this.markupBalloons.commentPrefix,
      cssPrefix: this.cssPrefix,
      font,
      numberCutBoxes: appendix,
      markupMode: this.markupMode,
    });
    const appendedPages: PageInfo[] = [];
    if (appendix && layout.cutComments.length > 0) {
      const pages = new BalloonAppendix(this.document, layout.cutComments, this.cssPrefix, font);
      while (!pages.finished) {
        this.checkpoint();
        pages.fill(this.appendBlankPage(appendedPages));
      }
    }
    return this.markupBalloons.result = { ...layout, appendedPages };
  }

  /**
   * A page after the last, in the last page's section, with no running stories: one more page of the
   * pagination, its result and its PageMap.
   */
  private appendBlankPage(appended: PageInfo[]): PageInfo {
    const last = this.lastPages[this.lastPages.length - 1];
    const number = (key: string, fallback: number) => Number.parseInt(last.element.dataset[key] ?? "", 10) || fallback;
    const displayed = number("displayedPageNumber", last.pageNumber) + 1;
    const page = this.createPage(this.facing(last.dimensions, displayed), last.pageNumber + 1, last.sectionIndex,
      displayed, [], number("pageInSection", 1) + 1, [], 0, null, undefined, true);
    page.element.dataset.balloonAppendix = "true";
    this.lastPages.push(page);
    appended.push(page);
    return page;
  }

  /**
   * Normalize visible fragment identities after a caller applies final standalone styles.  This
   * deliberately runs before the stability barrier; materializePageMap is read-only so PageMap
   * measurement cannot mutate a tree after it was declared stable.
   */
  normalizePageMapFragmentIdentities(): void {
    if (this.lastPages.length === 0) {
      throw new Error("paginate() must complete before fragment identities can be normalized");
    }
    this.normalizeVisiblePageFragments(this.lastPages);
  }

  /**
   * Materialize the last completed browser layout as portable page-relative point geometry.
   * The caller supplies both invalidation tokens; this engine never guesses a document version
   * or renderer fingerprint. A source block the layout gave no position is an error, unless
   * `allowUnplaced` is set: then {@link getUnplacedAnchors} names it and the caller must report it.
   */
  materializePageMap(documentVersion: number, rendererFingerprint: string,
    { allowUnplaced = false }: { allowUnplaced?: boolean } = {}): PageMap {
    this.lastClippedTableContentAnchors = [];
    this.lastUnplacedAnchors = [];
    if (!Number.isSafeInteger(documentVersion) || documentVersion < 0) {
      throw new Error("documentVersion must be a non-negative safe integer");
    }
    if (!rendererFingerprint) throw new Error("rendererFingerprint must be non-empty");
    if (this.lastPages.length === 0) throw new Error("paginate() must complete before materializePageMap()");

    const pages: PageMapPage[] = this.lastPages.map((page) => ({
      pageNumber: page.pageNumber,
      pageInSection: parseInt(page.element.dataset.pageInSection || "1", 10),
      width: page.dimensions.pageWidth,
      height: page.dimensions.pageHeight,
      sectionIndex: page.sectionIndex,
      pageName: `docxodus-section-${page.sectionIndex}`,
    }));

    const fragments: PageMapFragment[] = [];
    const requiredAnchorIds = new Set(this.expectedPageMapAnchorIds);
    // Hiding every source block is a legitimate blank review display. The converter emits
    // this explicit, unaddressed line only for that case; ordinary missing inventories fail.
    if (requiredAnchorIds.size === 0 && !this.stagingElement.querySelector('[data-docx-empty-review-display="true"]')) {
      throw new Error("cannot publish an available PageMap without canonical source inventory");
    }
    const measuredAnchorIds = new Set<string>();
    const unpaintedAnchorIds = new Set<string>();
    const clippedTextAnchorIds = new Set<string>();
    const clippedTableTextAnchorIds = new Set<string>();
    const emittedFragmentCounts = new Map<string, number>();
    const partialTextBoxInk = new Map<HTMLElement, boolean>();
    for (const page of this.lastPages) {
      this.checkpoint();
      const pageRect = page.element.getBoundingClientRect();
      if (pageRect.width <= 0 || pageRect.height <= 0) {
        throw new Error(`page ${page.pageNumber} has no measurable geometry`);
      }
      // Ratio-to-known-page-size removes CSS px, zoom, and transform from the contract.
      const pointPerRenderedX = page.dimensions.pageWidth / pageRect.width;
      const pointPerRenderedY = page.dimensions.pageHeight / pageRect.height;
      const sourceFrame = this.sourcePageFrame(page.element, page.dimensions);
      const nodes = page.element.querySelectorAll<HTMLElement>("[data-source-anchor-id]");
      for (const element of Array.from(nodes)) {
        this.checkpoint();
        // Preserve the source-side exclusion contract on presentation clones as well. This
        // covers the node itself and any excluded/hidden/aria-hidden ancestor within the page.
        if (this.isDeliberatelyUnrenderedSource(element, page.element)) continue;
        const anchorId = element.dataset.sourceAnchorId;
        if (!anchorId || !element.dataset.pageFragmentId
          || !Number.isInteger(parseInt(element.dataset.fragmentIndex || "", 10))) {
          throw new Error(`page ${page.pageNumber} contains an unqualified source anchor`);
        }

        const style = this.view.getComputedStyle(element);
        const deliberatelyHidden = style.display === "none" || style.visibility === "hidden";
        if (deliberatelyHidden) continue;
        const { rect, visible: visibleRect } = measureRenderedSource(this.view, element, page.element, pageRect);
        requiredAnchorIds.add(anchorId);
        const left = visibleRect.left;
        const top = visibleRect.top;
        const right = visibleRect.right;
        const bottom = visibleRect.bottom;
        if (rect.width <= 0 || rect.height <= 0 || right <= left || bottom <= top) {
          // A continued note/story clone can contain children clipped off this page which become
          // measurable on its next clone. Enforce completeness once every page has been inspected.
          // A source-sized zero-font blank line has no painted substrate. A visible run or a
          // line with authored height still has geometry and must remain in the map.
          const collapsedBlankLine = rect.height === 0 && style.fontSize === "0px" && rendersOnlyItsLine(element);
          // A row whose every column continues a merge from above holds nothing and takes no height.
          const continuedRow = rect.height === 0 && element instanceof this.view.HTMLTableRowElement
            && Array.from(element.cells).every(cell => !cell.hasChildNodes());
          if (collapsedBlankLine || continuedRow || clippedAwayByExactRow(element, rect) || blankLineClippedByTextBox(this.view, element, rect, sourceFrame.paper))
            unpaintedAnchorIds.add(anchorId);
          else if (this.isInitiallyClippedText(element, sourceFrame, page.element, partialTextBoxInk)
            || hiddenPastLinkedStoryEnd(element, rect) || this.hiddenByPaper(element, rect, sourceFrame)) {
            unpaintedAnchorIds.add(anchorId);
            if (ownsText(element)) clippedTextAnchorIds.add(anchorId);
          }
          continue;
        }

        measuredAnchorIds.add(anchorId);
        // Clipped descendants in repeated note/story clones are deliberately omitted from the
        // portable map. Re-number only the visible fragments so the emitted contract remains
        // contiguous even when an earlier DOM clone carried no visible geometry on its page.
        const fragmentIndex = emittedFragmentCounts.get(anchorId) ?? 0;
        emittedFragmentCounts.set(anchorId, fragmentIndex + 1);
        const fragmentId = `p${page.pageNumber}-f${fragmentIndex}-${anchorId}`;
        if (element.dataset.fragmentIndex !== String(fragmentIndex)
          || element.dataset.pageFragmentId !== fragmentId
          || element.dataset.pageNumber !== String(page.pageNumber)) {
          throw new Error(
            `page ${page.pageNumber} fragment identity changed after final-tree normalization`,
          );
        }
        fragments.push({
          fragmentId,
          anchorId,
          fragmentIndex,
          pageNumber: page.pageNumber,
          geometry: {
            x: (left - pageRect.left) * pointPerRenderedX,
            y: (top - pageRect.top) * pointPerRenderedY,
            width: (right - left) * pointPerRenderedX,
            height: (bottom - top) * pointPerRenderedY,
          },
          story: this.storyForCanonicalAnchor(anchorId),
          inTableCell: element.matches("td,th") || element.closest('td,th,[data-docx-frame-in-table-cell="true"]') !== null,
        });
      }
      this.collectClippedTableContent(sourceFrame.element, sourceFrame.paper, clippedTableTextAnchorIds);
    }

    const unplaced = Array.from(requiredAnchorIds)
      .filter((id) => !measuredAnchorIds.has(id) && !unpaintedAnchorIds.has(id));
    if (unplaced.length > 0 && !(allowUnplaced && fragments.length > 0)) {
      throw new Error(`source anchor ${unplaced[0]} has no measurable fragment in the paginated layout`);
    }
    this.lastUnplacedAnchors = unplaced;
    this.lastClippedTextAnchors = Array.from(clippedTextAnchorIds).filter(id => !measuredAnchorIds.has(id));
    this.lastClippedTableContentAnchors = Array.from(clippedTableTextAnchorIds);

    return {
      schemaVersion: 1,
      mode: "paginated",
      availability: "available",
      documentVersion,
      rendererFingerprint,
      pages,
      fragments,
    };
  }

  private normalizeVisiblePageFragments(pages: PageInfo[]): void {
    const emittedFragmentCounts = new Map<string, number>();
    for (const page of pages) {
      this.checkpoint();
      const pageRect = page.element.getBoundingClientRect();
      for (const element of Array.from(
        page.element.querySelectorAll<HTMLElement>("[data-source-anchor-id]"),
      )) {
        this.checkpoint();
        if (this.isDeliberatelyUnrenderedSource(element, page.element)) continue;
        const anchorId = element.dataset.sourceAnchorId;
        if (!anchorId) continue;
        const style = this.view.getComputedStyle(element);
        if (style.display === "none" || style.visibility === "hidden") continue;
        const { rect, visible } = measureRenderedSource(this.view, element, page.element, pageRect);
        if (rect.width <= 0 || rect.height <= 0
          || visible.right <= visible.left || visible.bottom <= visible.top) continue;
        const fragmentIndex = emittedFragmentCounts.get(anchorId) ?? 0;
        emittedFragmentCounts.set(anchorId, fragmentIndex + 1);
        element.dataset.pageNumber = String(page.pageNumber);
        element.dataset.fragmentIndex = String(fragmentIndex);
        element.dataset.pageFragmentId = `p${page.pageNumber}-f${fragmentIndex}-${anchorId}`;
      }
    }
  }

  private storyForCanonicalAnchor(anchorId: string): PageMapStory {
    const first = anchorId.indexOf(":");
    const second = first < 0 ? -1 : anchorId.indexOf(":", first + 1);
    const scope = first >= 0 && second > first ? anchorId.slice(first + 1, second) : "body";
    if (scope.startsWith("hdr")) return "header";
    if (scope.startsWith("ftr")) return "footer";
    if (scope === "fn") return "footnote";
    if (scope === "en") return "endnote";
    if (scope === "cmt") return "comment";
    return "body";
  }

  /**
   * Add canonical IDs from an addressable source subtree to the pre-pagination inventory.
   * Registry wrappers are excluded when scanning staging because selectable registry contents are
   * inventoried separately. Producers may explicitly mark content that has no visual substrate
   * with `data-page-map-exclude="true"`; native hidden semantics carry the same signal.
   */
  private collectExpectedSourceAnchors(
    source: HTMLElement,
    destination: Set<string>,
    excludeRegistries = false,
  ): void {
    const selector = '[data-source-anchor-id], [data-docx-required-source-anchors]';
    const candidates: HTMLElement[] = source.matches(selector) ? [source] : [];
    candidates.push(...Array.from(source.querySelectorAll<HTMLElement>(selector)));
    for (const element of candidates) {
      if (excludeRegistries && element.closest(
        "#pagination-hf-registry, #pagination-footnote-registry, #pagination-comment-margin-registry",
      )) {
        continue;
      }
      if (this.isZeroHeightExplicitBreakCarrier(element)) {
        // Flow consumes the following break marker and clones this otherwise-empty paragraph.
        // Persist the exclusion so that the clone cannot reintroduce the anchor during PageMap
        // measurement after the marker itself has disappeared.
        element.dataset.pageMapExclude = "true";
      }
      if (this.isDeliberatelyUnrenderedSource(element, source)) continue;
      // The converter inventories selected textbox paragraphs from OOXML on their host.
      // Missing HTML must not silently shrink the expected source set.
      for (const required of element.dataset.docxRequiredSourceAnchors?.split(/\s+/) ?? []) {
        if (required) destination.add(required);
      }
      const anchorId = element.dataset.sourceAnchorId;
      if (anchorId) {
        destination.add(anchorId);
        this.captureSourceTextClip(element);
      }
    }
  }

  /** Source paragraphs intentionally unpainted by their authored box or placement, after final mapping. */
  getSourceClippedTextAnchors(): readonly string[] {
    return [...this.lastClippedTextAnchors];
  }

  /** Source blocks the last PageMap, made with `allowUnplaced`, could not find on any page. */
  getUnplacedAnchors(): readonly string[] {
    return [...this.lastUnplacedAnchors];
  }

  /** Source text or visuals cut by the paper edge in an authored fixed-width table. */
  getClippedTableContentAnchors(): readonly string[] {
    return [...this.lastClippedTableContentAnchors];
  }

  /** The first paragraph of each linked text-box story that its last frame cannot hold. */
  getLinkedTextBoxOverflowAnchors(): readonly string[] {
    return [...this.linkedTextBoxOverflowAnchors];
  }

  private collectClippedTableContent(page: HTMLElement, paper: DOMRect, anchors: Set<string>): void {
    const selector = 'table[data-docx-fixed-width="true"]';
    const tables = new Set(Array.from(page.querySelectorAll<HTMLElement>(selector)).filter(table => {
      const box = table.getBoundingClientRect();
      return box.left < paper.left || box.right > paper.right;
    }));
    if (!tables.size) return;
    const tableAnchors = new Set<string>();
    for (const table of tables) {
      this.checkpoint();
      for (const element of [table, ...Array.from(table.querySelectorAll<HTMLElement>('[data-source-anchor-id]'))])
        if (element.dataset.sourceAnchorId) tableAnchors.add(element.dataset.sourceAnchorId);
    }
    const roots = new Set(tables);
    for (const drawing of Array.from(page.querySelectorAll<HTMLElement>(`[${DRAWING_HOST_ATTRIBUTE}]`))) {
      this.checkpoint();
      if (drawing.getAttribute(DRAWING_HOST_ATTRIBUTE)!.split(' ').some(id => tableAnchors.has(id))) roots.add(drawing);
    }
    const isVisible = (element: HTMLElement) => {
      const style = this.view.getComputedStyle(element);
      return style.display !== 'none' && style.visibility === 'visible'
        && !this.isDeliberatelyUnrenderedSource(element, page);
    };
    const inspect = (element: HTMLElement, rect: DOMRect, anchorId: string) => {
      if (!(rect.width > 0 && rect.height > 0) || anchors.has(anchorId)) return;
      // Apply authored row/text-box clips before asking whether paper cuts this content.
      const visible = this.visibleWithoutPaper(element, rect, page, paper);
      if (visible.right > visible.left && visible.bottom > visible.top
        && (visible.left < paper.left || visible.right > paper.right)) anchors.add(anchorId);
    };
    for (const root of roots) {
      this.checkpoint();
      // A nested table/drawing is already visited through its containing root.
      let ancestor = root.parentElement;
      while (ancestor && ancestor !== page && !roots.has(ancestor)) ancestor = ancestor.parentElement;
      if (ancestor && roots.has(ancestor)) continue;
      const walker = this.document.createTreeWalker(root, this.view.NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        this.checkpoint();
        const parent = node.parentElement;
        const anchorId = parent?.closest<HTMLElement>('[data-source-anchor-id]')?.dataset.sourceAnchorId;
        if (!parent || !anchorId || anchors.has(anchorId) || !isVisible(parent)) continue;
        // Range boxes include preserved trailing spaces. Only nonwhitespace text can lose ink.
        for (const match of (node.textContent ?? '').matchAll(/\S+/gu)) {
          this.checkpoint();
          const range = this.document.createRange();
          range.setStart(node, match.index);
          range.setEnd(node, match.index + match[0].length);
          for (const rect of Array.from(range.getClientRects())) inspect(parent, rect, anchorId);
        }
      }
      // Source SVG identity excludes the later word-text and table-border paint viewports.
      const visuals = 'img, svg[data-docx-visual-resource-id]';
      for (const visual of [...(root.matches(visuals) ? [root] : []), ...Array.from(root.querySelectorAll<HTMLElement>(visuals))]) {
        this.checkpoint();
        const hosts = visual.closest(`[${DRAWING_HOST_ATTRIBUTE}]`)?.getAttribute(DRAWING_HOST_ATTRIBUTE)?.split(' ') ?? [];
        const anchorId = visual.closest<HTMLElement>('[data-source-anchor-id]')?.dataset.sourceAnchorId
          ?? hosts.find(id => id.startsWith('p:'));
        if (anchorId && isVisible(visual)) inspect(visual, visual.getBoundingClientRect(), anchorId);
      }
    }
  }

  /** Where `rect` of `element` shows under every clip except the paper (`page`, sized `paper`). */
  private visibleWithoutPaper(element: HTMLElement, rect: DOMRect, page: HTMLElement, paper: DOMRect): VisibleBox {
    const left = Math.min(paper.left, rect.left), top = Math.min(paper.top, rect.top);
    const unbounded = new this.view.DOMRect(left, top,
      Math.max(paper.right, rect.right) - left, Math.max(paper.bottom, rect.bottom) - top);
    // Export's promoted-drawing layer repeats the paper clip; it is not an authored box.
    const layer = element.closest<HTMLElement>('.page-drawing-layer');
    return measureRenderedSource(this.view, element, page, unbounded, rect,
      layer?.parentElement === page ? layer : undefined).visible;
  }

  /**
   * Whether the paper alone hides `element`, as Word prints it (issues #1733, #1734): its layout
   * box has area and lies wholly outside the paper, every other clip would show it, and an
   * authored box carries it there — a fixed-width table, or a frame of a linked text-box story
   * placed from its source offsets. Anything else off the paper may be content the layout lost,
   * so it still fails completeness. An unlinked text box proves its own paragraphs off the paper
   * ({@link isInitiallyClippedText}); a linked story is distributed over its frames after they
   * are placed, so only the frames' placement comes from the source.
   */
  private hiddenByPaper(element: HTMLElement, rect: DOMRect, frame: SourcePageFrame): boolean {
    if (!(rect.width > 0 && rect.height > 0) || !outsidePaper(rect, frame.paper)) return false;
    const linkedFrame = element.closest<HTMLElement>('[data-docx-textbox="true"][data-docx-textbox-linked="true"]');
    if (!element.closest('table[data-docx-fixed-width="true"]') && !(linkedFrame && sourcePlacedDrawing(linkedFrame))) return false;
    const visible = this.visibleWithoutPaper(element, rect, frame.element, frame.paper);
    return visible.right > visible.left && visible.bottom > visible.top;
  }

  private sourcePageFrame(page: HTMLElement, dimensions: PageDimensions): SourcePageFrame {
    const holder = page.querySelector<HTMLElement>(
      `:scope > .${this.cssPrefix}markup-layer > .${this.cssPrefix}markup-page`);
    const element = holder ?? page;
    const paper = element.getBoundingClientRect();
    return { element, paper, dimensions, scaleX: paper.width / ptToPx(dimensions.pageWidth),
      scaleY: paper.height / ptToPx(dimensions.pageHeight) };
  }

  private sourceTextPlacementBounds(owner: HTMLElement, rects: DOMRect[], frame: SourcePageFrame,
    partialInk?: Map<HTMLElement, boolean>, paragraph?: HTMLElement | null): number[] | undefined {
    const { paper, scaleX, scaleY } = frame;
    const box = owner.getBoundingClientRect();
    const anchor = sourceTextBoxAnchor(owner);
    if (anchor !== owner) {
      const host = paragraph?.getBoundingClientRect();
      if (anchor.dataset.docxAnchorVRelative === 'paragraph' && !host) return;
      const context = { staticLeft: 0, staticTop: 0, lineHeight: 0, paragraphLeft: 0, paragraphWidth: 0,
        paragraphTop: host ? pxToPt((host.top - paper.top) / scaleY) : 0, paragraphHeight: 0 };
      const horizontal = this.horizontalAnchorReference(anchor.dataset.docxAnchorHRelative!, frame.dimensions, 1,
        context, this.horizontalSectionDimensions(paragraph ?? anchor, frame.dimensions));
      const vertical = this.verticalAnchorReference(anchor.dataset.docxAnchorVRelative!, frame.dimensions, 1, context);
      const root = anchor.getBoundingClientRect();
      if (Math.abs((root.left - paper.left) / scaleX - ptToPx(horizontal.start + this.anchorNumber(anchor, 'h-offset')!)) >= 0.1
        || Math.abs((root.top - paper.top) / scaleY - ptToPx(vertical.start + this.anchorNumber(anchor, 'v-offset')!)) >= 0.1) return;
    }
    if (owner.dataset.docxTextboxSourcePosition === 'page-offset') {
      const left = ptToPx(this.anchorNumber(owner, 'h-offset') ?? NaN);
      const top = ptToPx(this.anchorNumber(owner, 'v-offset') ?? NaN);
      if (!(left >= paper.width / scaleX || top >= paper.height / scaleY)
        || Math.abs((box.left - paper.left) / scaleX - left) >= 0.1
        || Math.abs((box.top - paper.top) / scaleY - top) >= 0.1) return;
    }
    const bounds = sourcePlacementBounds(box, rects, paper, scaleX, scaleY);
    if (!bounds) return;
    let partial = partialInk?.get(owner);
    if (partial === undefined) {
      // A hidden paragraph cannot excuse sibling ink cut by the paper edge. Cache only within
      // one placement batch or read-only map pass; later layout must measure the owner again.
      partial = sourceTextRects(this.view, owner, () => this.checkpoint()).some(rect =>
        rect.right > paper.left && rect.left < paper.right && rect.bottom > paper.top && rect.top < paper.bottom
        && (rect.left < paper.left || rect.right > paper.right || rect.top < paper.top || rect.bottom > paper.bottom));
      partialInk?.set(owner, partial);
    }
    return partial ? undefined : bounds;
  }

  private captureSourceTextClip(element: HTMLElement, frame?: SourcePageFrame, paragraph?: HTMLElement | null,
    partialInk?: Map<HTMLElement, boolean>): void {
    const paper = frame?.paper;
    if (!paper) {
      if (this.inspectedSourceText.has(element)) return;
      this.inspectedSourceText.add(element);
    }
    const owner = element.parentElement?.closest<HTMLElement>('[data-docx-textbox-source-clip="true"], [data-docx-textbox-source-position]');
    if (!owner || (!eligibleSourceTextBox(owner) && !eligibleSourceTextBox(owner, true))) return;
    if (!this.sourceClipBoxes.has(owner) && !paper) {
      owner.dataset.docxSourceClipId = `textbox-${++this.sourceClipBoxSequence}`;
      this.sourceClipBoxes.add(owner);
    }
    const boxId = owner.dataset.docxSourceClipId;
    const anchorId = element.dataset.sourceAnchorId;
    if (!boxId || !anchorId) return;
    const text = (element.textContent ?? '').replace(/\s/g, '');
    if (!text && (sourceTextBoxAnchor(owner) === owner || !rendersOnlyItsLine(element))) return;
    const rects = text ? sourceTextRects(this.view, element, () => this.checkpoint()) : [element.getBoundingClientRect()];
    let originalOutside = false;
    if (eligibleSourceTextBox(owner, true)) {
      const box = owner.getBoundingClientRect();
      const anchor = sourceTextBoxAnchor(owner), origin = anchor.getBoundingClientRect();
      const style = this.view.getComputedStyle(owner);
      const identity = JSON.stringify([boxId, text, style.transform, style.translate, style.rotate, style.scale,
        ...Array.from(anchor.attributes).filter(a => a.name.startsWith('data-docx-anchor-') && a.name !== DRAWING_HOST_ATTRIBUTE).map(a => [a.name, a.value])]);
      const bounds = textBounds(box, [element.getBoundingClientRect(), ...rects], origin,
        frame?.scaleX ?? 1, frame?.scaleY ?? 1);
      if (!frame) this.sourceTextPlacement.set(anchorId, { identity, bounds });
      else {
        const source = this.sourceTextPlacement.get(anchorId);
        if (!source || source.identity !== identity || source.bounds.length !== bounds.length
          || bounds.some((value, index) => Math.abs(value - source.bounds[index]) >= 0.1
            && !(frame.scaleY !== 1 && index >= 8 && index % 2 === 1))) return;
        // Zoom rounds Range glyph ascents/heights; the box and paragraph geometry stays bound.
        // Both original and actual ink must be off paper, so rounding cannot excuse new loss.
        const original = [];
        for (let i = 8; i < source.bounds.length; i += 4)
          original.push(new this.view.DOMRect(origin.left + source.bounds[i] * frame.scaleX,
            origin.top + source.bounds[i + 1] * frame.scaleY,
            source.bounds[i + 2] * frame.scaleX, source.bounds[i + 3] * frame.scaleY));
        originalOutside = sourcePlacementBounds(box, original, frame.paper) !== undefined;
      }
    }
    if (frame && originalOutside && eligibleSourceTextBox(owner, true)) {
      const placement = this.sourceTextPlacementBounds(owner, rects, frame, partialInk, paragraph);
      if (placement) {
        let host: { id: string; bounds: number[] } | undefined;
        const anchor = sourceTextBoxAnchor(owner);
        if (anchor.dataset.docxAnchorVRelative === 'paragraph' || (anchor !== owner && anchor.dataset.docxAnchorHRelative === 'column')) {
          if (!paragraph?.dataset.sourceAnchorId) return;
          const rect = paragraph.getBoundingClientRect();
          host = { id: paragraph.dataset.sourceAnchorId, bounds: textBounds(rect, [], frame.paper, frame.scaleX, frame.scaleY) };
        }
        this.initiallyClippedText.set(anchorId, { boxId, text, placement, host });
        return;
      }
    }
    if (!eligibleSourceTextBox(owner)) return;
    if (paper && sourceTextBoxAnchor(owner) !== owner) return;
    // At placement, only the paper can establish new authored clipping. A new overflow of
    // the box itself must still fail; it may be a pagination or inherited-formatting defect.
    if (paper) {
      const box = owner.getBoundingClientRect(), style = this.view.getComputedStyle(owner);
      const outsideX = (style.overflowX === 'hidden' || style.overflowX === 'clip')
        && (box.right <= paper.left || box.left >= paper.right);
      const outsideY = (style.overflowY === 'hidden' || style.overflowY === 'clip')
        && (box.bottom <= paper.top || box.top >= paper.bottom);
      if (!outsideX && !outsideY && !rects.every(rect => outsidePaper(rect, paper))) return;
    }
    const clip = clippedByTextBox(this.view, element, rects, paper, true);
    if (clip?.dataset.docxSourceClipId === boxId)
      this.initiallyClippedText.set(anchorId, { boxId, text });
  }

  private isInitiallyClippedText(element: HTMLElement, frame: SourcePageFrame, pageElement: HTMLElement,
    partialInk: Map<HTMLElement, boolean>): boolean {
    const proof = this.initiallyClippedText.get(element.dataset.sourceAnchorId ?? '');
    if (!proof || (element.textContent ?? '').replace(/\s/g, '') !== proof.text) return false;
    const rects = proof.text ? sourceTextRects(this.view, element, () => this.checkpoint()) : [element.getBoundingClientRect()];
    if (proof.placement) {
      let paragraph: HTMLElement | null = null;
      if (proof.host) {
        const host = pageElement.querySelector<HTMLElement>(`[data-source-anchor-id="${this.view.CSS.escape(proof.host.id)}"]`);
        if (!host) return false;
        paragraph = host;
        const rect = host.getBoundingClientRect();
        const bounds = textBounds(rect, [], frame.paper, frame.scaleX, frame.scaleY);
        if (bounds.some((value, index) => Math.abs(value - proof.host!.bounds[index]) >= 0.1)) return false;
      }
      const owner = element.parentElement?.closest<HTMLElement>('[data-docx-textbox-source-position], [data-docx-textbox-source-clip="true"]');
      if (!owner || owner.dataset.docxSourceClipId !== proof.boxId || !eligibleSourceTextBox(owner, true)) return false;
      const bounds = this.sourceTextPlacementBounds(owner, rects, frame, partialInk, paragraph);
      return bounds?.length === proof.placement.length
        && bounds.every((value, index) => Math.abs(value - proof.placement![index]) < 0.1);
    }
    return clippedByTextBox(this.view, element, rects, frame.paper, true)?.dataset.docxSourceClipId === proof.boxId;
  }

  private isZeroHeightExplicitBreakCarrier(element: HTMLElement): boolean {
    const next = element.nextElementSibling as HTMLElement | null;
    const bounds = element.getBoundingClientRect();
    return element.hasAttribute("data-source-anchor-id")
      && (element.textContent ?? "").replace(/\u00a0/g, "").trim() === ""
      // Exclude only the converter's zero-height carrier. A blank paragraph with height from
      // padding, borders, a background, or authored sizing still has a visible page substrate and
      // must remain addressable under the authoritative PageMap contract.
      && bounds.height <= 0.01
      && !element.querySelector("[data-source-anchor-id]")
      && !element.querySelector("img,svg,canvas,table,hr,input,textarea,select")
      && (next?.dataset.pageBreak === "true"
        || next?.classList.contains(`${this.cssPrefix}break`) === true);
  }

  private isDeliberatelyUnrenderedSource(element: HTMLElement, sourceRoot: HTMLElement): boolean {
    for (let current: HTMLElement | null = element; current; current = current.parentElement) {
      const zeroHeightExplicitBreakCarrier = current === element
        && this.isZeroHeightExplicitBreakCarrier(current);
      if (
        current.dataset.pageMapExclude === "true"
        // An explicit page-break marker controls flow but has no painted substrate. The converter
        // intentionally emits it as an empty div, so requiring point geometry for its source
        // identity would make every otherwise-valid document with w:br[type=page] fail closed.
        || current.dataset.pageBreak === "true"
        || current.classList.contains(`${this.cssPrefix}break`)
        || zeroHeightExplicitBreakCarrier
        || current.hidden
        || current.getAttribute("aria-hidden") === "true"
        || current.style.display === "none"
        || current.style.visibility === "hidden"
      ) {
        return true;
      }
      if (current === sourceRoot) break;
    }
    return false;
  }

  /**
   * Keep exactly one active bare-Unid editor anchor per source block. Presentation clones use
   * canonical source identity plus page/fragment qualification instead.
   */
  private qualifyPageFragments(pages: PageInfo[]): void {
    const fragmentCounts = new Map<string, number>();
    const activeCanonicalIds = new Set<string>();
    const activeBareAnchorIds = new Set<string>();

    const makeInactive = (element: HTMLElement): void => {
      element.removeAttribute("data-anchor");
      element.removeAttribute("data-committed-text");
      if (element.hasAttribute("contenteditable")) element.setAttribute("contenteditable", "false");
    };

    for (const page of pages) {
      const nodes = page.element.querySelectorAll<HTMLElement>("[data-source-anchor-id]");
      for (const element of Array.from(nodes)) {
        const anchorId = element.dataset.sourceAnchorId;
        if (!anchorId) continue;
        const fragmentIndex = fragmentCounts.get(anchorId) ?? 0;
        fragmentCounts.set(anchorId, fragmentIndex + 1);
        element.dataset.pageNumber = String(page.pageNumber);
        element.dataset.fragmentIndex = String(fragmentIndex);
        element.dataset.pageFragmentId = `p${page.pageNumber}-f${fragmentIndex}-${anchorId}`;

        const story = this.storyForCanonicalAnchor(anchorId);
        const mayOwnActiveEditorAnchor =
          story === "body" || story === "comment" || story === "footnote" || story === "endnote";
        if (element.hasAttribute("data-anchor")) {
          const bareAnchorId = element.dataset.anchor!;
          if (mayOwnActiveEditorAnchor
            && !activeCanonicalIds.has(anchorId)
            && !activeBareAnchorIds.has(bareAnchorId)) {
            activeCanonicalIds.add(anchorId);
            activeBareAnchorIds.add(bareAnchorId);
          } else {
            makeInactive(element);
          }
        }
      }
    }

    // Body/comment page nodes are the editable copies. A repeated header/footer registry entry can
    // also render the same source story once per section/variant, so retain at most one active
    // staging node per canonical source and make every presentation duplicate inert.
    const activeStagingCanonicalIds = new Set<string>();
    for (const element of Array.from(
      this.stagingElement.querySelectorAll<HTMLElement>("[data-source-anchor-id][data-anchor]"),
    )) {
      const anchorId = element.dataset.sourceAnchorId;
      if (!anchorId) continue;
      const bareAnchorId = element.dataset.anchor!;
      if (activeCanonicalIds.has(anchorId)
        || activeStagingCanonicalIds.has(anchorId)
        || activeBareAnchorIds.has(bareAnchorId)) {
        makeInactive(element);
      } else {
        activeStagingCanonicalIds.add(anchorId);
        activeBareAnchorIds.add(bareAnchorId);
      }
    }
  }

  /**
   * Page flow clones source blocks while the hidden staging tree stays in the document. Any HTML
   * fragment target copied into a visible page would therefore resolve to its earlier hidden
   * source. Transfer target ownership to the page presentation after flow is complete; registry
   * and wrapper IDs that have no visible counterpart remain available to pagination internals.
   */
  private transferVisibleFragmentTargets(): void {
    const visibleIds = new Set(Array.from(
      this.containerElement.querySelectorAll<HTMLElement>("[id]"),
    ).map((element) => element.id).filter(Boolean));
    if (visibleIds.size === 0) return;
    for (const source of Array.from(
      this.stagingElement.querySelectorAll<HTMLElement>("[id]"),
    )) {
      if (visibleIds.has(source.id)) source.removeAttribute("id");
    }
  }

  /** Read each section's `w:pgNumType` off its wrapper (see {@link SectionPageNumbering}). */
  private parsePageNumbering(sections: ArrayLike<HTMLElement>): Map<number, SectionPageNumbering> {
    const map = new Map<number, SectionPageNumbering>();
    for (const section of Array.from(sections)) {
      const index = parseInt(section.dataset.sectionIndex || "0", 10);
      const rawStart = section.dataset.pageNumStart;
      const start = rawStart === undefined ? undefined : parseInt(rawStart, 10);
      map.set(index, {
        start: start !== undefined && Number.isFinite(start) ? start : undefined,
        format: section.dataset.pageNumFmt,
      });
    }
    return map;
  }

  /**
   * Fill in the page-number fields inside every page's cloned header/footer.
   *
   * A header/footer is authored once and cloned onto each page, so a PAGE field's single cached
   * result would otherwise show the same number on every page — the whole reason the converter
   * marks these. `data-field-format` (the field's own `\*` switch) wins over the section's format
   * when present, which is exactly how Word resolves the two.
   *
   * Runs after layout because NUMPAGES cannot be known before the last page exists. In documents
   * with running STYLEREF fields, the reconciliation pass also measures these page-number values
   * before allocating body space. Other documents retain the established late substitution.
   *
   * Ordinary cached fields are scoped to the CLONED header/footer regions. A page-number field in body text is
   * ordinary run content that the editor may make editable, and committing an edited block writes
   * back whatever text the DOM holds — rewriting it here would mean a body field commits a number
   * the document never contained. Legacy w:pgNum blocks are the exception: they have no cached
   * text and are explicitly non-editable, so their marked projection follows the current page
   * in every story while ordinary body fields keep their cached results.
   */
  private substitutePageNumberFields(totalPages: number): void {
    const boxes = this.containerElement.querySelectorAll<HTMLElement>(`.${this.cssPrefix}box`);
    const numbered = new Set<HTMLElement>();
    for (const box of Array.from(boxes)) {
      const markers = box.querySelectorAll<HTMLElement>(
        `.${this.cssPrefix}header [data-field], .${this.cssPrefix}footer [data-field], [data-legacy-page-number="true"]`,
      );
      if (markers.length === 0) continue;

      const sectionIndex = parseInt(box.dataset.sectionIndex || "0", 10);
      const pageNumber = parseInt(box.dataset.pageNumber || "1", 10);
      const displayed = parseInt(box.dataset.displayedPageNumber || String(pageNumber), 10);
      this.substituteStoryPageNumbers(box, sectionIndex, displayed, totalPages, markers);
      for (const marker of Array.from(markers)) {
        const paragraph = tabbedParagraph(marker);
        if (paragraph) numbered.add(paragraph);
      }
    }
    // A number of another width moves the text on a centered or right stop.
    resolveTabStops([...numbered]);
  }

  private substituteStoryPageNumbers(
    story: HTMLElement, sectionIndex: number, displayed: number, totalPages: number,
    markers = story.querySelectorAll<HTMLElement>('[data-field]'),
  ): void {
    for (const marker of Array.from(markers)) {
      const kind = marker.dataset.field;
      if (kind !== "PAGE" && kind !== "NUMPAGES") continue;
      const format = marker.dataset.fieldFormat ?? this.pageNumbering.get(sectionIndex)?.format;
      marker.textContent = formatPageNumber(kind === "PAGE" ? displayed : totalPages, format);
    }
  }

  /**
   * Measures all content blocks in a section.
   */
  private measureBlocks(
    section: HTMLElement,
    dims: PageDimensions,
    sectionIndex: number,
    pictureBodyHeight = this.smallestEffectiveContentHeight(dims, sectionIndex),
  ): MeasuredBlock[] {
    const blocks: MeasuredBlock[] = [];
    this.alignFloatingTables(section, dims, this.fragmentParagraphs);
    if (this.fragmentParagraphs) {
      this.fitOverwideTables(section, dims);
      this.fitOversizedPictures(section, dims, sectionIndex, pictureBodyHeight);
    }
    this.prepareShapeClearance(section, dims);
    this.prepareTableText?.(section);

    // Get direct children (paragraphs, tables, divs, etc.)
    const children = Array.from(section.children) as HTMLElement[];

    for (const child of children) {
      this.checkpoint();
      // Skip section dividers that are just wrappers
      if (child.dataset.sectionIndex !== undefined) {
        // Recursively get blocks from nested sections
        const nestedSectionIndex = parseInt(child.dataset.sectionIndex || String(sectionIndex), 10);
        const nestedBlocks = this.measureBlocks(child, dims, nestedSectionIndex, pictureBodyHeight);
        blocks.push(...nestedBlocks);
        continue;
      }

      // Converter-shaped endnotes are a safe nested block structure whose outer
      // section/list wrappers must not make the complete endnote collection one
      // indivisible page block. Flatten only the exact shape we understand; any
      // richer author HTML retains the conservative whole-block fallback below.
      if (child.matches("section.endnotes")) {
        const endnoteBlocks = this.measureSafeEndnoteBlocks(child, dims, sectionIndex);
        if (endnoteBlocks) {
          blocks.push(...endnoteBlocks);
          continue;
        }
      }

      this.prepareCommentGroups(child);

      // A float may extend far below its paragraph and may have been pushed down by a prior
      // source float. Measure its own fresh block, including the picture's painted extent.
      if (this.floatingPictureCarriers(child).length > 0) {
        blocks.push(this.measureElement(child, dims, sectionIndex));
        continue;
      }

      // Measure height and margins separately for proper margin collapsing calculation
      // getBoundingClientRect() returns content+padding+border, not margins
      const rect = child.getBoundingClientRect();
      const { topPx: marginTopPx, bottomPx: marginBottomPx } = collapsedBlockMarginsPx(this.view, child);
      const heightPt = pxToPt(rect.height);
      const marginTopPt = pxToPt(marginTopPx);
      const marginBottomPt = pxToPt(marginBottomPx);

      const isPageBreak =
        child.dataset.pageBreak === "true" ||
        child.classList.contains(`${this.cssPrefix}break`);

      blocks.push({
        element: child,
        sectionIndex,
        heightPt,
        trailingLeadingPt: this.lastLineTrailingLeadingPt(child),
        marginTopPt,
        marginBottomPt,
        keepWithNext: child.dataset.keepWithNext === "true",
        keepLines: child.dataset.keepLines === "true",
        pageBreakBefore: child.dataset.pageBreakBefore === "true",
        isPageBreak,
        isWordParagraph: this.hasParagraphSpacing(child),
      });
    }

    return blocks;
  }

  /**
   * Give each floating table its stated horizontal place. The box spans the frame it is aligned in, so that
   * a table wider than that frame reaches over both edges. {@link flowToPages} places it vertically in the body
   * of a page; anywhere else it stays in the order of the text, below its distance from the text above.
   */
  private alignFloatingTables(story: HTMLElement, dims: PageDimensions, placed = false): void {
    for (const box of Array.from(story.querySelectorAll<HTMLElement>(':scope > [data-docx-table-h-anchor]'))) {
      this.alignFloatingTable(box, dims, story.dataset.paginationColumns === 'true');
      if (!placed) box.style.marginTop = `${box.dataset.docxTableAbove ?? 0}pt`;
    }
  }

  private alignFloatingTable(box: HTMLElement, dims: PageDimensions, inColumn = false): void {
    const { docxTableHAnchor: anchor, docxTableHAlign: align, docxTableHOffset: offset } = box.dataset;
    let start = 0, size = '100%';
    // A column does not know where on the page it stands, so there a table keeps to its text.
    const column = anchor !== 'text' && inColumn;
    if (anchor !== 'text' && !column) {
      const frame = this.horizontalAnchorReference(anchor!, dims, 1, { staticLeft: 0, paragraphLeft: 0, paragraphWidth: 0 });
      start = frame.start - dims.marginLeft;
      size = `${frame.size}pt`;
    }
    const left = start + Number(column ? 0 : offset ?? 0);
    box.style.marginLeft = `${left}pt`;
    if (!align) {
      // The facing page changes a table's place, not the width that the table may be a part of.
      if (this.mirrorMargins && !this.mirroredPages.has(dims)) box.style.width = `calc(100% - ${left}pt)`;
      return;
    }
    box.style.width = size;
    box.style.display = 'flex';
    const right = align === 'right' || align === (this.mirroredPages.has(dims) ? 'inside' : 'outside');
    box.style.justifyContent = align === 'center' ? 'center' : right ? 'right' : 'left';
    const table = box.lastElementChild as HTMLElement;
    if (table.dataset.docxFixedWidth === 'true') table.style.flexShrink = '0';
  }

  /** Only converter comment shells may be split recursively; retain custom HTML intact. */
  private prepareCommentGroups(section: HTMLElement): void {
    if (section.localName !== "aside") return;
    const name = Array.from(section.classList).find(value => value.endsWith("s-section"));
    if (!name) return;
    const base = name.slice(0, -"s-section".length);
    const header = section.children[1]?.firstElementChild?.firstElementChild;
    const prefix = Array.from(header?.classList ?? []).find(value => value.endsWith("header")
      && value.slice(0, -"header".length).replace(/-+$/, "") === base)?.slice(0, -"header".length);
    if (prefix === undefined) return;
    const matches = (element: HTMLElement, tag: string, name: string) =>
      element.localName === tag && element.classList.contains(name);
    const groups: HTMLElement[] = [], headings: HTMLElement[] = [];
    const visit = (element: HTMLElement, kind: "section" | "list" | "item" | "body"): boolean => {
      const children = Array.from(element.children) as HTMLElement[];
      this.checkpoint();
      const style = this.view.getComputedStyle(element);
      if (style.position === "absolute" || style.position === "fixed" || style.float !== "none"
        || !["block", "list-item"].includes(style.display) || style.columnCount !== "auto" || style.columnWidth !== "auto"
        || Array.from(element.childNodes).some(node => node.nodeType === this.view.Node.TEXT_NODE
          && this.hasVisibleText(node.textContent ?? ""))) return false;
      groups.push(element);
      if (kind === "section") {
        if (children.length !== 2 || children[0].localName !== "h2"
          || !matches(children[1], "ol", `${base}s-list`)) return false;
        headings.push(children[0]);
        return visit(children[1], "list");
      }
      if (kind === "list") return children.length > 0
        && children.every(child => matches(child, "li", base) && visit(child, "item"));
      if (kind === "body") return children.length > 0 && children.every(child => child.localName === "p");
      if (children.length < 2 || children.length > 3 || !matches(children[0], "div", `${prefix}header`)
        || !matches(children[1], "div", `${prefix}body`)) return false;
      headings.push(children[0]);
      return visit(children[1], "body") && (children.length === 2
        || (matches(children[2], "ol", `${prefix}replies`) && visit(children[2], "list")));
    };
    if (!visit(section, "section")) return;
    for (const group of groups) group.dataset.paginationCommentGroup = "true";
    for (const heading of headings) heading.dataset.keepWithNext = "true";
  }

  /** Floated pictures participate in page fit even though normal block height excludes them. */
  private floatingPictureCarriers(element: HTMLElement): HTMLElement[] {
    const carriers = new Set<HTMLElement>();
    const images = Array.from(element.querySelectorAll<HTMLImageElement>("img"));
    if (images.length === 0 || this.view.getComputedStyle(element).overflowY !== "visible") return [];
    for (const image of images) {
      this.checkpoint();
      if (image.closest(`[data-docx-drawing-anchor], ${EXACT_ROW_CELL}`)) continue;
      let floated: HTMLElement | null = null;
      for (let current: HTMLElement | null = image; current && current !== element; current = current.parentElement) {
        const style = this.view.getComputedStyle(current);
        if (style.position === "absolute" || style.position === "fixed" || (current !== image && style.overflowY !== "visible")) {
          floated = null;
          break;
        }
        if (style.float !== "none") floated = current;
      }
      if (floated) carriers.add(floated);
    }
    return [...carriers];
  }

  /** An indivisible picture must fit one page before paragraph fragmentation can help. */
  private fitOversizedPictures(
    section: HTMLElement, dims: PageDimensions, sectionIndex: number,
    availableBodyHeight = this.smallestEffectiveContentHeight(dims, sectionIndex),
  ): boolean {
    let changed = false;
    const sectionLeft = section.getBoundingClientRect().left;
    const paperLeft = sectionLeft - ptToPx(dims.marginLeft);
    const paperRight = sectionLeft + ptToPx(dims.contentWidth + dims.marginRight);
    const bodyHeight = ptToPx(availableBodyHeight);
    for (const image of Array.from(section.querySelectorAll<HTMLImageElement>("img"))) {
      this.checkpoint();
      if (image.closest("#pagination-hf-registry, #pagination-footnote-registry, #pagination-comment-margin-registry, [data-docx-drawing-anchor]")) continue;
      if (image.closest(EXACT_ROW_CELL)) continue;
      const paragraph = image.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
      if (!paragraph) continue;
      let supported = true;
      let floating: HTMLElement | null = null;
      for (let carrier: HTMLElement | null = image; carrier && carrier !== paragraph; carrier = carrier.parentElement) {
        const style = this.view.getComputedStyle(carrier);
        if (carrier !== image && style.overflowY !== "visible") { supported = false; break; }
        if (style.float !== "none" && style.position === "static" && style.transform === "none"
          && !floating && (carrier === image || (carrier.querySelectorAll("img").length === 1
            && !this.hasVisibleText(carrier.textContent ?? "")))) {
          floating = carrier;
          continue;
        }
        if (style.display !== "inline" || !this.hasRangeFragmentSafePosition(carrier, style)
          || style.float !== "none" || style.transform !== "none") { supported = false; break; }
      }
      if (!supported) continue;
      const style = this.view.getComputedStyle(paragraph);
      const lineHeight = parseFloat(style.lineHeight) || parseFloat(style.fontSize) * 1.2;
      const rect = image.getBoundingClientRect();
      const frame = floating?.getBoundingClientRect();
      const frameStyle = floating ? this.view.getComputedStyle(floating) : null;
      const extraWidth = frame ? Math.max(0, frame.width - rect.width) : 0;
      const extraHeight = frame ? Math.max(0, frame.height - rect.height) : 0;
      const frameMargins = (first: "marginLeft" | "marginTop", second: "marginRight" | "marginBottom") =>
        frameStyle ? Math.max(0, parseFloat(frameStyle[first]) || 0) + Math.max(0, parseFloat(frameStyle[second]) || 0) : 0;
      const maximumHeight = bodyHeight - lineHeight - Math.max(0, parseFloat(style.marginTop))
        - extraHeight - frameMargins("marginTop", "marginBottom");
      const maximumWidth = paragraph.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight)
        - extraWidth - frameMargins("marginLeft", "marginRight");
      if (!(maximumHeight > 0 && maximumWidth > 0 && rect.width > 0 && rect.height > 0)) continue;
      // Several fitting pictures may make their paragraph tall. Judge this indivisible image's
      // own line with its original inline carriers; the Range fragmenter can carry the others.
      let tooTall = rect.height > bodyHeight;
      if (!tooTall && rect.height > maximumHeight) {
        let isolated = image.cloneNode(true) as HTMLElement;
        for (let carrier = image.parentElement; carrier && carrier !== paragraph; carrier = carrier.parentElement) {
          const wrapper = carrier.cloneNode(false) as HTMLElement;
          wrapper.appendChild(isolated);
          isolated = wrapper;
        }
        const imageLine = paragraph.cloneNode(false) as HTMLElement;
        imageLine.appendChild(isolated);
        tooTall = ptToPx(this.measureElement(imageLine, dims, sectionIndex).heightPt) > bodyHeight;
      }
      if (!tooTall && rect.left >= paperLeft - 1 && rect.right <= paperRight + 1) continue;
      const ratio = Math.min(1, maximumWidth / rect.width, maximumHeight / rect.height);
      if (ratio >= 1) continue;
      changed = true;
      image.style.setProperty("width", `${rect.width * ratio}px`, "important");
      image.style.setProperty("height", `${rect.height * ratio}px`, "important");
      image.style.setProperty("min-width", "0", "important");
      image.style.setProperty("min-height", "0", "important");
      if (floating && floating !== image) {
        // Tight-wrap frames may have explicit dimensions. Their contour follows the fitted
        // image, retaining the frame's original padding/border/line-box clearance.
        floating.style.setProperty("box-sizing", "border-box", "important");
        floating.style.setProperty("width", `${rect.width * ratio + extraWidth}px`, "important");
        floating.style.setProperty("height", `${rect.height * ratio + extraHeight}px`, "important");
        floating.style.setProperty("min-width", "0", "important");
        floating.style.setProperty("min-height", "0", "important");
      }
    }
    return changed;
  }

  /** Fit to the actual page after a section transition or running field changes its body band. */
  private fitBlockPicturesToPage(block: MeasuredBlock, dims: PageDimensions, bodyHeight: number): MeasuredBlock | null {
    if (!block.element.querySelector("img")) return null;
    const host = this.document.createElement("div");
    host.style.cssText = `position:absolute;visibility:hidden;left:-9999px;width:${dims.contentWidth}pt`;
    const clone = block.element.cloneNode(true) as HTMLElement;
    host.appendChild(clone);
    this.stagingElement.appendChild(host);
    try {
      if (!this.fitOversizedPictures(host, dims, block.sectionIndex, bodyHeight)) return null;
      return { ...block, ...this.measureElement(clone, dims, block.sectionIndex) };
    } finally {
      clone.remove();
      host.remove();
    }
  }

  /** Reflow an over-wide table into its containing band without shrinking its text. */
  private fitOverwideTables(section: HTMLElement, dims: PageDimensions): void {
    const sectionLeft = section.getBoundingClientRect().left;
    const paperLeft = sectionLeft - ptToPx(dims.marginLeft);
    const paperRight = sectionLeft + ptToPx(dims.contentWidth + dims.marginRight);
    const fitted = new Set<HTMLTableElement>();
    // Outer tables are visited first: a nested table is then fitted against its actual cell.
    for (const table of Array.from(section.querySelectorAll<HTMLTableElement>("table"))) {
      this.checkpoint();
      if (table.closest("#pagination-hf-registry, #pagination-footnote-registry, #pagination-comment-margin-registry")) continue;
      if (table.dataset.docxFixedWidth === "true") continue;
      const parent = table.parentElement;
      if (!parent) continue;
      const rect = table.getBoundingClientRect();
      const outer = parent.closest("table");
      // Body content may intentionally extend into a margin. Preserve that geometry while all
      // of it remains on the paper; nested grids of a fitted table must fit their new cells.
      if (!outer || !fitted.has(outer)) {
        if (rect.left >= paperLeft - 1 && rect.right <= paperRight + 1) continue;
      }
      const style = this.view.getComputedStyle(table);
      const parentStyle = this.view.getComputedStyle(parent);
      if (style.position === "absolute" || style.position === "fixed") continue;
      const available = parent.clientWidth - parseFloat(parentStyle.paddingLeft)
        - parseFloat(parentStyle.paddingRight) - Math.max(0, parseFloat(style.marginLeft))
        - Math.max(0, parseFloat(style.marginRight));
      const width = rect.width;
      if (!(available > 0) || width <= available + 1) continue;

      // Browser-resolved columns include grid gaps and spanning cells. Preserve their relative
      // widths while allowing the cell text to wrap in the narrower grid on every continuation.
      const columns = Array.from(table.querySelectorAll<HTMLTableColElement>(":scope > colgroup > col"));
      const columnWidths = columns.map(column => column.getBoundingClientRect().width);
      const total = columnWidths.reduce((sum, value) => sum + value, 0);
      const cells = Array.from(table.rows).flatMap(row => Array.from(row.cells));
      const cellWidths = cells.map(cell => parseFloat(this.view.getComputedStyle(cell).width));
      table.style.setProperty("width", `${available}px`, "important");
      table.style.setProperty("min-width", "0", "important");
      table.style.setProperty("table-layout", "fixed", "important");
      for (const group of Array.from(table.children).filter(child => child.localName === "colgroup"))
        (group as HTMLElement).style.setProperty("width", "auto", "important");
      columns.forEach((column, index) => {
        if (total > 0) column.style.setProperty("width", `${columnWidths[index] / total * 100}%`, "important");
      });
      cells.forEach((cell, index) => {
        cell.style.setProperty("width", total > 0 ? "auto" : `${cellWidths[index] * available / width}px`, "important");
        cell.style.setProperty("min-width", "0", "important");
      });
      fitted.add(table);
    }
    // The tabs in them were set for wider cells.
    resolveTabStops([...new Set([...fitted].flatMap(table => tabbedParagraphs(table)))]);
  }

  /**
   * Flatten the converter's `section.endnotes > ol > li > p` presentation into
   * ordinary paragraph blocks. This preserves paragraph formatting and canonical
   * p:en/en:en identities while allowing the existing paragraph fragmenter to
   * split a long endnote across page boundaries.
   */
  private measureSafeEndnoteBlocks(
    section: HTMLElement,
    dims: PageDimensions,
    sectionIndex: number,
  ): MeasuredBlock[] | null {
    const sectionChildren = Array.from(section.children) as HTMLElement[];
    const list = sectionChildren.find((child) => child.tagName === "OL");
    if (
      !list
      || sectionChildren.some((child) => child.tagName !== "HR" && child !== list)
      || Array.from(list.children).some((child) => child.tagName !== "LI")
    ) {
      return null;
    }

    const items = Array.from(list.children) as HTMLElement[];
    if (items.length === 0 || items.some((item) =>
      item.children.length === 0
      || Array.from(item.children).some((child) => child.tagName !== "P")
    )) {
      return null;
    }

    const blocks: MeasuredBlock[] = [];
    const sectionStyle = this.view.getComputedStyle(section);
    for (const rule of sectionChildren.filter((child) => child.tagName === "HR")) {
      this.checkpoint();
      const clonedRule = rule.cloneNode(true) as HTMLElement;
      // The rule leaves its section when flattened, so preserve the section-scoped
      // print styling before measuring and painting the detached clone.
      const ruleStyle = this.view.getComputedStyle(rule);
      for (const property of ["height", "width", "max-width", "border", "background-color", "color",
        "margin-top", "margin-right", "margin-bottom", "margin-left"]) {
        clonedRule.style.setProperty(property, ruleStyle.getPropertyValue(property));
      }
      if (blocks.length === 0) {
        clonedRule.style.marginTop = `calc(${sectionStyle.marginTop} + ${ruleStyle.marginTop})`;
      }
      blocks.push(this.measureElement(clonedRule, dims, sectionIndex));
    }

    const listStyle = this.view.getComputedStyle(list);
    for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
      this.checkpoint();
      const item = items[itemIndex];
      const ownerAnchorId = item.dataset.sourceAnchorId;
      const paragraphs = Array.from(item.children) as HTMLElement[];
      for (let paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex++) {
        this.checkpoint();
        const paragraph = paragraphs[paragraphIndex];
        // The flattened clone no longer has the section/ol/li ancestors that supplied the
        // source's computed layout. Validate while the real paragraph is still attached; the
        // marker below records that completed check for canFragmentParagraph(), whose detached
        // clone cannot obtain meaningful computed styles. A richer custom endnote falls back to
        // the established indivisible section path instead of being range-split incorrectly.
        if (!this.hasRangeFragmentSafeLayout(paragraph)) {
          return null;
        }

        const clone = paragraph.cloneNode(true) as HTMLElement;
        clone.dataset.paginationSafeEndnote = "true";
        this.preserveInheritedPresentation(clone, this.view.getComputedStyle(paragraph));
        clone.style.paddingLeft ||= listStyle.paddingLeft;

        // Older/custom producers may put the endnote identity only on the li.
        // Mirror it into the visible paragraph without displacing the paragraph's
        // own identity, matching current converter output.
        if (ownerAnchorId && !Array.from(
          clone.querySelectorAll<HTMLElement>("[data-source-anchor-id]"),
        ).some((node) => node.dataset.sourceAnchorId === ownerAnchorId)) {
          const owner = this.document.createElement("span");
          owner.dataset.sourceAnchorId = ownerAnchorId;
          while (clone.firstChild) owner.appendChild(clone.firstChild);
          clone.appendChild(owner);
        }

        if (paragraphIndex === 0) {
          // Flattening must preserve both ends of the converter's endnote link and the list's
          // numbering format. The outer id survives only on the leading range fragment; normal
          // continuation cleanup removes it from every later fragment.
          const itemId = item.id;
          if (itemId) {
            if (clone.id && clone.id !== itemId) return null;
            clone.id = itemId;
          }
          if (!clone.querySelector('[data-endnote-number]')) {
            const value = parseInt(item.getAttribute("value") || String(itemIndex + 1), 10);
            const marker = this.formatOrderedListMarker(
              Number.isFinite(value) ? value : itemIndex + 1,
              listStyle.listStyleType,
            );
            clone.insertBefore(this.document.createTextNode(`${marker}. `), clone.firstChild);
          }
        }
        blocks.push(this.measureElement(clone, dims, sectionIndex));
      }
    }

    return blocks;
  }

  /** Render the CSS ordered-list formats emitted by the converter after an endnote is flattened. */
  private formatOrderedListMarker(value: number, listStyleType: string): string {
    const format = (() => {
      switch (listStyleType) {
        case "lower-roman": return "lowerRoman";
        case "upper-roman": return "upperRoman";
        case "lower-alpha":
        case "lower-latin": return "lowerLetter";
        case "upper-alpha":
        case "upper-latin": return "upperLetter";
        default: return "decimal";
      }
    })();
    return formatPageNumber(value, format);
  }

  /**
   * Flows a multi-column (`w:cols`) section's children into CSS-multicol container
   * blocks. Word lays such a section out as N columns inside the same body extent;
   * a `column-count` container reproduces that geometry, and the paginator
   * then places each container as one ordinary measured block. A container grows
   * greedily until it would exceed the smallest page body available to the section.
   * Final continuous sections fill that height sequentially; other sections retain
   * balancing. A long columned section still splits across pages at block
   * boundaries. Each child lands in exactly one container, so anchors never
   * duplicate. An explicit page break child passes through as its own block, which
   * ends the current container and lets the normal flow logic turn the page.
   */
  private buildColumnBlocks(
    section: HTMLElement,
    dims: PageDimensions,
    sectionIndex: number,
    columnCount: number,
    columnGapPt: number,
    sequential = false,
  ): MeasuredBlock[] {
    const children = Array.from(section.children) as HTMLElement[];
    const blocks: MeasuredBlock[] = [];
    const maxFragmentHeight = this.smallestEffectiveContentHeight(dims, sectionIndex);

    const isBreak = (child: HTMLElement) =>
      child.dataset.pageBreak === "true" ||
      child.classList.contains(`${this.cssPrefix}break`);

    const makeContainer = (slice: HTMLElement[]): HTMLElement => {
      const container = this.document.createElement("div");
      container.dataset.paginationColumns = "true";
      container.style.columnCount = String(columnCount);
      container.style.columnGap = `${columnGapPt}pt`;
      if (sequential) {
        container.dataset.paginationSequentialColumns = "true";
        container.style.columnFill = "auto";
        container.style.maxHeight = `${maxFragmentHeight}pt`;
      }
      for (const child of slice) {
        container.appendChild(child.cloneNode(true));
      }
      this.alignFloatingTables(container, dims);
      if (sequential) this.liftColumnSpaceBefore(container, dims);
      return container;
    };

    let start = 0;
    while (start < children.length) {
      this.checkpoint();
      if (isBreak(children[start])) {
        blocks.push(this.measureElement(children[start], dims, sectionIndex));
        start++;
        continue;
      }

      // Grow the container one child at a time. Even a single oversized child is
      // emitted alone, preserving the established oversized-block fallback.
      let end = start + 1;
      let container = makeContainer(children.slice(start, end));
      if (sequential && this.columnContainerOverflows(container, dims)) {
        // An indivisible child that exceeds all available columns keeps the established
        // oversized-block path; a constrained box must not hide it in an extra column.
        container.style.columnFill = "balance";
        container.style.maxHeight = "";
      }
      let measured = this.measureElement(container, dims, sectionIndex);
      while (end < children.length && !isBreak(children[end])) {
        this.checkpoint();
        const candidate = makeContainer(children.slice(start, end + 1));
        const candidateMeasured = this.measureElement(candidate, dims, sectionIndex);
        if (candidateMeasured.heightPt > maxFragmentHeight
          || (sequential && this.columnContainerOverflows(candidate, dims))) break;
        container = candidate;
        measured = candidateMeasured;
        end++;
      }

      blocks.push({
        element: container,
        sectionIndex,
        heightPt: measured.heightPt,
        marginTopPt: measured.marginTopPt,
        marginBottomPt: measured.marginBottomPt,
        keepWithNext: false,
        keepLines: false,
        pageBreakBefore: false,
        isPageBreak: false,
        isWordParagraph: false,
      });
      start = end;
    }

    return blocks;
  }

  /** Keep Word's paragraph space-before in the ordinary inter-block spacing budget. */
  private liftColumnSpaceBefore(container: HTMLElement, dims: PageDimensions): void {
    container.style.marginTop = "";
    const first = container.firstElementChild as HTMLElement | null;
    if (!first || !this.isWordParagraphElement(first)) return;
    const host = this.document.createElement("div");
    host.style.width = `${dims.contentWidth}pt`;
    host.appendChild(container);
    this.stagingElement.appendChild(host);
    try {
      const spaceBefore = first.dataset.paginationColumnSpaceBefore
        ?? this.view.getComputedStyle(first).marginTop;
      first.dataset.paginationColumnSpaceBefore = spaceBefore;
      first.style.marginTop = "0";
      container.style.marginTop = spaceBefore;
    } finally {
      container.remove();
      host.remove();
    }
  }

  /** A height-constrained multicol box overflows horizontally when it needs another column. */
  private columnContainerOverflows(element: HTMLElement, dims: PageDimensions): boolean {
    const host = this.document.createElement("div");
    host.style.width = `${dims.contentWidth}pt`;
    const clone = element.cloneNode(true) as HTMLElement;
    host.appendChild(clone);
    this.stagingElement.appendChild(host);
    try {
      if (clone.scrollWidth > clone.clientWidth + 1 || clone.scrollHeight > clone.clientHeight + 1) return true;
      // Keep-lines paragraphs must fit as a whole. A constrained column container
      // can report only its first partial box, even when scrollWidth still fits.
      // Move that source paragraph to the next page before print clips its text.
      return Array.from(clone.querySelectorAll<HTMLElement>('[data-keep-lines="true"]'))
        .some(paragraph => paragraph.getClientRects().length > 1);
    } finally {
      host.remove();
    }
  }

  /** CSS may break a column's table internally; protect row features it cannot model. */
  private canFragmentColumnTable(element: HTMLElement, container = element): boolean {
    const table = this.blockTable(element);
    return !!table && !container.querySelector('[data-footnote-id]') && !table.querySelector('table, [rowspan]:not([rowspan="1"]), '
      + '[data-docx-header-row="true"], [data-docx-cant-split="true"], [data-keep-with-next="true"]');
  }

  /** Reflow a column child stream against the actual remaining body band. */
  private reflowColumns(
    block: MeasuredBlock,
    dims: PageDimensions,
    availableHeightPt: number,
  ): MeasuredBlock[] | null {
    if (block.element.dataset.paginationColumns !== "true" || availableHeightPt <= 0) return null;
    const sequential = block.element.dataset.paginationSequentialColumns === "true";
    const height = Math.min(availableHeightPt, this.smallestEffectiveContentHeight(dims, block.sectionIndex));
    const children = Array.from(block.element.children) as HTMLElement[];
    const make = (slice: HTMLElement[], limit: number): HTMLElement => {
      const container = block.element.cloneNode(false) as HTMLElement;
      if (sequential) {
        container.style.columnFill = "auto";
        container.style.maxHeight = `${limit}pt`;
      }
      for (const child of slice) container.appendChild(child.cloneNode(true));
      if (sequential) this.liftColumnSpaceBefore(container, dims);
      return container;
    };
    const fits = (slice: HTMLElement[]) => {
      const candidate = make(slice, height);
      return this.measureElement(candidate, dims, block.sectionIndex).heightPt <= height
        && !this.columnContainerOverflows(candidate, dims);
    };
    if (fits(children)) {
      if (!sequential || (block.element.style.columnFill === "auto"
        && Math.abs(parseFloat(block.element.style.maxHeight) - height) < 0.01)) return null;
      return [this.measureElement(make(children, height), dims, block.sectionIndex)];
    }

    let end = 0;
    while (end < children.length && fits(children.slice(0, end + 1))) { this.checkpoint(); end++; }
    let head = children.slice(0, end);
    let tail = children.slice(end);
    // Range line geometry is monotone only within one column. Analyze the source there,
    // while every fit probe measures its complete prefix in the real multicol container.
    const host = this.document.createElement("div");
    const count = Number(block.element.style.columnCount);
    const gap = parseFloat(block.element.style.columnGap);
    const columnWidth = (dims.contentWidth - (count - 1) * gap) / count;
    host.style.width = `${columnWidth}pt`;
    const source = children[end].cloneNode(true) as HTMLElement;
    host.appendChild(source);
    this.stagingElement.appendChild(host);
    let split: { head: HTMLElement; tail: HTMLElement } | null = null;
    try {
      const fitsChild = (candidate: HTMLElement) => fits([...head, candidate]);
      // Column notes and complex table boundaries still require their own placement rules.
      // Preserve the existing whole-child fallback for those shapes.
      if (!block.element.querySelector("[data-footnote-id]")) {
        const measured = this.measureElement(source, { ...dims, contentWidth: columnWidth }, block.sectionIndex);
        if (this.canFragmentParagraph({ ...measured, element: source })) {
          const paragraph = this.splitParagraphAtLargestFit(source, fitsChild, {
            preserveWidowLines: source.dataset.widowControl !== "false",
          });
          if (paragraph.kind === "split") split = paragraph;
        } else if (this.fragmentParagraphs) {
          split = this.splitParagraphGroup(source, fitsChild, { bodyParagraph: true });
        }
        if (!split && this.canFragmentColumnTable(source)) {
          split = this.splitTableAtRows(source, fitsChild, false);
        }
      }
    } finally {
      host.remove();
    }
    if (split) {
      head = [...head, split.head];
      tail = [split.tail, ...children.slice(end + 1)];
      delete split.tail.dataset.paginationColumnSpaceBefore;
    } else {
      while (end > 0 && children[end - 1].dataset.keepWithNext === "true") end--;
      head = children.slice(0, end);
      tail = children.slice(end);
    }
    if (head.length === 0) return null;
    const parts = [make(head, height), make(tail, this.smallestEffectiveContentHeight(dims, block.sectionIndex))];
    delete parts[0].dataset.paginationColumnTail;
    parts[1].dataset.paginationColumnTail = "true";
    this.reconcileFragmentIdentities(parts[0], parts[1]);
    return parts.map(element => this.measureElement(element, dims, block.sectionIndex));
  }

  /**
   * Measures one element in the same hidden staging context used for the source blocks.
   * This is intentionally DOM-based: table row heights cannot be inferred from individual
   * rows because wrapping and collapsed borders change the height of a fragment.
   */
  private measureElement(
    element: HTMLElement,
    dims: PageDimensions,
    sectionIndex: number,
    preceding: readonly HTMLElement[] = [],
    pageNumber = Number(element.dataset.paginationPhysicalPage ?? 1),
  ): MeasuredBlock {
    element.dataset.paginationSection = String(sectionIndex);
    const measurementHost = this.document.createElement("div");
    measurementHost.style.position = "absolute";
    measurementHost.style.visibility = "hidden";
    measurementHost.style.left = "-9999px";
    measurementHost.style.width = `${dims.contentWidth}pt`;

    const measuredElement = element.cloneNode(true) as HTMLElement;
    this.appendSectionContent(measurementHost,
      [...preceding.map(previous => previous.cloneNode(true) as HTMLElement), measuredElement], dims);
    this.stagingElement.appendChild(measurementHost);

    let prefixTop: number | undefined;
    if (measuredElement.querySelector('[data-docx-frame-clearance]') || this.prepareFlow(measurementHost, dims, pageNumber)) {
      // Compare the same admitted prefix with and without this prospective block. An ordinary
      // sentinel measures flow, excluding float overhang that has its own frame extent budget.
      const sentinel = this.document.createElement('div');
      sentinel.style.cssText = `height:1px;margin:${collapsedBlockMarginsPx(this.view, measuredElement).topPx}px 0 0`;
      measuredElement.replaceWith(sentinel);
      this.prepareFlow(measurementHost, dims, pageNumber);
      prefixTop = sentinel.getBoundingClientRect().top;
      sentinel.replaceWith(measuredElement);
      this.prepareFlow(measurementHost, dims, pageNumber);
    }
    const rect = measuredElement.getBoundingClientRect();
    const margins = collapsedBlockMarginsPx(this.view, measuredElement);
    let clearancePt = 0;
    if (this.hasFlowExclusion(preceding)) {
      // A table/formatting context can move below a float without growing its own box.
      // Replace it briefly with an ordinary block to measure the un-cleared position;
      // inserting a sibling instead would count the table's top margin twice.
      clearancePt = pxToPt(Math.max(0, rect.top - this.unclearedBlockTop(measuredElement)));
    }
    if (prefixTop !== undefined) clearancePt += pxToPt(rect.top - prefixTop);
    const frameBottoms = Array.from(measurementHost.querySelectorAll<HTMLElement>('[data-docx-frame-exclusion] > [data-docx-text-frame]'))
      .filter(frame => !frame.closest('[data-docx-textbox]'))
      .map(frame => this.frameExclusionRectangle(frame).bottom - rect.top);
    const heightPt = pxToPt(Math.max(rect.height, ...this.floatingPictureCarriers(measuredElement)
      .map(picture => picture.getBoundingClientRect().bottom - rect.top)));
    const measured: MeasuredBlock = {
      element,
      sectionIndex,
      heightPt,
      trailingLeadingPt: this.lastLineTrailingLeadingPt(measuredElement),
      clearancePt,
      frameExtentPt: frameBottoms.length ? Math.max(0, pxToPt(Math.max(...frameBottoms))) : undefined,
      marginTopPt: pxToPt(margins.topPx),
      marginBottomPt: pxToPt(margins.bottomPx),
      keepWithNext: element.dataset.keepWithNext === "true",
      keepLines: element.dataset.keepLines === "true",
      pageBreakBefore: element.dataset.pageBreakBefore === "true",
      isPageBreak:
        element.dataset.pageBreak === "true" ||
        element.classList.contains(`${this.cssPrefix}break`),
      isWordParagraph: this.hasParagraphSpacing(measuredElement),
    };

    this.stagingElement.removeChild(measurementHost);
    return measured;
  }

  /**
   * Returns the contiguous keep-with-next chain beginning at a block.
   *
   * A hard page break or a page-break-before directive is stronger than a
   * keep-with-next directive, so it terminates the chain. The caller only
   * keeps a chain together when the whole chain or a valid first fragment can fit on a fresh page.
   */
  private getKeepWithNextChain(blocks: MeasuredBlock[], startIndex: number): MeasuredBlock[] {
    const firstBlock = blocks[startIndex];
    if (!firstBlock) return [];

    const chain = [firstBlock];
    let lastIndex = startIndex;

    while (blocks[lastIndex].keepWithNext) {
      const nextBlock = blocks[lastIndex + 1];
      if (!nextBlock || nextBlock.isPageBreak || nextBlock.pageBreakBefore) {
        break;
      }

      chain.push(nextBlock);
      lastIndex++;
    }

    return chain;
  }

  /**
   * Measures the visible body height of a keep-with-next chain using the same
   * collapsed-margin rules as normal block placement. The trailing margin is
   * intentionally excluded, matching the individual block fit check.
   */
  private measureKeepWithNextChainHeight(
    chain: MeasuredBlock[],
    previousMarginBottomPt: number,
    isFirstOnPage: boolean,
    pageInSection: number
  ): { flowHeight: number; frameBottom: number } {
    const firstBlock = chain[0];
    if (!firstBlock) return { flowHeight: 0, frameBottom: 0 };

    const firstMarginTop = this.effectiveBlockMarginTop(
      firstBlock,
      previousMarginBottomPt,
      isFirstOnPage,
      pageInSection
    );
    let bodyHeight = firstMarginTop + firstBlock.heightPt;
    let frameBottom = firstMarginTop + (firstBlock.frameExtentPt ?? 0);

    for (let index = 1; index < chain.length; index++) {
      const previousBlock = chain[index - 1];
      const block = chain[index];
      bodyHeight += Math.max(previousBlock.marginBottomPt, block.marginTopPt) + (block.clearancePt ?? 0);
      frameBottom = Math.max(frameBottom, bodyHeight + (block.frameExtentPt ?? 0));
      bodyHeight += block.heightPt;
    }

    return { flowHeight: bodyHeight, frameBottom };
  }

  /** Word paragraphs render as `p`, or as `h1`–`h6` when their style has an outline level. */
  private isWordParagraphElement(element: HTMLElement): boolean {
    return element.tagName === "P" || /^H[1-6]$/.test(element.tagName);
  }

  /**
   * Whether a laid-out block's top margin is Word paragraph space-before: a paragraph's own, or
   * that of the box around a bordered run of paragraphs, which carries the run's (issue #1677).
   */
  private hasParagraphSpacing(element: HTMLElement): boolean {
    return this.isWordParagraphElement(element) || this.isBorderGroup(element);
  }

  /**
   * The extra leading an auto line-spacing multiple puts below the text of a laid-out paragraph's
   * last line. Word puts that leading below the text (issue #908), and a page's last line needs
   * only its text height: the leading may run past the bottom margin (issue #1571). Only text the
   * converter's lift holds at the top of its line box qualifies; a run laid out with CSS's split
   * leading would paint below its text height, and pictures, bottom borders and padding keep the
   * full line. The smallest run bounds the leading below every run's text. Word centres a grid
   * line's text instead, so half of that line's extra height lies below its text (#1551). Mixed text's
   * line metrics carry their own lines, of which only a grid line's leading qualifies.
   */
  private lastLineTrailingLeadingPt(paragraph: HTMLElement): number {
    const style = this.view.getComputedStyle(paragraph);
    const multiple = parseFloat(style.getPropertyValue("--docx-auto-line-spacing"));
    const grid = parseFloat(style.getPropertyValue("--docx-line-grid")) > 0;
    if (!(multiple > 1 || grid) || !this.isWordParagraphElement(paragraph) || paragraph.querySelector("img, svg")
      || parseFloat(style.paddingBottom) > 0 || parseFloat(style.borderBottomWidth) > 0) return 0;
    const metric = Array.from(paragraph.querySelectorAll<HTMLElement>("[data-docx-line-metric]")).at(-1);
    if (metric) return metric.dataset.docxLineMetric === "grid" && isMixedLineMetric(metric)
      ? pxToPt((Number(metric.dataset.docxLineGrid) - Number(metric.dataset.docxLineNatural)) / 2) : 0;
    let leading = Infinity;
    let checked: Element | null = null;
    const walker = this.document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    for (let text = walker.nextNode(); text; text = walker.nextNode()) {
      if (!/\S/.test(text.textContent ?? "")) continue;
      let run = text.parentElement!;
      while (run !== paragraph && run.parentElement !== paragraph) run = run.parentElement!;
      if (run === checked) continue;
      checked = run;
      const runStyle = this.view.getComputedStyle(run);
      const height = parseFloat(runStyle.lineHeight);
      const native = grid ? parseFloat((run as HTMLElement).style.getPropertyValue("--docx-word-native-height")) : NaN;
      const natural = native > 0 ? native : height / multiple;
      // The lift is `top: (natural - height) / 2`, or none in a grid line; anything else leaves the text elsewhere.
      if (!(native > 0 || multiple > 1) || runStyle.position !== "relative"
        || !(Math.abs(parseFloat(runStyle.top) - (native > 0 ? 0 : (natural - height) / 2)) < 0.01)) return 0;
      leading = Math.min(leading, native > 0 ? (height - natural) / 2 : height - natural);
    }
    return Number.isFinite(leading) ? pxToPt(leading) : 0;
  }

  /**
   * The height a block needs above the bottom of the page; see `MeasuredBlock.trailingLeadingPt`.
   * Before compatibility mode 15 the leading may also run under a note band; from mode 15 the band
   * clears the full line box, and only the page foot lets the leading run past (#1751).
   */
  private fitHeightPt(block: MeasuredBlock, aboveNotes = false): number {
    const leading = aboveNotes && this.compatibilityMode >= 15 ? 0 : block.trailingLeadingPt ?? 0;
    return Math.max(0, block.heightPt - leading);
  }

  /** The leading a block placed in `availablePt` lets run past: its last line fits only by its text height. */
  private droppedLeadingPt(block: MeasuredBlock, availablePt: number): number {
    return block.heightPt > availablePt ? block.heightPt - this.fitHeightPt(block) : 0;
  }

  private shouldSuppressPageTopSpacing(
    block: MeasuredBlock,
    isFirstOnPage: boolean,
    pageInSection: number
  ): boolean {
    return isFirstOnPage && pageInSection > 1 && block.isWordParagraph === true;
  }

  /**
   * Resolves the part of a block's top margin that consumes the current page.
   *
   * In Word's native DOCX layout, paragraph space-before is suppressed when a paragraph is the
   * first body block on a later page of the SAME section. The first page of a document/section is
   * the exception and keeps its spacing. Tables and other block margins are not paragraph spacing,
   * so they continue to use the ordinary CSS collapsing rule.
   */
  private effectiveBlockMarginTop(
    block: MeasuredBlock,
    previousMarginBottomPt: number,
    isFirstOnPage: boolean,
    pageInSection: number
  ): number {
    const margin = this.shouldSuppressPageTopSpacing(block, isFirstOnPage, pageInSection) ? 0
      : isFirstOnPage ? block.marginTopPt
        : Math.max(block.marginTopPt, previousMarginBottomPt) - previousMarginBottomPt;
    return margin + (block.clearancePt ?? 0);
  }

  /** Clone a source block with the same page-top spacing decision used by the height budget. */
  private cloneBlockForPage(
    block: MeasuredBlock,
    isFirstOnPage: boolean,
    pageInSection: number,
    availablePt = Infinity,
  ): HTMLElement {
    const clone = block.element.cloneNode(true) as HTMLElement;
    // A last line that fits only by its text height ends the block there; its leading runs past.
    if (this.droppedLeadingPt(block, availablePt) > 0) {
      clone.style.setProperty("--docx-word-text-height", `${this.fitHeightPt(block)}pt`);
      clone.style.height = "var(--docx-word-text-height)";
    }
    // Freeze the measured column band. Chromium print can omit the first line of
    // later columns when their extent is expressed only as max-height.
    if (clone.dataset.paginationSequentialColumns === "true" && clone.style.columnFill === "auto"
      && block.heightPt >= parseFloat(clone.style.maxHeight) - pxToPt(1 / 64)) {
      clone.style.height = clone.style.maxHeight;
      clone.style.maxHeight = "";
    }
    if (this.shouldSuppressPageTopSpacing(block, isFirstOnPage, pageInSection)) {
      clone.style.setProperty("margin-top", "0", "important");
    }
    return clone;
  }

  /** Horizontal body geometry follows the source section, independently of the page's bands. */
  private horizontalSectionDimensions(element: HTMLElement, page: PageDimensions): PageDimensions {
    const section = element.closest<HTMLElement>('[data-pagination-section]')?.dataset.paginationSection;
    const dims = section === undefined ? undefined : this.bodySectionDimensions.get(Number(section));
    return dims ? this.mirroredPages.has(page) ? this.mirrored(dims) : dims : page;
  }

  /** The margins of an even page when pages face each other: the inside and outside trade places. */
  private mirrored(dims: PageDimensions): PageDimensions {
    const page = { ...dims, marginLeft: dims.marginRight, marginRight: dims.marginLeft };
    this.mirroredPages.set(page, dims);
    return page;
  }

  /** The dimensions of a page with this printed number, from its section's or from those of another page of it. */
  private facing(dims: PageDimensions, displayed: number): PageDimensions {
    const own = this.mirroredPages.get(dims) ?? dims;
    return this.mirrorMargins && displayed % 2 === 0 ? this.mirrored(own) : own;
  }

  /** Use the same ordinary block containers for physical pages and fragment measurement prefixes. */
  private appendSectionContent(host: HTMLElement, content: readonly HTMLElement[], dims: PageDimensions): void {
    let group: HTMLElement | undefined;
    let groupLeft = NaN, groupWidth = NaN;
    for (const element of content) {
      const section = this.horizontalSectionDimensions(element, dims);
      // The section's tables were measured with the margins of an odd page.
      if (this.mirrorMargins && element.dataset.docxTableHAnchor) this.alignFloatingTable(element, section);
      if (section.marginLeft === dims.marginLeft && section.contentWidth === dims.contentWidth) {
        host.appendChild(element);
        group = undefined;
      } else {
        if (!group || section.marginLeft !== groupLeft || section.contentWidth !== groupWidth) {
          group = this.document.createElement('div');
          group.style.width = `${section.contentWidth}pt`;
          group.style.marginLeft = `${section.marginLeft - dims.marginLeft}pt`;
          host.appendChild(group);
          groupLeft = section.marginLeft;
          groupWidth = section.contentWidth;
        }
        group.appendChild(element);
      }
    }
  }

  private hasFlowExclusion(content: readonly HTMLElement[]): boolean {
    const selector = '[data-docx-edge-picture],[data-docx-shape-exclusion],[data-docx-shape-clearance],[data-docx-frame-exclusion],[data-docx-header-exclusion],[data-docx-anchor-exclusion]';
    return content.some(element => element.matches(selector) || element.querySelector(selector));
  }

  /**
   * Finds footnote references introduced by a sequence of blocks, preserving
   * document order and excluding references already assigned to the page.
   */
  private collectNewFootnoteIds(
    blocks: MeasuredBlock[],
    existingFootnoteIds: string[]
  ): string[] {
    const knownIds = new Set(existingFootnoteIds);
    const newIds: string[] = [];

    for (const block of blocks) {
      this.checkpoint();
      for (const id of this.extractFootnoteRefs(block.element)) {
        if (!knownIds.has(id)) {
          knownIds.add(id);
          newIds.push(id);
        }
      }
    }

    return newIds;
  }

  /**
   * The shortest body available to a section's first, default, or even page.
   * A row fragment must fit every variant, otherwise a later header/footer could
   * send it through the oversized-block fallback again.
   */
  private smallestEffectiveContentHeight(dims: PageDimensions, sectionIndex: number): number {
    return Math.min(
      this.getPageBands(dims, sectionIndex, 1, 1).bodyHeight,
      this.getPageBands(dims, sectionIndex, 2, 2).bodyHeight,
      this.getPageBands(dims, sectionIndex, 3, 3).bodyHeight
    );
  }

  /**
   * Builds a clone of a simple table wrapper containing a contiguous run of rows.
   * The caller supplies complete vertical-merge groups: no rowspan crosses a
   * fragment boundary.
   * Horizontal merges (colspan) are confined to their own row. `repeatedRows` (the table's
   * header rows, on a continuation) are copied in first, marked as repeats.
   */
  private createSimpleTableFragment(
    wrapper: HTMLElement | null,
    table: HTMLTableElement,
    body: HTMLTableSectionElement,
    rows: HTMLTableRowElement[],
    retainAnchor: boolean,
    repeatedRows: HTMLTableRowElement[] = [],
  ): HTMLElement {
    const wrapperClone = wrapper ? wrapper.cloneNode(false) as HTMLElement : null;
    const tableClone = table.cloneNode(false) as HTMLTableElement;

    // The eligibility gate permits only colgroups alongside the body. Keep each
    // colgroup so fixed and proportional column widths remain stable per fragment.
    for (const child of Array.from(table.children)) {
      if (child !== body) {
        tableClone.appendChild(child.cloneNode(true));
      }
    }

    const bodyClone = body.cloneNode(false) as HTMLTableSectionElement;
    for (const row of repeatedRows) {
      // A presentation copy: the original row stays the editor anchor, the bookmark target and
      // the comment, so a comment in a header row is shown once, on the first page.
      const repeat = row.cloneNode(true) as HTMLTableRowElement;
      this.makePresentationCopyInert(repeat, true);
      repeat.dataset.docxRepeatedHeaderRow = "true";
      bodyClone.appendChild(repeat);
    }
    for (const row of rows) {
      bodyClone.appendChild(row.cloneNode(true));
    }
    tableClone.appendChild(bodyClone);
    this.prepareTableFragment?.(tableClone);

    if (!retainAnchor) {
      wrapperClone?.removeAttribute("data-anchor");
      tableClone.removeAttribute("data-anchor");
    }

    if (!wrapperClone) return tableClone;
    // HTML foster-parents bookmarks authored inside a table ahead of it. Keep those targets
    // once, with the first fragment, rather than making the wrapper indivisible or dropping them.
    if (retainAnchor) for (const sibling of Array.from(wrapper!.children)) {
      if (sibling === table) break;
      wrapperClone.appendChild(sibling.cloneNode(true));
    }
    wrapperClone.appendChild(tableClone);
    return wrapperClone;
  }

  /**
   * The row counts after which a table may split: a boundary is safe only after every cell
   * starting above it has ended. Overlapping merges in different columns extend the same
   * indivisible group; HTML rowspan=0 extends through the remainder of the row section. The last
   * entry is always `rows.length`.
   */
  private tableRowGroupEnds(rows: HTMLTableRowElement[]): number[] {
    const ends: number[] = [];
    let mergedEnd = 0;
    for (let index = 0; index < rows.length; index++) {
      this.checkpoint();
      for (const cell of Array.from(rows[index].cells)) {
        mergedEnd = Math.max(mergedEnd, cell.rowSpan === 0
          ? rows.length : Math.min(rows.length, index + cell.rowSpan));
      }
      if (index + 1 >= mergedEnd) ends.push(index + 1);
    }
    return ends;
  }

  /**
   * How many leading rows are the table's header rows (`w:tblHeader`), which a split repeats at
   * the top of each continuation: the run must end at a safe boundary and leave rows to carry.
   */
  private leadingHeaderRowCount(rows: HTMLTableRowElement[], ends: number[]): number {
    let count = 0;
    while (count < rows.length && rows[count].dataset.docxHeaderRow === "true") count++;
    return count === rows.length || !ends.includes(count) ? 0 : count;
  }

  /**
   * Splits an oversized, ordinary table at row boundaries. This only participates
   * in the existing oversized-block fallback; unsupported tables keep the previous
   * overflow behavior rather than risking broken table semantics.
   *
   * Word repeats a table's leading run of header rows (`w:tblHeader`) at the top of every page
   * the table continues on, whatever their height rule (issue #1171), so each continuation
   * starts with copies of them. When the copies leave no room to split the table, it splits as
   * it did without them (`repeatHeaderRows` false).
   */
  private trySplitSimpleOversizedTable(
    block: MeasuredBlock,
    dims: PageDimensions,
    sectionIndex: number,
    repeatHeaderRows = true,
  ): MeasuredBlock[] | null {
    const wrapper = block.element;
    if (
      wrapper.tagName !== "DIV" ||
      block.keepWithNext ||
      block.keepLines ||
      block.pageBreakBefore ||
      block.isPageBreak
    ) {
      return null;
    }

    const table = this.blockTable(wrapper);
    if (!table) return null;

    const body = table.tBodies.length === 1 ? table.tBodies[0] : null;
    if (
      !body ||
      table.tHead ||
      table.tFoot ||
      Array.from(table.children).some(child => child !== body && child.tagName !== "COLGROUP") ||
      table.querySelector("[data-footnote-id]") ||
      wrapper.querySelector("[data-footnote-id]")
    ) {
      return null;
    }

    const rows = Array.from(body.rows);
    const rowGroupEnds = this.tableRowGroupEnds(rows);
    const minimumContentHeight = this.smallestEffectiveContentHeight(dims, sectionIndex);
    // Use the source's full vertical margins while forming groups. Continuation
    // fragments later clear their joining margins, so this conservative bound
    // cannot create a fragment that overflows a header/footer variant.
    const maximumFragmentHeight = minimumContentHeight - block.marginTopPt - block.marginBottomPt;
    if (maximumFragmentHeight <= 0) {
      return null;
    }
    // Word ends a minimum-height row taller than a fresh page at the foot of that page's body
    // and does not carry the rest of its height over (issue #1558). Retry the capped table whole.
    if (this.capMinimumRowHeights(wrapper, table, body, rows, dims, maximumFragmentHeight)) {
      const capped = this.measureElement(wrapper, dims, block.sectionIndex);
      if (capped.heightPt <= maximumFragmentHeight) return [{ ...block, ...capped, keepWithNext: false,
        keepLines: false, pageBreakBefore: false, isPageBreak: false }];
    }

    if (this.fragmentParagraphs) {
      // Body cells and note cells have the same block structure. Continue their paragraphs and
      // nested tables through the shared fragmenter before treating a whole cell as indivisible.
      // A carried table is detached, so restore its styled measurement context for the layout gate.
      const host = !wrapper.isConnected ? this.document.createElement("div") : null;
      const candidate = host ? wrapper.cloneNode(true) as HTMLElement : wrapper;
      if (host) {
        host.style.cssText = `position:absolute;visibility:hidden;left:-9999px;width:${dims.contentWidth}pt`;
        host.appendChild(candidate);
        this.stagingElement.appendChild(host);
      }
      try {
        const recovered = this.recoverOversizedMergedGroups(candidate, maximumFragmentHeight);
        if (recovered) return this.trySplitSimpleOversizedTable({ ...block, element: recovered },
          dims, sectionIndex, repeatHeaderRows);
        const split = this.splitTableContent(candidate, head =>
          this.measureElement(head, dims, block.sectionIndex).heightPt <= maximumFragmentHeight, false, true);
        if (split) {
          this.reconcileFragmentIdentities(split.head, split.tail);
          split.head.style.setProperty("margin-bottom", "0", "important");
          split.tail.style.setProperty("margin-top", "0", "important");
          return [split.head, split.tail].map(element => ({
            ...this.measureElement(element, dims, block.sectionIndex),
            element,
            keepWithNext: false,
            keepLines: false,
            pageBreakBefore: false,
            isPageBreak: false,
          }));
        }
      } finally {
        host?.remove();
      }
    }

    // The header run must end at a safe boundary and leave body rows to carry.
    const headerCount = repeatHeaderRows ? this.leadingHeaderRowCount(rows, rowGroupEnds) : 0;
    const headerRows = rows.slice(0, headerCount);
    const withoutRepeats = (): MeasuredBlock[] | null => {
      if (headerCount === 0) return null;
      const fragments = this.trySplitSimpleOversizedTable(block, dims, sectionIndex, false);
      if (fragments && headerRows.some(row => row.querySelector(EXACT_ROW_CELL) !== null && !rowFits(row))) {
        // Word starts the text after a table with an indivisible oversized exact header on
        // a fresh page. finishPage ignores this marker when the last row already turned it.
        fragments.push({
          ...block,
          element: this.document.createElement("div"),
          heightPt: 0,
          marginTopPt: 0,
          marginBottomPt: 0,
          keepWithNext: false,
          keepLines: false,
          pageBreakBefore: false,
          isPageBreak: true,
        });
      }
      return fragments;
    };

    const groups: HTMLTableRowElement[][] = [];
    // Groups that are a page on their own however they are cut: one exact-height row, or the part
    // of a row that holds one block taller than a page. They are placed alone on a page and clipped.
    const oversizedGroups = new Set<HTMLTableRowElement[]>();
    const rowFits = (row: HTMLTableRowElement) => this.measureElement(
      this.createSimpleTableFragment(wrapper, table, body, [row], true), dims, block.sectionIndex,
    ).heightPt <= maximumFragmentHeight;
    let start = 0;
    let boundaryIndex = 0;
    while (start < rows.length) {
      this.checkpoint();
      let end = start;
      while (boundaryIndex < rowGroupEnds.length) {
        this.checkpoint();
        const candidateEnd = rowGroupEnds[boundaryIndex];
        const candidate = this.createSimpleTableFragment(
          wrapper,
          table,
          body,
          rows.slice(start, candidateEnd),
          start === 0,
          start === 0 ? [] : headerRows,
        );
        const measured = this.measureElement(candidate, dims, block.sectionIndex);
        if (measured.heightPt > maximumFragmentHeight) {
          break;
        }
        end = candidateEnd;
        boundaryIndex++;
      }

      // Header rows left alone at the foot of the first page do not count as its content, and a
      // header run that is not followed on the page by a complete row group is not repeated.
      if (headerCount > 0 && (end === start || (start === 0 && end <= headerCount))) {
        return withoutRepeats();
      }
      if (end === start) {
        // Even one complete row group cannot fit a page. Word breaks a row taller than a page
        // between the blocks its cells hold (issue #1202); a merged group keeps the established
        // overflow fallback rather than cutting a merged cell.
        const row = rows[start];
        if (rowGroupEnds[boundaryIndex] !== start + 1) return null;
        for (const piece of this.splitRowAtBlocks(row, rowFits)) {
          const group = [piece.row];
          groups.push(group);
          if (piece.oversized) oversizedGroups.add(group);
        }
        start++;
        boundaryIndex++;
        continue;
      }

      groups.push(rows.slice(start, end));
      start = end;
    }

    if (groups.length < 2) {
      return withoutRepeats();
    }

    const fragments: MeasuredBlock[] = [];
    for (let index = 0; index < groups.length; index++) {
      const isFirst = index === 0;
      const isLast = index === groups.length - 1;
      const fragment = this.createSimpleTableFragment(
        wrapper,
        table,
        body,
        groups[index],
        isFirst,
        isFirst ? [] : headerRows,
      );

      // Keep the source's outer spacing only at the table's real boundaries.
      // Continuation margins would otherwise add blank space at the top/bottom
      // of every paginated fragment.
      if (!isFirst) {
        fragment.style.setProperty("margin-top", "0", "important");
      }
      if (!isLast) {
        fragment.style.setProperty("margin-bottom", "0", "important");
      }

      const measured = this.measureElement(fragment, dims, block.sectionIndex);
      if (
        !oversizedGroups.has(groups[index]) &&
        measured.heightPt + measured.marginTopPt + measured.marginBottomPt >
        minimumContentHeight
      ) {
        return withoutRepeats();
      }

      fragments.push({
        ...measured,
        keepWithNext: false,
        keepLines: false,
        pageBreakBefore: false,
        isPageBreak: false,
      });
    }

    return fragments;
  }

  /**
   * A vertical merge taller than a fresh page has no legal whole-group boundary. Materialize
   * its occupied grid slots as rows: source content stays once at its starting row and empty
   * presentation cells carry the remaining span. The ordinary row/cell fragmenter then owns
   * continuation. Fitting merges, repeated-header groups and authored exact-height rows stay intact.
   * `wrapper` is laid out, so groups are measured in place. This cuts the groups of the first table
   * that has any, a table in a cell included; callers start over with the copy it returns.
   */
  private recoverOversizedMergedGroups(wrapper: HTMLElement, maximumHeight: number): HTMLElement | null {
    const tables = Array.from(wrapper.querySelectorAll("table"));
    for (const [index, table] of tables.entries()) {
      const rows = Array.from(table.rows);
      const starts = [0, ...this.tableRowGroupEnds(rows)];
      const groups = starts.slice(1).map((end, at) => rows.slice(starts[at], end)).filter(group => this.canUnmergeRows(group)
        && pxToPt(group.at(-1)!.getBoundingClientRect().bottom - group[0].getBoundingClientRect().top) > maximumHeight);
      if (groups.length === 0) continue;
      const recovered = wrapper.cloneNode(true) as HTMLElement;
      const targets = Array.from(recovered.querySelectorAll("table")[index].rows);
      for (const group of groups) this.unmergeRows(group).forEach((row, offset) =>
        targets[rows.indexOf(group[0]) + offset].replaceWith(row));
      return recovered;
    }
    return null;
  }

  /** Whether a merged group may be cut: repeated-header groups and authored exact-height rows stay intact. */
  private canUnmergeRows(group: HTMLTableRowElement[]): boolean {
    return group.length > 1 && !group.some(row => row.dataset.docxHeaderRow === "true"
      || row.dataset.docxRowHeightRule === "exact" || row.querySelector(EXACT_ROW_CELL));
  }

  /** Copies of a merged group's rows, each merged cell as its starting cell and empty cells below it. */
  private unmergeRows(group: HTMLTableRowElement[]): HTMLTableRowElement[] {
    const unmerged: HTMLTableRowElement[] = [];
    let slots: Array<{ cell: HTMLTableCellElement; column: number; from: number; to: number }> = [];
    for (let index = 0; index < group.length; index++) {
      this.checkpoint();
      const row = group[index];
      let column = 0;
      for (const cell of Array.from(row.cells)) {
        let occupying;
        while ((occupying = slots.find(slot => slot.from < index && slot.to > index
          && column >= slot.column && column < slot.column + slot.cell.colSpan))) {
          column = occupying.column + occupying.cell.colSpan;
        }
        slots.push({ cell, column, from: index,
          to: cell.rowSpan === 0 ? group.length : Math.min(group.length, index + cell.rowSpan) });
        column += cell.colSpan;
      }
      const clone = row.cloneNode(false) as HTMLTableRowElement;
      for (const slot of slots.filter(slot => slot.from <= index && slot.to > index)
        .sort((a, b) => a.column - b.column)) {
        const cell = slot.cell.cloneNode(slot.from === index) as HTMLTableCellElement;
        cell.removeAttribute("rowspan");
        if (slot.from !== index) {
          this.makePresentationCopyInert(cell, false);
          cell.style.setProperty("border-top", "0", "important");
        }
        if (slot.to > index + 1) cell.style.setProperty("border-bottom", "0", "important");
        clone.appendChild(cell);
      }
      unmerged.push(clone);
      // Only spans still occupying the next row matter; ordinary/expired cells must not
      // accumulate into a history scanned again for every row of a long merged group.
      slots = slots.filter(slot => slot.to > index + 1);
    }
    return unmerged;
  }

  /**
   * Lowers the minimum of each `atLeast` row whose minimum alone makes the row taller than
   * `maximumHeight` until it fits, and reports whether any changed. Content still sets its height.
   */
  private capMinimumRowHeights(
    wrapper: HTMLElement,
    table: HTMLTableElement,
    body: HTMLTableSectionElement,
    rows: HTMLTableRowElement[],
    dims: PageDimensions,
    maximumHeight: number,
  ): boolean {
    const minimums = rows.filter(row => row.dataset.docxRowHeightRule === "atLeast");
    if (minimums.length === 0) return false;
    // Without their content, the rows are as tall as their minimums. One layout measures them all.
    const empty = minimums.map(row => {
      const clone = row.cloneNode(false) as HTMLTableRowElement;
      for (const cell of Array.from(row.cells)) clone.appendChild(cell.cloneNode(false));
      return clone;
    });
    const host = this.document.createElement("div");
    host.style.cssText = `position:absolute;visibility:hidden;left:-9999px;width:${dims.contentWidth}pt`;
    const probe = host.appendChild(this.createSimpleTableFragment(wrapper, table, body, empty, false));
    this.stagingElement.appendChild(host);
    const heights = Array.from(this.blockTable(probe)!.rows, row => pxToPt(row.getBoundingClientRect().height));
    const chrome = pxToPt(probe.getBoundingClientRect().height) - heights.reduce((sum, height) => sum + height, 0);
    host.remove();
    let capped = false;
    minimums.forEach((row, index) => {
      // A quarter point more keeps layout rounding from pushing a part filled to the cap past the band.
      const excess = chrome + heights[index] - maximumHeight;
      if (!(excess > 0)) return;
      const lower = excess + 0.25;
      row.style.setProperty("height", `${Math.max(0, heights[index] - lower)}pt`, "important");
      // The export's border layout recomputes each fragment's row heights from the source height.
      const source = row.dataset.docxSourceRowHeight;
      if (source) row.dataset.docxSourceRowHeight = String(Math.max(0, Number(source) - lower));
      capped = true;
    });
    return capped;
  }

  /**
   * Cuts a row taller than a page into rows that each fit one (`fits`), as Word breaks such a row
   * (issue #1202): every cell keeps, in order, the blocks it holds, and a cell whose blocks are all
   * placed is left empty. A block taller than a page is a piece of its own, marked `oversized`. An
   * exact-height row is not cut: Word starts it on a new page and clips it there. Neither is a row
   * whose cells hold anything but blocks.
   */
  private splitRowAtBlocks(
    row: HTMLTableRowElement,
    fits: (row: HTMLTableRowElement) => boolean,
  ): Array<{ row: HTMLTableRowElement; oversized: boolean }> {
    const cells = Array.from(row.cells);
    const whole = [{ row, oversized: true }];
    if (cells.some(cell => cell.querySelector(`:scope > ${EXACT_ROW_CELL}`))) return whole;
    const pending = cells.map(cell => Array.from(cell.childNodes));
    if (pending.some(nodes => nodes.some(node => node.nodeType !== this.view.Node.ELEMENT_NODE
      && (node.nodeType !== this.view.Node.TEXT_NODE || (node.textContent ?? "").trim() !== "")))) return whole;
    const blocks = pending.map(nodes => nodes.filter(node => node.nodeType === this.view.Node.ELEMENT_NODE) as HTMLElement[]);

    const build = (parts: HTMLElement[][], first: boolean) => {
      const piece = row.cloneNode(false) as HTMLTableRowElement;
      cells.forEach((cell, index) => {
        const clone = cell.cloneNode(false) as HTMLElement;
        for (const element of parts[index]) clone.appendChild(element.cloneNode(true));
        if (!first) {
          clone.removeAttribute("id");
          clone.removeAttribute("data-anchor");
        }
        piece.appendChild(clone);
      });
      if (!first) {
        piece.removeAttribute("id");
        piece.removeAttribute("data-anchor");
      }
      return piece;
    };
    const pieces: Array<{ row: HTMLTableRowElement; oversized: boolean }> = [];
    while (blocks.some(list => list.length > 0)) {
      this.checkpoint();
      // A row is as tall as its tallest cell, so each cell takes the most of its blocks that fit.
      let take = blocks.map((list, index) => {
        let count = 0;
        while (count < list.length
          && fits(build(blocks.map((other, j) => j === index ? list.slice(0, count + 1) : []), true))) count++;
        return count;
      });
      const oversized = take.every(count => count === 0);
      if (oversized) take = blocks.map(list => Math.min(1, list.length));
      pieces.push({ row: build(blocks.map((list, index) => list.slice(0, take[index])), pieces.length === 0), oversized });
      blocks.forEach((list, index) => list.splice(0, take[index]));
    }
    return pieces.length > 0 ? pieces : whole;
  }

  /**
   * DOM endpoints that can finish a paragraph fragment. The flattened UTF-16
   * offsets are checked against the browser's Unicode grapheme segmenter, so a
   * formatting-run boundary can never bisect a surrogate pair, combining
   * sequence, or joined emoji. NBSP/word-joiner boundaries remain indivisible.
   * PAGE/NUMPAGES field results are atomic because splitting their marker would
   * make later substitution duplicate or replace only half of the field.
   */
  private paragraphFragmentEndpoints(
    paragraph: HTMLElement,
    emergencyGraphemeBreaks = false,
  ): ParagraphFragmentEndpoint[] {
    if (paragraph.hasAttribute('data-docx-mixed-lines')) {
      const endpoints: ParagraphFragmentEndpoint[] = [];
      const walker = this.document.createTreeWalker(paragraph,
        this.view.NodeFilter.SHOW_TEXT | this.view.NodeFilter.SHOW_ELEMENT);
      let textOffset = 0, pending = false;
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        this.checkpoint();
        if (node instanceof this.view.HTMLElement && isMixedLineMetric(node)) pending = true;
        if (node.nodeType !== this.view.Node.TEXT_NODE) continue;
        const text = (node as Text).data;
        const spaces = /^\s*/u.exec(text)![0].length;
        if (pending && spaces < text.length) {
          endpoints.push({ node, offset: spaces, textOffset: textOffset + spaces, priority: 2 });
          pending = false;
        }
        textOffset += text.length;
      }
      return endpoints;
    }
    const textNodes: Text[] = [];
    const textStarts = new Map<Text, number>();
    const lastTextByAtomic = new Map<HTMLElement, Text>();
    const layoutAtoms = this.rangeAtomicInlineBoxes(paragraph);
    const mathAtoms = new Set(Array.from(layoutAtoms).filter(atom => atom.dataset.docxMath === "true"));
    const atomicAncestor = (element: Element | null): HTMLElement | null => {
      let outer: HTMLElement | null = null;
      for (let current = element; current && current !== paragraph; current = current.parentElement) {
        if (layoutAtoms.has(current as HTMLElement) || current.matches("[data-field], [data-docx-word-line=true], [data-docx-frame-line]")) {
          outer = current as HTMLElement;
        }
      }
      return outer;
    };
    const breaks: Array<{ element: HTMLElement; textOffset: number }> = [];
    const images: Array<{ element: HTMLElement; textOffset: number }> = [];
    const drawings = new Set(this.fragmentDrawingBoxes(paragraph));
    const walker = this.document.createTreeWalker(paragraph,
      this.view.NodeFilter.SHOW_TEXT | this.view.NodeFilter.SHOW_ELEMENT, {
        acceptNode: node => drawings.has(node as HTMLElement) || mathAtoms.has(node.parentElement!)
          ? this.view.NodeFilter.FILTER_REJECT : this.view.NodeFilter.FILTER_ACCEPT,
      });
    const flattenedChunks: string[] = [];
    let flattenedLength = 0;
    let node: Node | null;
    while ((node = walker.nextNode())) {
      this.checkpoint();
      if (node.nodeType === this.view.Node.ELEMENT_NODE) {
        if ((node as Element).localName === "br") {
          breaks.push({ element: node as HTMLElement, textOffset: flattenedLength });
          flattenedChunks.push("\n");
          flattenedLength++;
        } else if ((node as Element).localName === "img" || mathAtoms.has(node as HTMLElement)) {
          // Images and equations occupy one indivisible object position. Adjacent equations
          // may wrap without whitespace; concatenating their operands would invent a word.
          images.push({ element: node as HTMLElement, textOffset: flattenedLength });
          flattenedChunks.push("\uFFFC");
          flattenedLength++;
        }
        continue;
      }
      const textNode = node as Text;
      textStarts.set(textNode, flattenedLength);
      textNodes.push(textNode);
      flattenedChunks.push(textNode.data);
      flattenedLength += textNode.data.length;
      const field = atomicAncestor(textNode.parentElement);
      if (field) lastTextByAtomic.set(field, textNode);
    }
    const flattenedText = flattenedChunks.join("");
    if (!this.hasVisibleText(flattenedText)) return [];

    const invisible = /[\s\u200B-\u200F\uFEFF]/;
    let firstVisibleOffset = -1;
    let lastVisibleOffset = -1;
    for (let index = 0; index < flattenedText.length; index++) {
      if (index % 4096 === 0) this.checkpoint();
      if (invisible.test(flattenedText[index])) continue;
      if (firstVisibleOffset < 0) firstVisibleOffset = index;
      lastVisibleOffset = index;
    }

    const graphemeBoundaries = this.graphemeBoundaryOffsets(flattenedText);
    const candidates: ParagraphFragmentEndpoint[] = [];
    const addCandidate = (candidate: ParagraphFragmentEndpoint): void => {
      const { textOffset } = candidate;
      if (textOffset <= 0 || textOffset >= flattenedText.length) return;
      if (textOffset <= firstVisibleOffset || textOffset > lastVisibleOffset) return;
      if (!candidate.consumeBreak && this.isNonBreakingTextBoundary(flattenedText, textOffset)) return;
      if (!this.isLegalParagraphLineBoundary(paragraph, flattenedText, textOffset)) return;
      if (graphemeBoundaries) {
        if (!graphemeBoundaries.has(textOffset)) return;
      } else if (!candidate.consumeBreak && flattenedText[textOffset - 1] !== "\uFFFC"
          && flattenedText[textOffset] !== "\uFFFC"
          && !this.isConservativeFallbackTextBoundary(flattenedText, textOffset)) {
        return;
      }
      candidates.push(candidate);
    };

    for (const { element, textOffset } of images) {
      this.checkpoint();
      if (atomicAncestor(element.parentElement) || element.closest("[data-list-marker], a[data-comment-id]")) continue;
      const parent = element.parentNode;
      if (!parent) continue;
      const offset = Array.prototype.indexOf.call(parent.childNodes, element);
      addCandidate({ node: parent, offset, textOffset, priority: 1 });
      addCandidate({ node: parent, offset: offset + 1, textOffset: textOffset + 1, priority: 1 });
    }

    for (const { element, textOffset } of breaks) {
      this.checkpoint();
      // Fields and marker wrappers remain atomic. Do not cut after an empty
      // line: a trailing BR alone does not create its final blank line in HTML.
      // Keeping a consecutive break sequence on the tail preserves those lines.
      if (atomicAncestor(element) || element.closest("[data-list-marker], a[data-comment-id]")
          || flattenedText[textOffset - 1] === "\n") continue;
      const parent = element.parentNode;
      if (!parent) continue;
      addCandidate({ node: parent, offset: Array.prototype.indexOf.call(parent.childNodes, element),
        textOffset, priority: 2, consumeBreak: true });
    }

    for (const node of textNodes) {
      this.checkpoint();
      const start = textStarts.get(node)!;
      // Field results and converter list markers are semantic atoms. A field
      // receives one boundary outside its wrapper below; a list marker stays
      // with the first real text fragment and is never emitted by itself.
      const atomic = node.parentElement?.closest<HTMLElement>(
        "[data-field], [data-list-marker], a[data-comment-id], [data-docx-word-line=true], [data-docx-frame-line]",
      );
      if (atomicAncestor(node.parentElement) || (atomic && paragraph.contains(atomic))) continue;

      // Only CSS-collapsible ASCII whitespace is a wrapping opportunity. JS's
      // broader `\s` class includes NBSP and other explicitly non-breaking text.
      const whitespace = /[\u0009-\u000D\u0020]+/g;
      let match: RegExpExecArray | null;
      let matchesSinceCheckpoint = 0;
      while ((match = whitespace.exec(node.data)) !== null) {
        if (++matchesSinceCheckpoint % 256 === 0) this.checkpoint();
        const offset = match.index + match[0].length;
        addCandidate({ node, offset, textOffset: start + offset, priority: 0 });
      }
      addCandidate({
        node,
        offset: node.data.length,
        textOffset: start + node.data.length,
        priority: 0,
      });
      if (emergencyGraphemeBreaks) {
        for (let offset = 1; offset < node.data.length; offset++) {
          if (offset % 256 === 0) this.checkpoint();
          addCandidate({
            node,
            offset,
            textOffset: start + offset,
            priority: -1,
          });
        }
      }
    }

    // Fields, fitted Word lines and known layout boxes split only after their complete outer wrapper.
    // Starting the tail at the parent's child boundary prevents Range from
    // cloning an empty `[data-field]` shell that substitution could repopulate.
    for (const [field, last] of lastTextByAtomic) {
      this.checkpoint();
      const parent = field.parentNode;
      if (!last || !parent) continue;
      const childIndex = Array.prototype.indexOf.call(parent.childNodes, field);
      if (childIndex < 0) continue;
      addCandidate({
        node: parent,
        offset: childIndex + 1,
        textOffset: textStarts.get(last)! + last.data.length,
        priority: 1,
      });
    }

    // Several DOM boundaries can represent the same flattened offset. Prefer
    // the consumed break, then an outer atomic boundary, in stable document order.
    candidates.sort((left, right) =>
      left.textOffset - right.textOffset || right.priority - left.priority);
    const endpoints: ParagraphFragmentEndpoint[] = [];
    for (const candidate of candidates) {
      if (endpoints[endpoints.length - 1]?.textOffset !== candidate.textOffset) {
        endpoints.push(candidate);
      }
    }
    return endpoints;
  }

  /** Browser-native UAX #29 boundaries; null keeps older runtimes conservative. */
  private graphemeBoundaryOffsets(text: string): Set<number> | null {
    type Segment = { segment: string; index: number };
    type Segmenter = new (
      locale?: string,
      options?: { granularity: "grapheme" },
    ) => { segment(value: string): Iterable<Segment> };
    const SegmenterConstructor = (this.view.Intl as typeof Intl & {
      Segmenter?: Segmenter;
    }).Segmenter;
    if (!SegmenterConstructor) return null;

    const boundaries = new Set<number>([0, text.length]);
    let segmentCount = 0;
    for (const part of new SegmenterConstructor("en", { granularity: "grapheme" }).segment(text)) {
      if (++segmentCount % 256 === 0) this.checkpoint();
      boundaries.add(part.index);
      boundaries.add(part.index + part.segment.length);
    }
    return boundaries;
  }

  /**
   * Conservative UAX #14/CSS wrapping opportunities used for synthetic page
   * boundaries. In particular, a formatting-run boundary is not itself a word
   * boundary, and Japanese opening/closing punctuation stays with its pair.
   * Arbitrary grapheme breaks are admitted only when the paragraph's CSS asks
   * the browser to wrap anywhere.
   */
  private isLegalParagraphLineBoundary(
    paragraph: HTMLElement,
    text: string,
    offset: number,
  ): boolean {
    const lastCodeUnit = text.charCodeAt(offset - 1);
    const beforeOffset = lastCodeUnit >= 0xDC00 && lastCodeUnit <= 0xDFFF
      ? Math.max(0, offset - 2)
      : offset - 1;
    const beforeCodePoint = text.codePointAt(beforeOffset);
    const afterCodePoint = text.codePointAt(offset);
    const before = beforeCodePoint === undefined ? "" : String.fromCodePoint(beforeCodePoint);
    const after = afterCodePoint === undefined ? "" : String.fromCodePoint(afterCodePoint);
    if (/^[\u0009-\u000D\u0020]$/.test(before)
        || /^[\u0009-\u000D\u0020]$/.test(after)) return true;
    if (/[-\u00AD\u2010]$/u.test(before)) return true;
    if (before === "\uFFFC" || after === "\uFFFC") return true;

    const style = this.view.getComputedStyle(paragraph);
    if (style.wordBreak === "break-all"
        || style.overflowWrap === "anywhere"
        || style.overflowWrap === "break-word") return true;

    const eastAsian = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
    if (!eastAsian.test(before) && !eastAsian.test(after)) return false;
    const opening = "([{<\u2018\u201C\u3008\u300A\u300C\u300E\u3010\u3014\u3016\u3018\u301A\uFF08\uFF3B\uFF5B";
    const closing = ")]}>\u2019\u201D\u3001\u3002\u3009\u300B\u300D\u300F\u3011\u3015\u3017\u3019\u301B\uFF01\uFF05\uFF09\uFF0C\uFF0E\uFF1A\uFF1B\uFF1F\uFF3D\uFF5D";
    return !opening.includes(before) && !closing.includes(after);
  }

  /** Never fragment across characters whose line-break meaning is explicitly non-breaking. */
  private isNonBreakingTextBoundary(text: string, offset: number): boolean {
    const codePointBefore = (index: number): number | undefined => {
      if (index <= 0) return undefined;
      const last = text.charCodeAt(index - 1);
      const start = last >= 0xDC00 && last <= 0xDFFF ? index - 2 : index - 1;
      return text.codePointAt(Math.max(0, start));
    };
    const nonBreaking = new Set([
      0x00A0, 0x200E, 0x200F, 0x2011, 0x202A, 0x202B, 0x202C,
      0x202D, 0x202E, 0x202F, 0x2060, 0x2066, 0x2067, 0x2068,
      0x2069, 0xFEFF,
    ]);
    return nonBreaking.has(codePointBefore(offset) ?? -1)
      || nonBreaking.has(text.codePointAt(offset) ?? -1);
  }

  /**
   * Without Intl.Segmenter, admit only an all-ASCII boundary. This still
   * fragments ordinary prose while refusing to guess about Unicode clusters.
   */
  private isConservativeFallbackTextBoundary(text: string, offset: number): boolean {
    return text.charCodeAt(offset - 1) <= 0x7F && text.charCodeAt(offset) <= 0x7F;
  }

  /**
   * Whether a range retains visible text or a whole inline image.
   */
  private hasVisibleFragmentContent(fragment: DocumentFragment): boolean {
    return this.hasVisibleText(fragment.textContent || "") || fragment.querySelector("img") !== null;
  }

  private hasVisibleText(text: string): boolean {
    return text
      .replace(/[\u200B-\u200F\uFEFF]/g, "")
      .trim()
      .length > 0;
  }

  /**
   * Text, hard line breaks and whole inline images share Range fragmentation.
   * Out-of-flow objects and richer inline boxes retain their dedicated layout rules.
   */
  private canFragmentParagraph(block: MeasuredBlock, relaxKeepLines = false, relaxKeepWithNext = false): boolean {
    if (!this.fragmentParagraphs) {
      return false;
    }

    const paragraph = block.element;
    if (
      (block.keepWithNext && !relaxKeepWithNext) ||
      (block.keepLines && !relaxKeepLines && !block.relaxedKeepLines) ||
      block.pageBreakBefore ||
      block.isPageBreak ||
      paragraph.hasAttribute("contenteditable")
    ) {
      return false;
    }

    // A body paragraph may cite notes: the paginator places a fragment's notes with the
    // fragment, so a citation never splits from its note (see notesCanStartOnPage).
    return this.canRangeFragmentParagraph(paragraph, false, true,
      relaxKeepLines || block.relaxedKeepLines === true, false, false, relaxKeepWithNext);
  }

  /**
   * Shared structural gate for body and note paragraph fragmentation. Footnote
   * first paragraphs are inline beside their marker, so that one known layout
   * context may opt into an inline root while retaining every descendant and
   * break-safety restriction used for body text.
   */
  private canRangeFragmentParagraph(
    paragraph: HTMLElement,
    allowInlineRoot: boolean = false,
    bodyParagraph: boolean = false,
    relaxKeepLines = false,
    terminalCellParagraph = false,
    textBoxParagraph = false,
    relaxKeepWithNext = false,
    drawings = this.fragmentDrawingBoxes(paragraph, bodyParagraph),
  ): boolean {
    // The converter writes a Word paragraph with an outline level (a heading style) as h1-h6;
    // it breaks across pages like any other paragraph unless it keeps its lines together.
    const wordParagraph = textBoxParagraph
      ? paragraph.localName === "span" && paragraph.dataset.docxTextboxParagraph === "true"
      : bodyParagraph ? this.isWordParagraphElement(paragraph) : paragraph.tagName === "P";
    if (
      !wordParagraph ||
      (paragraph.dataset.keepWithNext === "true" && !terminalCellParagraph && !relaxKeepWithNext) ||
      (paragraph.dataset.keepLines === "true" && !relaxKeepLines) ||
      paragraph.dataset.pageBreakBefore === "true" ||
      paragraph.hasAttribute("contenteditable")
    ) {
      return false;
    }

    // Non-textual/out-of-flow descendants still need dedicated fragmenters.
    // Inline ids/editor anchors are reconciled after Range cloning, and list
    // markers are kept atomically with the leading text fragment.
    const unsupportedDescendants = [
      ...(bodyParagraph || textBoxParagraph ? [] : ["img"]),
      "picture",
      "svg",
      "math",
      "canvas",
      "video",
      "audio",
      "iframe",
      "object",
      "embed",
      "input",
      "button",
      "select",
      "textarea",
      "table",
      "ol",
      "ul",
      "li",
      "dl",
      "div",
      "p",
      "section",
      "article",
      "aside",
      "figure",
      "fieldset",
      "details",
      ...(bodyParagraph ? [] : ["[data-footnote-id]"]),
      "[contenteditable]",
    ].join(", ");
    const atoms = this.rangeAtomicInlineBoxes(paragraph);
    if (Array.from(paragraph.querySelectorAll(unsupportedDescendants))
      .some(element => !drawings.some(drawing => drawing.contains(element))
        && !(element.localName === "math" && Array.from(atoms).some(atom =>
          atom.dataset.docxMath === "true" && atom.contains(element))))) {
      return false;
    }

    // Range endpoints keep images whole, but floats and positioned picture carriers have their
    // own placement rules. Do not mistake an empty-text leading wrapper for a safe inline atom.
    for (const image of Array.from(paragraph.querySelectorAll<HTMLElement>("img"))) {
      const drawing = drawings.find(drawing => drawing.contains(image));
      if (drawing?.dataset.docxDrawingAnchor === 'true') continue;
      if (image.closest("[data-field], [data-list-marker], a[data-comment-id]")) return false;
      if (!(image.getBoundingClientRect().width > 0 && image.getBoundingClientRect().height > 0)) return false;
      for (let carrier: HTMLElement | null = image; carrier && carrier !== paragraph && carrier !== drawing; carrier = carrier.parentElement) {
        const style = this.view.getComputedStyle(carrier);
        if (style.display !== "inline" || !this.hasRangeFragmentSafePosition(carrier, style)
          || style.float !== "none" || style.transform !== "none") return false;
      }
    }

    const isValidatedEndnote = paragraph.dataset.paginationSafeEndnote === "true";
    return isValidatedEndnote || this.hasRangeFragmentSafeLayout(paragraph, allowInlineRoot, relaxKeepLines, relaxKeepWithNext, drawings);
  }

  /** The converter's automatic-spacing lift moves ink without changing inline line boxes. */
  private hasRangeFragmentSafePosition(element: HTMLElement, style: CSSStyleDeclaration): boolean {
    const spacing = parseFloat(style.getPropertyValue("--docx-auto-line-spacing"));
    const automaticBaseline = spacing > 0 && spacing !== 1 && parseFloat(style.top) <= 0;
    const grid = parseFloat(element.style.getPropertyValue("--docx-word-grid-height"));
    const natural = parseFloat(element.style.getPropertyValue("--docx-word-native-height"));
    const gridBaseline = natural > 0 && grid >= natural && Math.abs(parseFloat(style.lineHeight) - grid) < 0.001
      && Math.abs(parseFloat(style.top)) < 0.001;
    const imageCarrier = element.localName !== "img" && !!element.querySelector("img")
      && !this.hasVisibleText(element.textContent ?? "");
    // tab-stops.ts moves a line's text sideways only, to draw it past the right indent.
    const tabbed = !!tabbedParagraph(element);
    return style.position === "static" || (style.position === "relative"
      && (automaticBaseline || gridBaseline || imageCarrier || (tabbed && !parseFloat(style.top)))
      && (tabbed || ((style.left === "auto" || parseFloat(style.left) === 0)
        && (style.right === "auto" || parseFloat(style.right) === 0))));
  }

  private isLeadingDrawing(paragraph: HTMLElement, drawing: HTMLElement): boolean {
    // Even a textless image, break or tab before it owns an earlier source position.
    for (let node: Node = drawing; node !== paragraph; node = node.parentNode!)
      for (let sibling = node.previousSibling; sibling; sibling = sibling.previousSibling)
        if (sibling.nodeType === this.view.Node.ELEMENT_NODE
          || (sibling.nodeType === this.view.Node.TEXT_NODE && sibling.textContent !== '')) return false;
    return true;
  }

  /** Drawings that follow their source Range into a fragment. A float does so only at its paragraph's beginning. */
  private fragmentDrawingBoxes(paragraph: HTMLElement, bodyParagraph = true): HTMLElement[] {
    return Array.from(paragraph.querySelectorAll<HTMLElement>(
      '[data-docx-drawing-anchor="true"], [data-docx-edge-picture="true"]'))
      .filter(drawing => {
        const style = this.view.getComputedStyle(drawing);
        if (drawing.dataset.docxDrawingAnchor === 'true') {
          if (drawing.hasAttribute('data-docx-anchor-exclusion')) return style.position === 'absolute';
          if (drawing.dataset.docxAnchorWrap !== 'wrapNone'
            || drawing.dataset.docxAnchorHRelative === 'character'
            || drawing.dataset.docxAnchorVRelative === 'line'
            || (drawing.dataset.docxAnchorVRelative === 'paragraph' && drawing.hasAttribute('data-docx-anchor-v-align'))
            || style.position !== 'absolute' || style.float !== 'none') return false;
          if (bodyParagraph) return true;
        } else if (!bodyParagraph || !(style.position === 'static' && ['left', 'right'].includes(style.float))
          || style.transform !== 'none' || style.translate !== 'none' || style.rotate !== 'none' || style.scale !== 'none'
          || drawing.children.length !== 1 || drawing.firstElementChild?.localName !== 'img'
          || this.hasVisibleText(drawing.textContent ?? '')) return false;
        return this.isLeadingDrawing(paragraph, drawing);
      });
  }

  /**
   * Boxes that move whole: an inline block (a converter shape, text box or ruby pair) lays out its
   * content in its own formatting context, and converter tab segments, inline math and fitted text
   * are likewise single units. Range endpoints never enter one, so it keeps its inner layout.
   */
  private rangeAtomicInlineBoxes(paragraph: HTMLElement): Set<HTMLElement> {
    const boxes = new Set<HTMLElement>();
    for (const marker of Array.from(paragraph.querySelectorAll<HTMLElement>('span'))) {
      if (isMixedLineMetric(marker)) { boxes.add(marker); continue; }
      if (marker.hasAttribute('data-docx-frame-line')) { boxes.add(marker); continue; }
      let box: HTMLElement | null = marker;
      const fitted = marker.hasAttribute('data-docx-fit-text-group');
      if (fitted) {
        if (!isFitTextInlineBox(marker)) continue;
      } else if (marker.dataset.docxMath === "true") {
        const math = marker.firstElementChild;
        if (marker.childNodes.length !== 1 || math?.localName !== "math" || math.getAttribute("display") !== "inline"
          || this.view.getComputedStyle(marker).display !== "inline"
          || [math, ...Array.from(math.querySelectorAll("*"))].some(element =>
            element.namespaceURI !== "http://www.w3.org/1998/Math/MathML"
            || !CONVERTER_MATHML_ELEMENTS.test(element.localName))) continue;
      } else if (marker.hasAttribute("data-docx-tab")) {
        if (marker.childNodes.length || this.view.getComputedStyle(marker).height !== "0px") continue;
        for (box = marker.parentElement; box && box !== paragraph; box = box.parentElement) {
          if (this.view.getComputedStyle(box).display === "inline-flex") break;
        }
        if (!box || box === paragraph) continue;
      } else if ((marker.dataset.docxRuby === "true"
          && (marker.children.length !== 1 || marker.firstElementChild?.localName !== "ruby"))
          || this.view.getComputedStyle(marker).display !== "inline-block") {
        continue;
      }
      if (box.localName !== "span" || box.querySelector("br, img")) continue;
      if ([box, ...Array.from(box.querySelectorAll<HTMLElement>("*"))].some((element) => {
        const style = this.view.getComputedStyle(element);
        const rubyAnnotation = marker.dataset.docxRuby === "true" && element.localName === "rt"
          && style.position === "relative" && (style.left === "auto" || parseFloat(style.left) === 0);
        return (!rubyAnnotation && !this.hasRangeFragmentSafePosition(element, style))
          || style.float !== "none" || (style.transform !== "none" && !(fitted && element === marker.firstElementChild));
      })) continue;
      boxes.add(box);
    }
    return boxes;
  }

  /**
   * A range clone preserves nested inline formatting exactly. Anything that establishes its own
   * box/layout context is deferred until a future fragmenter can model it accurately. Callers
   * must invoke this while the paragraph is attached to the styled document.
   */
  private hasRangeFragmentSafeLayout(
    paragraph: HTMLElement,
    allowInlineRoot: boolean = false,
    relaxKeepLines = false,
    relaxKeepWithNext = false,
    drawings = this.fragmentDrawingBoxes(paragraph, false),
  ): boolean {
    const paragraphStyle = this.view.getComputedStyle(paragraph);
    const avoidAfter = relaxKeepWithNext && paragraph.dataset.keepWithNext === "true";
    const unshiftedHost = paragraphStyle.position === 'relative'
      && paragraphStyle.transform === 'none' && paragraphStyle.translate === 'none'
      && paragraphStyle.rotate === 'none' && paragraphStyle.scale === 'none'
      && ['top', 'right', 'bottom', 'left'].every(side =>
        paragraphStyle.getPropertyValue(side) === 'auto' || parseFloat(paragraphStyle.getPropertyValue(side)) === 0);
    if (
      (paragraphStyle.display !== "block" &&
        !(allowInlineRoot && paragraphStyle.display === "inline")) ||
      (paragraphStyle.position !== "static" && !unshiftedHost) ||
      paragraphStyle.float !== "none" ||
      (paragraphStyle.whiteSpace !== "normal" && paragraphStyle.whiteSpace !== "pre-wrap") ||
      paragraphStyle.breakBefore !== "auto" ||
      (paragraphStyle.breakAfter !== "auto" && !(avoidAfter && paragraphStyle.breakAfter === "avoid")) ||
      (paragraphStyle.breakInside === "avoid" && !relaxKeepLines) ||
      paragraphStyle.pageBreakBefore !== "auto" ||
      (paragraphStyle.pageBreakAfter !== "auto" && !(avoidAfter && paragraphStyle.pageBreakAfter === "avoid")) ||
      (paragraphStyle.pageBreakInside === "avoid" && !relaxKeepLines)
    ) {
      return false;
    }

    // List markers stay with the first fragment. Known converter layout boxes also have
    // no internal endpoints, so moving a complete box preserves its inner layout.
    if (Array.from(paragraph.querySelectorAll<HTMLElement>('[data-docx-drawing-anchor]'))
      .some(drawing => !drawings.includes(drawing))) return false;
    const leading = new Set([...this.leadingAtomicBoxes(paragraph), ...this.rangeAtomicInlineBoxes(paragraph), ...drawings]);
    for (const descendant of Array.from(paragraph.querySelectorAll<HTMLElement>("*"))) {
      let carrier: HTMLElement | null = descendant;
      while (carrier && carrier !== paragraph && !leading.has(carrier)) carrier = carrier.parentElement;
      if (carrier && leading.has(carrier)) continue;
      const style = this.view.getComputedStyle(descendant);
      const wordLine = descendant.dataset.docxWordLine === "true"
        && Number(descendant.parentElement!.dataset.docxWordFit) > 0
        && descendant.children.length === 0;
      // Converter tab advances are empty, heightless boxes. Range endpoints never enter
      // them, so their width and leader stay whole with the adjoining source run.
      const tab = descendant.hasAttribute("data-docx-tab") && descendant.childNodes.length === 0
        && style.height === "0px";
      if (
        (style.display !== "inline" && !(wordLine && style.display === "block")
          && !(tab && style.display === "inline-block")) ||
        !this.hasRangeFragmentSafePosition(descendant, style) ||
        style.float !== "none" ||
        (style.whiteSpace !== "normal" && style.whiteSpace !== "pre-wrap" && !(wordLine && style.whiteSpace === "pre"))
      ) {
        return false;
      }
      if (descendant.localName === "br" && (style.clear !== "none"
          || style.breakBefore !== "auto" || style.breakAfter !== "auto")) return false;
    }
    return true;
  }

  /**
   * Whether the text after `endpoint` begins a new visual line of the laid-out `paragraph`: the
   * nearest glyph after it sits lower than the nearest glyph before it by more than half a line.
   * A raised citation number in the middle of a line sits higher, so it stays on its line.
   */
  private startsVisualLine(paragraph: HTMLElement, endpoint: ParagraphFragmentEndpoint): boolean {
    if (paragraph.hasAttribute('data-docx-mixed-lines')) return true;
    if (endpoint.consumeBreak) return true;
    const range = this.document.createRange();
    range.selectNodeContents(paragraph);
    range.setEnd(endpoint.node, endpoint.offset);
    const before = this.rangeEdgeGlyph(range, false);
    range.selectNodeContents(paragraph);
    range.setStart(endpoint.node, endpoint.offset);
    const after = this.rangeEdgeGlyph(range, true);
    return !before || !after || after.top > before.top + before.height / 2;
  }

  /** The first/last painted text glyph in a range, excluding whitespace and zero-width marks. */
  private rangeEdgeGlyph(range: Range, forward: boolean): DOMRect | null {
    const root = range.commonAncestorContainer;
    const texts: Text[] = [];
    if (root.nodeType === this.view.Node.TEXT_NODE) texts.push(root as Text);
    else {
      const walker = this.document.createTreeWalker(root, this.view.NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        this.checkpoint();
        if (range.intersectsNode(node)) texts.push(node as Text);
      }
    }
    if (!forward) texts.reverse();
    for (const text of texts) {
      // The reading shares its base's line. Its raised glyphs must not manufacture a line
      // boundary for keep-lines or widow decisions; ordinary fit measurement still sees them.
      if (text.parentElement?.closest('[data-docx-ruby="true"] rt, [data-docx-ruby="true"] rp')) continue;
      // Numerators and root indices occupy different heights within one indivisible line box.
      const math = text.parentElement?.closest<HTMLElement>('[data-docx-math="true"]');
      if (math?.parentElement && this.rangeAtomicInlineBoxes(math.parentElement).has(math))
        return math.getBoundingClientRect();
      const drawing = text.parentElement?.closest('[data-docx-drawing-anchor]');
      if (drawing && drawing !== root && root.contains(drawing)) continue;
      const start = text === range.startContainer ? range.startOffset : 0;
      const end = text === range.endContainer ? range.endOffset : text.data.length;
      for (let k = 0; k < end - start; k++) {
        this.checkpoint();
        const index = forward ? start + k : end - 1 - k;
        if (!this.hasVisibleText(text.data[index])) continue;
        const character = this.document.createRange();
        character.setStart(text, index);
        character.setEnd(text, index + 1);
        const rect = character.getBoundingClientRect();
        if (rect.width > 0 && rect.height > 0) return rect;
      }
    }
    return null;
  }

  private rangeHasMultipleTextLines(range: Range): boolean {
    const first = this.rangeEdgeGlyph(range, true);
    const last = this.rangeEdgeGlyph(range, false);
    return !!first && !!last && last.top > first.top + first.height / 2;
  }

  /**
   * The boxes a paragraph opens with before its first text: its list marker, a note's number,
   * and any box that holds no text, such as the tab that follows either.
   */
  private leadingAtomicBoxes(paragraph: HTMLElement): HTMLElement[] {
    const boxes: HTMLElement[] = [];
    for (const node of Array.from(paragraph.childNodes)) {
      if (node.nodeType === this.view.Node.TEXT_NODE) {
        if (this.hasVisibleText(node.textContent ?? "")) break;
        continue;
      }
      if (!(node instanceof this.view.HTMLElement)) continue;
      if (node.dataset.listMarker === "true" || node.dataset.noteRun === "true"
          || node.classList.contains("footnote-number") || node.classList.contains("endnote-number")
          || !this.hasVisibleText(node.textContent ?? "")) {
        boxes.push(node);
        continue;
      }
      break;
    }
    return boxes;
  }

  /**
   * Builds one range-cloned paragraph fragment. Only the leading fragment keeps
   * the source paragraph's addressability; continuations must not duplicate an
   * id/data-anchor in the rendered document.
   */
  private createParagraphFragment(
    paragraph: HTMLElement,
    range: Range,
    retainSourceIdentity: boolean,
    isFinalFragment: boolean
  ): HTMLElement {
    const fragment = paragraph.cloneNode(false) as HTMLElement;
    const contents = range.cloneContents();
    fragment.appendChild(contents);
    // The part keeping the paragraph's anchor shows only some of it, as one the converter splits at a break of its own
    // does, which the editor reads to lay out the pages again rather than give the part the whole paragraph.
    if (retainSourceIdentity && !isFinalFragment) fragment.setAttribute("data-docx-split-paragraph", "true");

    if (!retainSourceIdentity) {
      fragment.removeAttribute("id");
      fragment.removeAttribute("data-anchor");
      fragment.removeAttribute("data-docx-split-paragraph");
      // A continuation starts with a normal line rather than repeating a first-
      // line/hanging indent. Keep the side margin so paragraph alignment remains.
      fragment.style.setProperty("margin-top", "0", "important");
      fragment.style.setProperty("text-indent", "0", "important");
      // Nor does it repeat the rule a bordered box draws above the paragraph (`w:between`).
      fragment.style.setProperty("border-top", "none", "important");
      fragment.style.setProperty("padding-top", "0", "important");
      omitPaintedBorderSide(fragment, "top");
    }
    if (!isFinalFragment) {
      // The original bottom spacing belongs after the complete paragraph, not
      // between synthetic page fragments.
      fragment.style.setProperty("margin-bottom", "0", "important");
      fragment.style.setProperty("padding-bottom", "0", "important");
      const mixedLine = Array.from(fragment.querySelectorAll<HTMLElement>('[data-docx-line-metric]')).at(-1);
      if (mixedLine?.dataset.docxLineMetric === 'auto' && isMixedLineMetric(mixedLine)) {
        mixedLine.style.height = `${mixedLine.dataset.docxLineNatural}px`;
        mixedLine.style.verticalAlign = `${-Number(mixedLine.dataset.docxLineDescent)}px`;
      }
      // Word can place the final natural line box against the page edge;
      // inter-line leading belongs before a following line, not after this head.
      // Leading the paginator measures (lastLineTrailingLeadingPt) stays: fitHeightPt and
      // droppedLeadingPt drop it only where it may run past, never above a mode 15 note band.
      const fitted = this.lastLineTrailingLeadingPt(paragraph) > 0 ? null
        : fragment.querySelector<HTMLElement>('[data-docx-word-fit]');
      // Grid slots belong to the line itself; they are not optional trailing leading.
      const run = fitted?.style.getPropertyValue("--docx-word-grid-height") ? null : fitted;
      const last = run?.lastElementChild as HTMLElement | null;
      const natural = Number(run?.dataset.docxWordFit);
      if (last && natural > 0 && natural < parseFloat(run!.style.lineHeight))
        last.style.lineHeight = `${natural}px`;
      else if (run?.dataset.docxWordFit === "0") {
        // An unchanged inline flow has no private line boxes. Measure its
        // complete prefix in the laid-out source, then trim only this head.
        const plain = run;
        const text = paragraph.firstElementChild?.firstChild;
        const height = parseFloat(plain.style.getPropertyValue("--docx-word-native-height"));
        const pitch = parseFloat(plain.style.lineHeight);
        if (!plain.children.length && text?.nodeType === 3 && range.endContainer === text && height > 0 && pitch > height) {
          let end = range.endOffset;
          const content = text.textContent!;
          while (end > 0 && /\s/.test(content[end - 1])) {
            if ((end & 255) === 0) this.checkpoint();
            end--;
          }
          if (end > 0) {
            const glyph = range.cloneRange();
            glyph.setStart(text, 0); glyph.setEnd(text, 1);
            const firstBox = glyph.getBoundingClientRect();
            glyph.setStart(text, end - 1); glyph.setEnd(text, end);
            const lastBox = glyph.getBoundingClientRect();
            if (firstBox.height > 0 && lastBox.height > 0 && lastBox.top >= firstBox.top) {
              const lines = Math.round((lastBox.top - firstBox.top) / pitch);
              fragment.style.setProperty("--docx-word-text-height", `${lines * pitch + height}px`);
              fragment.style.height = "var(--docx-word-text-height)";
            }
          }
        }
      }
      // A page break is not the end of the source paragraph: its last line
      // still takes the paragraph's justification rather than last-line alignment.
      if (this.view.getComputedStyle(paragraph).textAlign === "justify")
        fragment.style.setProperty("text-align-last", "justify", "important");
    }

    return fragment;
  }

  /**
   * Range clones repeat an inline ancestor when the split lands inside it. Keep
   * semantic wrappers (links, comments, formatting) on both sides, but retain a
   * duplicated HTML/editor identity only on the leading fragment. Targets that
   * occur wholly after the split are absent from `head` and remain on `tail`.
   */
  private reconcileFragmentIdentities(
    head: HTMLElement,
    tail: HTMLElement,
  ): void {
    const elements = (root: HTMLElement, selector: string): HTMLElement[] => [
      ...(root.matches(selector) ? [root] : []),
      ...Array.from(root.querySelectorAll<HTMLElement>(selector)),
    ];

    const headIds = new Set(elements(head, "[id]").map((element) => element.id));
    for (const element of elements(tail, "[id]")) {
      if (headIds.has(element.id)) element.removeAttribute("id");
    }

    const headAnchors = new Set(elements(head, "[data-anchor]")
      .map((element) => element.dataset.anchor)
      .filter((anchor): anchor is string => Boolean(anchor)));
    for (const element of elements(tail, "[data-anchor]")) {
      if (!element.dataset.anchor || !headAnchors.has(element.dataset.anchor)) continue;
      element.removeAttribute("data-anchor");
      element.removeAttribute("data-committed-text");
    }
  }

  /**
   * Range-clone the largest safe prefix accepted by `fits`. The measurement
   * policy stays with the caller, allowing body blocks and note bands to share
   * one DOM fragmenter while measuring in their respective layout contexts.
   */
  private splitParagraphAtLargestFit(
    paragraph: HTMLElement,
    fits: (head: HTMLElement) => boolean,
    options: {
      emergencyGraphemeBreaks?: boolean;
      forceFirstOnNoFit?: boolean;
      /** Break only where a visual line starts, never within a line. */
      lineStartsOnly?: boolean;
      /** Keep at least two text lines on each side when widow control applies. */
      preserveWidowLines?: boolean;
      /** Whether an endpoint should fit, as far as the paragraph's present layout tells. */
      expected?: (endpoint: ParagraphFragmentEndpoint) => boolean;
    } = {},
  ): ParagraphSplitAttempt {
    const largestFit = (endpoints: ParagraphFragmentEndpoint[]) => {
      // Prefix height is usually monotone, but selector-sensitive inline CSS
      // (`:last-child`, `:only-child`) can make a longer Range clone shorter.
      // Probe the largest legal endpoint first so the common non-monotone case
      // cannot be discarded by the binary search below.
      const lastEndpoint = endpoints[endpoints.length - 1];
      if (lastEndpoint) {
        const lastRange = this.document.createRange();
        lastRange.setStart(paragraph, 0);
        lastRange.setEnd(lastEndpoint.node, lastEndpoint.offset);
        const lastContents = lastRange.cloneContents();
        if (this.hasVisibleFragmentContent(lastContents)) {
          const lastHead = this.createParagraphFragment(paragraph, lastRange, true, false);
          if (fits(lastHead)) return { endpoint: lastEndpoint, head: lastHead };
        }
      }

      let low = 0;
      let high = endpoints.length - 2;
      let best: { endpoint: ParagraphFragmentEndpoint; head: HTMLElement } | null = null;
      // Search outwards from the endpoint expected to be the last that fits.
      let probe = -1, step = 1;
      if (options.expected) {
        for (let end = high + 1; probe + 1 < end;) {
          const middle = (probe + 1 + end) >> 1;
          if (options.expected(endpoints[middle])) probe = middle; else end = middle;
        }
        probe = Math.max(0, probe);
      }
      while (low <= high) {
        this.checkpoint();
        const middle = probe >= low && probe <= high ? probe : Math.floor((low + high) / 2);
        const endpoint = endpoints[middle];
        const headRange = this.document.createRange();
        headRange.setStart(paragraph, 0);
        headRange.setEnd(endpoint.node, endpoint.offset);
        const headContents = headRange.cloneContents();
        if (!this.hasVisibleFragmentContent(headContents)) {
          low = middle + 1;
          continue;
        }

        const head = this.createParagraphFragment(paragraph, headRange, true, false);
        if (fits(head)) {
          best = { endpoint, head };
          low = middle + 1;
          if (options.expected) probe = middle + step;
        } else {
          high = middle - 1;
          if (options.expected) probe = middle - step;
        }
        step *= 2;
      }
      return best;
    };

    let endpoints = this.paragraphFragmentEndpoints(paragraph);
    let best = largestFit(endpoints);
    const hasMultipleFragmentLines = (fragment: HTMLElement) => {
      if (fragment.hasAttribute('data-docx-mixed-lines'))
        return fragment.querySelectorAll('[data-docx-line-metric]').length > 1;
      paragraph.replaceWith(fragment);
      try {
        const range = this.document.createRange();
        range.selectNodeContents(fragment);
        return this.rangeHasMultipleTextLines(range);
      } finally {
        fragment.replaceWith(paragraph);
      }
    };
    const legalBreak = (endpoint: ParagraphFragmentEndpoint) => {
      if (options.lineStartsOnly && !this.startsVisualLine(paragraph, endpoint)) return false;
      if (!options.preserveWidowLines) return true;
      // A word boundary need not start a source line: hyphenated words can wrap within the
      // word. Measure the actual fragments so a reflowed tail cannot collapse to one line,
      // without rejecting ordinary word breaks and falling back to emergency character cuts.
      const range = this.document.createRange();
      range.selectNodeContents(paragraph);
      range.setEnd(endpoint.node, endpoint.offset);
      const head = this.createParagraphFragment(paragraph, range, true, false);
      range.selectNodeContents(paragraph);
      range.setStart(endpoint.node, endpoint.offset + (endpoint.consumeBreak ? 1 : 0));
      const tail = this.createParagraphFragment(paragraph, range, false, true);
      return hasMultipleFragmentLines(head) && hasMultipleFragmentLines(tail);
    };
    if (best && !legalBreak(best.endpoint)) {
      // Search earlier endpoints for the largest fitting prefix with enough lines on each side.
      let index = endpoints.indexOf(best.endpoint) - 1;
      while (index >= 0 && !legalBreak(endpoints[index])) index--;
      if (index < 0) {
        best = null;
      } else {
        const headRange = this.document.createRange();
        headRange.setStart(paragraph, 0);
        headRange.setEnd(endpoints[index].node, endpoints[index].offset);
        best = { endpoint: endpoints[index], head: this.createParagraphFragment(paragraph, headRange, true, false) };
      }
    }
    if (!best && options.emergencyGraphemeBreaks) {
      endpoints = this.paragraphFragmentEndpoints(paragraph, true);
      best = largestFit(endpoints);
    }
    if (!best && options.forceFirstOnNoFit && endpoints.length > 0) {
      const endpoint = endpoints[0];
      const headRange = this.document.createRange();
      headRange.setStart(paragraph, 0);
      headRange.setEnd(endpoint.node, endpoint.offset);
      best = {
        endpoint,
        head: this.createParagraphFragment(paragraph, headRange, true, false),
      };
    }
    if (!best) {
      return endpoints.length > 0 ? { kind: "no-fit" } : { kind: "indivisible" };
    }

    const tailRange = this.document.createRange();
    tailRange.setStart(best.endpoint.node, best.endpoint.offset + (best.endpoint.consumeBreak ? 1 : 0));
    tailRange.setEnd(paragraph, paragraph.childNodes.length);
    const tailContents = tailRange.cloneContents();
    if (!this.hasVisibleFragmentContent(tailContents)) return { kind: "indivisible" };

    const tail = this.createParagraphFragment(paragraph, tailRange, false, true);
    this.reconcileFragmentIdentities(best.head, tail);

    return {
      kind: "split",
      head: best.head,
      tail,
    };
  }

  /**
   * The converter's box around a run of paragraphs that share one border (`w:pBdr`): a `div` whose
   * element children are all Word paragraphs and that draws a border. `element` must be laid out.
   */
  private isBorderGroup(element: HTMLElement): boolean {
    if (element.localName !== "div" || element.children.length === 0
      || !Array.from(element.children).every(child => this.isWordParagraphElement(child as HTMLElement))) return false;
    // The PDF export replaces declared-width borders with padding and paints them after pagination.
    const style = this.view.getComputedStyle(element);
    // A frame or other out-of-flow box is not a run of body paragraphs.
    if (style.position === "absolute" || style.position === "fixed" || style.float !== "none"
      || element.hasAttribute("data-docx-frame-container")) return false;
    if (element.hasAttribute(PAINTED_BORDER)) return true;
    return [style.borderTopStyle, style.borderBottomStyle, style.borderLeftStyle, style.borderRightStyle]
      .some(value => value !== "none" && value !== "hidden");
  }

  /**
   * Splits a bordered paragraph group where Word breaks it across pages (issue #1202): after the last
   * paragraph that fits, or inside the paragraph that does not, as an ordinary paragraph splits. Word
   * leaves the border open at the break: the first part has no bottom border and the rest no top
   * border, so each part keeps its side borders. A group that cites notes, or keeps its lines or its
   * next paragraph, keeps the whole-block fallback.
   */
  private tryFragmentParagraphGroup(
    block: MeasuredBlock,
    dims: PageDimensions,
    fitsHead: (head: HTMLElement) => boolean,
  ): MeasuredBlock[] | null {
    // A box's page start is spent once it is placed, and its keep belongs to its last paragraph.
    if (!this.fragmentParagraphs || block.keepLines
      || block.isPageBreak || block.element.querySelector("[data-footnote-id]")) return null;

    // Continuations are detached clones: lay the group out in the staging context first.
    const host = !block.element.isConnected ? this.document.createElement("div") : null;
    const group = host ? block.element.cloneNode(true) as HTMLElement : block.element;
    if (host) {
      host.style.cssText = `position:absolute;visibility:hidden;left:-9999px;width:${dims.contentWidth}pt`;
      host.appendChild(group);
      this.stagingElement.appendChild(host);
    }
    try {
      const split = this.splitParagraphGroup(group, fitsHead, { bodyParagraph: true });
      if (!split) return null;
      return [split.head, split.tail].map((element, index) => ({
        ...this.measureElement(element, dims, block.sectionIndex),
        element,
        keepWithNext: index === 1 && block.keepWithNext,
        keepLines: false,
        pageBreakBefore: false,
        isPageBreak: false,
      }));
    } finally {
      host?.remove();
    }
  }

  /** Split paragraph groups in the caller's context, retaining every comment shell around each candidate. */
  private splitParagraphGroup(
    group: HTMLElement,
    fitsCandidate: (head: HTMLElement) => boolean,
    options: { bodyParagraph?: boolean; relaxKeepLines?: boolean; forceProgress?: boolean } = {},
  ): { head: HTMLElement; tail: HTMLElement } | null {
    const boxed = group.dataset.paginationCommentGroup !== "true";
    if (boxed && !this.isBorderGroup(group)) return null;
    this.checkpoint();
    const paragraphs = Array.from(group.children) as HTMLElement[];
    const part = (content: HTMLElement[], open: "bottom" | "top") => {
      const wrapper = group.cloneNode(false) as HTMLElement;
      wrapper.style.setProperty(`border-${open}`, "none", "important");
      wrapper.style.setProperty(`padding-${open}`, "0", "important");
      wrapper.style.setProperty(`margin-${open}`, "0", "important");
      omitPaintedBorderSide(wrapper, open);
      for (const paragraph of content) wrapper.appendChild(paragraph);
      // A bordered box holds its last paragraph's space after as that paragraph's padding. Like any
      // space after, it need not fit above the break.
      if (open === "bottom" && boxed) content.at(-1)?.style.setProperty("padding-bottom", "0", "important");
      return wrapper;
    };
    const fits = (content: HTMLElement[]) => fitsCandidate(part(content, "bottom"));
    const clones = (from: number, to: number) => paragraphs.slice(from, to).map(p => p.cloneNode(true) as HTMLElement);

    // Keep a fitting heading with a nonempty fragment of the paragraph it introduces.
    let whole = 0;
    while (whole + 1 < paragraphs.length && fits(clones(0, whole + 1))) whole++;
    let head = clones(0, whole);
    let tail = clones(whole, paragraphs.length);
    const next = paragraphs[whole];
    const relaxKeepLines = options.relaxKeepLines
      && paragraphs.slice(0, whole).every(p => p.dataset.keepWithNext === "true");
    let divided = false;
    if (this.canRangeFragmentParagraph(next, !options.bodyParagraph, options.bodyParagraph, relaxKeepLines)) {
      const split = this.splitParagraphAtLargestFit(next, candidate => fits([...clones(0, whole), candidate]), {
        emergencyGraphemeBreaks: options.forceProgress && whole === 0,
        forceFirstOnNoFit: options.forceProgress && whole === 0,
        preserveWidowLines: next.dataset.widowControl !== "false",
      });
      if (split.kind === "split") {
        head.push(split.head);
        tail = [split.tail, ...clones(whole + 1, paragraphs.length)];
        divided = true;
      }
    } else if (next.dataset.paginationCommentGroup === "true") {
      const split = this.splitParagraphGroup(next, candidate => fits([...clones(0, whole), candidate]), options);
      if (split) {
        head.push(split.head);
        tail = [split.tail, ...clones(whole + 1, paragraphs.length)];
        divided = true;
      }
    }
    if (!divided) {
      while (whole > 0 && paragraphs[whole - 1].dataset.keepWithNext === "true") whole--;
      head = clones(0, whole);
      tail = clones(whole, paragraphs.length);
    }
    if (head.length === 0) return null;
    // Do not repeat a paragraph's space before at the top of its continuation. Inside a bordered
    // box that space is part of the paragraph's padding, below the rule it may draw above itself.
    tail[0].style.setProperty("margin-top", "0", "important");
    const spaceBefore = ptToPx(Number.parseFloat(tail[0].dataset.docxSpaceBefore ?? "0"));
    if (!divided && spaceBefore > 0) tail[0].style.setProperty("padding-top",
      `${Number.parseFloat(this.view.getComputedStyle(paragraphs[whole]).paddingTop) - spaceBefore}px`, "important");
    const result = { head: part(head, "bottom"), tail: part(tail, "top") };
    this.reconcileFragmentIdentities(result.head, result.tail);
    return result;
  }

  /**
   * Splits a simple paragraph at the largest DOM Range endpoint that fits the
   * currently available body space. The caller then processes the tail normally,
   * allowing it to fragment again on later pages when necessary.
   */
  private tryFragmentParagraph(
    block: MeasuredBlock,
    dims: PageDimensions,
    availableHeightPt: number,
    effectiveMarginTopPt: number,
    notesStart?: (footnoteIds: string[], headHeightPt: number) => boolean,
    preceding: readonly HTMLElement[] = [],
    relaxKeepLines = false,
    freshPage = false,
    aboveNotes = false,
    anyLine = false,
  ): MeasuredBlock[] | null {
    if (availableHeightPt <= effectiveMarginTopPt) return null;
    if (block.element.localName === "div" || block.element.dataset.paginationCommentGroup === "true") {
      return this.tryFragmentParagraphGroup(block, dims, head => effectiveMarginTopPt
        + this.measureElement(head, dims, block.sectionIndex).heightPt <= availableHeightPt);
    }
    // Keep-next is relaxed only for an oversized body paragraph on an empty page. Note,
    // cell and textbox callers of the shared Range gate retain their own keep policies.
    const relaxKeepWithNext = block.relaxedKeepWithNext === true || (freshPage
      && this.extractFootnoteRefs(block.element).every(id => this.footnoteRegistry.has(id)));

    // Continuations are detached Range clones. Validate their computed layout
    // in the same staging context used for measurement before splitting again.
    // A preceding float still narrows this paragraph's first lines. Measure candidate heads
    // beside the actual page prefix, not in a full-width paragraph in isolation. Continuations
    // on another page do not inherit that page-owned exclusion.
    const prefix = this.hasFlowExclusion([...preceding, block.element]) ? preceding : [];
    const host = !block.element.isConnected || prefix.length > 0 ? this.document.createElement("div") : null;
    const paragraph = host ? block.element.cloneNode(true) as HTMLElement : block.element;
    if (host) {
      host.style.cssText = `position:absolute;visibility:hidden;left:-9999px;width:${dims.contentWidth}pt`;
      this.appendSectionContent(host,
        [...prefix.map(previous => previous.cloneNode(true) as HTMLElement), paragraph], dims);
      this.stagingElement.appendChild(host);
    }
    if (host) this.prepareFlow(host, dims, Number(paragraph.dataset.paginationPhysicalPage ?? 1));
    let split: ParagraphSplitAttempt;
    try {
      if (!this.canFragmentParagraph({ ...block, element: paragraph }, relaxKeepLines, relaxKeepWithNext)) return null;

      // Word moves a citing line, never part of one, to the page where its note can begin:
      // stop the head above the first citation whose note cannot start beside it. A head
      // holding any part of that line is taller than the citation's top.
      let headLimitPt = availableHeightPt;
      if (notesStart) {
        const top = paragraph.getBoundingClientRect().top;
        const cited: string[] = [];
        for (const reference of Array.from(paragraph.querySelectorAll<HTMLElement>("[data-footnote-id]"))) {
          const footnoteId = reference.dataset.footnoteId;
          if (!footnoteId || cited.includes(footnoteId)) continue;
          const marker = this.document.createRange();
          marker.selectNodeContents(reference);
          const rect = marker.getBoundingClientRect();
          if (rect.height === 0) continue;
          if (notesStart([...cited, footnoteId], pxToPt(rect.bottom - top))) {
            cited.push(footnoteId);
            continue;
          }
          headLimitPt = Math.min(headLimitPt, effectiveMarginTopPt + pxToPt(rect.top - top));
          break;
        }
        if (headLimitPt <= effectiveMarginTopPt) return null;
      }

      // Below the last citation, the head's own lines still compete with its notes for the page.
      // A head whose notes do not start may still fit by ending earlier on the citing line, so a
      // note-aware split breaks only where a line starts: the citing line moves whole.
      const fits = (head: HTMLElement) => {
        const measured = this.measureElement(head, dims, block.sectionIndex, prefix);
        return effectiveMarginTopPt + this.fitHeightPt(measured, aboveNotes) <= headLimitPt
          && (!notesStart || notesStart(this.extractFootnoteRefs(head), measured.heightPt));
      };
      const limit = paragraph.getBoundingClientRect().top + ptToPx(headLimitPt - effectiveMarginTopPt), head = this.document.createRange();
      split = this.splitParagraphAtLargestFit(paragraph, fits, {
        lineStartsOnly: notesStart !== undefined,
        // Every measurement lays the page out again around its exclusions. Make few of them.
        expected: prefix.length || wrapsText(paragraph) ? ({ node, offset }) => {
          head.setStart(paragraph, 0);
          head.setEnd(node, offset);
          return (Array.from(head.getClientRects()).at(-1)?.bottom ?? 0) <= limit;
        } : undefined,
        preserveWidowLines: !anyLine && paragraph.dataset.widowControl !== "false"
          && this.hasVisibleText(paragraph.textContent ?? ""),
      });
      // Tall inline pictures can make two text lines impossible even on a fresh page.
      // First seek a legal widow split; only relax it when that empty page cannot fit one.
      if (split.kind === "no-fit" && freshPage && paragraph.querySelector("img")) {
        split = this.splitParagraphAtLargestFit(paragraph, fits, { lineStartsOnly: notesStart !== undefined });
      }
    } finally {
      host?.remove();
    }
    if (split.kind !== "split") return null;

    return [split.head, split.tail].map((element, index) => ({
      ...this.measureElement(element, dims, block.sectionIndex, index === 0 ? prefix : []),
      element,
      keepWithNext: index === 1 && block.keepWithNext,
      keepLines: false,
      relaxedKeepLines: relaxKeepLines || block.relaxedKeepLines,
      relaxedKeepWithNext: relaxKeepWithNext,
      pageBreakBefore: false,
      isPageBreak: false,
    }));
  }

  /** Fill the remaining body band without separating a citation from its note. */
  private tryFragmentTable(
    block: MeasuredBlock,
    dims: PageDimensions,
    availableHeightPt: number,
    effectiveMarginTopPt: number,
    notesStart: (footnoteIds: string[], headHeightPt: number) => boolean,
  ): MeasuredBlock[] | null {
    if (block.keepLines || block.keepWithNext || block.pageBreakBefore
      || availableHeightPt <= effectiveMarginTopPt || !this.blockTable(block.element)) return null;
    // Carried fragments are detached. Cell splitting must still see their inherited styles.
    const host = !block.element.isConnected ? this.document.createElement("div") : null;
    const candidate = host ? block.element.cloneNode(true) as HTMLElement : block.element;
    if (host) {
      host.style.cssText = `position:absolute;visibility:hidden;left:-9999px;width:${dims.contentWidth}pt`;
      host.appendChild(candidate);
      this.stagingElement.appendChild(host);
    }
    let split: { head: HTMLElement; tail: HTMLElement } | null;
    try {
      const fits = (head: HTMLElement) => {
        const measured = this.measureElement(head, dims, block.sectionIndex);
        return effectiveMarginTopPt + measured.heightPt <= availableHeightPt
          && notesStart(this.extractFootnoteRefs(head), measured.heightPt);
      };
      const recovered = this.fragmentParagraphs
        && this.recoverOversizedMergedGroups(candidate, this.smallestEffectiveContentHeight(dims, block.sectionIndex));
      if (recovered) return this.tryFragmentTable({ ...block, element: recovered },
        dims, availableHeightPt, effectiveMarginTopPt, notesStart);
      split = this.fragmentParagraphs
        ? this.splitTableContent(candidate, fits, false)
        : this.splitTableAtRows(candidate, fits, false);
    } finally {
      host?.remove();
    }
    if (!split) return null;
    this.reconcileFragmentIdentities(split.head, split.tail);
    split.head.style.setProperty("margin-bottom", "0", "important");
    split.tail.style.setProperty("margin-top", "0", "important");
    return [split.head, split.tail].map(element => ({
      ...this.measureElement(element, dims, block.sectionIndex),
      keepWithNext: false,
      pageBreakBefore: false,
    }));
  }

  /**
   * Parses the header/footer registry from the staging element.
   * Also measures heights during parsing for lazy-loading compatibility.
   */
  private parseHeaderFooterRegistry(): HeaderFooterRegistry {
    const registry: HeaderFooterRegistry = new Map();
    const registryEl = this.stagingElement.querySelector("#pagination-hf-registry");

    if (!registryEl) return registry;

    // Measure each running story against the same paper and content band as its section.
    const sectionDimensions = new Map<number, PageDimensions>();
    const sections = Array.from(this.stagingElement.querySelectorAll<HTMLElement>("[data-section-index]"));
    for (const section of sections) {
      const idx = parseInt(section.dataset.sectionIndex || "0", 10);
      sectionDimensions.set(idx, parseSectionDimensions(section));
    }
    const defaultDimensions = sectionDimensions.get(0) ?? parseSectionDimensions(this.stagingElement);

    const entries = Array.from(registryEl.querySelectorAll<HTMLElement>("[data-section][data-hf-type]"));

    for (const entry of entries) {
      const sectionIndex = parseInt(entry.dataset.section || "0", 10);
      const hfType = entry.dataset.hfType as string;

      if (!registry.has(sectionIndex)) {
        registry.set(sectionIndex, {});
      }

      const section = registry.get(sectionIndex)!;
      // Clone the first child element (the actual header/footer content)
      const content = entry.cloneNode(true) as HTMLElement;

      const dims = sectionDimensions.get(sectionIndex) ?? defaultDimensions;
      this.alignFloatingTables(content, dims);

      // Measure height during parsing (one-time cost, enables lazy loading)
      const measuredHeight = this.measureHeaderFooterHeight(content, dims);

      switch (hfType) {
        case "header-default":
          section.headerDefault = content;
          section.headerDefaultHeight = measuredHeight;
          break;
        case "header-first":
          section.headerFirst = content;
          section.headerFirstHeight = measuredHeight;
          break;
        case "header-even":
          section.headerEven = content;
          section.headerEvenHeight = measuredHeight;
          break;
        case "footer-default":
          section.footerDefault = content;
          section.footerDefaultHeight = measuredHeight;
          break;
        case "footer-first":
          section.footerFirst = content;
          section.footerFirstHeight = measuredHeight;
          break;
        case "footer-even":
          section.footerEven = content;
          section.footerEvenHeight = measuredHeight;
          break;
      }
    }

    return registry;
  }

  /**
   * Parses the footnote registry from the staging element.
   */
  private parseFootnoteRegistry(): FootnoteRegistry {
    const registry: FootnoteRegistry = new Map();
    const registryEl = this.stagingElement.querySelector("#pagination-footnote-registry");

    if (!registryEl) return registry;

    // Only direct registry entries are definitions. Custom separator stories may
    // legitimately contain arbitrary converted markup, including stale semantic
    // attributes that must never be mistaken for another note definition.
    const entries = Array.from(registryEl.children)
      .filter((entry): entry is HTMLElement =>
        entry instanceof this.view.HTMLElement && entry.hasAttribute("data-footnote-id"));

    for (const entry of entries) {
      const footnoteId = entry.dataset.footnoteId;
      if (footnoteId) {
        // Clone the footnote element for later use
        registry.set(footnoteId, entry.cloneNode(true) as HTMLElement);
      }
    }

    return registry;
  }

  /** Read Word's optional normal and continuation separator stories. */
  private parseFootnoteSeparators(): {
    normal: HTMLElement | null;
    continuation: HTMLElement | null;
  } {
    const registry = this.stagingElement.querySelector("#pagination-footnote-registry");
    const clone = (kind: "normal" | "continuation") => {
      const source = Array.from(registry?.children ?? []).find((entry) =>
        entry instanceof this.view.HTMLElement
        && entry.getAttribute("data-footnote-separator") === kind,
      );
      return source?.cloneNode(true) as HTMLElement | undefined;
    };
    return {
      normal: clone("normal") ?? null,
      continuation: clone("continuation") ?? null,
    };
  }

  /** Append the exact separator story selected for this initial/continued note band. */
  private appendFootnoteSeparator(container: HTMLElement, continuation: boolean): void {
    const kind = continuation ? "continuation" : "normal";
    const source = continuation ? this.footnoteContinuationSeparator : this.footnoteSeparator;
    if (!source) {
      const fallback = this.document.createElement("hr");
      fallback.dataset.footnoteSeparator = kind;
      container.appendChild(fallback);
      return;
    }

    const clone = source.cloneNode(true) as HTMLElement;
    this.makePresentationCopyInert(clone, false);
    container.appendChild(clone);
  }

  /**
   * Strip every identity from a copy the paginator paints again: element ids and anchor names,
   * editor anchors, note, comment and annotation ids, and internal links, so the copy is not a
   * second bookmark target, comment, note citation or annotation and cannot be edited.
   * `keepSourceAnchors` keeps the canonical source identity, for a copy (a repeated table header
   * row) that the PageMap maps as one more fragment of its source.
   */
  private makePresentationCopyInert(root: HTMLElement, keepSourceAnchors: boolean): void {
    // A comment's reference mark (`[1]`) is the comment's presentation, not document text: the
    // original shows it once. The converter names every mark `comment-ref-<id>`.
    for (const mark of Array.from(root.querySelectorAll('a[id^="comment-ref-"]'))) mark.remove();
    for (const element of [root, ...Array.from(root.querySelectorAll<HTMLElement>("*"))]) {
      element.removeAttribute("id");
      element.removeAttribute("data-anchor");
      element.removeAttribute("data-committed-text");
      // Only the copied content's own identity is kept: an inline comment's story is not copied.
      if (!keepSourceAnchors || this.storyForCanonicalAnchor(element.dataset.sourceAnchorId ?? "") === "comment") {
        element.removeAttribute("data-source-anchor-id");
        element.removeAttribute("data-page-fragment-id");
        element.removeAttribute("data-fragment-index");
      }
      element.removeAttribute("data-footnote-id");
      element.removeAttribute("data-comment-id");
      element.removeAttribute("data-annotation-id");
      element.removeAttribute("name");
      if (element instanceof this.view.HTMLAnchorElement
          && element.getAttribute("href")?.startsWith("#")) {
        element.removeAttribute("href");
      }
      element.setAttribute("contenteditable", "false");
    }
  }

  /** Parses the hidden source notes used to render paginated margin comments. */
  private parseCommentMarginRegistry(): Map<string, HTMLElement> {
    const registry = new Map<string, HTMLElement>();
    const registryEl = marginNoteRegistry(this.stagingElement);
    if (!registryEl) return registry;

    for (const entry of Array.from(
      registryEl.querySelectorAll<HTMLElement>("[data-comment-id]"),
    )) {
      const commentId = entry.dataset.commentId;
      if (!commentId) continue;
      // A reply's note nests inside its thread root (issue #540), so every id in a thread
      // maps to the root's clone — a reply marker selects the whole thread, and the
      // placement loop dedupes by the clone's own id so the thread lands once per page.
      let root = entry;
      for (
        let parent = root.parentElement?.closest<HTMLElement>("[data-comment-id]");
        parent && registryEl.contains(parent);
        parent = root.parentElement?.closest<HTMLElement>("[data-comment-id]")
      ) {
        root = parent;
      }
      registry.set(commentId, root.cloneNode(true) as HTMLElement);
    }
    return registry;
  }

  /**
   * Extracts footnote reference IDs from an element.
   */
  private extractFootnoteRefs(element: HTMLElement): string[] {
    const refs = element.querySelectorAll<HTMLElement>("[data-footnote-id]");
    const ids: string[] = [];
    for (const ref of Array.from(refs)) {
      const id = ref.dataset.footnoteId;
      if (id && !ids.includes(id)) {
        ids.push(id);
      }
    }
    return ids;
  }

  /** Clone a note child for the continuation queue with its original selector position. */
  private cloneFootnoteElementForContinuation(
    element: HTMLElement,
    sourceIndex: number,
  ): HTMLElement {
    const clone = element.cloneNode(true) as HTMLElement;
    clone.setAttribute(
      FOOTNOTE_SOURCE_POSITION_ATTR,
      sourceIndex === 0 ? "first" : "later",
    );
    return clone;
  }

  /** Remove identities that belong only to the initial registry presentation shell. */
  private makeContinuationShellInert(element: HTMLElement): void {
    element.removeAttribute("id");
    element.removeAttribute("data-anchor");
    element.removeAttribute("data-committed-text");
  }

  /**
   * Build the exact continuation shape shared by measurement and paint.
   *
   * Keep the source `.footnote-item > .footnote-content` ancestry: document
   * CSS, inherited direction/language, and custom classes frequently target
   * those shells. Only a number rendered beside the content and the initial
   * HTML/editor identities are omitted; the converter's number travels inside
   * the first paragraph (issue #1130). A hidden sentinel preserves
   * `p:not(:first-of-type)` in document CSS for a page whose first carried
   * element was a later source paragraph; the generated stylesheet has no
   * first-paragraph rule any more.
   */
  private createFootnoteContinuationWrapper(
    continuation: FootnoteContinuation,
    elements: readonly HTMLElement[] = continuation.remainingElements,
  ): HTMLElement {
    const source = this.footnoteRegistry.get(continuation.footnoteId);
    const wrapper = source
      ? source.cloneNode(false) as HTMLElement
      : this.document.createElement("div");
    this.makeContinuationShellInert(wrapper);
    wrapper.classList.add("footnote-continuation");
    wrapper.dataset.footnoteId = continuation.footnoteId;
    if (continuation.sourceAnchorId) {
      wrapper.dataset.sourceAnchorId = continuation.sourceAnchorId;
    }

    const sourceContent = source?.querySelector<HTMLElement>(".footnote-content");
    const content = sourceContent
      ? sourceContent.cloneNode(false) as HTMLElement
      : this.document.createElement("span");
    this.makeContinuationShellInert(content);
    if (!sourceContent) content.className = "footnote-content";

    const first = elements[0];
    if (
      first?.tagName === "P"
      && first.getAttribute(FOOTNOTE_SOURCE_POSITION_ATTR) === "later"
    ) {
      const sentinel = this.document.createElement("p");
      sentinel.className = "footnote-continuation-position-sentinel";
      sentinel.setAttribute("aria-hidden", "true");
      sentinel.style.setProperty("display", "none", "important");
      content.appendChild(sentinel);
    }
    for (let index = 0; index < elements.length; index++) {
      this.checkpoint();
      const element = elements[index];
      const clone = element.cloneNode(true) as HTMLElement;
      clone.removeAttribute(FOOTNOTE_SOURCE_POSITION_ATTR);
      if (index === 0 && clone.tagName === "P") {
        // A carried paragraph always starts a new line, even when document CSS
        // makes the note's first paragraph inline (the generated stylesheet no
        // longer does, issue #1130).
        clone.style.setProperty("display", "block", "important");
      }
      content.appendChild(clone);
    }
    wrapper.appendChild(content);
    return wrapper;
  }

  /** Build the exact partial-note item shape shared by measurement and paint. */
  private createPartialFootnoteItem(
    footnote: HTMLElement,
    fittingElements: readonly HTMLElement[],
  ): HTMLElement {
    const item = footnote.cloneNode(false) as HTMLElement;
    // Only a number rendered beside the content. The converter puts it inside the first
    // paragraph, as Word does (issue #1130), where it travels with that paragraph's leading
    // fragment in `fittingElements`; copying it here as well would draw it twice.
    const number = footnote.querySelector(":scope > .footnote-number");
    if (number) item.appendChild(number.cloneNode(true));

    const sourceContent = footnote.querySelector<HTMLElement>(".footnote-content");
    const content = sourceContent
      ? sourceContent.cloneNode(false) as HTMLElement
      : this.document.createElement("span");
    if (!sourceContent) content.className = "footnote-content";
    for (const element of fittingElements) {
      this.checkpoint();
      content.appendChild(element.cloneNode(true));
    }
    item.appendChild(content);
    return item;
  }

  /**
   * Where a note measurement tree is attached.
   *
   * A note band is reserved from a measurement and then painted; if the two
   * happen under different inherited typography the painted notes overflow the
   * reserve, which is the invisible clipping this engine exists to avoid. The
   * registry lives in the staging tree but a band paints inside the output
   * container, so measure there. The host is never a page box, so a page's
   * `zoom` cannot scale a reserve that is accounted for in unscaled points.
   */
  private noteMeasurementHost(): HTMLElement {
    return this.containerElement.isConnected
      ? this.containerElement
      : this.stagingElement;
  }

  /**
   * Measures the height of footnotes for given IDs (in points).
   * Creates a temporary container to measure the footnotes.
   * @param footnoteIds - IDs of footnotes to measure
   * @param contentWidth - Width for measurement
   * @param continuation - Optional continuation content to include first
   */
  private measureFootnotesHeight(
    footnoteIds: string[],
    contentWidth: number,
    continuation?: FootnoteContinuation | null,
    partialFootnotes?: readonly PartialFootnote[],
  ): number {
    const hasContinuation = continuation && continuation.remainingElements.length > 0;
    if (footnoteIds.length === 0 && !hasContinuation) {
      return 0;
    }
    // Mirror addPageFootnotes: with no registry and nothing carried, no band is
    // painted, so reserving the separator's height would shrink every page's
    // body for a document whose note references resolve to nothing.
    if (this.footnoteRegistry.size === 0 && !hasContinuation) {
      return 0;
    }

    // Measure in the SAME styling context the notes render in: `.page-footnotes` carries
    // its own font-size and line-height, so measuring without the class sizes the note
    // block against body type and the reserve can never match what is drawn.
    // Create a temporary measurement container
    const measureContainer = this.document.createElement("div");
    measureContainer.style.position = "absolute";
    measureContainer.style.visibility = "hidden";
    measureContainer.style.width = `${contentWidth}pt`;
    measureContainer.style.left = "-9999px";
    measureContainer.className = this.cssPrefix + "footnotes";

    // Add the same normal/continuation separator story that will be painted.
    this.appendFootnoteSeparator(measureContainer, Boolean(hasContinuation));

    // Add continuation content first (if any)
    if (hasContinuation) {
      measureContainer.appendChild(this.createFootnoteContinuationWrapper(continuation!));
    }

    // Add footnotes
    const partialById = new Map(
      partialFootnotes?.map((partial) => [partial.footnoteId, partial] as const) ?? [],
    );
    for (const id of footnoteIds) {
      this.checkpoint();
      const footnote = this.footnoteRegistry.get(id);
      if (footnote) {
        const partial = partialById.get(id);
        measureContainer.appendChild(partial
          ? this.createPartialFootnoteItem(footnote, partial.fittingElements)
          : footnote.cloneNode(true));
      }
    }

    // Append to staging for measurement
    this.noteMeasurementHost().appendChild(measureContainer);
    try {
      this.prepareFootnoteText(measureContainer);
      return pxToPt(measureContainer.getBoundingClientRect().height);
    } finally {
      measureContainer.remove();
    }
  }

  private blockTable(element: HTMLElement): HTMLTableElement | null {
    if (element.localName === "table") return element as HTMLTableElement;
    const table = element.lastElementChild;
    if (table?.localName !== "table") return null;
    for (const child of Array.from(element.childNodes)) {
      if (child === table) continue;
      if (child.nodeType === this.view.Node.TEXT_NODE && !(child.textContent ?? "").trim()) continue;
      if (!this.isEmptyBookmarkTarget(child)) return null;
    }
    return table as HTMLTableElement;
  }

  /**
   * Split a body or note table at the largest complete row-group boundary that fits, preserving
   * vertical merges and repeated headers. Null if no group fits, unless `forceFirst` requests
   * the note-only liveness fallback. A wrapper holding only the table is retained.
   */
  private splitTableAtRows(
    element: HTMLElement,
    fits: (head: HTMLElement) => boolean,
    forceFirst: boolean,
    allowNested = false,
    relaxKeeps = false,
  ): { head: HTMLElement; tail: HTMLElement } | null {
    const table = this.blockTable(element);
    if (!table || table.tBodies.length !== 1 || (!allowNested && table.querySelector("table"))
      || Array.from(table.children).some(child => child !== table.tBodies[0] && child.localName !== "colgroup")) {
      return null;
    }
    const body = table.tBodies[0];
    const rows = Array.from(body.rows);
    const allEnds = this.tableRowGroupEnds(rows);
    const headerRows = rows.slice(0, this.leadingHeaderRowCount(rows, allEnds));
    // A cut inside or right after the header run would leave a page of header rows alone.
    const ends = allEnds.filter((end) => end > headerRows.length && end < rows.length
      && (relaxKeeps || !this.rowKeepsWithNext(rows[end - 1])));
    if (ends.length === 0) return null;
    const wrapper = element === table ? null : element;
    // The table's header rows open the continuation again, as on a body table's later pages.
    const fragment = (from: number, to: number, first: boolean): HTMLElement =>
      this.createSimpleTableFragment(wrapper, table, body, rows.slice(from, to), first,
        first ? [] : headerRows);
    let low = 0;
    let high = ends.length - 1;
    let best = -1;
    while (low <= high) {
      this.checkpoint();
      const middle = Math.floor((low + high) / 2);
      if (fits(fragment(0, ends[middle], true))) {
        best = middle;
        low = middle + 1;
      } else {
        high = middle - 1;
      }
    }
    if (best < 0 && !forceFirst) return null;
    const cut = ends[Math.max(best, 0)];
    return { head: fragment(0, cut, true), tail: fragment(cut, rows.length, false) };
  }

  private isEmptyBookmarkTarget(node: Node): boolean {
    return node instanceof this.view.HTMLAnchorElement && !!node.id
      && !node.hasAttribute("href") && node.childNodes.length === 0;
  }

  /** A terminal flow paragraph can keep this row with its successor. Nested tables own their keeps. */
  private rowKeepsWithNext(row: HTMLTableRowElement): boolean {
    return Array.from(row.cells).some(cell => {
      let last = cell.lastElementChild as HTMLElement | null;
      while (last) {
        if (this.isEmptyBookmarkTarget(last)) last = last.previousElementSibling as HTMLElement | null;
        else if (last.dataset.paginationCommentGroup === "true" || this.isBorderGroup(last)) {
          last = last.lastElementChild as HTMLElement | null;
        } else return this.isWordParagraphElement(last) && last.dataset.keepWithNext === "true";
      }
      return false;
    });
  }

  /** Split a table between rows, or inside the first row when no complete row fits. */
  private splitTableContent(
    element: HTMLElement,
    fits: (head: HTMLElement) => boolean,
    forceFirst: boolean,
    freshBody = false,
  ): { head: HTMLElement; tail: HTMLElement } | null {
    const relaxKeeps = freshBody || forceFirst;
    const wholeRows = this.splitTableAtRows(element, fits, false, true, relaxKeeps);
    if (wholeRows) return wholeRows;
    const fallback = () => forceFirst ? this.splitTableAtRows(element, fits, true, true, true) : null;
    const table = this.blockTable(element);
    if (!table || table.tBodies.length !== 1
      || Array.from(table.children).some(child => child !== table.tBodies[0] && child.localName !== "colgroup")) {
      return null;
    }
    const body = table.tBodies[0];
    const rows = Array.from(body.rows);
    const ends = this.tableRowGroupEnds(rows);
    const headers = rows.slice(0, this.leadingHeaderRowCount(rows, ends));
    // No whole group fits this page. If the page is fresh, a merged group will not fit the next one
    // either (repeated headers can leave less than its height), so its merged cells are cut between
    // their rows. The copy stands beside the table while it is measured.
    const group = rows.slice(headers.length, ends.find(end => end > headers.length));
    if (freshBody && this.canUnmergeRows(group)) {
      const copy = element.cloneNode(true) as HTMLElement;
      const target = this.blockTable(copy)!.tBodies[0];
      this.unmergeRows(group).forEach((row, index) => target.rows[headers.length + index].replaceWith(row));
      element.after(copy);
      try { return this.splitTableContent(copy, fits, forceFirst, true); } finally { copy.remove(); }
    }
    const row = rows[headers.length];
    // Keep vertical merges and declared row heights intact. These need their own layout rules;
    // ordinary rows can partition each cell in the same measured band. A centered or bottom cell
    // keeps its alignment in each part, as Word aligns content within the page it lands on.
    if (!row || !ends.includes(headers.length + 1) || (row.dataset.docxCantSplit === "true" && !freshBody)
      || (!relaxKeeps && rows.length > headers.length + 1 && this.rowKeepsWithNext(row))
      || row.dataset.docxHeaderRow === "true"
      // Word gives each page's part of a minimum-height row that minimum, capped at the page (see
      // capMinimumRowHeights); both parts below are copies of the row, so both keep it.
      || (row.dataset.docxRowHeightRule ? row.dataset.docxRowHeightRule !== "atLeast"
        : row.style.height || row.style.minHeight)
      || Array.from(row.cells).some(cell => cell.rowSpan !== 1)) return fallback();

    // DOCX cells contain blocks. Direct HTML callers can also supply bare text; the block
    // partition below cannot represent it, so retain the whole row rather than dropping it.
    if (Array.from(row.cells).some(cell => Array.from(cell.childNodes).some(node =>
      node.nodeType !== this.view.Node.ELEMENT_NODE
      && (node.nodeType !== this.view.Node.TEXT_NODE || (node.textContent ?? "").trim() !== "")))) {
      return fallback();
    }

    const emptyRow = row.cloneNode(false) as HTMLTableRowElement;
    for (const cell of Array.from(row.cells)) emptyRow.appendChild(cell.cloneNode(false));
    const wrapper = element === table ? null : element;
    const head = this.createSimpleTableFragment(wrapper, table, body, [...headers, emptyRow], true);
    const tail = this.createSimpleTableFragment(wrapper, table, body,
      [emptyRow, ...rows.slice(headers.length + 1)], false, headers);
    const headCells = this.blockTable(head)!.tBodies[0].rows[headers.length].cells;
    const tailCells = this.blockTable(tail)!.tBodies[0].rows[headers.length].cells;
    let hasOverflow = rows.length > headers.length + 1;
    let hasContent = false;
    for (let column = 0; column < row.cells.length; column++) {
      this.checkpoint();
      const children = Array.from(row.cells[column].children) as HTMLElement[];
      const current = headCells[column];
      const remaining = tailCells[column];
      for (let index = 0; index < children.length; index++) {
        this.checkpoint();
        const child = children[index];
        // A keep-with-next chain is one candidate. It may move to the next band, but a prefix
        // must not leave a heading alone at the end of this cell fragment.
        let end = index + 1;
        while (end < children.length && children[end - 1].dataset.keepWithNext === "true") {
          this.checkpoint();
          end++;
        }
        const group = children.slice(index, end).map(node => node.cloneNode(true) as HTMLElement);
        for (const node of group) current.appendChild(node);
        if (fits(head)) {
          hasContent ||= group.some(node => this.hasVisibleText(node.textContent ?? ""));
          index = end - 1;
          continue;
        }
        group.forEach(node => node.remove());
        const fitsChild = (piece: HTMLElement) => {
          current.appendChild(piece);
          try { return fits(head); } finally { piece.remove(); }
        };
        let split: { head: HTMLElement; tail: HTMLElement } | null = null;
        if (end === index + 1) {
          // A fresh body band is the cell's final retry. Relax an impossible line/row keep,
          // retaining widow lines, and ignore keepNext on the cell's terminal paragraph.
          const relaxKeepLines = freshBody && current.childElementCount === 0;
          const terminal = freshBody && end === children.length;
          if (this.canRangeFragmentParagraph(child, false, false, relaxKeepLines, terminal)) {
            const paragraph = this.splitParagraphAtLargestFit(child, fitsChild, {
              preserveWidowLines: child.dataset.widowControl !== "false",
            });
            if (paragraph.kind === "split") split = paragraph;
          } else {
            split = this.splitParagraphGroup(child, fitsChild, { relaxKeepLines })
              ?? this.splitTableContent(child, fitsChild, false, relaxKeepLines);
          }
        }
        if (split) {
          current.appendChild(split.head);
          remaining.appendChild(split.tail);
          hasContent = true;
          index++;
        }
        for (const rest of children.slice(index)) remaining.appendChild(rest.cloneNode(true));
        hasOverflow = true;
        break;
      }
    }
    if (!hasContent || !hasOverflow || !fits(head)) return fallback();
    this.reconcileFragmentIdentities(head, tail);
    return { head, tail };
  }

  /** Partition a carried note, advancing even when its first indivisible element is oversized. */
  private splitContinuationForPage(
    continuation: FootnoteContinuation,
    availableHeightPt: number,
    contentWidth: number,
  ): { current: FootnoteContinuation; overflow: FootnoteContinuation | null } {
    const fitting: HTMLElement[] = [];
    let remaining: HTMLElement[] = [];

    // Keep one live measurement tree and append each candidate exactly once.
    // Rebuilding `[...fitting, candidate]` for every child cloned 1+2+...+N
    // descendants before a page/resource cap could run, which is quadratic for
    // producer-authored notes containing thousands of tiny paragraphs/runs.
    const measureContainer = this.document.createElement("div");
    measureContainer.style.position = "absolute";
    measureContainer.style.visibility = "hidden";
    measureContainer.style.width = `${contentWidth}pt`;
    measureContainer.style.left = "-9999px";
    measureContainer.className = this.cssPrefix + "footnotes";
    this.appendFootnoteSeparator(measureContainer, true);
    const wrapper = this.createFootnoteContinuationWrapper(continuation, []);
    const content = wrapper.querySelector<HTMLElement>(":scope > .footnote-content");
    if (!content) {
      throw new Error("Footnote continuation is missing its content shell");
    }
    measureContainer.appendChild(wrapper);
    this.noteMeasurementHost().appendChild(measureContainer);

    try {
      for (let index = 0; index < continuation.remainingElements.length; index++) {
        this.checkpoint();
        const element = continuation.remainingElements[index];
        const sourcePosition = element.getAttribute(FOOTNOTE_SOURCE_POSITION_ATTR);
        if (
          fitting.length === 0
          && element.tagName === "P"
          && element.getAttribute(FOOTNOTE_SOURCE_POSITION_ATTR) === "later"
        ) {
          const sentinel = this.document.createElement("p");
          sentinel.className = "footnote-continuation-position-sentinel";
          sentinel.setAttribute("aria-hidden", "true");
          sentinel.style.setProperty("display", "none", "important");
          content.appendChild(sentinel);
        }

        const candidate = element.cloneNode(true) as HTMLElement;
        candidate.removeAttribute(FOOTNOTE_SOURCE_POSITION_ATTR);
        if (fitting.length === 0 && candidate.tagName === "P") {
          candidate.style.setProperty("display", "block", "important");
        }
        content.appendChild(candidate);
        this.prepareFootnoteText(candidate);
        const candidateHeight = pxToPt(measureContainer.getBoundingClientRect().height);
        if (candidateHeight <= availableHeightPt) {
          if (sourcePosition !== null) candidate.setAttribute(FOOTNOTE_SOURCE_POSITION_ATTR, sourcePosition);
          fitting.push(candidate);
          continue;
        }

        // A kept paragraph that reaches an otherwise empty continuation band has
        // exhausted its fresh-page retry. Word relaxes the keep here, preserving
        // the source metadata and the usual safe-inline fragmentation guard.
        const relaxKeepLines = this.fragmentParagraphs && fitting.length === 0
          && candidate.dataset.keepLines === "true";
        const canSplitCandidate = candidate.tagName === "P"
          && this.canRangeFragmentParagraph(candidate, false, false, relaxKeepLines);
        // Keep the source attached between probes so nested paragraphs retain their actual
        // table-cell styles when the shared fragmenter checks whether a range split is safe.
        const fitsCandidate = (head: HTMLElement) => {
          candidate.replaceWith(head);
          try {
            return pxToPt(measureContainer.getBoundingClientRect().height) <= availableHeightPt;
          } finally {
            head.replaceWith(candidate);
          }
        };
        let split: ParagraphSplitAttempt | null = null;
        if (canSplitCandidate) {
          split = this.splitParagraphAtLargestFit(candidate, fitsCandidate, {
            // Both fallbacks below cut where ordinary line breaking would not,
            // so they are only ever right for an element that owns the whole
            // band: if this page already carries earlier content, a paragraph
            // that will not start here belongs intact in the next note band.
            emergencyGraphemeBreaks: fitting.length === 0,
            // A continuation page owns the full note band. If even one legal
            // grapheme is taller than it, clip only that unit and keep draining.
            forceFirstOnNoFit: fitting.length === 0,
            preserveWidowLines: candidate.dataset.widowControl !== "false",
          });
        }
        const wrappedSplit = split?.kind === "split" ? null : this.splitParagraphGroup(candidate, fitsCandidate, {
          relaxKeepLines: this.fragmentParagraphs && fitting.length === 0,
          forceProgress: fitting.length === 0,
        })
          ?? this.splitTableContent(candidate, fitsCandidate, fitting.length === 0);
        candidate.remove();
        if (split?.kind === "split") {
          if (sourcePosition) {
            split.head.setAttribute(FOOTNOTE_SOURCE_POSITION_ATTR, sourcePosition);
            split.tail.setAttribute(FOOTNOTE_SOURCE_POSITION_ATTR, sourcePosition);
          }
          fitting.push(split.head);
          remaining = [split.tail, ...continuation.remainingElements.slice(index + 1)];
        } else if (wrappedSplit) {
          if (sourcePosition) wrappedSplit.tail.setAttribute(FOOTNOTE_SOURCE_POSITION_ATTR, sourcePosition);
          fitting.push(wrappedSplit.head);
          remaining = [wrappedSplit.tail, ...continuation.remainingElements.slice(index + 1)];
        } else if (fitting.length === 0) {
          // A genuinely indivisible first element retains the established visible
          // clipped fallback, but only for itself. Its siblings continue later.
          if (sourcePosition !== null) candidate.setAttribute(FOOTNOTE_SOURCE_POSITION_ATTR, sourcePosition);
          fitting.push(candidate);
          remaining = continuation.remainingElements.slice(index + 1);
        } else {
          remaining = continuation.remainingElements.slice(index);
        }
        break;
      }
    } finally {
      measureContainer.remove();
    }

    return {
      current: {
        footnoteId: continuation.footnoteId,
        sourceAnchorId: continuation.sourceAnchorId,
        remainingElements: fitting,
      },
      overflow: remaining.length > 0 ? {
        footnoteId: continuation.footnoteId,
        sourceAnchorId: continuation.sourceAnchorId,
        remainingElements: remaining,
      } : null,
    };
  }

  /**
   * Whether every note in `footnoteIds` can begin in a note band of `availableHeightPt` that
   * already holds the page's packed payload: each whole except the last, which may be split
   * provided at least its first line fits. Mirrors the placement loop's decisions without
   * changing any page state, so the paginator can move a citation to the next page instead of
   * separating it from its note (Word starts a note on the page that cites it).
   */
  private notesCanStartOnPage(
    footnoteIds: string[],
    availableHeightPt: number,
    contentWidth: number,
    payload: FootnotePackingContext,
    splitTailTaken: boolean,
    memo?: NoteStartMemo,
  ): boolean {
    // The answer only improves as the band grows, so one known answer settles every band on
    // its side. Paragraph fragmentation asks about the same citations at many head heights.
    const key = footnoteIds.join(" ");
    const startsFrom = memo?.startsFrom.get(key);
    if (startsFrom !== undefined && availableHeightPt >= startsFrom) return true;
    const failsUpTo = memo?.failsUpTo.get(key);
    if (failsUpTo !== undefined && availableHeightPt <= failsUpTo) return false;
    const starts = this.notesStart(footnoteIds, availableHeightPt, contentWidth, payload, splitTailTaken, memo);
    if (memo && starts) memo.startsFrom.set(key, Math.min(startsFrom ?? Infinity, availableHeightPt));
    if (memo && !starts) memo.failsUpTo.set(key, Math.max(failsUpTo ?? -Infinity, availableHeightPt));
    return starts;
  }

  private notesStart(
    footnoteIds: string[],
    availableHeightPt: number,
    contentWidth: number,
    payload: FootnotePackingContext,
    splitTailTaken: boolean,
    memo?: NoteStartMemo,
  ): boolean {
    // The packed height of whole notes does not depend on the band.
    const packedHeight = (ids: string[]) => {
      const key = ids.join(" ");
      let height = memo?.packedHeights.get(key);
      if (height === undefined) {
        height = this.measureFootnotesHeight(
          ids, contentWidth, payload.continuation, payload.partialFootnotes);
        memo?.packedHeights.set(key, height);
      }
      return height;
    };
    const placed = [...payload.footnoteIds];
    let placedHeight = packedHeight(placed);
    for (let index = 0; index < footnoteIds.length; index++) {
      this.checkpoint();
      const footnoteId = footnoteIds[index];
      const footnote = this.footnoteRegistry.get(footnoteId);
      if (!footnote) continue;
      if (splitTailTaken) return false;
      const candidateHeight = packedHeight([...placed, footnoteId]);
      if (candidateHeight + FOOTNOTE_MEASUREMENT_GUARD_PT <= availableHeightPt) {
        placed.push(footnoteId);
        placedHeight = candidateHeight;
        continue;
      }
      if (availableHeightPt - placedHeight <= MIN_FOOTNOTE_START_PT) return false;
      const { fits } = this.splitFootnoteToFit(footnote, availableHeightPt, contentWidth, false, {
        footnoteIds: placed,
        continuation: payload.continuation,
        partialFootnotes: payload.partialFootnotes,
      });
      // A split note takes the page's only continuation slot; a later note cannot start here.
      return fits.length > 0 && index === footnoteIds.length - 1;
    }
    return true;
  }

  /**
   * Splits a footnote element into parts that fit within the available height.
   * Returns the elements that fit and the elements that need to continue.
   */
  private splitFootnoteToFit(
    footnoteElement: HTMLElement,
    availableHeightPt: number,
    contentWidth: number,
    forceProgress = false,
    existingPayload?: FootnotePackingContext,
  ): { fits: HTMLElement[]; overflow: HTMLElement[]; keptParagraph?: boolean } {
    // Registry entries are detached clones, so getComputedStyle() cannot validate
    // their real paragraph layout. Attach an exact clone in the rendered note
    // context for the duration of the conservative range-fragmentation check.
    const layoutContext = this.document.createElement("div");
    layoutContext.style.position = "absolute";
    layoutContext.style.visibility = "hidden";
    layoutContext.style.width = `${contentWidth}pt`;
    layoutContext.style.left = "-9999px";
    layoutContext.className = this.cssPrefix + "footnotes";
    this.appendFootnoteSeparator(layoutContext, false);
    const attachedFootnote = footnoteElement.cloneNode(true) as HTMLElement;
    layoutContext.appendChild(attachedFootnote);
    this.noteMeasurementHost().appendChild(layoutContext);

    // A second live tree represents the exact already-packed page payload plus
    // an initially empty partial item. Candidates are appended once and layout
    // is read in place, avoiding cumulative prefix re-cloning.
    const measureContainer = this.document.createElement("div");
    measureContainer.style.position = "absolute";
    measureContainer.style.visibility = "hidden";
    measureContainer.style.width = `${contentWidth}pt`;
    measureContainer.style.left = "-9999px";
    measureContainer.className = this.cssPrefix + "footnotes";
    const hasContinuation = Boolean(existingPayload?.continuation?.remainingElements.length);
    this.appendFootnoteSeparator(measureContainer, hasContinuation);
    if (hasContinuation) {
      measureContainer.appendChild(this.createFootnoteContinuationWrapper(
        existingPayload!.continuation!,
      ));
    }
    const partialById = new Map(
      existingPayload?.partialFootnotes?.map((partial) =>
        [partial.footnoteId, partial] as const) ?? [],
    );
    for (const id of existingPayload?.footnoteIds ?? []) {
      this.checkpoint();
      const source = this.footnoteRegistry.get(id);
      if (!source) continue;
      const partial = partialById.get(id);
      measureContainer.appendChild(partial
        ? this.createPartialFootnoteItem(source, partial.fittingElements)
        : source.cloneNode(true));
    }
    const measuredPartial = this.createPartialFootnoteItem(attachedFootnote, []);
    const measuredContent = measuredPartial.querySelector<HTMLElement>(":scope > .footnote-content");
    if (!measuredContent) {
      layoutContext.remove();
      throw new Error("Footnote is missing its content shell");
    }
    measureContainer.appendChild(measuredPartial);
    this.noteMeasurementHost().appendChild(measureContainer);

    // Get child elements (paragraphs) of the footnote content.
    //
    // `fits` is spliced into a freshly built `.footnote-item` > `.footnote-content` wrapper by
    // addPageFootnotes, so it must contain the note's CONTENT, never the note element itself.
    // Returning the whole `.footnote-item` here nested a complete item (number span and all)
    // inside another item's content span; the inner block-level div then broke the line, so the
    // note's number rendered alone above its text — the same visible symptom as the escaped-CSS
    // bug, from an unrelated cause, on the notes that happened to take a can't-split path.
    try {
      this.prepareFootnoteText(attachedFootnote);
      this.prepareFootnoteText(measureContainer);
      const footnoteContent = attachedFootnote.querySelector(".footnote-content");
      if (!footnoteContent) {
        // No content structure to split — hand back the element's own children.
        return {
          fits: Array.from(attachedFootnote.children).map((el) =>
            el.cloneNode(true) as HTMLElement),
          overflow: [],
        };
      }

      const children = Array.from(footnoteContent.children) as HTMLElement[];
      const fits: HTMLElement[] = [];
      let overflow: HTMLElement[] = [];
      let keptParagraph = false;

      for (let i = 0; i < children.length; i++) {
        this.checkpoint();
        const child = children[i];
        const measuredCandidate = child.cloneNode(true) as HTMLElement;
        measuredContent.appendChild(measuredCandidate);
        this.prepareFootnoteText(measuredCandidate);
        const candidateFits = pxToPt(measureContainer.getBoundingClientRect().height)
          <= availableHeightPt;
        if (candidateFits) {
          fits.push(child.cloneNode(true) as HTMLElement);
          continue;
        }

        measuredCandidate.remove();

        const fitsCandidate = (head: HTMLElement) => {
          measuredContent.appendChild(head);
          try {
            return pxToPt(measureContainer.getBoundingClientRect().height) <= availableHeightPt;
          } finally {
            head.remove();
          }
        };
        const firstParagraph = this.isBorderGroup(child) ? child.firstElementChild as HTMLElement : child;
        keptParagraph = this.fragmentParagraphs && fits.length === 0
          && firstParagraph.dataset.keepLines === "true"
          && this.canRangeFragmentParagraph(firstParagraph, true, false, true);
        // Word mode 15 retries the whole kept note on its own page. Older modes
        // relax an oversized keep beside the citation; the caller probes a fresh
        // band before requesting forced progress. Complex inline content keeps
        // its existing conservative fallback in both modes.
        const relaxKeepLines = keptParagraph && forceProgress;
        const split = this.canRangeFragmentParagraph(child, true, false, relaxKeepLines)
          ? this.splitParagraphAtLargestFit(child, fitsCandidate, {
            // Both fallbacks cut where ordinary line breaking would not, so they
            // are only ever right for an element that owns the whole band: with
            // earlier siblings already packed here, a paragraph that will not
            // start belongs intact in the next note band.
            emergencyGraphemeBreaks: fits.length === 0 && forceProgress,
            forceFirstOnNoFit: fits.length === 0 && forceProgress,
            preserveWidowLines: child.dataset.widowControl !== "false",
          })
          : null;
        const wrappedSplit = split ? null : this.splitParagraphGroup(child, fitsCandidate, {
          relaxKeepLines: this.fragmentParagraphs && fits.length === 0 && forceProgress,
          forceProgress: fits.length === 0 && forceProgress,
        })
          ?? this.splitTableContent(child, fitsCandidate, fits.length === 0 && forceProgress);
        if (wrappedSplit) {
          fits.push(wrappedSplit.head);
          wrappedSplit.tail.setAttribute(FOOTNOTE_SOURCE_POSITION_ATTR, i === 0 ? "first" : "later");
          overflow = [wrappedSplit.tail, ...children.slice(i + 1).map((element, offset) =>
            this.cloneFootnoteElementForContinuation(element, i + 1 + offset))];
        } else if (split?.kind === "split") {
          fits.push(split.head);
          split.tail.setAttribute(
            FOOTNOTE_SOURCE_POSITION_ATTR,
            i === 0 ? "first" : "later",
          );
          overflow = [split.tail, ...children.slice(i + 1).map((element, offset) =>
            this.cloneFootnoteElementForContinuation(element, i + 1 + offset))];
        } else if (split?.kind === "no-fit") {
          // The paragraph is splittable, but this citation page has less than
          // one line left. Defer it whole so a fresh note band can try again.
          overflow = children.slice(i).map((element, offset) =>
            this.cloneFootnoteElementForContinuation(element, i + offset));
        } else if (fits.length === 0 && forceProgress) {
          // Preserve the one-element clipping fallback for content that cannot be
          // range-fragmented only on a dedicated full note band, while allowing
          // every later sibling to continue. A residual citation-page band must
          // defer the whole element: it may fit untouched on the next page.
          fits.push(child.cloneNode(true) as HTMLElement);
          overflow = children.slice(i + 1).map((element, offset) =>
            this.cloneFootnoteElementForContinuation(element, i + 1 + offset));
        } else {
          overflow = children.slice(i).map((element, offset) =>
            this.cloneFootnoteElementForContinuation(element, i + offset));
        }
        break;
      }

      return { fits, overflow, keptParagraph };
    } finally {
      measureContainer.remove();
      layoutContext.remove();
    }
  }

  /**
   * Adds footnotes to a page container, including continuation content.
   */
  private addPageFootnotes(
    pageBox: HTMLElement,
    footnoteIds: string[],
    dims: PageDimensions,
    bands: PageBands,
    footnoteHeight: number,
    continuation?: FootnoteContinuation | null,
    partialFootnotes?: PartialFootnote[],
    noteBandLimitPt = bands.bodyHeight * MAX_FOOTNOTE_AREA_RATIO,
  ): void {
    const hasContinuation = continuation && continuation.remainingElements.length > 0;
    if (footnoteIds.length === 0 && !hasContinuation) {
      return;
    }
    if (this.footnoteRegistry.size === 0 && !hasContinuation) {
      return;
    }

    // Calculate max height for footnotes area (content height minus margin for body content)
    const maxFootnoteHeight = Math.min(footnoteHeight, noteBandLimitPt);

    const footnotesDiv = this.document.createElement("div");
    footnotesDiv.className = `${this.cssPrefix}footnotes`;
    footnotesDiv.style.position = "absolute";
    // Notes sit at the FOOT OF THE BODY BAND, not at the bottom margin: a footer taller than
    // its margin raises that edge, and anchoring to the raw margin would draw notes over it.
    footnotesDiv.style.bottom = `${dims.pageHeight - (bands.bodyTop + bands.bodyHeight)}pt`;
    footnotesDiv.style.left = `${dims.marginLeft}pt`;
    footnotesDiv.style.width = `${dims.contentWidth}pt`;
    footnotesDiv.style.boxSizing = "border-box";
    // Constrain height and clip overflow to prevent footnotes covering body content
    footnotesDiv.style.maxHeight = `${maxFootnoteHeight}pt`;
    footnotesDiv.style.overflow = "hidden";

    this.appendFootnoteSeparator(footnotesDiv, Boolean(hasContinuation));

    // Add continuation content first (if any)
    if (hasContinuation) {
      footnotesDiv.appendChild(this.createFootnoteContinuationWrapper(continuation!));
    }

    // Clone footnotes in order of appearance
    for (const id of footnoteIds) {
      // Check if this is a partial footnote
      const partial = partialFootnotes?.find(p => p.footnoteId === id);
      if (partial) {
        // Render partial footnote (only the fitting elements)
        const footnote = this.footnoteRegistry.get(id);
        if (footnote) {
          footnotesDiv.appendChild(
            this.createPartialFootnoteItem(footnote, partial.fittingElements),
          );
        }
      } else {
        // Render full footnote from registry
        const footnote = this.footnoteRegistry.get(id);
        if (footnote) {
          footnotesDiv.appendChild(footnote.cloneNode(true));
        }
      }
    }

    pageBox.appendChild(footnotesDiv);
  }

  /** Select the section's first/odd/even header from its one-based page position. */
  private selectHeader(
    sectionIndex: number,
    pageInSection: number,
    displayedPageNumber: number,
  ): HTMLElement | undefined {
    const sectionHf = this.hfRegistry.get(sectionIndex);
    if (!sectionHf) return undefined;

    // First page of section uses first header if available
    if (pageInSection === 1 && sectionHf.headerFirst) {
      return sectionHf.headerFirst;
    }

    // ECMA-376 §17.10.5 hangs the even story on "even numbered pages": the PAGE NUMBER,
    // which keeps counting across a section boundary unless w:pgNumType restarts it (and a
    // restart moves the parity with it). Word and LibreOffice both render DB001-Sections
    // this way; selecting by position-in-section flips every story of a section that
    // begins on an even page (issue #536).
    if (displayedPageNumber % 2 === 0 && sectionHf.headerEven) {
      return sectionHf.headerEven;
    }

    // Default (odd) pages
    return sectionHf.headerDefault;
  }

  /**
   * The story KIND (`"first"` / `"even"` / `"default"`) a page position selects — the same
   * decision {@link selectHeader} / {@link selectFooter} make, named rather than resolved to
   * an element, so a page can advertise which OOXML story it is showing.
   */
  private storyKindFor(
    which: "header" | "footer",
    sectionIndex: number,
    pageInSection: number,
    displayedPageNumber: number,
  ): "first" | "even" | "default" {
    const sectionHf = this.hfRegistry.get(sectionIndex);
    const first = which === "header" ? sectionHf?.headerFirst : sectionHf?.footerFirst;
    const even = which === "header" ? sectionHf?.headerEven : sectionHf?.footerEven;
    if (pageInSection === 1 && first) return "first";
    if (displayedPageNumber % 2 === 0 && even) return "even";
    return "default";
  }

  /** Select the section's first/odd/even footer from its one-based page position. */
  private selectFooter(
    sectionIndex: number,
    pageInSection: number,
    displayedPageNumber: number,
  ): HTMLElement | undefined {
    const sectionHf = this.hfRegistry.get(sectionIndex);
    if (!sectionHf) return undefined;

    // First page of section uses first footer if available
    if (pageInSection === 1 && sectionHf.footerFirst) {
      return sectionHf.footerFirst;
    }

    if (displayedPageNumber % 2 === 0 && sectionHf.footerEven) {
      return sectionHf.footerEven;
    }

    // Default (odd) pages
    return sectionHf.footerDefault;
  }

  /**
   * The header, body, and footer bands for one page position.
   *
   * The single owner of "where does anything sit vertically on this page" — placement in
   * {@link createPage}, the body budget the flow loop spends, and the note area's anchor all
   * read it, so those three cannot disagree about where the body ends.
   *
   * Within a flow pass, story values and heights are fixed. STYLEREF documents reconcile page
   * ownership between passes; placement and body budgeting consume the same prepared stories.
   */
  /** The body height a physical page may fill: its body band less any caller-requested reduction. */
  private bodyBudgetPt(bodyHeightPt: number, physicalPageNumber: number): number {
    return Math.max(0, bodyHeightPt - (this.bodyBudgetReductionsPt[physicalPageNumber] ?? 0));
  }

  private getPageBands(
    dims: PageDimensions,
    sectionIndex: number,
    pageInSection: number,
    displayedPageNumber: number,
    physical = displayedPageNumber,
  ): PageBands {
    const prepared = this.prepareRunningStories(dims, sectionIndex, pageInSection, displayedPageNumber, physical);
    const sectionHf = this.hfRegistry.get(sectionIndex);
    const bands = prepared ? resolvePageBands(dims, prepared.headerHeight, prepared.footerHeight) : resolvePageBands(
      dims,
      this.selectStoryHeight(
        sectionHf?.headerFirstHeight,
        sectionHf?.headerEvenHeight,
        sectionHf?.headerDefaultHeight,
        pageInSection,
        displayedPageNumber
      ),
      this.selectStoryHeight(
        sectionHf?.footerFirstHeight,
        sectionHf?.footerEvenHeight,
        sectionHf?.footerDefaultHeight,
        pageInSection,
        displayedPageNumber
      )
    );
    this.bodyTops.set(physical, bands.bodyTop);
    return bands;
  }

  /**
   * The measured height of the running story this page position selects, mirroring
   * {@link selectHeader}/{@link selectFooter}. Zero when the page has no such story.
   */
  private selectStoryHeight(
    first: number | undefined,
    even: number | undefined,
    fallback: number | undefined,
    pageInSection: number,
    displayedPageNumber: number,
  ): number {
    if (pageInSection === 1 && first != null) return first;
    if (displayedPageNumber % 2 === 0 && even != null) return even;
    return fallback ?? 0;
  }

  /** Carry the selected header's overhanging frame exclusion into body layout, without its text. */
  private headerFramePrefix(dims: PageDimensions, section: number, page: number, displayed: number, physical = displayed): HTMLElement[] {
    const prepared = this.prepareRunningStories(dims, section, page, displayed, physical);
    const source = prepared ? prepared.header : this.selectHeader(section, page, displayed);
    const measured = source ? this.storyFrameExclusions.get(source) ?? [] : [];
    if (measured.length === 0) return [];
    const bands = this.getPageBands(dims, section, page, displayed, physical);
    const offset = bands.headerTop - bands.bodyTop;
    const rectangles = measured
      .map(rect => ({ top: Math.max(0, rect.top + offset), bottom: rect.bottom + offset, left: rect.left, right: rect.right }))
      .filter(rect => rect.bottom > rect.top && rect.right > 0);
    if (rectangles.length === 0) return [];
    const exclusion = this.document.createElement('div');
    exclusion.dataset.docxHeaderExclusion = JSON.stringify(rectangles);
    exclusion.setAttribute('aria-hidden', 'true');
    exclusion.style.cssText = `float:left;width:${Math.max(...rectangles.map(rect => rect.right))}pt;height:${Math.max(...rectangles.map(rect => rect.bottom))}pt;shape-outside:${this.frameExclusionPolygon(rectangles)}`;
    return [exclusion];
  }

  private frameExclusionRectangles(host: HTMLElement): FrameExclusion[] {
    const origin = host.getBoundingClientRect();
    return Array.from(host.querySelectorAll<HTMLElement>('[data-docx-frame-exclusion] > [data-docx-text-frame]'))
      .filter(frame => !frame.closest('[data-docx-textbox]'))
      .map(frame => {
        const rect = this.frameExclusionRectangle(frame);
        return { top: pxToPt(rect.top - origin.top), bottom: pxToPt(rect.bottom - origin.top), left: pxToPt(rect.left - origin.left), right: pxToPt(rect.right - origin.left) };
      });
  }

  private frameExclusionRectangle(frame: HTMLElement, scale = 1): FrameExclusion {
    const paint = frame.getBoundingClientRect();
    const distance = (parseFloat(this.view.getComputedStyle(frame).marginRight) || 0) * scale;
    const vertical = ptToPx(Number(frame.dataset.docxFrameClearance ?? 0)) * scale;
    const column = frame.closest('[data-docx-frame-container]')!.getBoundingClientRect();
    const below = frame.dataset.docxFrameWrap === 'notBeside';
    return { top: paint.top - vertical, bottom: paint.bottom + vertical,
      left: below ? column.left : paint.left - distance, right: below ? column.right : paint.right + distance };
  }

  private frameExclusionPolygon(rectangles: FrameExclusion[]): string {
    // One float describes the right edge of the union. Separate floats would add their widths
    // where frames overlap, and one bounding rectangle would fill gaps between their heights.
    const width = Math.max(...rectangles.map(rect => rect.right));
    const height = Math.max(...rectangles.map(rect => rect.bottom));
    if (!(width > 0 && height > 0)) return 'none';
    const levels = [...new Set([0, ...rectangles.flatMap(rect => [rect.top, rect.bottom])])].sort((a, b) => a - b);
    const point = (x: number, y: number) => `${x / width * 100}% ${y / height * 100}%`;
    const points = [point(0, 0)];
    for (let i = 1; i < levels.length; i++) {
      const top = levels[i - 1], bottom = levels[i];
      const right = Math.max(0, ...rectangles.filter(rect => rect.top < bottom && rect.bottom > top).map(rect => rect.right));
      points.push(point(right, top), point(right, bottom));
    }
    points.push(point(0, height));
    return `polygon(${points.join(',')})`;
  }

  /** Probe ordinary flow without changing the preceding paragraphs' float wrapping. */
  private unclearedBlockTop(element: HTMLElement): number {
    const probe = this.document.createElement('div');
    probe.style.cssText = `height:1px;margin-top:${collapsedBlockMarginsPx(this.view, element).topPx}px`;
    element.replaceWith(probe);
    const top = probe.getBoundingClientRect().top;
    probe.replaceWith(element);
    return top;
  }

  /** Lay out a paragraph's lines around these areas and the paragraph frames they already stand around. */
  private layoutFramedParagraph(paragraph: HTMLElement, rectangles: FrameExclusion[], scale: number): void {
    const lines = Array.from(paragraph.querySelectorAll('[data-docx-frame-line],[data-docx-frame-slot]')).reverse();
    const kept = lines.length ? Array.from(paragraph.cloneNode(true).childNodes) : null;
    for (const line of lines) line.replaceWith(...Array.from(line.childNodes));
    const top = paragraph.getBoundingClientRect().top, frames = lines.length ? this.frameAreas.get(paragraph) ?? [] : [];
    const areas = [...frames.map(rect => ({ ...rect, top: rect.top + top, bottom: rect.bottom + top })), ...rectangles];
    if (!this.layoutFrameParagraph(paragraph, areas, scale) && kept) paragraph.replaceChildren(...kept);
  }

  /** Lay out each source line in the intervals left by the union of frame rectangles. */
  private layoutFrameParagraph(paragraph: HTMLElement, rectangles: FrameExclusion[], scale: number, source = paragraph): boolean {
    const style = this.view.getComputedStyle(paragraph);
    const drawings = this.fragmentDrawingBoxes(paragraph), floating = (node: Element) => drawings.some(drawing => drawing.contains(node));
    const inline = Array.from(paragraph.querySelectorAll('*')).filter(node => !floating(node));
    const own = paragraph.cloneNode(true) as HTMLElement;
    for (const drawing of Array.from(own.querySelectorAll('[data-docx-drawing-anchor]'))) drawing.remove();
    const text = own.textContent ?? '';
    if (!this.hasVisibleText(text) && !inline.some(node => node.localName === 'img')) return true;
    if (style.direction !== 'ltr' || style.writingMode !== 'horizontal-tb' || inline.some(node => node.matches('br,img,svg'))
      || !this.hasRangeFragmentSafeLayout(paragraph, false, true, false, drawings)) return false;
    // Independent intervals do not share a bidi ordering context. Keep complex scripts
    // diagnosed, as the precision text fitter does, until that ordering is implemented.
    if (!/^[\u0020-\u024f\s\u2000-\u200a\u2010-\u201f\u2026]*$/u.test(text)
      || style.unicodeBidi.includes('override')
      || inline.some(node => {
        const run = this.view.getComputedStyle(node);
        return run.direction !== 'ltr' || run.unicodeBidi !== 'normal';
      })) return false;
    const box = paragraph.getBoundingClientRect();
    const inset = (side: string) => (parseFloat(style.getPropertyValue(`padding-${side}`))
      + parseFloat(style.getPropertyValue(`border-${side}-width`))) * scale;
    const left = box.left + inset('left'), right = box.right - inset('right');
    const pitch = parseFloat(style.lineHeight) * scale;
    if (!(pitch > 0 && right > left)) return false;
    const holder = this.document.createElement('div');
    holder.style.cssText = `position:absolute;visibility:hidden;width:${(right - left) / scale}px`;
    paragraph.parentElement!.appendChild(holder);
    const rest = source.cloneNode(true) as HTMLElement;
    // Precision and condensed lines chosen at full width are provisional when this page has exclusions.
    for (const line of Array.from(rest.querySelectorAll<HTMLElement>('[data-docx-word-line], [data-docx-condensed-line]'))) {
      line.parentElement!.removeAttribute('data-docx-word-fit');
      line.replaceWith(...Array.from(line.childNodes));
    }
    rest.normalize();
    rest.style.cssText += ';margin:0;padding:0;border:0;overflow-wrap:normal';
    // The slots below must be exactly as high as Chromium's own lines.
    holder.appendChild(rest);
    const natural = rest.getBoundingClientRect().height / scale, height = natural / Math.round(natural * scale / pitch);
    if (!(Math.abs(height - pitch / scale) < 1 / 16)) { holder.remove(); return false; }
    // Rows the next word does not fit, and the room it needs. Go below an exclusion there, never break inside source text.
    const passed = new Map<number, number>(), indent = (parseFloat(style.textIndent) || 0) * scale;
    const floor = Math.max(...rectangles.map(rect => rect.bottom));
    type Slot = { top: number; left: number; right: number };
    try {
      for (;;) {
        this.checkpoint();
        const slots: Slot[] = [];
        let top = box.top + inset('top'), needs = 0;
        while (top < floor || !slots.length) {
          needs = passed.get(top) ?? needs;
          const start = left + (slots.length ? 0 : indent), beside = rectangles.filter(rect => rect.top < top + pitch && rect.bottom > top);
          let intervals = [{ top, left: start, right }];
          for (const rect of beside) {
            intervals = intervals.flatMap(slot => rect.right <= slot.left || rect.left >= slot.right ? [slot]
              : [{ top, left: slot.left, right: Math.min(slot.right, rect.left) },
                { top, left: Math.max(slot.left, rect.right), right: slot.right }].filter(slot => slot.right > slot.left));
          }
          if (intervals.some(slot => slot.right - slot.left > needs)) {
            // An object the paragraph starts beside takes the column edge's place, so its first line is indented from there.
            if (!slots.length && intervals[0].left > start) intervals[0].left += start - left;
            slots.push(...intervals);
            top += pitch;
            needs = 0;
          } else if (beside.length) top = Math.min(...beside.map(rect => rect.bottom));
          else return false;
        }
        // Lay the text out once, as if the slots were lines below each other.
        const whole = Array.from(rest.querySelectorAll<HTMLElement>(UNBROKEN_LINE_CONTENT)), wrapping = whole.map(node => node.style.whiteSpace);
        for (const node of whole) node.style.whiteSpace = 'nowrap';
        rest.style.textIndent = `${Math.min(0, right - left - slots[0].right + slots[0].left) / scale}px`;
        holder.replaceChildren(...slots.map(slot => {
          const float = this.document.createElement('div');
          float.style.cssText = `float:right;clear:right;height:${height}px;`
            + `width:${Math.max(0, right - left - slot.right + slot.left) / scale + 1 / 32}px`;
          return float;
        }), rest);
        const lines = this.visualLines(rest, height * scale);
        whole.forEach((node, index) => { node.style.whiteSpace = wrapping[index]; });
        if (!lines) return false;
        const slotOf = (row: number): Slot => slots[row] ?? { top: top + (row - slots.length) * pitch, left, right };
        const used = new Set(lines.map(line => slotOf(line.row).top)), last = Math.max(...used);
        const empty = slots.find(slot => slot.top < last && !used.has(slot.top));
        if (empty) {
          const next = lines.find(line => slotOf(line.row).top > empty.top)!;
          passed.set(empty.top, Math.max(next.first, ...slots.filter(slot => slot.top === empty.top).map(slot => slot.right - slot.left)));
          continue;
        }
        if (lines.some(line => line.width > slotOf(line.row).right - slotOf(line.row).left + .1)) return false;

        const parts: HTMLElement[] = [], range = this.document.createRange();
        for (const line of lines.slice(1).reverse()) {
          range.setStart(line.node, line.offset);
          range.setEnd(rest, rest.childNodes.length);
          const tail = rest.cloneNode(false) as HTMLElement;
          tail.append(range.extractContents());
          this.reconcileFragmentIdentities(rest, tail);
          parts.unshift(tail);
        }
        parts.unshift(rest);
        const output = this.document.createDocumentFragment();
        let row: HTMLElement | null = null, bottom = box.top + inset('top'), previous = -Infinity;
        parts.forEach((part, index) => {
          const { top, left: from, right: to } = slotOf(lines[index].row);
          if (top > previous + pitch / 2) {
            // The row also takes the height of what it had to pass.
            row = this.document.createElement('span');
            row.dataset.docxFrameLine = 'true';
            row.style.cssText = `display:block;position:relative;height:${(top + pitch - bottom) / scale}px;text-indent:0;text-align:left`;
            output.appendChild(row);
          }
          const slot = this.document.createElement('span');
          slot.dataset.docxFrameSlot = 'true';
          slot.style.cssText = `position:absolute;left:${(from - left) / scale}px;bottom:0;height:${pitch / scale}px;width:${(to - from) / scale}px;text-indent:0`;
          slot.style.textAlign = style.textAlign;
          slot.style.textAlignLast = index < parts.length - 1 && style.textAlign === 'justify' ? 'justify' : style.textAlignLast;
          slot.append(...Array.from(part.childNodes));
          row!.appendChild(slot);
          previous = top;
          bottom = top + pitch;
        });
        paragraph.replaceChildren(output);
        return true;
      }
    } finally {
      holder.remove();
    }
  }

  /**
   * Where each line of laid out text starts, in rows of `height` from the top, and how wide its text and its first word are.
   * Null when the text does not stand in such rows.
   */
  private visualLines(root: HTMLElement, height: number): TextLine[] | null {
    const lines: TextLine[] = [];
    const box = root.getBoundingClientRect(), range = this.document.createRange();
    const drawings = this.fragmentDrawingBoxes(root), atoms = this.rangeAtomicInlineBoxes(root);
    const apart = (node: Node) => drawings.includes(node as HTMLElement);
    const atomic = (node: Node) => node instanceof this.view.HTMLElement
      && (atoms.has(node) || node.matches(UNBROKEN_LINE_CONTENT));
    const rowOf = (rect: DOMRect) => Math.floor(((rect.top + rect.bottom) / 2 - box.top) / height);
    const add = (rect: DOMRect, node: Node, offset: number, first = rect.width): number => {
      const row = rowOf(rect);
      if (!lines.length || row > lines.at(-1)!.row) {
        // Start the line outside elements that would otherwise stay behind empty.
        while (offset === 0 && node !== root) { offset = Array.prototype.indexOf.call(node.parentNode!.childNodes, node); node = node.parentNode!; }
        lines.push({ node, offset, row, width: 0, first });
      }
      return row;
    };
    const widen = (rect: DOMRect) => { lines.at(-1)!.width = Math.max(lines.at(-1)!.width, rect.right - box.left); };
    const walker = this.document.createTreeWalker(root, this.view.NodeFilter.SHOW_TEXT | this.view.NodeFilter.SHOW_ELEMENT, {
      acceptNode: node => apart(node) || atomic(node.parentNode!) ? this.view.NodeFilter.FILTER_REJECT : this.view.NodeFilter.FILTER_ACCEPT });
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      this.checkpoint();
      if (atomic(node)) {
        const rect = (node as HTMLElement).getBoundingClientRect();
        if (rect.width > 0) { add(rect, node, 0); widen(rect); }
      }
      if (node.nodeType !== this.view.Node.TEXT_NODE) continue;
      const text = node as Text, rectAt = (index: number): DOMRect | null => {
        range.setStart(text, index); range.setEnd(text, index + 1);
        const rect = range.getBoundingClientRect();
        return rect.height > 0 ? rect : null;
      };
      // Only text with ink decides where a line starts. The space before it hangs from the last one.
      const nextInk = (index: number) => { while (index < text.length && !(this.hasVisibleText(text.data[index]) && rectAt(index))) index++; return index; };
      range.selectNodeContents(text);
      const rects = Array.from(range.getClientRects()), density = text.length / rects.reduce((sum, rect) => sum + rect.width, 0);
      for (let from = nextInk(0); from < text.length;) {
        const start = rectAt(from)!;
        range.setEnd(text, from + /^[^\s\u2010-\u2014-]*/u.exec(text.data.slice(from, from + 200))![0].length);
        const row = add(start, text, from, range.getBoundingClientRect().width);
        // Look for the next line around where the width of this one suggests.
        let low = from + 1, high = text.length, step = 4;
        let probe = from + Math.round(density * (rects.find(rect => rowOf(rect) >= row)?.width ?? 0));
        while (low < high) {
          const middle = probe >= low && probe < high ? probe : (low + high) >> 1, ink = nextInk(middle);
          if (ink < text.length && rowOf(rectAt(ink)!) > row) { high = middle; probe = middle - step; }
          else { low = ink < text.length ? ink + 1 : high; probe = low + step; }
          step *= 2;
        }
        const next = nextInk(low), end = text.data.slice(from, next).trimEnd().length + from;
        const rect = rectAt(end - 1);
        if (rect) widen(rect);
        from = next;
      }
    }
    return lines.length && Math.abs(box.height - (lines.at(-1)!.row + 1) * height) < 1 ? lines : null;
  }

  /** Lay the host's text out around its paragraph frames, then around its floating drawings. */
  private prepareFlow(host: HTMLElement, dims: PageDimensions, pageNumber = 1, storyTop?: number): boolean {
    this.prepareFrameExclusions(host, dims, pageNumber);
    let reachesUp = false;
    // An earlier layout's floats and tabs also go when the object they made room for is gone.
    if (!wrapsText(host) && !host.querySelector('[data-docx-wrap-float],[data-docx-tabs-beside]')) return reachesUp;
    const page = host.classList.contains(`${this.cssPrefix}box`) ? host.getBoundingClientRect() : null;
    const flows = Array.from(host.querySelectorAll<HTMLElement>(`.${this.cssPrefix}content,[data-docx-story-flow]`));
    for (const story of flows.length ? flows : [host]) {
      const corner = story.getBoundingClientRect(), perPoint = corner.width / dims.contentWidth, scale = perPoint * 72 / 96;
      if (!(scale > 0)) continue;
      const top = page ? (corner.top - page.top) / perPoint : storyTop ?? this.bodyTops.get(pageNumber) ?? dims.marginTop;
      const origin = page ?? { left: corner.left - dims.marginLeft * perPoint, top: corner.top - top * perPoint };
      reachesUp = flowAroundDrawings(story, {
        width: ptToPx(dims.contentWidth),
        height: ptToPx(dims.marginTop + dims.contentHeight - top),
        place: drawing => {
          delete drawing.dataset.docxAnchorPlace;
          delete drawing.dataset.docxAnchorFitted;
          let place = this.placeDrawing(drawing, origin, perPoint, dims, pageNumber);
          // Show a picture larger than the sheet whole.
          const fit = drawing.querySelector('img') ? Math.min(dims.pageWidth / place.width, dims.pageHeight / place.height) : 1;
          if (fit < 1) {
            drawing.style.width = `${place.width * fit}pt`;
            drawing.style.height = `${place.height * fit}pt`;
            drawing.dataset.docxAnchorFitted = 'true';
            place = this.placeDrawing(drawing, origin, perPoint, dims, pageNumber);
          }
          // Word keeps an object placed from its text on the page.
          if (['paragraph', 'line'].includes(drawing.dataset.docxAnchorVRelative ?? ''))
            place.top = Math.max(0, Math.min(place.top, dims.pageHeight - place.height));
          drawing.dataset.docxAnchorPlace = `${place.left} ${place.top}`;
          const left = ptToPx(place.left) + (origin.left - corner.left) / scale, y = ptToPx(place.top - top);
          return { left, top: y, right: left + ptToPx(place.width), bottom: y + ptToPx(place.height) };
        },
        // An editable page keeps every paragraph one element of running text.
        setLines: this.fragmentParagraphs ? (paragraph, blocked) => this.layoutFramedParagraph(paragraph, blocked, scale) : undefined,
        followsOutline: this.followsOutline,
        checkpoint: () => this.checkpoint(),
      }) || reachesUp;
    }
    return reachesUp;
  }

  private prepareFrameExclusions(host: HTMLElement, dims: PageDimensions, pageNumber = 1): void {
    for (const node of Array.from(host.querySelectorAll('[data-docx-frame-line],[data-docx-frame-slot]')).reverse())
      node.replaceWith(...Array.from(node.childNodes));
    for (const proxy of Array.from(host.querySelectorAll('[data-docx-frame-exclusion-segment]'))) proxy.remove();
    const carriers = Array.from(host.querySelectorAll<HTMLElement>('[data-docx-header-exclusion],[data-docx-frame-exclusion]'))
      .filter(carrier => !carrier.closest('[data-docx-textbox]'));
    if (!carriers.length) return;
    const reflowsPrefix = carriers.some(carrier => carrier.querySelector('[data-docx-frame-clearance]'));
    const paragraphSources = new Map<HTMLElement, HTMLElement>(reflowsPrefix ? Array.from(host.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6'))
      .map(paragraph => [paragraph, paragraph.cloneNode(true) as HTMLElement]) : []);
    for (const carrier of carriers) if (carrier.hasAttribute('data-docx-frame-exclusion')) {
      // Float packing must not move a frame away from its own authored source anchor.
      carrier.style.float = 'none';
      carrier.style.position = 'absolute';
      carrier.style.left = carrier.style.top = '0';
    }
    const hostRect = host.getBoundingClientRect();
    const pageHost = host.classList.contains(`${this.cssPrefix}box`);
    const pixelsPerPoint = hostRect.width / (pageHost ? dims.pageWidth : dims.contentWidth);
    const pageLeft = hostRect.left - (pageHost ? 0 : dims.marginLeft * pixelsPerPoint);
    for (const carrier of carriers) for (const frame of Array.from(carrier.children) as HTMLElement[]) {
      if (!frame.hasAttribute('data-docx-text-frame')) continue;
      if (reflowsPrefix) {
        frame.dataset.docxFrameTopMargin ??= this.view.getComputedStyle(frame).marginTop;
        frame.style.marginTop = frame.dataset.docxFrameTopMargin;
      }
      const rect = frame.getBoundingClientRect(), anchor = carrier.parentElement!.getBoundingClientRect();
      const context = { staticLeft: (anchor.left - pageLeft) / pixelsPerPoint,
        paragraphLeft: (anchor.left - pageLeft) / pixelsPerPoint, paragraphWidth: anchor.width / pixelsPerPoint };
      const left = this.frameHorizontalPosition(frame, dims, pageNumber, context, rect.width / pixelsPerPoint);
      const margin = pxToPt(parseFloat(this.view.getComputedStyle(frame).marginLeft) || 0);
      frame.style.marginLeft = `${margin + left - (rect.left - pageLeft) / pixelsPerPoint}pt`;
    }
    type Segment = { proxy: HTMLElement; anchor: HTMLElement; origin: DOMRect; scale: number; rectangles: FrameExclusion[] };
    const previous = new Map<HTMLElement, Segment>();
    const history = new Map<HTMLElement, Segment[]>();
    const painted = new Map<HTMLElement, { top: number; scale: number }>();
    const render = (segment: Segment, end = Infinity) => {
      const { proxy, origin, scale } = segment;
      const rectangles = segment.rectangles.map(rect => ({
        top: Math.max(0, rect.top - origin.top),
        bottom: Math.min(end, rect.bottom) - origin.top,
        left: rect.left - origin.left,
        right: rect.right - origin.left,
      })).filter(rect => rect.bottom > rect.top && rect.right > 0);
      proxy.style.width = `${Math.max(0, ...rectangles.map(rect => rect.right)) / scale}px`;
      proxy.style.height = `${Math.max(0, ...rectangles.map(rect => rect.bottom)) / scale}px`;
      proxy.style.shapeOutside = this.frameExclusionPolygon(rectangles);
    };
    let supported = true;
    for (const [index, carrier] of carriers.entries()) {
      const context = carrier.closest<HTMLElement>(`[data-docx-frame-story],.${this.cssPrefix}content`) ?? host;
      const preceding = previous.get(context);
      const header = carrier.dataset.docxHeaderExclusion;
      const anchor = header ? carrier : carrier.parentElement!;
      // End each float at the next source anchor. The following segment carries surviving
      // exclusions, but cannot widen an earlier table's float margin box retroactively.
      if (preceding) render(preceding, anchor.getBoundingClientRect().top);
      const proxy = header ? carrier : this.document.createElement('div');
      if (!header) {
        proxy.dataset.docxFrameExclusionSegment = 'true';
        proxy.setAttribute('aria-hidden', 'true');
        anchor.prepend(proxy);
      }
      // A one-pixel probe also supplies the zoom/transform scale without rounded offsetWidth.
      proxy.style.cssText = 'float:left;width:1px;height:0';
      const origin = proxy.getBoundingClientRect(), scale = origin.width;
      const rectangles = (preceding?.rectangles ?? []).filter(rect => rect.bottom > origin.top);
      const backflow = Array.from(carrier.children).some(frame => Number((frame as HTMLElement).dataset.docxFrameClearance) > 0);
      if (header) {
        for (const rect of JSON.parse(header) as FrameExclusion[]) rectangles.push({
          top: origin.top + ptToPx(rect.top) * scale,
          bottom: origin.top + ptToPx(rect.bottom) * scale,
          left: origin.left + ptToPx(rect.left) * scale,
          right: origin.left + ptToPx(rect.right) * scale,
        });
      } else for (const frame of Array.from(carrier.children) as HTMLElement[]) {
        const rect = frame.getBoundingClientRect();
        painted.set(frame, { top: rect.top, scale });
        rectangles.push(this.frameExclusionRectangle(frame, scale));
      }
      const segment = { proxy, anchor, origin, scale, rectangles };
      const segments = [...(history.get(context) ?? []), segment];
      history.set(context, segments);
      const accumulated = segments.flatMap(segment => segment.rectangles);
      render(segment);
      const next = carriers.slice(index + 1).find(other =>
        (other.closest<HTMLElement>(`[data-docx-frame-story],.${this.cssPrefix}content`) ?? host) === context);
      const between = (node: Element) => (backflow || !!(carrier.compareDocumentPosition(node) & this.view.Node.DOCUMENT_POSITION_FOLLOWING))
        && (!next || !!(node.compareDocumentPosition(next) & this.view.Node.DOCUMENT_POSITION_FOLLOWING))
        && !node.closest('[data-docx-text-frame]');
      const obstacles = Array.from(context.querySelectorAll<HTMLElement>('table,hr,div,p')).filter(node => {
        if (!between(node) || node.matches('[data-docx-frame-container],[data-docx-frame-exclusion],[data-docx-frame-exclusion-segment],[data-docx-header-exclusion]')) return false;
        const style = this.view.getComputedStyle(node);
        return node.matches('table,hr') || ['flow-root', 'flex', 'grid', 'inline-block'].includes(style.display)
          || style.overflow !== 'visible' || style.columnCount !== 'auto' || style.columnWidth !== 'auto';
      });
      for (const paragraph of Array.from(context.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6')).filter(between)) {
        if (obstacles.some(obstacle => obstacle.contains(paragraph))) continue;
        const bounds = paragraph.getBoundingClientRect();
        if (rectangles.some(rect => rect.bottom > bounds.top && rect.top < bounds.bottom)
          // The existing float already represents a union joined to the left edge exactly.
          && (backflow || rectangles.some(rect => rect.left > bounds.left))) {
          const areas = backflow ? accumulated : rectangles;
          this.frameAreas.set(paragraph, areas.map(rect => ({ ...rect, top: rect.top - bounds.top, bottom: rect.bottom - bounds.top })));
          if (!this.layoutFrameParagraph(paragraph, areas, scale, paragraphSources.get(paragraph))) supported = false;
        }
      }
      for (const obstacle of obstacles) {
        const bounds = obstacle.getBoundingClientRect(), top = this.unclearedBlockTop(obstacle);
        if (rectangles.some(rect => (backflow || rect.left > origin.left) && rect.top < top + bounds.height && rect.bottom > top))
          supported = false;
      }
      if (backflow) {
        for (const [frame, fixed] of painted) {
          const offset = (fixed.top - frame.getBoundingClientRect().top) / fixed.scale;
          frame.style.marginTop = `${(parseFloat(this.view.getComputedStyle(frame).marginTop) || 0) + offset}px`;
        }
        // Reflow may move the source slots while their paint stays fixed. Rebuild the float
        // origins from those new slots so following flow cannot be charged twice.
        for (const prior of segments) prior.proxy.style.cssText = 'float:left;width:1px;height:0';
        for (const prior of segments) prior.origin = prior.proxy.getBoundingClientRect();
        segments.forEach((prior, index) => render(prior, segments[index + 1]?.anchor.getBoundingClientRect().top));
      }
      previous.set(context, segment);
    }
    if (pageHost && supported) for (const carrier of carriers) {
      for (const frame of Array.from(carrier.querySelectorAll<HTMLElement>('[data-docx-frame-pending]'))) {
        for (const name of ['data-docx-frame-pending', 'data-docx-shape', 'data-content-type', 'data-element-name', 'title'])
          frame.removeAttribute(name);
      }
    }
  }

  /**
   * Measures the content height of a header or footer element.
   *
   * This is what tells {@link resolvePageBands} whether the story stays inside its margin or
   * pushes the body, so it must measure the story ALONE — any padding added here would have to
   * be added to the rendered band too, and the two drifting apart is exactly how a header
   * silently starts overlapping body text.
   */
  private measureHeaderFooterHeight(
    source: HTMLElement,
    dims: PageDimensions,
    physical = 1,
  ): number {
    // Create a temporary measurement container
    const measureContainer = this.document.createElement("div");
    measureContainer.style.position = "absolute";
    measureContainer.style.visibility = "hidden";
    measureContainer.style.width = `${dims.contentWidth}pt`;
    measureContainer.style.left = "-9999px";
    // Final running-story bands are flex columns, whose items never collapse their margins.
    // Measure in that same formatting context or later paragraphs can be clipped away.
    measureContainer.style.display = "flex";
    measureContainer.style.flexDirection = "column";

    // The source is already a registry clone. Retain fitted column widths for every page copy.
    for (const child of Array.from(source.childNodes)) {
      measureContainer.appendChild(child);
    }

    // Append to staging for measurement
    this.stagingElement.appendChild(measureContainer);

    // Inline frames and following paragraphs share an ordinary block context. Keep each
    // frame's anchor after the preceding paragraph's after-space while collapsing the gap
    // between ordinary paragraphs; zero-height frames do not consume that pending margin.
    if (measureContainer.querySelector('[data-docx-frame-exclusion],[data-docx-frame-flow]')
      && !measureContainer.querySelector('[data-docx-frame-story]')) {
      const flow = this.document.createElement('div');
      flow.dataset.docxFrameStory = 'true';
      let previousAfter = 0;
      for (const child of Array.from(measureContainer.children) as HTMLElement[]) {
        const margins = this.view.getComputedStyle(child);
        const slot = this.document.createElement('div');
        slot.style.paddingTop = `${Math.max(previousAfter, parseFloat(margins.marginTop) || 0) - previousAfter}px`;
        slot.style.paddingBottom = margins.marginBottom;
        if (child.dataset.docxFrameContainer !== 'true' || child.dataset.docxFrameFlow === 'true') {
          previousAfter = parseFloat(margins.marginBottom) || 0;
        }
        child.style.marginTop = child.style.marginBottom = '0';
        slot.appendChild(child);
        flow.appendChild(slot);
      }
      measureContainer.appendChild(flow);
    } else if (!measureContainer.querySelector('[data-docx-frame-story],[data-docx-story-flow]')) {
      // Word collapses adjoining paragraph spacing in a header or footer as in the body (#1553),
      // but a flex column never collapses its items' margins. The paragraphs therefore share one
      // block, which the page copies clone; as the band's only item it still holds the first
      // paragraph's space before and the last one's space after inside the band.
      const flow = this.document.createElement('div');
      flow.dataset.docxStoryFlow = 'true';
      flow.append(...Array.from(measureContainer.childNodes));
      measureContainer.appendChild(flow);
    }

    const frameStory = measureContainer.querySelector<HTMLElement>('[data-docx-frame-story]');
    if (frameStory) frameStory.style.height = '';
    if (this.fragmentParagraphs) this.fitOverwideTables(measureContainer, dims);
    // A page's own field values can be wider or narrower than those the tabs were set for.
    resolveTabStops(tabbedParagraphs(measureContainer));
    this.prepareStoryText?.(measureContainer);
    this.prepareFrameExclusions(measureContainer, dims, physical);
    if (frameStory) {
      // Flex items contain descendant floats. Count ordinary flow after every field refresh
      // and table fit; frame paint may overhang that band without freezing later story heights.
      const top = frameStory.getBoundingClientRect().top;
      frameStory.style.height = `${(frameStory.lastElementChild?.getBoundingClientRect().bottom ?? top) - top}px`;
    }

    // This pristine source story is attached only for measurement. Capture authored clipping
    // now; page clones inherit its box identity, while later band/placement changes cannot
    // turn newly lost text into source clipping.
    for (const element of Array.from(measureContainer.querySelectorAll<HTMLElement>('[data-source-anchor-id]')))
      this.captureSourceTextClip(element);

    // Measure
    const rect = measureContainer.getBoundingClientRect();
    const heightPt = pxToPt(rect.height);
    this.storyFrameExclusions.set(source, this.frameExclusionRectangles(measureContainer));

    // Clean up
    source.replaceChildren(...Array.from(measureContainer.childNodes));
    this.stagingElement.removeChild(measureContainer);

    return heightPt;
  }

  /**
   * Flows measured blocks into page containers.
   * Implements a single-pass, forward-only algorithm that is compatible with future lazy loading.
   * Supports footnote continuation - long footnotes can split across pages.
   */
  private flowToPages(
    blocks: MeasuredBlock[],
    dims: PageDimensions,
    startPageNumber: number,
    sectionIndex: number,
    sectionDimensions: ReadonlyMap<number, PageDimensions>,
  ): PageInfo[] {
    const pages: PageInfo[] = [];
    let currentContent: HTMLElement[] = [];
    let pageNumber = startPageNumber;
    let pageSectionIndex = sectionIndex;
    // A continuous section can begin on a page owned by its predecessor. That shared physical
    // page is still page 1 of the later section, so its first independently owned page is page 2.
    const sectionStartPages = new Map<number, number>([[sectionIndex, startPageNumber]]);
    const pageInSection = (owner = pageSectionIndex, physicalPage = pageNumber) =>
      physicalPage - (sectionStartPages.get(owner) ?? physicalPage) + 1;
    const dimensionsFor = (owner = pageSectionIndex) => this.facing(sectionDimensions.get(owner) ?? dims, displayedPageNumber());
    // Float wrapping and shape clearance belong to the destination page. Keep these
    // measurements local: a fresh-page retry must not reuse the previous page's height,
    // and the source block identities are also the keep-chain retry guards.
    const hasExclusions = this.hasFlowExclusion(blocks.map(block => block.element));
    const reflowsPrefix = blocks.some(block => block.element.querySelector('[data-docx-frame-clearance]'));
    const movesEarlierText = (added: readonly MeasuredBlock[]) =>
      hasExclusions && added.some(block => block.element.querySelector(MOVES_EARLIER_TEXT));
    const measureOnPage = (chain: MeasuredBlock[], page: PageDimensions,
      preceding: readonly HTMLElement[] = [], owner = pageSectionIndex, physical = pageNumber): MeasuredBlock[] => {
      const prefix = pagePrefix(preceding, owner, physical, chain);
      if (!hasExclusions && prefix.length === 0) return chain;
      return chain.map(source => {
        const element = source.element.cloneNode(true) as HTMLElement;
        this.prepareShapeClearance(element, page);
        element.dataset.paginationPhysicalPage = String(physical);
        const { heightPt, frameExtentPt, clearancePt, marginTopPt, marginBottomPt } =
          this.measureElement(element, page, source.sectionIndex, prefix, physical);
        prefix.push(element);
        return { ...source, element, heightPt, frameExtentPt, clearancePt, marginTopPt, marginBottomPt };
      });
    };
    const markSectionPlaced = (owner: number) => {
      if (!sectionStartPages.has(owner)) sectionStartPages.set(owner, pageNumber);
    };
    const previousBox = this.containerElement.querySelector<HTMLElement>(
      `.${this.cssPrefix}box:last-of-type`,
    );
    let precedingDisplayedPageNumber = parseInt(
      previousBox?.dataset.displayedPageNumber ?? "0",
      10,
    );
    const displayedPageNumber = (
      owner = pageSectionIndex,
      ownerPageInSection = pageInSection(owner),
      physicalPage = pageNumber,
    ) => {
      const numbering = this.pageNumbering.get(owner) ?? {};
      if (numbering.start !== undefined) {
        return numbering.start + ownerPageInSection - 1;
      }
      const ownerNumbering = this.pageNumbering.get(pageSectionIndex) ?? {};
      const currentPhysicalNumber = ownerNumbering.start !== undefined
        ? ownerNumbering.start + pageInSection(pageSectionIndex) - 1
        : precedingDisplayedPageNumber + 1;
      return currentPhysicalNumber + physicalPage - pageNumber;
    };
    const pagePrefix = (preceding: readonly HTMLElement[], owner = pageSectionIndex, physical = pageNumber,
      added: readonly MeasuredBlock[] = []): HTMLElement[] => {
      const page = pageInSection(owner, physical);
      const prefix = [...this.headerFramePrefix(dimensionsFor(owner), owner, page,
        displayedPageNumber(owner, page, physical), physical), ...preceding];
      return reflowsPrefix || this.hasFlowExclusion(prefix) || movesEarlierText(added) ? prefix : [];
    };

    // Get effective content height for first page (accounts for header/footer sizes)
    let effectiveContentHeight = this.bodyBudgetPt(this.getPageBands(
      dimensionsFor(), pageSectionIndex, pageInSection(), displayedPageNumber(), pageNumber
    ).bodyHeight, pageNumber);
    let remainingHeight = effectiveContentHeight;

    // Track the previous block's bottom margin for margin collapsing
    let prevMarginBottomPt = 0;
    // The leading the previous block's clone lets run under the note band (cloneBlockForPage):
    // body flow still counts it, but it is not body text the band must stay clear of.
    let prevDroppedLeadingPt = 0;
    // Track footnote IDs for the current page
    let currentFootnoteIds: string[] = [];
    let currentPageHasFootnoteReference = false;
    // Track height consumed by footnotes on current page
    let currentFootnoteHeight = 0;
    // Track footnote continuation for current page (from previous page)
    let currentContinuation: FootnoteContinuation | null = this.pendingFootnoteContinuation;
    // Track any new continuation that will carry to next page
    let nextPageContinuation: FootnoteContinuation | null = null;
    let currentContinuationPartitioned = false;
    // Set when the carried continuation does not end on this page: the page is the note's alone.
    let continuationRunsOn = false;
    let currentPageAdmitted = false;
    /**
     * Whole notes that could not be started on this page and must render on the next one.
     *
     * `nextPageContinuation` is a single slot, but the code that fills it runs once per note in a
     * page's citation list — so when two notes on the same page both failed to fit, the second
     * overwrote the first and that note was never rendered anywhere. On a 94-footnote document
     * four notes disappeared from the output entirely. A deferral queue keeps the single-slot
     * continuation for its real meaning (the tail of a note that was SPLIT) and carries
     * never-started notes forward as ordinary footnote ids, which the next page already knows how
     * to lay out.
     */
    let deferredFootnoteIds: string[] = [];
    // Track partial footnotes for current page (footnotes that were split)
    let currentPartialFootnotes: PartialFootnote[] = [];
    // The note band a page offers: up to the cap, never over the body already placed on it.
    // An indivisible note part taller than that is clipped in the band, leaving the body visible.
    const noteBandLimit = (bodyHeight: number) => Math.max(0, Math.min(bodyHeight * MAX_FOOTNOTE_AREA_RATIO,
      bodyHeight - (effectiveContentHeight - remainingHeight - prevMarginBottomPt - prevDroppedLeadingPt)));

    const adoptEmptyPageOwner = (owner: number) => {
      pageSectionIndex = owner;
      const bands = this.getPageBands(
        dimensionsFor(owner),
        owner,
        pageInSection(owner),
        displayedPageNumber(owner),
        pageNumber,
      );
      effectiveContentHeight = this.bodyBudgetPt(bands.bodyHeight, pageNumber);
      remainingHeight = effectiveContentHeight;
    };

    const admitCurrentPage = () => {
      if (currentPageAdmitted) return;
      this.admitPageAllocation();
      currentPageAdmitted = true;
    };

    const prepareCurrentContinuation = () => {
      if (currentContinuationPartitioned
          || (currentContinuation?.remainingElements.length ?? 0) === 0) return;
      // A continuation guarantees that this physical page will exist. Admit it
      // before touching the carried DOM, then partition once and retain that
      // exact head while body placement is decided.
      admitCurrentPage();
      const ownedDimensions = dimensionsFor();
      const pageBands = this.getPageBands(
        ownedDimensions,
        pageSectionIndex,
        pageInSection(),
        displayedPageNumber(),
        pageNumber,
      );
      const partition = this.splitContinuationForPage(
        currentContinuation!,
        noteBandLimit(pageBands.bodyHeight),
        ownedDimensions.contentWidth,
      );
      currentContinuation = partition.current;
      continuationRunsOn = partition.overflow !== null;
      if (partition.overflow) {
        nextPageContinuation = partition.overflow;
        // The carried note continues again, so it stays last here: notes deferred to this page
        // move on with it (issue #1179).
        deferredFootnoteIds = [...currentFootnoteIds, ...deferredFootnoteIds];
        currentFootnoteIds = [];
      }
      currentContinuationPartitioned = true;
      currentFootnoteHeight = this.measureFootnotesHeight(
        currentFootnoteIds,
        ownedDimensions.contentWidth,
        currentContinuation,
        currentPartialFootnotes,
      );
    };

    const finishPage = (
      nextPageSectionIndex = pageSectionIndex,
      forceEmptyPage = false,
    ) => {
      const hasCurrentContinuation =
        (currentContinuation?.remainingElements.length ?? 0) > 0;
      if (!forceEmptyPage && currentContent.length === 0 && currentFootnoteIds.length === 0
          && !hasCurrentContinuation) {
        adoptEmptyPageOwner(nextPageSectionIndex);
        return;
      }

      prepareCurrentContinuation();
      // Pages without a carried continuation are charged here. Continuation
      // pages were charged before their page-owned partition above.
      admitCurrentPage();

      let pageContinuation = currentContinuation;
      const ownedPageInSection = pageInSection();
      const ownedDimensions = dimensionsFor();
      const ownedDisplayedPageNumber = displayedPageNumber(
        pageSectionIndex,
        ownedPageInSection,
      );
      const pageBands = this.getPageBands(
        ownedDimensions,
        pageSectionIndex,
        ownedPageInSection,
        ownedDisplayedPageNumber,
        pageNumber,
      );
      const maxFootnoteHeight = noteBandLimit(pageBands.bodyHeight);
      // `prepareCurrentContinuation` has already packed the exact head for this
      // page. Keeping that partition stable lets body fit decisions share the
      // remaining band without rescanning the entire tail.
      pageContinuation = currentContinuation;

      // Recompute the entire painted payload after continuation partitioning.
      // Measuring only the carried head here discarded the reserve for a newer
      // whole/partial note and let the clipped note band silently consume it.
      currentFootnoteHeight = this.measureFootnotesHeight(
        currentFootnoteIds,
        ownedDimensions.contentWidth,
        pageContinuation,
        currentPartialFootnotes,
      );

      // A final body page can seed the next page with several whole notes. Partition that queue
      // before materializing a note-only page: addPageFootnotes deliberately clips its band, so
      // placing the entire queue in one page would keep the DOM nodes while making later notes
      // invisible (and therefore absent from a geometry-clipped PageMap).
      if (currentContent.length === 0 && currentFootnoteIds.length > 0
          && currentPartialFootnotes.length === 0) {
        const fittingIds: string[] = [];
        for (let index = 0; index < currentFootnoteIds.length; index++) {
          const footnoteId = currentFootnoteIds[index];
          const candidateIds = [...fittingIds, footnoteId];
          const candidateHeight = this.measureFootnotesHeight(
            candidateIds, ownedDimensions.contentWidth, pageContinuation);
          const guardedCandidateHeight = candidateHeight + FOOTNOTE_MEASUREMENT_GUARD_PT;
          if (guardedCandidateHeight <= maxFootnoteHeight) {
            fittingIds.push(footnoteId);
            currentFootnoteHeight = guardedCandidateHeight;
            continue;
          }

          const hasPageContinuation =
            (pageContinuation?.remainingElements.length ?? 0) > 0;
          if (fittingIds.length === 0 && !hasPageContinuation) {
            // One note alone is taller than the note band. Split at the same safe paragraph
            // boundaries used during body flow; if it is indivisible, preserve the established
            // visible clipped fallback while still advancing the queue.
            const source = this.footnoteRegistry.get(footnoteId);
            // Fragment probes measure the exact painted payload, as carried
            // continuations do. The whole-note guard above must not also shrink
            // this physical band and discard a line that actually fits.
            const split = source
              ? this.splitFootnoteToFit(
                source,
                maxFootnoteHeight,
                ownedDimensions.contentWidth,
                true,
              )
              : null;
            fittingIds.push(footnoteId);
            if (source && split && split.fits.length > 0 && split.overflow.length > 0) {
              currentPartialFootnotes.push({ footnoteId, fittingElements: split.fits });
              nextPageContinuation = {
                footnoteId,
                sourceAnchorId: source.dataset.sourceAnchorId,
                remainingElements: split.overflow,
              };
              currentFootnoteHeight = maxFootnoteHeight;
            } else {
              currentFootnoteHeight = guardedCandidateHeight;
            }
            deferredFootnoteIds.push(...currentFootnoteIds.slice(index + 1));
          } else {
            deferredFootnoteIds.push(...currentFootnoteIds.slice(index));
          }
          break;
        }
        currentFootnoteIds = fittingIds;
      }

      const page = this.createPage(
        ownedDimensions,
        pageNumber,
        pageSectionIndex,
        ownedDisplayedPageNumber,
        currentContent,
        ownedPageInSection,
        currentFootnoteIds,
        currentFootnoteHeight,
        pageContinuation,
        currentPartialFootnotes.length > 0 ? currentPartialFootnotes : undefined,
        false,
        currentPageAdmitted,
        maxFootnoteHeight,
      );
      pages.push(page);
      precedingDisplayedPageNumber = ownedDisplayedPageNumber;

      pageNumber++;
      currentContent = [];

      pageSectionIndex = nextPageSectionIndex;
      if (!sectionStartPages.has(pageSectionIndex)) {
        // A carried note can own pages before the first body block of a new
        // section lands. Count those physical pages in that section so first /
        // odd / even stories and restarted displayed numbering advance once.
        sectionStartPages.set(pageSectionIndex, pageNumber);
      }

      // Get effective content height for new page position
      const newBands = this.getPageBands(
        dimensionsFor(),
        pageSectionIndex,
        pageInSection(),
        displayedPageNumber(),
        pageNumber,
      );
      effectiveContentHeight = this.bodyBudgetPt(newBands.bodyHeight, pageNumber);
      remainingHeight = effectiveContentHeight;

      prevMarginBottomPt = 0; // Reset margin tracking for new page
      prevDroppedLeadingPt = 0;
      currentFootnoteIds = []; // Reset footnotes for new page
      currentPageHasFootnoteReference = false;
      currentPartialFootnotes = []; // Reset partial footnotes for new page

      // Carry over continuation to next page
      currentContinuation = nextPageContinuation;
      nextPageContinuation = null;
      currentContinuationPartitioned = false;
      continuationRunsOn = false;
      currentPageAdmitted = false;

      // Notes that never got started land at the top of the new page's note area. They are
      // ordinary footnotes from here on, so the normal fitting path handles them — and because
      // this page is fresh, the space they were denied now exists.
      if (deferredFootnoteIds.length > 0) {
        currentFootnoteIds = [...deferredFootnoteIds];
        deferredFootnoteIds = [];
      }

      // Whole deferred notes have no carried DOM and can be measured directly.
      // A continuation is partitioned lazily after the prospective page has
      // passed its resource admission check, so never clone its entire tail here.
      const nextDimensions = dimensionsFor();
      currentFootnoteHeight = currentContinuation
        ? 0
        : this.measureFootnotesHeight(currentFootnoteIds, nextDimensions.contentWidth);
    };

    const pageHasNotes = () => currentFootnoteIds.length > 0
      || (currentContinuation?.remainingElements.length ?? 0) > 0;
    const pageHasPayload = () => currentContent.length > 0 || pageHasNotes();
    // Word keeps a continued note last on its page and its notes in citation order (issue #1179):
    // once a note on this page continues onto the next, or a note cited here has been deferred
    // to it, no later note starts on this page. Its notes start on the next page instead, below
    // the continuation and after the deferred notes.
    const laterNotesClosed = () => nextPageContinuation !== null || deferredFootnoteIds.length > 0;
    // A keep chain gets one fresh-page retry. If its own note still cannot start there,
    // Word can leave the heading and move/split the citing paragraph rather than retrying
    // the same chain on every page beside a carried note.
    const retriedKeepChains = new Set<MeasuredBlock>();
    const releasedKeepPredecessors = new Set<MeasuredBlock>();
    // Each floating table's place on its page, the table a placed one stands for, and the page's first block.
    const tableTops = new Map<MeasuredBlock, { page: number; top: number }>();
    const placedTables = new Map<MeasuredBlock, MeasuredBlock>();
    let marginTables: MeasuredBlock[] = [];
    let pageStart = 0;
    const floats = (block?: MeasuredBlock) => block?.element.dataset.docxTableVAnchor !== undefined;
    /**
     * Prepare the flow for the floating table at `index`; the loop goes on from the index this returns. The
     * table stays an ordinary block, which can split at the page's foot, and the text goes around it as Word's
     * does: the text after the table comes first while it fits above the table's place, and text already
     * placed below the table's top goes back behind it.
     */
    const placeFloatingTable = (index: number): number => {
      if (blocks[index].pageBreakBefore) blocks[index] = { ...blocks[index], pageBreakBefore: false };
      const table = blocks[index], section = table.sectionIndex;
      // Tables in a row belong to the same paragraph, the one after them.
      let owner = index + 1;
      while (floats(blocks[owner]) && blocks[owner].sectionIndex === section && !blocks[owner].pageBreakBefore) owner++;
      const next = blocks[owner]?.sectionIndex === section && !blocks[owner].isPageBreak && !floats(blocks[owner])
        ? blocks[owner] : undefined;
      const flowTop = effectiveContentHeight - remainingHeight;
      /** What fits of the block after the tables, and its rest. No page ends in a gap above a table, so any line may. */
      const nextFits = (available: number, anyLine: boolean) => {
        const measured = measureOnPage([next!], dimensionsFor(), currentContent)[0];
        const margin = this.effectiveBlockMarginTop(measured, prevMarginBottomPt, currentContent.length === 0, pageInSection());
        if (margin + this.fitHeightPt(measured) <= available) return [next!];
        return this.tryFragmentParagraph(measured, dimensionsFor(), available, margin, undefined,
          pagePrefix(currentContent), anyLine, false, false, anyLine);
      };
      const place = tableTops.get(table);
      if (!place) {
        // The tables go to the page where their paragraph starts.
        const breaks = next?.pageBreakBefore === true;
        if (breaks) blocks[owner] = { ...next!, pageBreakBefore: false };
        if (currentContent.length > 0 && next && (breaks || table.element.dataset.docxTableVAnchor !== 'text'
          && !nextFits(remainingHeight - currentFootnoteHeight, false))) {
          finishPage(section);
          return index;
        }
        const page = pageInSection();
        const { bodyTop } = this.getPageBands(dimensionsFor(), pageSectionIndex, page, displayedPageNumber(), pageNumber);
        let tables = blocks.slice(index, owner);
        for (const block of tables) {
          const { docxTableVAnchor: anchor, docxTableVAlign: align, docxTableVOffset: offset } = block.element.dataset;
          const frame = anchor === 'text' ? { start: bodyTop + flowTop, size: 0 }
            : this.verticalAnchorReference(anchor!, dimensionsFor(), pageNumber,
              { staticTop: 0, lineHeight: 0, paragraphTop: 0, paragraphHeight: 0 });
          tableTops.set(block, { page: pageNumber, top: this.resolveAnchorAxis(frame, block.heightPt, align ?? null,
            align ? undefined : Number(offset ?? 0), page) - bodyTop });
        }
        // Text that is in a table's place goes behind it: the page starts over with its tables first. Notes
        // and sections that share the page tie the text to where it is; there the table follows it.
        const restart = currentContent.length > 0 && !pageHasNotes() && !currentPageHasFootnoteReference && blocks[pageStart].sectionIndex === section
          && tables.some(block => tableTops.get(block)!.top < flowTop - prevMarginBottomPt - 0.05
            + (block.element.dataset.docxTableVAnchor === 'text' ? 0 : Number(block.element.dataset.docxTableAbove ?? 0)));
        let start = index;
        if (restart) {
          start = pageStart;
          const text = blocks.slice(start, index).filter(block => !placedTables.has(block));
          tables = [...marginTables, ...blocks.slice(start, index).flatMap(block => placedTables.get(block) ?? []), ...tables];
          marginTables = [];
          if (text[0]?.pageBreakBefore) text[0] = { ...text[0], pageBreakBefore: false };
          blocks.splice(owner, 0, ...text);
          currentContent = [];
          remainingHeight = effectiveContentHeight;
          prevMarginBottomPt = prevDroppedLeadingPt = 0;
        }
        tables.sort((a, b) => tableTops.get(a)!.top - tableTops.get(b)!.top);
        blocks.splice(start, owner - start, ...tables);
        return start;
      }
      const element = table.element.cloneNode(true) as HTMLElement;
      delete element.dataset.docxTableVAnchor;
      const { bodyTop, bodyHeight } = this.getPageBands(dimensionsFor(), pageSectionIndex, pageInSection(), displayedPageNumber(), pageNumber);
      const inMargin = place.top + table.heightPt <= 0.05 || place.top >= bodyHeight - 0.05;
      // One that cites a note stays in the text, where the note's room is counted.
      const onPaper = place.page === pageNumber && bodyTop + place.top + table.heightPt <= dimensionsFor().pageHeight + 0.05
        && this.extractFootnoteRefs(table.element).length === 0;
      const standInMargin = () => {
        element.style.position = 'absolute';
        element.style.top = `${place.top}pt`;
        element.style.width ||= '100%';
        element.dataset.docxTableInMargin = 'true';
        currentContent.push(element);
        marginTables.push(table);
        blocks.splice(index, 1);
        return index;
      };
      // Wholly in the page's top or bottom margin, a table takes no room from the text.
      if (onPaper && inMargin) return standInMargin();
      const gap = place.page === pageNumber && !inMargin ? place.top - flowTop : 0;
      const room = gap - Number(table.element.dataset.docxTableAbove ?? 0);
      if (next && room > 0 && !next.pageBreakBefore && next.element.dataset.paginationColumns !== 'true') {
        const [above, ...rest] = nextFits(room, true) ?? [];
        if (above) {
          blocks.splice(owner, 1, ...rest);
          blocks.splice(index, 0, above);
          return index;
        }
      }
      // A table from the text down into the bottom margin splits where the text ends. Aligned to the paper's foot, or
      // with no row that ends above there, it stands at its place whole, and the page's text ends above it.
      if (onPaper && !inMargin && place.top + table.heightPt > bodyHeight + 0.05 && !pageHasNotes() && !currentPageHasFootnoteReference
        && (table.element.dataset.docxTableVAnchor === 'page' && table.element.dataset.docxTableVAlign === 'bottom'
          || !this.tryFragmentTable(table, dimensionsFor(), bodyHeight - place.top, 0, () => true))) {
        remainingHeight = Math.max(0, room);
        return standInMargin();
      }
      blocks[index] = { ...table, element };
      placedTables.set(blocks[index], table);
      // Whole twips, rounded towards the top, so that a table placed at the page's foot still fits there.
      const space = gap > 0 ? Math.max(0, Math.floor((gap - table.marginTopPt) * 20) / 20)
        : currentContent.length > 0 ? Math.max(gap, -prevMarginBottomPt) : gap;
      if (Math.abs(space) < 0.05) return index;
      const spacer = this.document.createElement('div');
      spacer.setAttribute('aria-hidden', 'true');
      spacer.dataset.pageMapExclude = 'true';
      spacer.style.cssText = `display:flow-root;height:${Math.max(0, space)}pt;margin-top:${Math.min(0, space)}pt`;
      if (space < 0 && currentContent.length === 0) spacer.dataset.docxTableInMargin = 'true';
      currentContent.push(spacer);
      remainingHeight -= space;
      prevMarginBottomPt = 0;
      return index;
    };

    for (let i = 0; i < blocks.length; i++) {
      this.checkpoint();
      const sourceBlock = blocks[i];
      let block = sourceBlock;
      const allBlockFootnoteIds = this.extractFootnoteRefs(block.element);

      // Word normally lets a same-box continuous section begin on its predecessor's page. By
      // default, a footnote reference before that boundary promotes it to a page break. The
      // footnoteLayoutLikeWW8 compatibility switch permits post-break paragraphs without their own
      // references to remain on the shared page; keep checking until the page turns so a later
      // referenced paragraph still begins on a fresh page.
      if (block.sectionIndex !== pageSectionIndex && currentPageHasFootnoteReference
        && (!this.footnoteLayoutLikeWord8 || allBlockFootnoteIds.length > 0)) {
        finishPage(block.sectionIndex);
      }

      const pageIsEmpty = currentContent.length === 0
        && currentFootnoteIds.length === 0
        && (currentContinuation?.remainingElements.length ?? 0) === 0;
      if (pageIsEmpty && block.sectionIndex !== pageSectionIndex) {
        adoptEmptyPageOwner(block.sectionIndex);
      }

      prepareCurrentContinuation();
      if (currentContent.length === 0) { pageStart = i; marginTables = []; }

      // A carried note that does not end on this page fills it: Word reference PDFs show such a
      // page holding the note alone, and body text, with any new citation, resumes on the page
      // where the note ends (issue #1178).
      if (continuationRunsOn && currentContent.length === 0) {
        finishPage(block.sectionIndex);
        i--;
        continue;
      }

      if (currentFootnoteHeight > 0) {
        const ownerDimensions = dimensionsFor();
        const ownerBands = this.getPageBands(
          ownerDimensions,
          pageSectionIndex,
          pageInSection(),
          displayedPageNumber(),
          pageNumber,
        );
        const ownerMaxFootnoteArea = ownerBands.bodyHeight * MAX_FOOTNOTE_AREA_RATIO;
        if (currentFootnoteHeight > ownerMaxFootnoteArea) {
          // A queue of whole notes deferred to this page that is taller than the
          // band: keep the notes that fit here, defer the rest, and only fall back
          // to a note-owned page when not even one note fits — that case needs the
          // splitting finishPage performs.
          const fittingIds: string[] = [];
          let fittingHeight = 0;
          if ((currentContinuation?.remainingElements.length ?? 0) === 0
              && currentPartialFootnotes.length === 0) {
            for (const footnoteId of currentFootnoteIds) {
              this.checkpoint();
              const candidateHeight = this.measureFootnotesHeight(
                [...fittingIds, footnoteId],
                ownerDimensions.contentWidth,
              );
              if (candidateHeight + FOOTNOTE_MEASUREMENT_GUARD_PT > ownerMaxFootnoteArea) break;
              fittingIds.push(footnoteId);
              fittingHeight = candidateHeight;
            }
          }
          if (fittingIds.length > 0) {
            deferredFootnoteIds = [
              ...currentFootnoteIds.slice(fittingIds.length),
              ...deferredFootnoteIds,
            ];
            currentFootnoteIds = fittingIds;
            currentFootnoteHeight = fittingHeight;
          } else {
            finishPage(block.sectionIndex);
            i--;
            continue;
          }
        }
      }
      if (this.fragmentParagraphs && floats(block)
        && block.sectionIndex === pageSectionIndex && !(block.pageBreakBefore && currentContent.length > 0)) {
        i = placeFloatingTable(i) - 1;
        continue;
      }
      const blockDimensions = dimensionsFor(block.sectionIndex);
      const noteWidth = dimensionsFor().contentWidth;
      block = measureOnPage([sourceBlock], dimensionsFor(), currentContent)[0];
      if (this.fragmentParagraphs && currentContent.length === 0
        && block.heightPt > effectiveContentHeight) {
        const fitted = this.fitBlockPicturesToPage(block, blockDimensions, effectiveContentHeight);
        if (fitted) {
          if (placedTables.has(sourceBlock)) placedTables.set(fitted, placedTables.get(sourceBlock)!);
          blocks[i] = fitted;
          i--;
          continue;
        }
      }
      const nextBlockPageInSection = pageInSection(block.sectionIndex, pageNumber + 1);
      const freshBlockPageBodyHeight = this.getPageBands(
        blockDimensions,
        block.sectionIndex,
        nextBlockPageInSection,
        displayedPageNumber(block.sectionIndex, nextBlockPageInSection, pageNumber + 1),
        pageNumber + 1,
      ).bodyHeight;
      const freshMeasured = measureOnPage([sourceBlock], blockDimensions, [], block.sectionIndex, pageNumber + 1)[0];
      const freshBlockHeight = Math.max(freshMeasured.heightPt, freshMeasured.frameExtentPt ?? 0)
        + this.effectiveBlockMarginTop(freshMeasured, 0, true, nextBlockPageInSection);

      // Handle explicit page breaks
      if (block.isPageBreak) {
        finishPage(block.sectionIndex);
        continue;
      }

      // Handle page break before. The block then starts over on the fresh page, so that page's
      // carried note is partitioned before any placement decision reads its height.
      if (block.pageBreakBefore && currentContent.length > 0) {
        finishPage(block.sectionIndex);
        i--;
        continue;
      }

      // Keep the chain's headings with the following paragraph or a valid first fragment.
      // If neither fits here, move a chain that fits a fresh page as a unit. Oversized
      // indivisible chains retain the established greedy/overflow behavior.
      const previousBlock = blocks[i - 1];
      const startsKeepChain =
        !previousBlock ||
        !previousBlock.keepWithNext ||
        previousBlock.isPageBreak ||
        block.pageBreakBefore;
      // A footnote continuation also occupies this page even when its body has
      // no blocks yet. In that case a feasible chain may need to move past the
      // continuation as a unit.
      const pageHasOccupiedSpace = currentContent.length > 0 || currentFootnoteHeight > 0;
      if (!pageHasOccupiedSpace && block.keepWithNext && startsKeepChain) {
        const chain = this.getKeepWithNextChain(blocks, i);
        const last = chain[chain.length - 1];
        if (chain.length > 1 && this.fragmentParagraphs && last.keepLines
          && this.isWordParagraphElement(last.element)
          && this.collectNewFootnoteIds(chain, currentFootnoteIds).length > 0) {
          retriedKeepChains.add(sourceBlock);
          releasedKeepPredecessors.add(last);
        }
      }
      if (pageHasOccupiedSpace && block.keepWithNext && startsKeepChain && !retriedKeepChains.has(sourceBlock)) {
        const sourceChain = this.getKeepWithNextChain(blocks, i);
        const keepChain = measureOnPage(sourceChain, dimensionsFor(), currentContent);
        if (keepChain.length > 1) {
          const newChainFootnoteIds = this.collectNewFootnoteIds(
            keepChain,
            currentFootnoteIds
          );
          // A note need only start beside the line that cites it; the rest may run on. Whether
          // the chain's notes can start is asked the way a citing paragraph asks it
          // (notesCanStartOnPage), here beside this page's notes and on a fresh page alike.
          const chainNotesStart = (bodyPt: number, bandPt: number, payload: FootnotePackingContext,
            closed: boolean, ids = newChainFootnoteIds, width = noteWidth) =>
            ids.length === 0 || this.footnoteRegistry.size === 0
            || this.notesCanStartOnPage(ids, bandPt - bodyPt,
              width, payload, closed);
          const currentChain =
            this.measureKeepWithNextChainHeight(
              keepChain,
              prevMarginBottomPt,
              currentContent.length === 0,
              pageInSection(block.sectionIndex)
            );
          const currentChainHeight = Math.max(currentChain.flowHeight, currentChain.frameBottom);
          const currentAvailableHeight = remainingHeight - currentFootnoteHeight;
          // Once a note cited here has ended, Word may defer a later whole note while
          // keeping its short, kept citing chain here. A carried tail alone, or a note
          // already running on from this page, does not permit that deferral.
          const canDeferChainNote = this.fragmentParagraphs
            && keepChain[keepChain.length - 1].keepLines
            && this.isWordParagraphElement(keepChain[keepChain.length - 1].element)
            && newChainFootnoteIds.length > 0 && currentPageHasFootnoteReference
            && currentFootnoteIds.length > 0 && !laterNotesClosed();
          const chainFitsHere = currentChainHeight <= currentAvailableHeight
            && (canDeferChainNote || chainNotesStart(currentChainHeight, remainingHeight, {
              footnoteIds: currentFootnoteIds,
              continuation: currentContinuation,
              partialFootnotes: currentPartialFootnotes,
            }, laterNotesClosed()));

          if (!chainFitsHere) {
            // A box's keep is its last paragraphs'. Word leaves the paragraphs before them here,
            // the box open below them, and takes only the kept ones to the next page (issue #1692).
            const marginTop = this.effectiveBlockMarginTop(block, prevMarginBottomPt, currentContent.length === 0,
              pageInSection(block.sectionIndex));
            const unkept = this.tryFragmentParagraphGroup(block, blockDimensions, head =>
              (head.lastElementChild as HTMLElement).dataset.keepWithNext !== "true"
              && marginTop + this.measureElement(head, blockDimensions, block.sectionIndex).heightPt <= currentAvailableHeight);
            if (unkept) {
              blocks.splice(i, 1, ...unkept);
              i--;
              continue;
            }
            const last = keepChain[keepChain.length - 1];
            const canRelaxChain = this.fragmentParagraphs && last.keepLines
              && this.isWordParagraphElement(last.element) && newChainFootnoteIds.length > 0;
            const precedingNoteIds = this.collectNewFootnoteIds(keepChain.slice(0, -1), currentFootnoteIds);
            const fragmentLast = (chain: MeasuredBlock[], measured: { flowHeight: number; frameBottom: number }, available: number, band: number,
              payload: FootnotePackingContext, closed: boolean, preceding: readonly HTMLElement[], width = noteWidth) => {
              const last = chain[chain.length - 1];
              if (measured.frameBottom > available) return null;
              const beforeLastHeight = measured.flowHeight - last.heightPt;
              return this.tryFragmentParagraph(last, dimensionsFor(last.sectionIndex), available - beforeLastHeight, 0,
                (ids, headHeight) => chainNotesStart(Math.max(beforeLastHeight + headHeight, measured.frameBottom), band, payload, closed,
                  [...new Set([...precedingNoteIds, ...ids])].filter(id => !currentFootnoteIds.includes(id)), width),
                [...preceding, ...chain.slice(0, -1).map(item => item.element)]);
            };
            const fragments = fragmentLast(keepChain, currentChain, currentAvailableHeight, remainingHeight, {
              footnoteIds: currentFootnoteIds,
              continuation: currentContinuation,
              partialFootnotes: currentPartialFootnotes,
            }, laterNotesClosed(), pagePrefix(currentContent, undefined, undefined, keepChain));
            if (fragments) {
              blocks.splice(i + keepChain.length - 1, 1, ...fragments);
              i--;
              continue;
            }

            const nextPageBands = this.getPageBands(
              dimensionsFor(block.sectionIndex),
              block.sectionIndex,
              pageInSection(block.sectionIndex, pageNumber + 1),
              displayedPageNumber(
                block.sectionIndex,
                pageInSection(block.sectionIndex, pageNumber + 1),
                pageNumber + 1,
              ),
              pageNumber + 1,
            );
            const freshChain = measureOnPage(sourceChain, blockDimensions, [], block.sectionIndex, pageNumber + 1);
            const freshChainMeasurement = this.measureKeepWithNextChainHeight(
              freshChain,
              0,
              true,
              pageInSection(block.sectionIndex, pageNumber + 1)
            );
            const freshChainBodyHeight = Math.max(freshChainMeasurement.flowHeight, freshChainMeasurement.frameBottom);
            // Whether the chain can fit a page at all, its notes started beside it. A carried note on
            // the next page does not count against it: Word reference PDFs show that note either
            // leaving the chain its room or keeping the page, the chain opening the page after
            // (issue #1180). Counting the note refused the move, and the chain's first block was
            // left alone at this page's foot.
            if (
              (freshChainBodyHeight <= nextPageBands.bodyHeight
                && (canRelaxChain || chainNotesStart(freshChainBodyHeight, nextPageBands.bodyHeight,
                  { footnoteIds: [], continuation: null, partialFootnotes: [] }, false,
                  newChainFootnoteIds, blockDimensions.contentWidth)))
              || fragmentLast(freshChain, freshChainMeasurement, nextPageBands.bodyHeight, nextPageBands.bodyHeight,
                { footnoteIds: [], continuation: null, partialFootnotes: [] }, false,
                pagePrefix([], block.sectionIndex, pageNumber + 1), blockDimensions.contentWidth) !== null
            ) {
              // Start the chain over on the fresh page, so that page's carried note is
              // partitioned first and the chain is judged again beside it.
              if (canRelaxChain) {
                retriedKeepChains.add(sourceBlock);
                releasedKeepPredecessors.add(sourceChain[sourceChain.length - 1]);
              }
              finishPage(block.sectionIndex);
              i--;
              continue;
            }
          }
        }
      }

      // After a newly split note, body text resumes on the page where that note ends.
      // Keep-chain handling above records its retry before this page turn.
      if (this.fragmentParagraphs && nextPageContinuation && currentContent.length > 0) {
        finishPage(block.sectionIndex);
        i--;
        continue;
      }

      // Extract footnote references from this block
      // Only count new footnotes (not already on this page)
      const newFootnoteIds = this.collectNewFootnoteIds([block], currentFootnoteIds);

      // Calculate additional footnote height if this block is added
      let combinedFootnoteHeight = currentFootnoteHeight;
      let additionalFootnoteHeight = 0;
      if (newFootnoteIds.length > 0 && this.footnoteRegistry.size > 0) {
        // Measure the combined height of all footnotes that would be on this page
        // (including any continuation)
        const combinedFootnoteIds = [...currentFootnoteIds, ...newFootnoteIds];
        combinedFootnoteHeight = this.measureFootnotesHeight(
          combinedFootnoteIds,
          noteWidth,
          currentContinuation,
          currentPartialFootnotes,
        );
        additionalFootnoteHeight = Math.max(
          0,
          combinedFootnoteHeight - currentFootnoteHeight,
        );
      }

      // Calculate the effective height this block will consume
      // Account for margin collapsing: the gap between blocks is max(prevBottom, currTop), not sum
      const isFirstOnPage = currentContent.length === 0;
      const effectiveMarginTop = this.effectiveBlockMarginTop(
        block,
        prevMarginBottomPt,
        isFirstOnPage,
        pageInSection(block.sectionIndex)
      );
      const nextColumn = blocks[i + 1];
      if (block.element.dataset.paginationColumnTail === "true" && nextColumn
        && nextColumn.sectionIndex === block.sectionIndex && nextColumn.element.dataset.paginationColumns === "true"
        && block.heightPt + effectiveMarginTop <= remainingHeight - currentFootnoteHeight - additionalFootnoteHeight
        && !this.columnContainerOverflows(block.element, blockDimensions)) {
        const joined = block.element.cloneNode(true) as HTMLElement;
        for (const child of Array.from(nextColumn.element.children)) {
          const clone = child.cloneNode(true) as HTMLElement;
          // The next chunk lifted its first paragraph's space-before into its wrapper.
          // That space is inter-paragraph spacing again when the child joins this tail.
          if (clone.dataset.paginationColumnSpaceBefore) clone.style.marginTop = clone.dataset.paginationColumnSpaceBefore;
          joined.appendChild(clone);
        }
        blocks.splice(i, 2, this.measureElement(joined, blockDimensions, block.sectionIndex));
        i--;
        continue;
      }
      const columnFragments = this.reflowColumns(
        block,
        blockDimensions,
        remainingHeight - currentFootnoteHeight - additionalFootnoteHeight - effectiveMarginTop,
      );
      if (columnFragments) {
        blocks.splice(i, 1, ...columnFragments);
        i--;
        continue;
      }
      // Visible height = top margin gap + content + footnote space
      // Note: bottom margin is NOT included in the fit check because the last block's
      // bottom margin extends beyond the content area and is clipped by overflow:hidden.
      // It is still tracked in remainingHeight for correct margin collapsing with the next block.
      // A page's last line needs only its text height: its leading may run past the page foot
      // (issue #1571) and, before compatibility mode 15, under the note band (#1751).
      // Under widow control Word lays a paragraph out whole beside the notes it brings, leading
      // included, as a citing head is measured (tryFragmentParagraph), so a paragraph whose notes do
      // not fit beside it breaks before the citing line (#1738).
      const aboveNotes = currentFootnoteHeight > 0 || newFootnoteIds.length > 0;
      const ownHeight = newFootnoteIds.length > 0 && block.element.dataset.widowControl !== "false"
        ? block.heightPt : this.fitHeightPt(block, aboveNotes);
      const requiredHeight = Math.max(ownHeight, block.frameExtentPt ?? 0);
      const blockSpace = effectiveMarginTop + requiredHeight + additionalFootnoteHeight;

      // Effective remaining height (content area minus footnotes already on page)
      const effectiveRemainingHeight = remainingHeight - currentFootnoteHeight;

      // Calculate maximum footnote area for this page (can expand into body content space)
      const bodyContentUsed = effectiveContentHeight - remainingHeight;
      const maxFootnoteArea = effectiveContentHeight * MAX_FOOTNOTE_AREA_RATIO;

      // The note band left beside `bodyPt` more of body on this page, and whether a paragraph
      // head of that height can start every note it cites in it. Word begins a note on the page
      // that cites it, so a fragment ends before a citation whose note cannot start here.
      const notePayload = {
        footnoteIds: currentFootnoteIds,
        continuation: currentContinuation,
        partialFootnotes: currentPartialFootnotes,
      };
      const noteBandWith = (bodyPt: number) => Math.min(
        maxFootnoteArea, effectiveContentHeight - bodyContentUsed - Math.max(bodyPt,
          effectiveMarginTop + (block.frameExtentPt ?? 0)));
      const noteStartMemo: NoteStartMemo = { packedHeights: new Map(), startsFrom: new Map(), failsUpTo: new Map() };
      const headNotesStart = (footnoteIds: string[], headHeightPt: number) => {
        const headIds = footnoteIds.filter((id) => !currentFootnoteIds.includes(id));
        return headIds.length === 0 || this.notesCanStartOnPage(headIds,
          noteBandWith(effectiveMarginTop + headHeightPt), noteWidth,
          notePayload, laterNotesClosed(), noteStartMemo);
      };

      // A paragraph that cannot fit as a whole may still have a simple text-only
      // prefix that fits this page. Fragment before the ordinary next-page or
      // oversized fallback so the cloned head participates in the same margin
      // and footnote accounting as every other block. Only the paragraph's own lines decide
      // this: notes too tall for the page are split or moved by the note placement below.
      if (effectiveMarginTop + ownHeight > effectiveRemainingHeight) {
        const fragments = this.tryFragmentParagraph(
          block,
          blockDimensions,
          effectiveRemainingHeight,
          effectiveMarginTop,
          headNotesStart,
          pagePrefix(currentContent, undefined, undefined, [block]),
          // A keep cannot be satisfied by a paragraph taller than a fresh page. Once it has
          // moved there, use the same line-safe split as a kept citation, retaining two lines
          // on either side when widow control applies. Unresolved notes still stay guarded.
          (block.keepLines || block.element.dataset.widowControl === "true")
            && isFirstOnPage && block.heightPt > freshBlockPageBodyHeight
            && allBlockFootnoteIds.every(id => this.footnoteRegistry.has(id)),
          isFirstOnPage && currentFootnoteHeight === 0 && !currentContinuation
            && block.heightPt > freshBlockPageBodyHeight,
          currentFootnoteHeight > 0,
        ) ?? this.tryFragmentTable(block, blockDimensions, effectiveRemainingHeight,
          effectiveMarginTop, headNotesStart);
        if (fragments) {
          blocks.splice(i, 1, ...fragments);
          i--;
          continue;
        }
        if (pageHasPayload() && block.element.dataset.paginationColumns === "true"
          && Array.from(block.element.querySelectorAll<HTMLElement>("table"))
            .some(table => !this.canFragmentColumnTable(table, block.element))) {
          // Complex tables still move whole when their column boundaries cannot be modeled.
          block.element.dataset.docxColumnTableDeferred = "true";
          sourceBlock.element.dataset.docxColumnTableDeferred = "true";
        }
      }

      // Check if block fits on current page (including its footnotes). The note cap judges the
      // notes this block adds; notes already admitted to the page do not refuse a block that
      // cites none (a carried continuation can fill the capped area exactly).
      if (
        blockSpace <= effectiveRemainingHeight
        && (newFootnoteIds.length === 0
          || (!laterNotesClosed()
            && combinedFootnoteHeight + FOOTNOTE_MEASUREMENT_GUARD_PT <= maxFootnoteArea))
      ) {
        // Block fits with current footnote allocation
        markSectionPlaced(block.sectionIndex);
        const availablePt = effectiveRemainingHeight - effectiveMarginTop - additionalFootnoteHeight;
        currentContent.push(this.cloneBlockForPage(
          block,
          isFirstOnPage,
          pageInSection(block.sectionIndex),
          availablePt,
        ));
        remainingHeight -= (effectiveMarginTop + block.heightPt + block.marginBottomPt);
        prevMarginBottomPt = block.marginBottomPt;
        prevDroppedLeadingPt = this.droppedLeadingPt(block, availablePt);
        // Add new footnotes to current page
        if (newFootnoteIds.length > 0) {
          currentFootnoteIds.push(...newFootnoteIds);
          currentFootnoteHeight = combinedFootnoteHeight;
        }
        currentPageHasFootnoteReference ||= allBlockFootnoteIds.length > 0;
      } else if (freshBlockHeight <= freshBlockPageBodyHeight) {
        // Block doesn't fit with current allocation - try expanding footnote area
        const blockSpaceWithoutFootnotes = effectiveMarginTop + requiredHeight;

        if (newFootnoteIds.length > 0 && blockSpaceWithoutFootnotes <= effectiveRemainingHeight) {
          // Keep a paragraph's earlier lines or a table's earlier row groups here, moving the
          // citing line/group with its note. Paragraph splitting remains opt-in for the editor;
          // tables retain whole rows in either mode. A whole table moves only if its notes can
          // actually start beside it on a fresh page.
          const table = this.blockTable(block.element);
          const turnHelps = noteBandWith(blockSpaceWithoutFootnotes) - currentFootnoteHeight
            < freshBlockPageBodyHeight * MAX_FOOTNOTE_AREA_RATIO;
          if ((this.fragmentParagraphs || table) && turnHelps && !this.notesCanStartOnPage(newFootnoteIds,
            noteBandWith(blockSpaceWithoutFootnotes), noteWidth, notePayload,
            laterNotesClosed(), noteStartMemo)) {
            const fragments = this.tryFragmentParagraph(
              block,
              blockDimensions,
              effectiveRemainingHeight,
              effectiveMarginTop,
              headNotesStart,
              pagePrefix(currentContent, undefined, undefined, [block]),
              block.keepLines && isFirstOnPage && currentFootnoteHeight === 0 && !currentContinuation,
              false,
              currentFootnoteHeight > 0,
            ) ?? this.tryFragmentTable(block, blockDimensions, effectiveRemainingHeight,
              effectiveMarginTop, headNotesStart);
            if (fragments) {
              blocks.splice(i, 1, ...fragments);
              i--;
              continue;
            }
            const canMoveWhole = this.isWordParagraphElement(block.element) || (table
              && this.notesCanStartOnPage(newFootnoteIds, freshBlockPageBodyHeight - freshBlockHeight,
              blockDimensions.contentWidth, { footnoteIds: [], continuation: null, partialFootnotes: [] }, false));
            // A preceding keep-with-next block belongs with the citation; the chain path owns it.
            if (currentContent.length > 0 && canMoveWhole
                && (!blocks[i - 1]?.keepWithNext || releasedKeepPredecessors.has(sourceBlock))) {
              finishPage(block.sectionIndex);
              i--;
              continue;
            }
          }
          // Block itself fits, but footnotes don't - expand footnote area
          markSectionPlaced(block.sectionIndex);

          // Calculate EXPANDED space available for footnotes
          // Footnotes can take up to maxFootnoteArea or all remaining space, whichever is less
          const availableForFootnotes = Math.min(
            maxFootnoteArea,
            effectiveContentHeight - bodyContentUsed - blockSpaceWithoutFootnotes
          );
          // Deferring a note costs a page turn, and it only buys anything if the
          // next page's band is larger than what this page can already offer.
          // When this page already offers the maximum band, a note that cannot
          // start here cannot start there either: keep the established clipped
          // fallback on the citing page rather than evacuating it.
          const nextPageMaxFootnoteArea =
            freshBlockPageBodyHeight * MAX_FOOTNOTE_AREA_RATIO;
          const deferralCannotHelp = availableForFootnotes >= nextPageMaxFootnoteArea;

          // Try to fit as much of each new footnote as possible in expanded area
          for (let noteIndex = 0; noteIndex < newFootnoteIds.length; noteIndex++) {
            this.checkpoint();
            const footnoteId = newFootnoteIds[noteIndex];
            const footnote = this.footnoteRegistry.get(footnoteId);
            if (!footnote) continue;

            // One page can carry only one split tail, and it stays last. Once that slot is
            // used, or an earlier note was deferred, keep every later note in source order
            // on the deferral queue.
            if (laterNotesClosed()) {
              deferredFootnoteIds.push(...newFootnoteIds.slice(noteIndex));
              break;
            }

            const candidateIds = [...currentFootnoteIds, footnoteId];
            const candidateHeight = this.measureFootnotesHeight(
              candidateIds,
              noteWidth,
              currentContinuation,
              currentPartialFootnotes,
            );
            const spaceLeftForFootnotes = availableForFootnotes - currentFootnoteHeight;

            if (candidateHeight + FOOTNOTE_MEASUREMENT_GUARD_PT <= availableForFootnotes) {
              // Whole footnote fits in expanded area
              currentFootnoteIds.push(footnoteId);
              currentFootnoteHeight = candidateHeight;
            } else {
              // Footnote needs to be split - use all available expanded space
              if (spaceLeftForFootnotes > MIN_FOOTNOTE_START_PT) {
                const payload = {
                  footnoteIds: currentFootnoteIds,
                  continuation: currentContinuation,
                  partialFootnotes: currentPartialFootnotes,
                };
                let { fits, overflow, keptParagraph } = this.splitFootnoteToFit(
                  footnote,
                  availableForFootnotes,
                  noteWidth,
                  deferralCannotHelp,
                  payload,
                );
                // Editor mode defers an explicitly kept first paragraph to its own page.
                // Other indivisible content retains its existing progress fallback here.
                const firstPart = footnote.querySelector<HTMLElement>(":scope > .footnote-content")?.firstElementChild;
                const deferKeptEditorNote = !this.fragmentParagraphs
                  && firstPart instanceof this.view.HTMLElement && firstPart.dataset.keepLines === "true";
                if (!deferKeptEditorNote
                  && !(keptParagraph && this.compatibilityMode >= 15)
                  && fits.length === 0 && !deferralCannotHelp
                  && this.splitFootnoteToFit(footnote, keptParagraph
                    ? nextPageMaxFootnoteArea - freshBlockHeight
                    : nextPageMaxFootnoteArea, blockDimensions.contentWidth).fits.length === 0) {
                  ({ fits, overflow } = this.splitFootnoteToFit(
                    footnote, availableForFootnotes, noteWidth, true, payload));
                }

                if (fits.length > 0) {
                  // Add partial footnote to current page
                  currentFootnoteIds.push(footnoteId);
                  currentPartialFootnotes.push({
                    footnoteId,
                    fittingElements: fits
                  });
                  if (overflow.length > 0) {
                    nextPageContinuation = {
                      footnoteId,
                      sourceAnchorId: footnote.dataset.sourceAnchorId,
                      remainingElements: overflow
                    };
                  }
                  currentFootnoteHeight = this.measureFootnotesHeight(
                    currentFootnoteIds,
                    noteWidth,
                    currentContinuation,
                    currentPartialFootnotes,
                  );
                  if (overflow.length > 0) {
                    deferredFootnoteIds.push(...newFootnoteIds.slice(noteIndex + 1));
                    break;
                  }
                } else {
                  // Nothing of this note fits: defer the WHOLE note rather than assigning the
                  // single continuation slot, which a later note on this page would overwrite.
                  deferredFootnoteIds.push(...newFootnoteIds.slice(noteIndex));
                  break;
                }
              } else {
                // Not enough space to even start the note — same deferral.
                deferredFootnoteIds.push(...newFootnoteIds.slice(noteIndex));
                break;
              }
            }
          }
          // Clone the block beside the notes now packed with it, which may take its last line's leading.
          const availablePt = remainingHeight - currentFootnoteHeight - effectiveMarginTop;
          currentContent.push(this.cloneBlockForPage(
            block,
            isFirstOnPage,
            pageInSection(block.sectionIndex),
            availablePt,
          ));
          remainingHeight -= (effectiveMarginTop + block.heightPt + block.marginBottomPt);
          prevMarginBottomPt = block.marginBottomPt;
          prevDroppedLeadingPt = this.droppedLeadingPt(block, availablePt);
          currentPageHasFootnoteReference ||= allBlockFootnoteIds.length > 0;
        } else {
          // Block itself doesn't fit. Retry after the page turn so carried
          // continuations and deferred notes participate in the normal fit and
          // split decisions instead of being overwritten by forced placement.
          finishPage(block.sectionIndex, !pageHasPayload());
          i--;
          continue;
        }
      } else {
        // The ordinary fragmenters found no legal remainder head. Move before oversized
        // recovery relaxes keeps or cantSplit, so its fresh-body rules apply on a fresh page.
        if (pageHasPayload()) {
          finishPage(block.sectionIndex);
          i--;
          continue;
        }
        // Block is taller than a page. Ordinary tables can recover row/cell fragments;
        // every other block retains the established overflow path.
        const tableFragments = this.trySplitSimpleOversizedTable(
          block,
          dimensionsFor(block.sectionIndex),
          block.sectionIndex,
        );
        if (tableFragments) {
          // Retry the recovered fragments through the ordinary fitting and note accounting.
          blocks.splice(i, 1, ...tableFragments);
          i--;
          continue;
        }

        // Unsupported oversized blocks are intentionally left intact. Splitting
        // arbitrary HTML, merged tables, or footnote-bearing tables would be less
        // correct than the prior clipped fallback.
        markSectionPlaced(block.sectionIndex);
        const oversized = this.cloneBlockForPage(
          block,
          true,
          pageInSection(block.sectionIndex),
        );
        // A known exact row clips at the paper edge; other fallback overflow stays guarded.
        oversized.setAttribute(OVERSIZED_BLOCK_ATTRIBUTE, "true");
        currentContent.push(oversized);
        // An unsupported body block already occupies/clips its whole body band.
        // Preserve its notes losslessly on following note-only pages rather
        // than drawing them underneath that clipped fallback.
        deferredFootnoteIds.push(...newFootnoteIds);
        currentPageHasFootnoteReference ||= allBlockFootnoteIds.length > 0;
        finishPage(block.sectionIndex);
      }
    }

    // Finish last page
    finishPage();

    // A split created while finishing the final body page still needs a page substrate.
    // Drain all remaining note paragraphs into footnote-only continuation pages.
    while (
      currentFootnoteIds.length > 0
      || deferredFootnoteIds.length > 0
      || (currentContinuation?.remainingElements.length ?? 0) > 0
    ) {
      finishPage();
    }

    // Store any remaining continuation for next section
    this.pendingFootnoteContinuation = nextPageContinuation;

    return pages;
  }


  /**
   * Strip block addressing from a header/footer node cloned into a page box.
   *
   * A running story is authored ONCE and cloned onto every page, so the clones all carry the same
   * `data-anchor` — on this document, 42 page boxes claiming one footer paragraph. Left editable,
   * committing any one of them writes back through that single shared anchor, and the per-page
   * page-number substitution makes it worse: each clone shows a DIFFERENT number, so a commit
   * writes that page's number into the story as literal text and destroys the PAGE field.
   *
   * Page-box header/footer content is presentation. The docked editing bands
   * (`editor-headerfooter.ts`) are the addressable affordance, and they exist precisely because a
   * cloned node cannot be uniquely addressed.
   */
  private makeClonedStoryInert(root: HTMLElement): void {
    const nodes = [root, ...Array.from(root.querySelectorAll<HTMLElement>("*"))];
    for (const el of nodes) {
      el.removeAttribute("data-anchor");
      el.removeAttribute("data-committed-text");
      if (el.getAttribute("contenteditable") !== null) el.setAttribute("contenteditable", "false");
    }
  }

  /** Keep repeated note identities inert; resolve their return links after every page exists. */
  private makeClonedMarginCommentInert(root: HTMLElement): void {
    this.makeClonedStoryInert(root);
    const nodes = [root, ...Array.from(root.querySelectorAll<HTMLElement>("*"))];
    for (const element of nodes) {
      element.removeAttribute("id");
      const href = element.getAttribute("href");
      if (element.localName === "a" && href?.startsWith("#")) {
        if (element instanceof this.view.HTMLAnchorElement && /^#comment-ref--?[0-9]+$/.test(href)
            && Array.from(element.classList).some(name => name.endsWith("margin-backref"))
            && element.getAttribute("aria-disabled") !== "true") {
          // This temporary key survives ordinary block/Range clones in a comment appendix.
          element.dataset.paginationCommentReturn = String(this.commentReturnLinks.length);
          this.commentReturnLinks.push({ href,
            ariaDisabled: element.getAttribute("aria-disabled"),
            tabIndex: element.getAttribute("tabindex") });
        }
        element.removeAttribute("href");
        element.setAttribute("aria-disabled", "true");
        element.tabIndex = -1;
      }
    }
  }

  /** A return link may target only one actual rendered reference, including on a later page. */
  private activateCommentReturnLinks(pages: PageInfo[]): void {
    if (this.commentReturnLinks.length === 0) return;
    const wanted = new Set(this.commentReturnLinks.map(({ href }) => href.slice(1)));
    const targets = new Map<string, HTMLElement | null>();
    for (const element of Array.from(this.document.querySelectorAll<HTMLElement>('[id^="comment-ref-"]'))) {
      this.checkpoint();
      if (!wanted.has(element.id)) continue;
      targets.set(element.id, targets.has(element.id) ? null : element);
    }
    const pageElements = new Set<Element>(pages.map(page => page.element));
    const eligible = new Set<string>();
    for (const [id, target] of targets) {
      this.checkpoint();
      if (!target) continue;
      let page: Element | null = target;
      while (page && !pageElements.has(page)) page = page.parentElement;
      if (!page || target.closest(`.${this.cssPrefix}header, .${this.cssPrefix}footer, .${this.cssPrefix}comment-margin`)) continue;
      const sourceId = target.closest<HTMLElement>('[data-source-anchor-id]')?.dataset.sourceAnchorId;
      if (sourceId) {
        const story = this.storyForCanonicalAnchor(sourceId);
        if (story !== "body" && story !== "footnote" && story !== "endnote") continue;
      } else if (!target.closest(`.${this.cssPrefix}content, .${this.cssPrefix}footnotes`)) continue;
      const pageElement = page as HTMLElement;
      // A painted citation may be excluded from PageMap's authored source inventory.
      if (this.view.getComputedStyle(target).visibility !== "visible") continue;
      const { visible } = measureRenderedSource(this.view, target, pageElement);
      if (visible.right <= visible.left || visible.bottom <= visible.top) continue;
      let transparent = false;
      for (let ancestor: HTMLElement | null = target; ancestor; ancestor = ancestor.parentElement) {
        if (Number(this.view.getComputedStyle(ancestor).opacity) === 0) { transparent = true; break; }
        if (ancestor === pageElement) break;
      }
      if (!transparent) eligible.add(id);
    }
    for (const link of Array.from(this.containerElement.querySelectorAll<HTMLAnchorElement>("a[data-pagination-comment-return]"))) {
      this.checkpoint();
      const entry = this.commentReturnLinks[Number(link.dataset.paginationCommentReturn)];
      delete link.dataset.paginationCommentReturn;
      if (!entry) continue;
      const { href, ariaDisabled, tabIndex } = entry;
      if (!eligible.has(href.slice(1))) continue;
      link.setAttribute("href", href);
      if (ariaDisabled === null) link.removeAttribute("aria-disabled");
      else link.setAttribute("aria-disabled", ariaDisabled);
      if (tabIndex === null) link.removeAttribute("tabindex");
      else link.setAttribute("tabindex", tabIndex);
    }
    this.commentReturnLinks.length = 0;
  }

  /** Freeze inherited presentation before moving content out of its source ancestors. */
  private preserveInheritedPresentation(content: HTMLElement,
    computed = this.view.getComputedStyle(content)): void {
    for (const property of ['font-family', 'font-size', 'font-style', 'font-weight', 'line-height',
      'color', 'direction', 'text-align', 'letter-spacing', 'word-spacing', 'white-space']) {
      content.style.setProperty(property, computed.getPropertyValue(property));
    }
  }

  /** Keep the visible content of emptied paragraphs, cells and tables linked to its source. */
  private promoteSourceContent(content: HTMLElement, pageBox: HTMLElement): void {
    const section = content.closest<HTMLElement>('[data-pagination-section]')?.dataset.paginationSection;
    if (section !== undefined) content.dataset.paginationSection = section;
    this.preserveInheritedPresentation(content);
    const hosts: HTMLElement[] = [];
    const ownerIds = new Set<string>();
    for (let host = content.parentElement; host && host !== pageBox; host = host.parentElement) {
      if (host.dataset.sourceAnchorId) { hosts.push(host); ownerIds.add(host.dataset.sourceAnchorId); }
      // A drawing inside an already-promoted frame keeps that frame's original owners too.
      for (const id of host.getAttribute(DRAWING_HOST_ATTRIBUTE)?.split(" ") ?? []) ownerIds.add(id);
    }
    if (ownerIds.size > 0) content.setAttribute(DRAWING_HOST_ATTRIBUTE, [...ownerIds].join(" "));
    if (content.closest('td,th,[data-docx-frame-in-table-cell="true"]')) content.dataset.docxFrameInTableCell = "true";
    pageBox.appendChild(content);
    // A host that retains text keeps its own box; an emptied host renders through the content
    // promoted out of it, together with any remaining paragraph-mark line (issues #849, #880).
    for (const host of hosts) {
      if (rendersOnlyItsLine(host)) host.setAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE, "true");
    }
  }

  /** Keep a raised inline text box's paint above the body band without moving its flow slot. */
  private positionRaisedInlineTextBoxes(pageBox: HTMLElement, contentArea: HTMLElement, dims: PageDimensions): void {
    const paper = pageBox.getBoundingClientRect();
    const body = contentArea.getBoundingClientRect();
    const pixelsPerPoint = paper.width / dims.pageWidth;
    if (!(pixelsPerPoint > 0)) return;
    for (const box of Array.from(contentArea.querySelectorAll<HTMLElement>('[data-docx-textbox="true"]'))) {
      const rect = box.getBoundingClientRect();
      const style = this.view.getComputedStyle(box);
      if (box.dataset.docxDrawingAnchor || style.position !== 'static' || style.display !== 'inline-block' || style.transform !== 'none'
        || !(rect.width > 0 && rect.height > 0) || rect.top >= body.top - 0.5 || rect.bottom > body.bottom + 0.5) continue;
      // A cell, nested text box, or other authored clip remains authoritative. Moving through
      // an ancestor's compositing effects would also change the object's visible presentation.
      let eligible = true;
      for (let ancestor = box.parentElement; ancestor && ancestor !== contentArea; ancestor = ancestor.parentElement) {
        const inherited = this.view.getComputedStyle(ancestor);
        if (inherited.overflowX !== 'visible' || inherited.overflowY !== 'visible'
          || inherited.clipPath !== 'none' || inherited.transform !== 'none'
          || inherited.filter !== 'none' || inherited.opacity !== '1' || inherited.visibility !== 'visible') {
          eligible = false;
          break;
        }
      }
      if (!eligible) continue;
      const placeholder = box.cloneNode(false) as HTMLElement;
      for (const attribute of Array.from(placeholder.attributes)) {
        if (attribute.name !== 'class' && attribute.name !== 'style') placeholder.removeAttribute(attribute.name);
      }
      placeholder.setAttribute('aria-hidden', 'true');
      placeholder.style.visibility = 'hidden';
      placeholder.style.width = `${rect.width / pixelsPerPoint}pt`;
      placeholder.style.height = `${rect.height / pixelsPerPoint}pt`;
      placeholder.style.boxSizing = 'border-box';
      box.before(placeholder);
      this.promoteSourceContent(box, pageBox);
      box.dataset.docxRaisedInlineTextbox = 'true';
      box.style.position = 'absolute';
      box.style.left = `${(rect.left - paper.left) / pixelsPerPoint}pt`;
      box.style.top = `${(rect.top - paper.top) / pixelsPerPoint}pt`;
      box.style.width = `${rect.width / pixelsPerPoint}pt`;
      box.style.height = `${rect.height / pixelsPerPoint}pt`;
      box.style.boxSizing = 'border-box';
      box.style.margin = '0';
    }
  }

  /** Measurement and paint read the same authored offset, before placement mutates inline styles. */
  private frameHorizontalPosition(frame: HTMLElement, dims: PageDimensions, pageNumber: number,
    context: { staticLeft: number; paragraphLeft: number; paragraphWidth: number }, width: number): number {
    if (frame.dataset.docxFrameOffset === undefined) {
      const style = this.view.getComputedStyle(frame);
      const offset = frame.closest('[data-docx-frame-exclusion]') ? style.marginLeft : style.left;
      frame.dataset.docxFrameOffset = String(pxToPt(parseFloat(offset) || 0));
    }
    const horizontal = this.horizontalAnchorReference(
      frame.dataset.docxFrameHAnchor === 'text' ? 'column' : frame.dataset.docxFrameHAnchor ?? 'column',
      dims, pageNumber, context, this.horizontalSectionDimensions(frame, dims));
    const alignment = frame.getAttribute('data-docx-frame-xalign');
    return this.resolveAnchorAxis(horizontal, width, alignment,
      alignment ? undefined : Number(frame.dataset.docxFrameOffset), pageNumber);
  }

  /** Resolve legacy paragraph frames after their ordinary anchor paragraphs have flowed. */
  private positionTextFrames(pageBox: HTMLElement, dims: PageDimensions, pageNumber: number): HTMLElement[] {
    const frames = Array.from(pageBox.querySelectorAll<HTMLElement>('[data-docx-text-frame="true"]'));
    const pageRect = pageBox.getBoundingClientRect();
    const pixelsPerPoint = pageRect.width / dims.pageWidth;
    if (!(pixelsPerPoint > 0)) return [];
    for (const frame of frames) {
      const placeholder = frame.closest<HTMLElement>('[data-docx-frame-container="true"]');
      if (!placeholder) continue;
      let following = placeholder.nextElementSibling;
      while (following instanceof this.view.HTMLElement && following.dataset.docxFrameContainer === 'true') {
        following = following.nextElementSibling;
      }
      const paragraph = following instanceof this.view.HTMLElement
        ? (following.matches('p,h1,h2,h3,h4,h5,h6') ? following : following.querySelector<HTMLElement>('p,h1,h2,h3,h4,h5,h6'))
        : null;
      const anchorRect = (paragraph ?? placeholder).getBoundingClientRect();
      const rect = frame.getBoundingClientRect();
      const computed = this.view.getComputedStyle(frame);
      const inlineFlow = placeholder.dataset.docxFrameFlow === 'true';
      const exclusion = frame.closest<HTMLElement>('[data-docx-frame-exclusion]');
      const context = {
        staticLeft: (anchorRect.left - pageRect.left) / pixelsPerPoint,
        staticTop: (anchorRect.top - pageRect.top) / pixelsPerPoint,
        paragraphLeft: (anchorRect.left - pageRect.left) / pixelsPerPoint,
        paragraphTop: (anchorRect.top - pageRect.top) / pixelsPerPoint,
        paragraphWidth: anchorRect.width / pixelsPerPoint,
        paragraphHeight: anchorRect.height / pixelsPerPoint,
        lineHeight: anchorRect.height / pixelsPerPoint,
      };
      const vertical = this.verticalAnchorReference(
        frame.dataset.docxFrameVAnchor === 'text' ? 'paragraph' : frame.dataset.docxFrameVAnchor ?? 'paragraph',
        dims, pageNumber, context,
      );
      const yAlign = frame.getAttribute('data-docx-frame-yalign');
      const left = this.frameHorizontalPosition(frame, dims, pageNumber, context, rect.width / pixelsPerPoint);
      const top = inlineFlow || exclusion ? (rect.top - pageRect.top) / pixelsPerPoint
        : this.resolveAnchorAxis(vertical, rect.height / pixelsPerPoint, yAlign,
          yAlign ? undefined : pxToPt(parseFloat(computed.top) || 0), pageNumber);
      const slot = exclusion ?? (inlineFlow ? placeholder : null);
      if (slot) {
        const reserved = slot.getBoundingClientRect();
        slot.style.boxSizing = 'border-box';
        slot.style.height = `${reserved.height / pixelsPerPoint}pt`;
        slot.style.width = `${reserved.width / pixelsPerPoint}pt`;
      }
      this.promoteSourceContent(frame, pageBox);
      frame.style.position = 'absolute';
      frame.style.left = `${left}pt`;
      frame.style.top = `${top}pt`;
      frame.style.margin = '0';
    }
    return frames;
  }

  /** Flow one source story through its declared, already positioned text-box frames. */
  private flowLinkedTextBoxes(): void {
    if (!this.fragmentParagraphs) return;
    const stories = new Map<string, HTMLElement[]>();
    for (const box of Array.from(this.containerElement.querySelectorAll<HTMLElement>('[data-docx-textbox-linked="true"]'))) {
      this.checkpoint();
      const story = box.dataset.docxTextboxStory;
      if (!story) throw new Error("A linked text box has no source story identity");
      // Running stories repeat independently on each page; body chains may cross pages.
      const key = story + (box.dataset.docxTextboxRepeat === "true"
        ? "@" + box.closest<HTMLElement>(`.${this.cssPrefix}box`)?.dataset.pageNumber : "");
      const boxes = stories.get(key) ?? [];
      boxes.push(box);
      stories.set(key, boxes);
    }
    for (const boxes of stories.values()) {
      boxes.sort((a, b) => Number(a.dataset.docxTextboxSeq) - Number(b.dataset.docxTextboxSeq));
      const sequences = boxes.map(box => box.dataset.docxTextboxSeq);
      if (sequences[0] !== "0" || sequences.some((sequence, index) => !/^\d+$/.test(sequence ?? "")
          || (index > 0 && Number(sequence) <= Number(sequences[index - 1])))) {
        throw new Error("A linked text-box story has a missing or repeated frame sequence");
      }
      if (boxes.slice(1).some(box => box.childNodes.length > 0)) {
        throw new Error("A linked text-box continuation unexpectedly owns source content");
      }
      const pending = Array.from(boxes[0].children) as HTMLElement[];
      // A continuation may have a differently styled anchor run. Retain the story's inherited
      // typography while allowing every paragraph to wrap at its destination frame's width.
      for (const paragraph of pending) this.preserveInheritedPresentation(paragraph);
      boxes[0].replaceChildren();
      let next = 0, relaxedKeepUntil = 0;
      for (let frameIndex = 0; frameIndex < boxes.length; frameIndex++) {
        const box = boxes[frameIndex];
        this.checkpoint();
        while (next < pending.length) {
          this.checkpoint();
          const paragraph = pending[next];
          let end = next + 1;
          if (next >= relaxedKeepUntil) {
            while (end < pending.length && pending[end - 1].dataset.keepWithNext === "true") end++;
          }
          const group = pending.slice(next, end);
          for (const item of group) box.appendChild(item);
          if (this.linkedTextBoxFits(box)) { next = end; continue; }
          if (group.length > 1) {
            for (const item of group) item.remove();
            // Honor a keep chain when any remaining frame can hold it. If none can, use the
            // ordinary paragraph fragmenter to relax that impossible keep without dropping text.
            const fitsLater = boxes.slice(frameIndex + 1).some(frame => {
              this.checkpoint();
              for (const item of group) frame.appendChild(item);
              try { return this.linkedTextBoxFits(frame); }
              finally { for (const item of group) item.remove(); }
            });
            if (fitsLater) break;
            relaxedKeepUntil = end;
            box.appendChild(paragraph);
            if (this.linkedTextBoxFits(box)) { next++; continue; }
          }
          const measureHead = (head: HTMLElement): boolean => {
            paragraph.replaceWith(head);
            try { return this.linkedTextBoxFits(box); } finally { head.replaceWith(paragraph); }
          };
          if (this.canRangeFragmentParagraph(paragraph, false, false, true,
            next < relaxedKeepUntil || next === pending.length - 1, true)) {
            const split = this.splitParagraphAtLargestFit(paragraph, measureHead, {
              preserveWidowLines: paragraph.dataset.widowControl !== "false",
            });
            if (split.kind === "split") {
              this.reconcileFragmentIdentities(split.head, split.tail);
              paragraph.replaceWith(split.head);
              pending[next] = split.tail;
              break;
            }
          }
          paragraph.remove();
          break;
        }
      }
      // Word hides what a story's last frame cannot hold, as it hides a fixed box's overflow
      // (issue #1558). Keep it there, clipped, and report it: a partially visible paragraph still
      // has a measurable fragment, so the PageMap cannot tell that its end is hidden.
      if (next < pending.length) {
        const last = boxes[boxes.length - 1];
        last.append(...pending.slice(next));
        last.dataset.docxTextboxOverflow = "true";
        const first = pending[next], anchored = "[data-source-anchor-id]";
        const hidden = first.matches(anchored) ? first : first.querySelector<HTMLElement>(anchored);
        if (hidden?.dataset.sourceAnchorId) this.linkedTextBoxOverflowAnchors.push(hidden.dataset.sourceAnchorId);
      }
    }
  }

  private linkedTextBoxFits(box: HTMLElement): boolean {
    const last = box.lastElementChild as HTMLElement | null;
    if (!last) return true;
    const style = this.view.getComputedStyle(box), rect = box.getBoundingClientRect();
    const scale = rect.width / parseFloat(style.width);
    if (!(scale > 0)) return false;
    const inset = (name: string) => (parseFloat(style.getPropertyValue(name)) || 0) * scale;
    const top = rect.top + inset("border-top-width") + inset("padding-top");
    const bottom = rect.bottom - inset("border-bottom-width") - inset("padding-bottom");
    const right = rect.right - inset("border-right-width") - inset("padding-right");
    const left = rect.left + inset("border-left-width") + inset("padding-left");
    const range = this.document.createRange();
    range.selectNodeContents(box);
    const ink = range.getBoundingClientRect(), block = last.getBoundingClientRect();
    if ((ink.height > 0 && ink.top < top - 0.5) || Math.max(ink.bottom, block.bottom) > bottom + 0.5) return false;
    if (ink.right <= right + 0.5 && ink.left >= left - 0.5) return true;
    // Preserved trailing spaces may have advances outside the line without painting
    // anything there. Check actual word/object rectangles before rejecting that width.
    const outside = (rect: DOMRect) => rect.width > 0 && rect.height > 0
      && (rect.right > right + 0.5 || rect.left < left - 0.5);
    const walker = this.document.createTreeWalker(box, this.view.NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      this.checkpoint();
      const text = node as Text;
      for (const word of text.data.matchAll(/[^\s\u200B-\u200F\uFEFF]+/gu)) {
        range.setStart(text, word.index!);
        range.setEnd(text, word.index! + word[0].length);
        if (Array.from(range.getClientRects()).some(outside)) return false;
      }
    }
    return !Array.from(box.querySelectorAll<HTMLElement>('img,svg,canvas,[data-docx-shape],[data-docx-tab]')).some(element => {
      if (element.hasAttribute("data-docx-tab") && this.view.getComputedStyle(element).borderBottomStyle === "none") return false;
      return outside(element.getBoundingClientRect());
    });
  }

  private prepareSourceTextBoxSizes(section: HTMLElement, dims: PageDimensions): void {
    const context = { staticLeft: 0, staticTop: 0, lineHeight: 0, paragraphLeft: 0,
      paragraphTop: 0, paragraphWidth: 0, paragraphHeight: 0 };
    for (const box of Array.from(section.querySelectorAll<HTMLElement>('[data-docx-textbox-source-position="page-offset"]'))) {
      // Page percentages have no host or page-parity dependency. Resolve them before the
      // pristine text/geometry snapshot, never after a placement has already lost content.
      if (eligibleSourceTextBox(box, true)) this.sizeDrawingAnchor(box, dims, 1, context);
    }
  }

  private sizeDrawingAnchor(anchor: HTMLElement, dims: PageDimensions, pageNumber: number,
    context: { staticLeft: number; staticTop: number; lineHeight: number; paragraphLeft: number;
      paragraphTop: number; paragraphWidth: number; paragraphHeight: number }): void {
    // A picture larger than its paper already has the size that fits.
    if (anchor.dataset.docxAnchorFitted) return;
    const widthReference = this.horizontalAnchorReference(
      anchor.getAttribute('data-docx-anchor-width-relative') ?? 'margin',
      dims,
      pageNumber,
      context,
    );
    const widthPercent = this.anchorNumber(anchor, 'width-percent');
    // Word supports strictly positive relative dimensions (MS-ODRAWXML 2.18.3.1/2).
    // Zero is schema-valid but must not collapse a visible object with a stored extent.
    if (widthPercent !== undefined && widthPercent > 0) {
      anchor.style.width = `${widthReference.size * widthPercent / 100}pt`;
    }

    const heightReference = this.verticalAnchorReference(
      anchor.getAttribute('data-docx-anchor-height-relative') ?? 'margin',
      dims,
      pageNumber,
      context,
    );
    const heightPercent = this.anchorNumber(anchor, 'height-percent');
    if (heightPercent !== undefined && heightPercent > 0 && anchor.dataset.docxAnchorAutofit !== 'true') {
      anchor.style.height = `${heightReference.size * heightPercent / 100}pt`;
    }
  }

  private prepareShapeClearance(section: HTMLElement, dims: PageDimensions): void {
    const context = {staticLeft: 0, staticTop: 0, lineHeight: 0, paragraphLeft: 0,
      paragraphTop: 0, paragraphWidth: dims.contentWidth, paragraphHeight: 0};
    const bottoms = new Map<HTMLElement, number>();
    const relaxed = new Set<HTMLElement>();
    for (const anchor of Array.from(section.querySelectorAll<HTMLElement>('[data-docx-shape-anchor="true"]'))) {
      // Page/margin percentages are independent of the eventual page number. Page-dependent
      // margin variants retain unsupported metadata from conversion until they can be laid out.
      this.sizeDrawingAnchor(anchor, dims, 1, context);
      const width = parseFloat(anchor.style.width) || this.anchorNumber(anchor, 'extent-width') || 0;
      const height = parseFloat(anchor.style.height) || this.anchorNumber(anchor, 'extent-height') || 0;
      const exclusion = anchor.parentElement?.closest<HTMLElement>('[data-docx-shape-exclusion]');
      if (exclusion) { exclusion.style.width = `${width}pt`; exclusion.style.height = `${height}pt`; }
      if (anchor.dataset.docxAnchorWrap !== 'wrapTopAndBottom') continue;
      const paragraph = anchor.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6');
      if (!paragraph) continue;
      const offset = anchor.dataset.docxAnchorVRelative === 'paragraph' ? this.anchorNumber(anchor, 'v-offset') ?? 0 : 0;
      const bottom = height + offset + (this.anchorNumber(anchor, 'wrap-bottom') ?? 0);
      // A top/bottom exclusion as tall as the entire body leaves nowhere for its own
      // anchor line on any page. Retain the drawing and relax only that impossible
      // clearance; fixed text boxes keep their separate authored clipping contract.
      const impossible = dims.contentHeight > 0 && bottom >= dims.contentHeight
        && !paragraph.closest('[data-docx-textbox]');
      if (impossible) relaxed.add(paragraph);
      bottoms.set(paragraph, Math.max(bottoms.get(paragraph) ?? 0, impossible ? 0 : bottom));
    }
    for (const [paragraph, height] of bottoms) {
      const spacer = Array.from(paragraph.children).find(e => e.hasAttribute('data-docx-shape-clearance')) as HTMLElement | undefined;
      if (!spacer) continue;
      spacer.toggleAttribute('data-docx-relaxed-clearance', relaxed.has(paragraph));
      spacer.style.height = `${Math.max(0, height)}pt`;
    }
  }

  /**
   * Resolves floating DrawingML objects after their anchor paragraphs have landed on a page.
   *
   * The converter deliberately carries the OOXML bases and offsets as data instead of flattening
   * them into CSS: page/margin/column bases belong to the page, while paragraph/line/character
   * bases belong to the laid-out anchor. Once both coordinate systems exist, promote the object
   * from the clipped text column into the page box and position it in one shared point space.
   */
  private positionDrawingAnchors(
    pageBox: HTMLElement,
    contentArea: HTMLElement,
    dims: PageDimensions,
    pageNumber: number,
  ): void {
    const anchors = Array.from(
      contentArea.querySelectorAll<HTMLElement>('[data-docx-drawing-anchor="true"]'),
    );
    if (anchors.length === 0) return;

    const pageRect = pageBox.getBoundingClientRect();
    const pixelsPerPoint = pageRect.width / dims.pageWidth;
    if (!(pixelsPerPoint > 0)) return;
    const sourceFrame = this.sourcePageFrame(pageBox, dims);

    for (const anchor of anchors) {
      const paragraph = anchor.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6');
      const place = this.placeDrawing(anchor, pageRect, pixelsPerPoint, dims, pageNumber);
      // Text already flows around a wrapping object's place, which its own text can no longer tell.
      const [left, top] = anchor.dataset.docxAnchorPlace?.split(' ').map(Number) ?? [place.left, place.top];

      this.promoteSourceContent(anchor, pageBox);
      anchor.style.position = 'absolute';
      anchor.style.left = `${left}pt`;
      anchor.style.top = `${top}pt`;
      anchor.style.margin = '0';
      const partialTextBoxInk = new Map<HTMLElement, boolean>();
      for (const source of Array.from(anchor.querySelectorAll<HTMLElement>('[data-source-anchor-id]')))
        this.captureSourceTextClip(source, sourceFrame, paragraph, partialTextBoxInk);
    }

    // relativeHeight is an unsigned 32-bit value; using it directly as a CSS z-index would
    // clamp distinct values above 2^31. Dense ranks also keep every behindDoc object below
    // the text, independently of its relativeHeight and XML order.
    const paintOrder = [...anchors].sort((a, b) =>
      (this.anchorNumber(a, 'order') ?? 0) - (this.anchorNumber(b, 'order') ?? 0));
    paintOrder.forEach((anchor, index) => {
      anchor.style.zIndex = String(anchor.dataset.docxAnchorBehind === 'true'
        ? index - paintOrder.length : index + 1);
    });
  }

  /** Where a drawing stands on its page, in points from the paper's corner, as its text is laid out now. */
  private placeDrawing(anchor: HTMLElement, page: { left: number; top: number }, pixelsPerPoint: number,
    dims: PageDimensions, pageNumber: number): { left: number; top: number; width: number; height: number } {
    const staticRect = anchor.getBoundingClientRect();
    const paragraph = anchor.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6');
    const paragraphRect = paragraph?.getBoundingClientRect() ?? staticRect;
    const toPageX = (x: number) => (x - page.left) / pixelsPerPoint;
    const toPageY = (y: number) => (y - page.top) / pixelsPerPoint;

    const context = {
      staticLeft: toPageX(staticRect.left),
      staticTop: toPageY(staticRect.top),
      lineHeight: paragraph
        ? (parseFloat(this.view.getComputedStyle(paragraph).lineHeight) || staticRect.height) / pixelsPerPoint
        : staticRect.height / pixelsPerPoint,
      paragraphLeft: toPageX(paragraphRect.left),
      paragraphTop: toPageY(paragraphRect.top),
      paragraphWidth: paragraphRect.width / pixelsPerPoint,
      paragraphHeight: paragraphRect.height / pixelsPerPoint,
    };

    const sectionDimensions = this.horizontalSectionDimensions(anchor, dims);
    this.sizeDrawingAnchor(anchor, dims, pageNumber, context);

    // Read the final border-box size after relative sizing and before reparenting. The stored
    // wp:extent remains the fallback; wps:bodyPr insets stay inside it through border-box sizing.
    const sizedRect = anchor.getBoundingClientRect();
    const width = sizedRect.width / pixelsPerPoint;
    const height = sizedRect.height / pixelsPerPoint;
    const horizontal = this.horizontalAnchorReference(
      anchor.getAttribute('data-docx-anchor-h-relative') ?? 'column',
      dims,
      pageNumber,
      context,
      sectionDimensions,
    );
    const vertical = this.verticalAnchorReference(
      anchor.getAttribute('data-docx-anchor-v-relative') ?? 'paragraph',
      dims,
      pageNumber,
      context,
    );
    const left = this.resolveAnchorAxis(
      horizontal,
      width,
      anchor.getAttribute('data-docx-anchor-h-align'),
      this.anchorNumber(anchor, 'h-offset'),
      pageNumber,
    );
    const top = this.resolveAnchorAxis(
      vertical,
      height,
      anchor.getAttribute('data-docx-anchor-v-align'),
      this.anchorNumber(anchor, 'v-offset'),
      pageNumber,
    );
    return { left, top, width, height };
  }

  private anchorNumber(anchor: HTMLElement, suffix: string): number | undefined {
    const raw = anchor.getAttribute(`data-docx-anchor-${suffix}`);
    if (raw === null) return undefined;
    const value = Number(raw);
    return Number.isFinite(value) ? value : undefined;
  }

  private horizontalAnchorReference(
    relativeFrom: string,
    dims: PageDimensions,
    pageNumber: number,
    context: {
      staticLeft: number;
      paragraphLeft: number;
      paragraphWidth: number;
    },
    columnDimensions = dims,
  ): { start: number; size: number } {
    const leftMargin = { start: 0, size: dims.marginLeft };
    const rightMargin = {
      start: dims.marginLeft + dims.contentWidth,
      size: dims.marginRight,
    };
    switch (relativeFrom) {
      case 'page':
        return { start: 0, size: dims.pageWidth };
      case 'character':
        return { start: context.staticLeft, size: 0 };
      case 'leftMargin':
        return leftMargin;
      case 'rightMargin':
        return rightMargin;
      case 'insideMargin':
        return pageNumber % 2 === 1 ? leftMargin : rightMargin;
      case 'outsideMargin':
        return pageNumber % 2 === 1 ? rightMargin : leftMargin;
      case 'paragraph':
        // Not part of ST_RelFromH, but accepting it gives malformed/legacy producers the
        // intuitive base without conflating it with the whole text column.
        return { start: context.paragraphLeft, size: context.paragraphWidth };
      case 'column':
        return { start: columnDimensions.marginLeft, size: columnDimensions.contentWidth };
      case 'margin':
      default:
        // Page-relative margins remain owned by the page even when a continuous section
        // changes the horizontal text column on that same sheet.
        return { start: dims.marginLeft, size: dims.contentWidth };
    }
  }

  private verticalAnchorReference(
    relativeFrom: string,
    dims: PageDimensions,
    pageNumber: number,
    context: {
      staticTop: number;
      lineHeight: number;
      paragraphTop: number;
      paragraphHeight: number;
    },
  ): { start: number; size: number } {
    const topMargin = { start: 0, size: dims.marginTop };
    const bottomMargin = {
      start: dims.marginTop + dims.contentHeight,
      size: dims.marginBottom,
    };
    switch (relativeFrom) {
      case 'page':
        return { start: 0, size: dims.pageHeight };
      case 'paragraph':
        return { start: context.paragraphTop, size: context.paragraphHeight };
      case 'line':
        return { start: context.staticTop, size: context.lineHeight };
      case 'topMargin':
        return topMargin;
      case 'bottomMargin':
        return bottomMargin;
      case 'insideMargin':
        return pageNumber % 2 === 1 ? topMargin : bottomMargin;
      case 'outsideMargin':
        return pageNumber % 2 === 1 ? bottomMargin : topMargin;
      case 'margin':
      default:
        return { start: dims.marginTop, size: dims.contentHeight };
    }
  }

  private resolveAnchorAxis(
    reference: { start: number; size: number },
    objectSize: number,
    alignment: string | null,
    offset: number | undefined,
    pageNumber: number,
  ): number {
    if (offset !== undefined) return reference.start + offset;

    let fraction = 0;
    if (alignment === 'center') fraction = 0.5;
    else if (alignment === 'right' || alignment === 'bottom') fraction = 1;
    else if (alignment === 'inside') fraction = pageNumber % 2 === 1 ? 0 : 1;
    else if (alignment === 'outside') fraction = pageNumber % 2 === 1 ? 1 : 0;
    return reference.start + (reference.size - objectSize) * fraction;
  }

  /** Charge a physical page before any page-owned partitioning or DOM allocation. */
  private admitPageAllocation(): void {
    const prospectivePageCount = this.createdPageCount + 1;
    this.pageCountCheckpoint?.(prospectivePageCount);
    this.createdPageCount = prospectivePageCount;
  }

  /**
   * Creates a page container element.
   */
  private createPage(
    dims: PageDimensions,
    pageNumber: number,
    sectionIndex: number,
    displayedPageNumber: number,
    content: HTMLElement[],
    pageInSection: number,
    footnoteIds: string[] = [],
    footnoteHeight: number = 0,
    continuation?: FootnoteContinuation | null,
    partialFootnotes?: PartialFootnote[],
    isSectionFiller = false,
    pageAlreadyAdmitted = false,
    noteBandLimitPt?: number,
  ): PageInfo {
    if (!pageAlreadyAdmitted) this.admitPageAllocation();
    // Create page box at full size, then scale the entire box
    // This ensures proper clipping and consistent scaling of all elements
    const pageBox = this.document.createElement("div");
    pageBox.className = `${this.cssPrefix}box`;
    pageBox.style.width = `${dims.pageWidth}pt`;
    pageBox.style.height = `${dims.pageHeight}pt`;
    pageBox.style.overflow = "hidden";
    pageBox.style.position = "relative";
    // Standalone export removes contain/will-change. Keep negative drawing layers above
    // this page's paper background after those performance hints are stripped.
    pageBox.style.isolation = "isolate";
    // Use CSS zoom for better text rendering when supported, fall back to transform
    // Zoom affects layout (no negative margin hack needed) and renders text more crisply
    // Note: zoom is non-standard but supported in all major browsers
    if (this.scale !== 1) {
      if (this.view.CSS?.supports("zoom", "1")) {
        pageBox.style.zoom = String(this.scale);
      } else {
        pageBox.style.transform = `scale(${this.scale})`;
        pageBox.style.transformOrigin = "top left";
        // Transform does not affect layout, so compensate for the natural box dimensions.
        const heightReductionPt = dims.pageHeight * (1 - this.scale);
        const widthReductionPt = dims.pageWidth * (1 - this.scale);
        const heightReductionPx = ptToPx(heightReductionPt);
        const widthReductionPx = ptToPx(widthReductionPt);
        pageBox.style.marginRight = `-${widthReductionPx}px`;
        pageBox.style.marginBottom = `${this.pageGap - heightReductionPx}px`;
      }
    }
    // Hint browser for GPU compositing and layout isolation
    pageBox.style.willChange = "transform";
    pageBox.style.contain = "layout paint";
    pageBox.dataset.pageNumber = String(pageNumber);
    pageBox.dataset.sectionIndex = String(sectionIndex);
    pageBox.dataset.displayedPageNumber = String(displayedPageNumber);
    if (isSectionFiller) pageBox.dataset.sectionFiller = "true";
    // Needed by substitutePageNumberFields: a section that restarts numbering counts from its own
    // first page, not from the document's.
    pageBox.dataset.pageInSection = String(pageInSection);

    // Band measurement and cloning use the same prepared running stories.
    const bands = this.getPageBands(dims, sectionIndex, pageInSection, displayedPageNumber, pageNumber);
    const prepared = this.prepareRunningStories(dims, sectionIndex, pageInSection, displayedPageNumber, pageNumber);

    // Add header if available for this section/page
    const headerSource = isSectionFiller
      ? undefined
      : prepared ? prepared.header : this.selectHeader(sectionIndex, pageInSection, displayedPageNumber);

    if (headerSource) {
      const headerDiv = this.document.createElement("div");
      headerDiv.className = `${this.cssPrefix}header`;
      // Which story this page shows, so an editor can map the page back to the OOXML part it
      // edits in place (a first-page header is a different part from the default one).
      headerDiv.dataset.hfType = this.storyKindFor(
        "header", sectionIndex, pageInSection, displayedPageNumber,
      );
      headerDiv.style.position = "absolute";
      // `w:header` is the distance to the TOP of the story, and the story grows downward from
      // there; `flex-start` therefore pins the edge the OOXML actually declares, and content
      // taller than the measurement clips at the bottom rather than sliding up the page.
      headerDiv.style.top = `${bands.headerTop}pt`;
      headerDiv.style.bottom = "auto";
      headerDiv.style.left = `${dims.marginLeft}pt`;
      headerDiv.style.width = `${dims.contentWidth}pt`;
      headerDiv.style.height = `${bands.headerHeight}pt`;
      // Running-story tables can extend into the side margins, just like body tables.
      // Keep the measured vertical band while leaving the paper edge to clip horizontally.
      headerDiv.style.overflowX = "visible";
      headerDiv.style.overflowY = "clip";
      headerDiv.style.boxSizing = "border-box";
      headerDiv.style.display = "flex";
      headerDiv.style.flexDirection = "column";
      headerDiv.style.justifyContent = "flex-start";
      // Clone the header content (skip the wrapper div's data attributes)
      for (const child of Array.from(headerSource.childNodes)) {
        const clonedheaderDiv = child.cloneNode(true) as HTMLElement;
        if (clonedheaderDiv.nodeType === 1) this.makeClonedStoryInert(clonedheaderDiv);
        headerDiv.appendChild(clonedheaderDiv);
      }
      pageBox.appendChild(headerDiv);
    }

    // Create content area using pre-computed effective heights
    const contentAreaTop = bands.bodyTop;
    const contentAreaHeight = bands.bodyHeight;

    const contentArea = this.document.createElement("div");
    contentArea.className = `${this.cssPrefix}content`;
    contentArea.style.position = "absolute";
    contentArea.style.top = `${contentAreaTop}pt`;
    contentArea.style.left = `${dims.marginLeft}pt`;
    contentArea.style.width = `${dims.contentWidth}pt`;
    contentArea.style.height = `${contentAreaHeight}pt`;
    // Clip only vertically: Word lets over-wide content (e.g. a table pulled left by a negative
    // w:tblInd, issue #827) run into the side margins, clipping it only at the paper edge.
    // `clip` rather than `hidden`, because `hidden` would force the x axis to `auto`.
    contentArea.style.overflowX = "visible";
    contentArea.style.overflowY = "clip";

    // Add content
    const inMargin = (element: HTMLElement) => element.style.position === 'absolute' && element.dataset.docxTableInMargin === 'true';
    const marginTables = content.filter(inMargin);
    this.appendSectionContent(contentArea, [
      ...(!isSectionFiller ? this.headerFramePrefix(dims, sectionIndex, pageInSection, displayedPageNumber, pageNumber) : []),
      ...content.filter(element => !inMargin(element)),
    ], dims);

    pageBox.appendChild(contentArea);
    // Tables in the page's margins have a layer of their own, which nothing clips.
    let layer: HTMLElement | undefined;
    if (marginTables.length > 0) {
      layer = contentArea.cloneNode() as HTMLElement;
      layer.dataset.docxTableInMargin = 'true';
      layer.style.height = '0';
      layer.style.overflowY = 'visible';
      this.appendSectionContent(layer, marginTables, dims);
      pageBox.appendChild(layer);
    }

    // Add footnotes if any references appear on this page (or continuation from previous)
    const hasContinuation = continuation && continuation.remainingElements.length > 0;
    if (!isSectionFiller && (footnoteIds.length > 0 || hasContinuation)) {
      this.addPageFootnotes(pageBox, footnoteIds, dims, bands, footnoteHeight, continuation, partialFootnotes,
        noteBandLimitPt);

    }

    // Materialize margin comments after footnotes exist so markers inside a
    // note participate in the same page-owned comment story as body markers. The page's header
    // and footer count too: a running story's comment prints on every page that story prints on,
    // as its balloon does (issue #1310). The footer is placed below, so read it from its source.
    const footerSource = isSectionFiller
      ? undefined
      : prepared ? prepared.footer : this.selectFooter(sectionIndex, pageInSection, displayedPageNumber);
    const pageCommentIds: string[] = [];
    for (const marker of [pageBox, footerSource].flatMap((story) =>
      Array.from(story?.querySelectorAll<HTMLElement>("[data-comment-id]") ?? []))) {
      if (marker.closest(`.${this.cssPrefix}comment-margin`)) continue;
      const id = marker.dataset.commentId;
      if (id && this.commentMarginRegistry.has(id) && !pageCommentIds.includes(id)) {
        pageCommentIds.push(id);
      }
    }
    let outsideCommentColumn: HTMLElement | undefined;
    if (this.commentColumnPlacement !== "balloons" && pageCommentIds.length > 0) {
      const marginColumn = this.document.createElement("aside");
      marginColumn.className = `${this.cssPrefix}comment-margin`;
      marginColumn.style.position = "absolute";
      marginColumn.style.top = `${contentAreaTop}pt`;
      marginColumn.style.left = `${dims.marginLeft + dims.contentWidth + 3}pt`;
      marginColumn.style.width = `${Math.max(12, dims.marginRight - 6)}pt`;
      marginColumn.style.maxHeight = `${contentAreaHeight}pt`;
      marginColumn.style.overflowY = "auto";
      marginColumn.style.overflowX = "hidden";
      marginColumn.tabIndex = 0;
      marginColumn.setAttribute("aria-label", `Comments for page ${displayedPageNumber}`);
      marginColumn.dataset.pageNumber = String(pageNumber);
      marginColumn.style.boxSizing = "border-box";
      const placedThreadRoots = new Set<string>();
      for (const id of pageCommentIds) {
        const source = this.commentMarginRegistry.get(id);
        if (source) {
          // Every id in a nested thread maps to the same root note; place it once even
          // when the root's and a reply's markers share the page.
          const rootId = source.dataset.commentId ?? id;
          if (placedThreadRoots.has(rootId)) continue;
          placedThreadRoots.add(rootId);
          const clone = source.cloneNode(true) as HTMLElement;
          this.makeClonedMarginCommentInert(clone);
          marginColumn.appendChild(clone);
        }
      }
      if (this.commentColumnPlacement === "outside") {
        marginColumn.style.top = `${contentAreaTop * this.scale}pt`;
        marginColumn.style.left = "0";
        marginColumn.style.width = `${this.commentColumnWidthPt}pt`;
        marginColumn.style.transform = `scale(${this.scale})`;
        marginColumn.style.transformOrigin = "top left";
        marginColumn.dataset.pageMapExclude = "true";
        outsideCommentColumn = marginColumn;
      } else pageBox.appendChild(marginColumn);
    }

    // Add footer if available for this section/page
    if (footerSource) {
      const footerDiv = this.document.createElement("div");
      footerDiv.className = `${this.cssPrefix}footer`;
      footerDiv.dataset.hfType = this.storyKindFor(
        "footer", sectionIndex, pageInSection, displayedPageNumber,
      );
      footerDiv.style.position = "absolute";
      // `w:footer` is the distance to the BOTTOM of the story, and the story grows upward from
      // there — the mirror of the header, so `flex-end` and a bottom anchor.
      footerDiv.style.top = "auto";
      footerDiv.style.bottom = `${dims.footerDistance}pt`;
      footerDiv.style.left = `${dims.marginLeft}pt`;
      footerDiv.style.width = `${dims.contentWidth}pt`;
      footerDiv.style.height = `${bands.footerHeight}pt`;
      footerDiv.style.overflowX = "visible";
      footerDiv.style.overflowY = "clip";
      footerDiv.style.boxSizing = "border-box";
      footerDiv.style.display = "flex";
      footerDiv.style.flexDirection = "column";
      footerDiv.style.justifyContent = "flex-end";
      // Clone the footer content (skip the wrapper div's data attributes)
      for (const child of Array.from(footerSource.childNodes)) {
        const clonedfooterDiv = child.cloneNode(true) as HTMLElement;
        if (clonedfooterDiv.nodeType === 1) this.makeClonedStoryInert(clonedfooterDiv);
        footerDiv.appendChild(clonedfooterDiv);
      }
      pageBox.appendChild(footerDiv);
    }

    // The page's borders lie on top of its text, and its margin comments on top of them.
    const bordered = this.borderedSections.get(sectionIndex);
    if (bordered && !isSectionFiller) {
      drawPageBorders(pageBox, bordered, dims, bands, pageInSection, !!headerSource, !!footerSource);
      pageBox.append(...Array.from(pageBox.querySelectorAll(`:scope > .${this.cssPrefix}comment-margin`)));
    }

    // Add page number (will be hidden by CSS if document has footer)
    if (this.showPageNumbers && !isSectionFiller) {
      const pageNum = this.document.createElement("div");
      pageNum.className = `${this.cssPrefix}number`;
      pageNum.textContent = String(pageNumber);
      pageBox.appendChild(pageNum);
    }

    // Add to container
    if (this.commentColumnPlacement === "outside" && this.commentMarginRegistry.size > 0) {
      const row = this.document.createElement("div");
      row.dataset.docxPageCommentsRow = "true";
      row.style.display = "flex";
      row.style.alignItems = "flex-start";
      row.style.width = "max-content";
      // Auto margins center a row when it fits, and become zero when a narrow viewer must pan.
      row.style.alignSelf = "flex-start";
      row.style.marginLeft = "auto";
      row.style.marginRight = "auto";
      row.style.gap = `${this.commentColumnGapPt * this.scale}pt`;
      pageBox.style.flexShrink = "0";
      const panel = this.document.createElement("div");
      panel.dataset.docxCommentPanel = "true";
      panel.style.position = "relative";
      panel.style.flexShrink = "0";
      panel.style.width = `${this.commentColumnWidthPt * this.scale}pt`;
      panel.style.height = `${dims.pageHeight * this.scale}pt`;
      if (outsideCommentColumn) panel.appendChild(outsideCommentColumn);
      else panel.setAttribute("aria-hidden", "true");
      row.append(pageBox, panel);
      this.containerElement.appendChild(row);
      if (!this.document.head.querySelector("style[data-docx-comment-column-print]")) {
        const printStyle = this.document.createElement("style");
        printStyle.dataset.docxCommentColumnPrint = "true";
        printStyle.textContent = "@media print { [data-docx-comment-panel] { display:none!important; } " +
          "[data-docx-page-comments-row] { display:block!important; width:auto!important; } }";
        this.document.head.appendChild(printStyle);
      }
    } else this.containerElement.appendChild(pageBox);

    // Floating objects need the final page and anchor-paragraph boxes. Resolve them only after
    // append, when getBoundingClientRect() is meaningful, and lift them out of content clipping.
    if (this.mirrorMargins) for (const story of Array.from(pageBox.querySelectorAll<HTMLElement>('[data-docx-story-flow],[data-docx-frame-story]')))
      this.alignFloatingTables(story, dims, true);
    this.prepareFlow(pageBox, dims, pageNumber);
    this.positionTextFrames(pageBox, dims, pageNumber);
    // One page-wide pass includes running stories and compares all drawings in the same
    // stacking order, including those nested in a promoted paragraph frame.
    this.positionDrawingAnchors(pageBox, pageBox, dims, pageNumber);

    // Body and notes must occupy DISJOINT bands. The note block is absolutely positioned against
    // the page bottom and grows upward, while the content area spans the whole text height — so
    // nothing but the layout loop's arithmetic keeps them apart, and any disagreement between the
    // height the loop reserved and the height the notes actually render at draws body text and note
    // text on top of each other (observed on a 94-footnote document: ~134pt of superimposed,
    // illegible glyphs). Shrinking the content area to the space the notes actually left removes
    // the failure mode by construction — the worst case becomes a clean clip by the content area's
    // vertical overflow clip, which is obvious and recoverable rather than silent corruption.
    //
    // This runs AFTER the append on purpose: `getBoundingClientRect()` on a detached node is all
    // zeroes, so measuring while building the page silently did nothing.
    const notesEl = pageBox.querySelector<HTMLElement>(`.${this.cssPrefix}footnotes`);
    if (notesEl) {
      this.prepareFootnoteText(notesEl);
      const notesHeightPt = pxToPt(notesEl.getBoundingClientRect().height);
      if (notesHeightPt > 0) {
        contentArea.style.height = `${Math.max(0, contentAreaHeight - notesHeightPt)}pt`;
      }
    }

    // Word lets an oversized exact row paint through the bottom margin and even behind a
    // footer. The page box still clips at the paper edge; notes keep their disjoint body band.
    // So does a floating table whose place is above the body band.
    const tableAbove = contentArea.querySelector('[data-docx-table-in-margin]') !== null;
    if (tableAbove || (!notesEl || notesEl.getBoundingClientRect().height === 0)
      && Array.from(contentArea.querySelectorAll(`[${OVERSIZED_BLOCK_ATTRIBUTE}]`))
        .some(block => findOversizedExactRow(block))) {
      contentArea.style.overflowY = "visible";
      // Only the top opens for the table; the notes stay clear of the text.
      if (tableAbove) contentArea.style.clipPath = 'inset(-9999px -9999px 0)';
    }

    // Paint offsets must follow range fragmentation: positioned runs are deliberately excluded
    // from that structural algorithm, even though these offsets leave every line box unchanged.
    alignExactLineBaselines(contentArea);
    if (layer) alignExactLineBaselines(layer);
    // Note paragraphs keep their own exact spacing too (issue #1120); the band is bottom-anchored,
    // so only glyphs move within their unchanged line boxes.
    if (notesEl) alignExactLineBaselines(notesEl);
    const paper = pageBox.getBoundingClientRect();
    const header = pageBox.querySelector<HTMLElement>(`.${this.cssPrefix}header`);
    const footer = pageBox.querySelector<HTMLElement>(`.${this.cssPrefix}footer`);
    preserveExactLineInk(contentArea,
      Math.max(paper.top, header?.getBoundingClientRect().bottom ?? paper.top),
      Math.min(paper.bottom, footer?.getBoundingClientRect().top ?? paper.bottom,
        notesEl?.getBoundingClientRect().top ?? paper.bottom), paper, tableAbove);

    this.positionRaisedInlineTextBoxes(pageBox, contentArea, dims);

    return {
      pageNumber,
      sectionIndex,
      dimensions: dims,
      element: pageBox,
    };
  }
}

/**
 * Internal (shared with the ribbon, not public API).
 * Records the scroll offsets of `element` and of every box around it, across shadow roots and slots,
 * for the returned function to put back once its pages are replaced (issue #1863). Emptying the element
 * for the new HTML collapses it for the layout the engine forces, and the browser clamps each of those
 * offsets to the collapsed size. Put back at once (not smoothly) in the same task, before anything
 * paints, they fire no scroll event in the common case; an offset that was not clamped is left alone,
 * so a smooth scroll under way goes on. If the new pages are shorter or narrower, an offset stops at
 * their end.
 */
export function keepScrollOffsets(element: HTMLElement): () => void {
  const scrolled: Array<[Element, number, number]> = [];
  for (let box: Element | null = element; box;
    box = box.assignedSlot ?? box.parentElement ?? ((box.parentNode as ShadowRoot | null)?.host ?? null))
    if (box.scrollTop || box.scrollLeft) scrolled.push([box, box.scrollTop, box.scrollLeft]);
  return () => {
    for (const [box, top, left] of scrolled)
      if (box.scrollTop !== top || box.scrollLeft !== left) box.scrollTo({ top, left, behavior: "instant" });
  };
}

/**
 * Convenience function to paginate HTML content.
 *
 * @param html - HTML string with pagination metadata
 * @param container - Container element or ID where pages will be rendered
 * @param options - Pagination options
 * @returns PaginationResult
 *
 * @example
 * ```typescript
 * const html = await convertDocxToHtml(docx, { paginationMode: PaginationMode.Paginated });
 *
 * // Create a container for the paginated view
 * const container = document.getElementById('viewer');
 *
 * // Parse and paginate
 * container.innerHTML = html;
 * const staging = document.getElementById('pagination-staging');
 * const pageContainer = document.getElementById('pagination-container');
 *
 * const engine = new PaginationEngine(staging, pageContainer, { scale: 0.8 });
 * const result = engine.paginate();
 *
 * console.log(`Document has ${result.totalPages} pages`);
 * ```
 */
export function paginateHtml(
  html: string,
  container: HTMLElement | string,
  options: PaginationOptions = {}
): PaginationResult {
  const ownerDocument =
    typeof container === "string" ? globalThis.document : container.ownerDocument;
  const containerEl =
    typeof container === "string"
      ? (ownerDocument.getElementById(container) as HTMLElement)
      : container;

  if (!containerEl) {
    throw new Error("Container element not found");
  }

  const restoreScroll = keepScrollOffsets(containerEl);
  try {
    containerEl.innerHTML = html;

    // Find staging and page container
    const cssPrefix = options.cssPrefix ?? "page-";
    const staging = containerEl.querySelector<HTMLElement>("#pagination-staging") ||
      containerEl.querySelector<HTMLElement>(`.${cssPrefix}staging`);
    const pageContainer = containerEl.querySelector<HTMLElement>("#pagination-container") ||
      containerEl.querySelector<HTMLElement>(`.${cssPrefix}container`);

    if (!staging) {
      throw new Error(
        "Pagination staging element not found. Make sure the HTML was generated with PaginationMode.Paginated"
      );
    }

    if (!pageContainer) {
      throw new Error("Pagination container element not found");
    }

    // This convenience function is the read-only HTML viewer path. Keep the
    // lower-level engine conservative by default, while enabling paragraph
    // fragmentation here unless a caller deliberately opts out.
    const engine = new PaginationEngine(staging, pageContainer, {
      ...options,
      fragmentParagraphs: options.fragmentParagraphs ?? true,
      alignBaselinesToWord: options.alignBaselinesToWord ?? true,
      commentColumnPlacement: options.commentColumnPlacement ?? "outside",
    });
    return engine.paginate();
  } finally {
    restoreScroll();
  }
}
