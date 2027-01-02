/**
 * DocxEditor — a framework-agnostic, in-browser DOCX block editor.
 *
 * Architecture (see docs/architecture/ir_editor_feasibility.md, "Option B"):
 *   - model-of-record: a live DocxSession in WASM (lossless save);
 *   - rendering: WmlToHtmlConverter HTML (faithful) stamped with data-anchor;
 *   - editing: each block is contenteditable; on commit, the edit goes through
 *     DocxSession by anchor, then ONLY that block is re-rendered from the live
 *     session (session-attached RenderBlockHtml) and patched into the DOM.
 *
 * The IR/anchor system is the addressing spine; the live OOXML is the truth.
 * This is the pure-TypeScript core; a React wrapper can sit on top.
 *
 * MVP scope: per-block, commit-on-blur editing of paragraphs/headings. An edited
 * block's content is replaced from its plain text (inline formatting within an
 * edited block is not preserved — a documented MVP limit); UNTOUCHED blocks keep
 * full fidelity, and save() is lossless for them.
 */

import { DRAWING_HOST_ATTRIBUTE, HOSTS_PROMOTED_DRAWING_ATTRIBUTE, paginateHtml } from "./pagination.js";
import { applyUnroundedNormalLineHeights } from "./line-metrics.js";
import { resolveTabStops, tabbedParagraph, unresolvedTabs } from "./tab-stops.js";
import { reflowBesideDrawings } from "./wrapped-drawings.js";
import { DocumentViewport } from "./viewport.js";
import type { ColumnWidth } from "./viewport.js";
import { HeaderFooterRegion } from "./editor-headerfooter.js";
import { countedText, FieldTexts } from "./field-text.js";
import type { BandWhich } from "./editor-headerfooter.js";
import { CommentGutter, COMMENT_GUTTER_CSS } from "./editor-comments.js";
import type { CommentTarget } from "./editor-comments.js";
import {
  draggable,
  dropTargetForElements,
  monitorForElements,
} from "@atlaskit/pragmatic-drag-and-drop/element/adapter";
import { setCustomNativeDragPreview } from "@atlaskit/pragmatic-drag-and-drop/element/set-custom-native-drag-preview";
import { pointerOutsideOfPreview } from "@atlaskit/pragmatic-drag-and-drop/element/pointer-outside-of-preview";
import {
  autoScrollForElements,
  autoScrollWindowForElements,
} from "@atlaskit/pragmatic-drag-and-drop-auto-scroll/element";
import { ProjectionScopes, TrackedChangeMode } from "./types.js";
import { requireRevisionIdentitySupport } from "./session.js";
import type {
  CommentListEntry,
  EditErrorCode,
  EditResult,
  FormattingInspection,
  HeaderFooterKind,
  HyperlinkInfo,
  ImageInsertOptions,
  ImageOccurrence,
  ListFormat,
  NumberFormat,
  PageSetupOp,
  RevisionListEntry,
  RevisionIdentity,
  RevisionAuthorNameInfo,
  SectionInfo,
  StyleInfo,
  TableBorderSpec,
  TableOfContentsOptions,
} from "./types.js";
import { diffUnits, needsRemount, tokenOf, unidOf } from "./editor-reconcile.js";
import { imageOnlyDelta, patchImageAttributes } from "./editor-image-patch.js";
import type { RenderPlan, RenderUnit, UnitDiff } from "./editor-reconcile.js";

/** The subset of WASM bridge exports the editor needs (as exposed on `window.Docxodus`). */
export interface DocxEditorExports {
  DocxSessionBridge: {
    GetVersion?: (handle: number) => string;
    OpenSession: (bytes: Uint8Array, settingsJson: string) => number;
    CloseSession: (handle: number) => void;
    CreateBlankDocx: () => Uint8Array;
    Project: (handle: number) => string;
    ReplaceText: (handle: number, anchor: string, md: string) => string;
    ReplaceTextAtSpan: (
      handle: number,
      anchor: string,
      spanStart: number,
      spanLength: number,
      replace: string,
      deletedTextSide?: string,
    ) => string;
    /** `deletedTextSide`: "before" | "after" | "" — see `splitSideAt`; an engine older than issue #1958 ignores it. */
    SplitParagraph: (handle: number, anchor: string, offset: number, deletedTextSide?: string) => string;
    MergeParagraphs: (handle: number, first: string, second: string) => string;
    /** An anchor's live facts (`AnchorInfo` JSON); its visibleText checks a merge's join. */
    GetAnchorInfo?: (handle: number, anchorId: string) => string;
    DeleteBlock: (handle: number, anchor: string) => string;
    /** Delete the sibling blocks from `fromAnchor` up to (not including) `toAnchorExclusive`. */
    DeleteRange?: (handle: number, fromAnchor: string, toAnchorExclusive: string) => string;
    BeginTransaction?: (handle: number) => number;
    CommitTransaction?: (transactionHandle: number) => void;
    RollbackTransaction?: (transactionHandle: number) => void;
    MoveBlock?: (handle: number, sourceAnchor: string, targetAnchor: string, pos: string) => string;
    /** JSON `{anchorId, before, after}[]`: where a block may legally move, per side. Optional —
     *  without it the drag UI offers every block and lets the engine refuse, as it did before. */
    ValidMoveTargets?: (handle: number, sourceAnchor: string) => string;
    InsertHorizontalRule: (handle: number, anchor: string, pos: string, ruleJson: string) => string;
    InsertTable: (
      handle: number,
      anchor: string,
      pos: string,
      rows: number,
      cols: number,
      optionsJson: string,
    ) => string;
    InsertTableRow: (handle: number, cellAnchor: string, pos: string) => string;
    InsertTableColumn: (handle: number, cellAnchor: string, pos: string) => string;
    DeleteTableRow: (handle: number, cellAnchor: string) => string;
    DeleteTableColumn: (handle: number, cellAnchor: string) => string;
    ApplyFormat: (handle: number, anchor: string, spanJson: string, opJson: string) => string;
    SetParagraphStyle: (handle: number, anchor: string, styleId: string) => string;
    SetParagraphFormat: (handle: number, anchor: string, opJson: string) => string;
    ApplyListFormat: (handle: number, anchor: string, kind: string) => string;
    SetListLevel: (handle: number, anchor: string, delta: number) => string;
    GetListMembership: (handle: number, anchor: string) => string;
    RenderBlockHtml: (
      handle: number,
      anchorId: string,
      cssPrefix: string,
      fabricateClasses: boolean,
    ) => string;
    RenderBlockHtmlForReview?: (
      handle: number,
      anchorId: string,
      cssPrefix: string,
      fabricateClasses: boolean,
      renderTrackedChanges: boolean,
    ) => string;
    /** Session-attached full-document render (optional: older WASM bundles lack it). */
    RenderHtml?: (
      handle: number,
      cssPrefix: string,
      fabricateClasses: boolean,
      paginated: boolean,
      scale: number,
    ) => string;
    RenderHtmlForReview?: (
      handle: number,
      cssPrefix: string,
      fabricateClasses: boolean,
      paginated: boolean,
      scale: number,
      renderTrackedChanges: boolean,
    ) => string;
    Save: (handle: number) => Uint8Array;
    /** Save keeping the projector's Unid bookkeeping — remount only, never a user download.
     *  Optional so a bridge predating it still satisfies this type. */
    SaveWithAnchorIds?: (handle: number) => Uint8Array;
    Undo: (handle: number) => boolean;
    Redo: (handle: number) => boolean;
    /** Header/footer region: the section a body anchor belongs to (kind → part mapping). */
    GetSectionInfo: (handle: number, anchorId: string) => string;
    SetHeaderText: (handle: number, anchor: string, kind: string, markdown: string) => string;
    SetFooterText: (handle: number, anchor: string, kind: string, markdown: string) => string;
    InsertPageNumberField: (handle: number, anchor: string, field: string, format: string) => string;
    EnsureHeaderFooterVisible: (handle: number, anchor: string, kind: string) => string;
    SetPageNumbering: (handle: number, anchor: string, opJson: string) => string;
    ClearPageNumbering: (handle: number, anchor: string) => string;
    /** Note authoring (optional: older WASM bundles predate it). */
    InsertFootnote?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      markdown: string,
    ) => string;
    InsertEndnote?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      markdown: string,
    ) => string;
    /** Native comment authoring (optional: older WASM bundles predate it; issue #580). */
    AddComment?: (
      handle: number,
      anchor: string,
      spanJson: string,
      author: string,
      initials: string,
      date: string,
      markdown: string,
    ) => string;
    SetCommentResolved?: (handle: number, commentAnchor: string, resolved: boolean) => string;
    ListComments?: (handle: number) => string;
    AddCommentReply?: (
      handle: number,
      parentCommentAnchor: string,
      author: string,
      initials: string,
      date: string,
      markdown: string,
    ) => string;
    UpdateComment?: (handle: number, commentAnchor: string, markdown: string) => string;
    RemoveComment?: (handle: number, commentAnchor: string) => string;
    /** The editor's own render profile as one JSON object — the comment-aware twin of
     *  RenderHtml / RenderBlockHtml / RenderBlocksHtml (optional: older bundles lack it). */
    RenderEditorHtml?: (handle: number, optionsJson: string) => string;
    RenderEditorBlockHtml?: (handle: number, anchorId: string, optionsJson: string) => string;
    RenderEditorBlocksHtml?: (handle: number, anchorIdsJson: string, optionsJson: string) => string;
    RenderEditorChromeHtml?: (handle: number, optionsJson: string) => string;
    RenderEditorRangeHtml?: (handle: number, anchorIdsJson: string, optionsJson: string) => string;
    /** Review-mode controls (optional). */
    SetTrackedChanges?: (handle: number, mode: number) => void;
    SetRevisionAuthor?: (handle: number, author: string) => void;
    SetRevisionIdentities?: (handle: number, identitiesJson: string) => void;
    GetRevisionAuthorNameStatus?: (handle: number, author: string) => string;
    ListRevisions?: (handle: number) => string;
    AcceptRevision?: (handle: number, revisionId: string) => string;
    RejectRevision?: (handle: number, revisionId: string) => string;
    AcceptAllRevisions?: (handle: number) => string;
    RejectAllRevisions?: (handle: number) => string;
    /** Links, images, references (optional). */
    ListHyperlinks?: (handle: number, scopes: number) => string;
    AddHyperlink?: (
      handle: number,
      anchor: string,
      start: number,
      length: number,
      kind: string,
      target: string,
    ) => string;
    RemoveHyperlink?: (handle: number, hyperlinkId: string) => string;
    InsertImage?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      imageBase64: string,
      optionsJson: string,
    ) => string;
    /** JSON `ImageOccurrence[]`, and the removal of one; a picture an edit took out is removed by its id. */
    ListImages?: (handle: number, scopes: number) => string;
    RemoveImage?: (handle: number, imageId: string) => string;
    InsertTableOfContents?: (handle: number, anchor: string, pos: string, optionsJson: string) => string;
    /** Table cell structure and appearance (optional). */
    MergeCells?: (handle: number, cellAnchor: string, rowSpan: number, colSpan: number, content: string) => string;
    UnmergeCells?: (handle: number, cellAnchor: string) => string;
    SetTableBorders?: (handle: number, cellAnchor: string, specJson: string) => string;
    SetCellShading?: (handle: number, cellAnchor: string, fill: string, scope: string) => string;
    SetRepeatHeaderRow?: (handle: number, cellAnchor: string, repeat: boolean) => string;
    /** Section page setup and header/footer flags (optional). */
    SetPageSetup?: (handle: number, anchor: string, opJson: string) => string;
    SetHeaderFooterKindEnabled?: (handle: number, anchor: string, kind: string, enabled: boolean) => string;
    /** Introspection (optional). */
    ListStyles?: (handle: number) => string;
    GetFormatting?: (handle: number, anchorId: string) => string;
    ReplaceTextRange?: (handle: number, anchor: string, find: string, replace: string, optionsJson: string) => string;
    /** Incremental-reconcile endpoints (optional: older WASM bundles predate them;
     *  the editor falls back to full remounts / full projections without them). */
    ListBlocks?: (handle: number) => string;
    ListRenderedBlocks?: (handle: number, renderTrackedChanges: boolean) => string;
    ListNotes?: (handle: number, endnotes: boolean) => string;
    ListAnchors?: (handle: number) => string;
    RenderBlocksHtml?: (
      handle: number,
      anchorIdsJson: string,
      cssPrefix: string,
      fabricateClasses: boolean,
    ) => string;
    RenderBlocksHtmlForReview?: (
      handle: number,
      anchorIdsJson: string,
      cssPrefix: string,
      fabricateClasses: boolean,
      renderTrackedChanges: boolean,
    ) => string;
  };
  DocumentConverter: {
    ConvertDocxToHtmlComplete: (...args: any[]) => string;
  };
}

export interface DocxEditorOptions {
  /** CSS class prefix for rendered HTML. Default "docx-". */
  cssPrefix?: string;
  /**
   * Fabricate CSS classes (vs inline styles). Default FALSE for the editor: a per-block
   * re-render must be self-contained, but fabricated class names are per-conversion and
   * have no matching stylesheet on the page, so re-rendered blocks would lose styling.
   * Inline styles keep every block's formatting intact on incremental re-render.
   */
  fabricateClasses?: boolean;
  /** Make paragraph/heading blocks editable. Default true. */
  editable?: boolean;
  /** Render block-flow pages (page boxes via pagination.ts) vs a continuous view. Default false. */
  paginated?: boolean;
  /** Author-pinned page render scale (1.0 = 100%). Default 1. */
  scale?: number;
  /**
   * How the continuous view sizes its text column. `"section"` (default) uses the width the
   * document's `w:sectPr` defines, so line breaking matches Word on every screen; `"fluid"`
   * lets the column follow the host, the pre-geometry behavior.
   */
  columnWidth?: ColumnWidth;
  /**
   * Zoom the page down to fit a host narrower than it, the way a word processor's
   * fit-to-width does, instead of letting it overflow. Default true.
   */
  fitToWidth?: boolean;
  /**
   * Render docked Header/Footer editing bands around the body flow. Default FALSE — with it off
   * the editor's DOM is unchanged, so existing consumers are unaffected. When on, the body flow
   * is wrapped in a `.docx-body-flow` element that becomes the edit root, keeping band blocks out
   * of the body's block list (which indexes remount focus).
   */
  headerFooter?: boolean;
  /** Enable the editor-owned block drag handle. Default false (the ribbon defaults it to true). */
  blockDrag?: boolean;
  /** How editor mutations are recorded. RenderInline enables native Word revisions. */
  trackedChanges?: TrackedChangeMode;
  /**
   * Whether the document's tracked revisions render inline (`ins`/`del`) or as if every change
   * were accepted, independently of how `trackedChanges` records edits. Unset, it follows
   * `trackedChanges`: shown under RenderInline, hidden otherwise.
   */
  showRevisions?: boolean;
  /** Author stamped on native Word revisions. Default "docxodus". */
  revisionAuthor?: string;
  /** Account identifiers for ownership; absent, null or empty retains display-name ownership. */
  revisionIdentities?: readonly RevisionIdentity[] | null;
  /**
   * Render comments Word-style: the commented range highlighted inline and each thread as a
   * bubble in a gutter beside the page. Default true. With it off the document renders without
   * comment markup at all (the pre-gutter behaviour).
   */
  comments?: boolean;
  /** Author stamped on comments posted from the gutter. Defaults to `revisionAuthor`. */
  commentAuthor?: string;
  /** Called after a block edit commits (with the affected anchor). */
  onEdit?: (info: { anchorId: string; unid: string }) => void;
  /**
   * Called when the engine rejects an edit. The editor has already put the affected block back
   * to the session's content, so the screen never shows text the document does not hold. When no
   * handler is set, the editor logs the rejection with `console.warn` instead.
   */
  onEditFailed?: (info: EditFailure) => void;
  /** Called after a successful block move. */
  onMove?: (info: { sourceAnchorId: string; destinationAnchorId: string }) => void;
  /** Called when the caret enters or leaves a header/footer story (`null` = back in the body). */
  onStoryChange?: (which: BandWhich | null) => void;
  /** Called after every comment-gutter layout with thread counts and the active thread. */
  onCommentsChange?: (info: { threads: number; open: number; active: string | null }) => void;
}

/** Options for {@link DocxEditor.openAsync}: the mount's window size and a progress callback. */
export interface DocxEditorOpenAsyncOptions extends DocxEditorOptions {
  /**
   * Body units (top-level paragraphs and tables) mounted per task before yielding to the event
   * loop. Default 24 — on the reference 17-page document that is a ~50 ms task. A window is
   * extended past the size so it never ends inside a border box the renderer groups adjacent
   * paragraphs into.
   */
  windowSize?: number;
  /** Called after each window lands with the count of body units mounted so far. */
  onProgress?: (mounted: number, total: number) => void;
}

/**
 * Word's Page Setup, as {@link DocxEditor.setPageSetup} takes it — the session's own
 * {@link PageSetupOp} (all twips; omit = unchanged), so the two cannot drift.
 */
export type EditorPageSetup = PageSetupOp;

/** One hit from {@link DocxEditor.find}: a content-offset span inside an editable block. */
export interface EditorMatch {
  block: HTMLElement;
  start: number;
  length: number;
}

interface AnchorTargetLite {
  unid: string;
  kind: string;
  scope: string;
  textPreview?: string;
}

const EDITABLE_TAGS = new Set(["P", "H1", "H2", "H3", "H4", "H5", "H6"]);

const BLOCK_DRAG_TYPE = "docxodus-block";
const blockDragStyledDocuments = new WeakSet<Document>();

/** One-line description of a block, for the handle's label and the drag preview chip. */
function blockPreviewText(unit: HTMLElement): string {
  if (unit.tagName === "TABLE") return "Table";
  const text = (unit.textContent ?? "").trim().replace(/\s+/g, " ");
  return text.length > 48 ? `${text.slice(0, 48)}…` : text;
}

/**
 * A capture-time snapshot of one movable block's box, in viewport coordinates.
 *
 * Taken once per drag: nothing reflows while a drag is in flight, so re-measuring every block on
 * every `dragover` would buy nothing. Scrolling (including drag autoscroll) moves the whole flow
 * rigidly, which `dropZoneShift` corrects for with one subtraction.
 */
interface BlockDropZone {
  unit: HTMLElement;
  anchorId: string;
  /** Position in `dropZones`, so a neighbour is one index away — see `dropEdgeY`. */
  index: number;
  top: number;
  bottom: number;
  left: number;
  width: number;
  /** Own outer margin, read only for the first/last zone — see `dropEdgeY`. */
  marginBefore: number;
  marginAfter: number;
}

/** The floating handle's own box and its gap to the block, as `ensureBlockDragStyles` sizes it. */
const BLOCK_HANDLE_WIDTH = 26;
const BLOCK_HANDLE_HEIGHT = 28;
const BLOCK_HANDLE_GAP = 6;

/** `value` pulled into [`low`, `high`]; `low` wins when the range is narrower than the box. */
function clampToRange(value: number, low: number, high: number): number {
  return Math.max(low, Math.min(value, high));
}

function ensureBlockDragStyles(doc: Document): void {
  if (blockDragStyledDocuments.has(doc)) return;
  blockDragStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusBlockDrag = "true";
  style.textContent = `
.docx-block-handle {
  position: fixed; z-index: 2147483000; display: none; width: 26px; height: 28px;
  align-items: center; justify-content: center; padding: 0; border: 1px solid #d0d5dd;
  border-radius: 6px; background: #fff; color: #667085; box-shadow: 0 1px 3px rgba(16,24,40,.12);
  cursor: grab; font: 700 17px/1 system-ui, sans-serif; user-select: none; touch-action: none;
}
.docx-block-handle:hover, .docx-block-handle:focus-visible { color: #344054; border-color: #98a2b3; outline: none; }
.docx-block-handle[aria-pressed="true"] { color: #175cd3; border-color: #84adff; background: #eff8ff; }
.docx-block-handle.docx-block-dragging { cursor: grabbing; opacity: .35; }
/* The block being carried. Dimming it is the "a drag is happening" signal that survives the
   pointer being anywhere on screen — the drop line only says where, not what. */
.docx-block-drag-source { opacity: .38; transition: opacity 120ms ease-out; }
/* Positioned by transform so tracking the pointer costs no layout. Flipping display none→block
   restarts the fade — one cheap entry animation per appearance, none while it tracks. */
.docx-block-drop-indicator {
  position: fixed; top: 0; left: 0; z-index: 2147482999; display: none; height: 0;
  pointer-events: none; border-top: 2px solid #2e90fa;
  filter: drop-shadow(0 1px 2px rgba(46,144,250,.5));
  animation: docx-block-drop-in 110ms ease-out;
}
.docx-block-drop-indicator::before {
  content: ""; position: absolute; top: -5px; left: -2px; width: 8px; height: 8px;
  border-radius: 50%; background: #2e90fa;
}
@keyframes docx-block-drop-in { from { opacity: 0; } to { opacity: 1; } }
.docx-block-drag-preview {
  max-width: 320px; padding: 6px 10px; border: 1px solid #b2ddff; border-radius: 6px;
  background: #eff8ff; color: #175cd3; box-shadow: 0 6px 16px rgba(16,24,40,.18);
  font: 500 13px/1.35 system-ui, sans-serif; white-space: nowrap; overflow: hidden;
  text-overflow: ellipsis;
}
.docx-block-move-menu {
  position: fixed; z-index: 2147483001; display: none; min-width: 150px; padding: 5px;
  border: 1px solid #d0d5dd; border-radius: 8px; background: #fff;
  box-shadow: 0 8px 24px rgba(16,24,40,.18); font: 13px/1.35 system-ui, sans-serif;
}
.docx-block-move-menu button { display: block; width: 100%; padding: 7px 9px; border: 0; border-radius: 5px; background: transparent; color: #344054; text-align: left; }
.docx-block-move-menu button:hover, .docx-block-move-menu button:focus-visible { background: #f2f4f7; outline: none; }
.docx-block-move-menu button:disabled { color: #98a2b3; background: transparent; }
.docx-block-move-flash { animation: docx-block-move-flash 800ms ease-out; }
@keyframes docx-block-move-flash { from { box-shadow: 0 0 0 3px rgba(46,144,250,.55); } to { box-shadow: none; } }
.docx-block-live-region { position: fixed; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
`;
  (doc.head ?? doc.documentElement).appendChild(style);
}

/**
 * Let the event loop run — input, rendering, and any other task — before the next window
 * of a mount. `scheduler.yield` where the browser has it (it keeps the continuation ahead of
 * other tasks), otherwise a frame followed by a macrotask.
 */
/**
 * Give the page a turn between mount windows: a frame, so a paint and any input handling
 * happen, then a macrotask, so the host's own timers run too. `scheduler.yield()` is not used
 * on purpose — its continuation is scheduled ahead of timer tasks, so a progress spinner or a
 * poll the host drives with `setInterval` would not tick until the whole mount was done.
 */
/** The anchor of the empty paragraphs a chrome render leaves where body content was
 *  (`HtmlConversionOps.ChromeCarrierAnchor`); a windowed mount removes them before it fills
 *  the sections. */
const CHROME_CARRIER_ANCHOR = "chrome-carrier";

function yieldToEventLoop(): Promise<void> {
  return new Promise((resolve) => {
    const settle = (): void => { setTimeout(resolve, 0); };
    if (typeof requestAnimationFrame === "function") requestAnimationFrame(settle);
    else settle();
  });
}

function trackedChangeWireName(mode: TrackedChangeMode): "accept" | "render_inline" | "strip_deletions" {
  if (mode === TrackedChangeMode.RenderInline) return "render_inline";
  if (mode === TrackedChangeMode.StripDeletions) return "strip_deletions";
  return "accept";
}

// ─── M1: inline HTML → markdown (preserve formatting on edit) ───────────────

interface InlineSeg {
  text: string;
  bold: boolean;
  italic: boolean;
  href: string | null;
}

function fontWeightIsBold(w: string): boolean {
  if (w === "bold" || w === "bolder") return true;
  const n = parseInt(w, 10);
  return !Number.isNaN(n) && n >= 600;
}

function escapeInlineMarkdown(text: string, outsideLink = false): string {
  // Escape the markdown the projector subset is sensitive to; keep it minimal. Outside a link, its brackets too: after a
  // link, the subset reads one as the link's address when it could close a bracket the address left open (#1933). Text in
  // a link is its own: the subset takes it as written.
  return text.replace(outsideLink ? /([\\`*_[\]()])/g : /([\\`*_[\]])/g, "\\$1");
}

/**
 * Escape block-construct markers at the start of every line of the assembled
 * payload (#571). The projector escapes literal markers on the way out
 * (`\#\# x`) and the parser unescapes `\X` generically, so this is the
 * serializer's half of that contract: a typed leading `## `, `> `, `- `,
 * `+ `, `1. `, or `|` must commit as literal text, not be consumed as a
 * heading/quote/list marker — and a list marker after a soft break must not
 * be split into a second block the session then discards. Line starts only:
 * the parser detects block constructs at line start, and `*` needs no rule
 * here because a literal `*` is already inline-escaped, so an unescaped
 * leading `*` can only be our own emphasis emission.
 */
function escapeLeadingBlockMarkers(md: string): string {
  return md
    .split("\n")
    .map((line) => {
      if (/^[#>|]/.test(line) || /^[-+] /.test(line)) return "\\" + line;
      if (/^\d+\. /.test(line)) return line.replace(".", "\\.");
      return line;
    })
    .join("\n");
}

function collectInlineSegments(node: Node, out: InlineSeg[]): void {
  node.childNodes.forEach((child) => {
    // Skip converter-generated chrome (list markers, note citation markers, note backrefs) —
    // it isn't part of the paragraph's content and must never be committed as text.
    if (isGeneratedChrome(child)) return;
    if (isField(child)) {
      // A field serializes as its cached result (the session's own text for it).
      const text = fieldText(child);
      if (text) out.push({ text, bold: false, italic: false, href: null });
      return;
    }
    const atom = atomText(child);
    if (atom !== null) {
      if (atom) out.push(styledSegment(atom, child.parentElement));
      return;
    }
    if (child.nodeType === 3 /* TEXT_NODE */) {
      // The direction mark that holds the caret on a line a Shift+Enter starts is the page's, not the paragraph's, wherever
      // text typed on that line put it (#1933).
      const raw = child.textContent ?? "";
      const mark = caretHolders.get(child as Text);
      const text = mark ? raw.replace(mark, "") : raw;
      if (!text) return;
      out.push(styledSegment(text, child.parentElement));
    } else if (child.nodeType === 1 /* ELEMENT_NODE */) {
      const el = child as HTMLElement;
      collectInlineSegments(el, out);
    }
  });
}

/** `text` with the bold, italic and link the page shows it in, inside `parent`. */
function styledSegment(text: string, parent: HTMLElement | null): InlineSeg {
  let bold = false;
  let italic = false;
  let href: string | null = null;
  if (parent && typeof getComputedStyle === "function") {
    const cs = getComputedStyle(parent);
    bold = fontWeightIsBold(cs.fontWeight);
    italic = cs.fontStyle === "italic" || cs.fontStyle === "oblique";
    // Only a paragraph that holds no link of the document's is serialized (`rewritesFromStart`, #1933): a link here is a
    // paste's, a drop's or a host's insertHTML. It is written only to a web or mail address, as the paste step reads it:
    // that step makes a link to the host page's own address with a fragment (a bookmark of the document, as the browser
    // writes one it copies) a link to the bookmark, and reports one to another address of its site
    // (`commitInsertedMarkup`, #1911).
    const written = parent.closest("a")?.getAttribute("href") ?? null;
    const target = written === null ? null : pastedLinkTarget(written, parent.ownerDocument);
    href = target?.kind === "external" ? target.target : null;
  }
  return { text, bold, italic, href };
}

/** Whether two link addresses name the same place, as a browser reads them: `a b` and `a%20b` are one. An address no URL
 *  parses (a bookmark's name) is compared as it is. */
function sameAddress(one: string | null | undefined, other: string | null | undefined): boolean {
  const read = (address: string): string => {
    try {
      return decodeURI(new URL(address).href);
    } catch {
      return address;
    }
  };
  return one != null && other != null && read(one) === read(other);
}

/**
 * Trim placeholder padding, retaining native tabs and line breaks in the session's text.
 */
const LEADING_SPACES = /^[^\S\t\n]+/;
const TRAILING_SPACES = /[^\S\t\n]+$/;
function trimSpaces(s: string): string {
  return s.replace(LEADING_SPACES, "").replace(TRAILING_SPACES, "");
}

function segToMarkdown(seg: InlineSeg): string {
  // A <br> segment is a hard line break → the canonical GFM "  \n", which the
  // DocxSession markdown parser turns into a real w:br (Word's intra-paragraph
  // line break) instead of a literal newline in w:t.
  if (seg.text === "\n") return "  \n";
  let md = escapeInlineMarkdown(seg.text, !seg.href).replace(/[ \t]*\n/g, "  \n");
  if (/\S/.test(seg.text)) {
    // Don't wrap pure whitespace — `** **` is not valid emphasis.
    if (seg.bold && seg.italic) md = `***${md}***`;
    else if (seg.bold) md = `**${md}**`;
    else if (seg.italic) md = `*${md}*`;
  }
  if (seg.href) md = `[${md}](${seg.href})`;
  return md;
}

/**
 * Serialize a block's inline content to the projector's markdown subset, preserving
 * bold / italic / links (emphasis detected via computed style). Used so an edit keeps
 * the block's formatting instead of flattening it to plain text. Formatting the markdown
 * subset cannot express (font size/color) is still dropped on an edited block.
 */
export function serializeInlineMarkdown(block: HTMLElement): string {
  const segs: InlineSeg[] = [];
  collectInlineSegments(block, segs);
  // Merge adjacent segments with identical formatting to avoid `**a****b**`.
  const merged: InlineSeg[] = [];
  for (const s of segs) {
    const prev = merged[merged.length - 1];
    if (
      prev &&
      prev.text !== "\n" &&
      s.text !== "\n" &&
      prev.bold === s.bold &&
      prev.italic === s.italic &&
      prev.href === s.href
    ) {
      prev.text += s.text;
    } else {
      merged.push({ ...s });
    }
  }
  // Leading whitespace is never content (a rendered empty paragraph carries a placeholder
  // space, and typing lands after it). Trailing whitespace usually is not either — the
  // browser's bogus trailing <br> serializes as a hard break — EXCEPT the single space a user
  // types before a page-number field goes in: "Page " + PAGE must not commit as "Page". The
  // engine writes it with xml:space="preserve"; `trimBounds` counts it the same way.
  trimEdgeSpaces(merged, keepsTrailingSpace(block));
  return escapeLeadingBlockMarkers(merged.map(segToMarkdown).join(""));
}

/**
 * Trim, in place, the spaces the text of `segs` starts and ends with (as far as a line break), and with `keep` end it in
 * one space. The text is trimmed, not its markdown, so emphasis keeps the spaces inside it (issue #1940): a bold empty
 * paragraph's placeholder space, which typed text lands after, is not saved as the bold text's first character; a space
 * before a line break stays in the emphasis it ends, where the markdown parser keeps it (it drops the plain spaces before a
 * break); and the space kept at the end takes the formatting of the text it ends.
 */
function trimEdgeSpaces(segs: InlineSeg[], keep: boolean): void {
  for (const seg of segs) if (seg.text === "\n" || (seg.text = seg.text.replace(LEADING_SPACES, ""))) break;
  for (const seg of [...segs].reverse()) if (seg.text === "\n" || (seg.text = seg.text.replace(TRAILING_SPACES, ""))) break;
  const last = segs[segs.length - 1];
  if (keep && last && last.text !== "\n") last.text += " ";
  else if (keep) segs.push({ text: " ", bold: false, italic: false, href: null });
}

/**
 * Whether a block's content text ends in a space the commit should keep: a plain or no-break
 * space (contenteditable turns a typed trailing space into U+00A0) after some non-whitespace
 * text. A whitespace-only block (the placeholder an empty paragraph renders as) keeps nothing.
 */
function keepsTrailingSpace(block: HTMLElement): boolean {
  const text = blockContentText(block);
  if (trimSpaces(text).length === 0) return false;
  // An ordinary trailing space can only have come from the document (the converter renders
  // it from a preserved w:t), so it is content. A trailing NBSP is ambiguous: the browser
  // writes one for a typed space, but the placeholder an empty paragraph renders as is one
  // too, and typing at the start of such a paragraph leaves it dangling at the end. Only the
  // typed one counts, which `wireBlock` records from the input event.
  if (/ $/.test(text)) return true;
  return /\u00a0$/.test(text) && block.dataset.typedTrailingSpace === "1";
}

/** `text` without the copies of `unit` it ends with. A scan, not a regular expression: one anchored only at the end tries
 *  again from every start, which takes long on text holding many copies. */
function trimTrailing(text: string, unit: string): string {
  let end = text.length;
  while (end >= unit.length && text.startsWith(unit, end - unit.length)) end -= unit.length;
  return text.slice(0, end);
}

/** Record whether the last input left a typed space at the end of the block \u2014 see
 *  {@link keepsTrailingSpace}. */
function noteTypedSpace(block: HTMLElement, event: Event): void {
  const input = event as InputEvent;
  const typedSpace =
    input.inputType === "insertText" && typeof input.data === "string" && /[ \u00a0]$/.test(input.data);
  const atEnd = typedSpace && caretOffsetIn(block) === blockContentText(block).length;
  if (atEnd) block.dataset.typedTrailingSpace = "1";
  else delete block.dataset.typedTrailingSpace;
}

// ─── M2: structural editing (split / merge) ─────────────────────────────────

interface AnchorRef {
  id: string;
  kind: string;
  scope: string;
  unid: string;
}

/**
 * An `EditResult` as the editor reads it straight off the bridge. It is derived from the public
 * type the typed session wrapper (`session.ts`) returns, so a change to the wire shape surfaces
 * in both at compile time; the lists are optional because a malformed reply may omit them.
 */
type EditResultLite = Pick<EditResult, "success">
  & Partial<Pick<EditResult, "created" | "removed" | "modified" | "error">>;

/** What {@link DocxEditorOptions.onEditFailed} receives when the engine rejects an edit. */
export interface EditFailure {
  /** The engine's error code, when it sent one. */
  code?: EditErrorCode;
  /** The engine's error message. */
  message: string;
  /** The anchor the engine named in its error, else the block being edited, when there is one. */
  anchorId: string | null;
}

interface DomSelectionPoint {
  node: Node;
  offset: number;
}

interface CrossBlockSelectionBookmark {
  startUnid: string;
  startOffset: number;
  endUnid: string;
  endOffset: number;
}

interface CrossBlockDragSelection {
  anchor: DomSelectionPoint;
  origin: HTMLElement;
  crossedBlockBoundary: boolean;
  focus: DomSelectionPoint | null;
  frame: number | null;
}

/** True if `block` renders as a list item (has a generated marker as its first child). */
function isListBlock(block: HTMLElement): boolean {
  return !!listMarkerOf(block);
}

/** A list item's number: the marker the converter opens the block with, or, with tracked changes shown inline, the one
 *  inside the chrome of the tracked insertion or deletion of the item's paragraph mark, as a new item made with Enter
 *  shows it (#1940). Null for a block that is no list item. */
function listMarkerOf(block: Element): HTMLElement | null {
  return block.querySelector<HTMLElement>(":scope > [data-list-marker], :scope > ins > [data-list-marker], :scope > del > [data-list-marker]");
}

/** The children of list item `block` that draw its number and the tab after it, in order: the marker the converter opens
 *  the block with, or, with tracked changes shown inline, each tracked insertion or deletion of the item's paragraph mark
 *  that holds a piece of it, as the number and its tab of a new item made with Enter (#1940, #1961). Empty for a block
 *  that is no list item. */
function listNumberParts(block: Element): HTMLElement[] {
  const marker = listMarkerOf(block);
  const parts: HTMLElement[] = [];
  for (let part = marker && marker.parentElement !== block ? marker.parentElement : marker; part; part = part.nextElementSibling as HTMLElement | null) {
    if (part.hasAttribute("data-editor-list-separator")) break;
    if (!part.matches("[data-list-marker]") && !(part.matches("ins, del") && part.children.length > 0
      && Array.from(part.children).every((child) => child.matches("[data-list-marker]")))) break;
    parts.push(part);
  }
  return parts;
}

/**
 * The converter's tab box must stay text-empty because any child changes its inline baseline.
 * Editable list items still need a textContent separator between generated marker chrome and an
 * empty body so typing produces "2. BB", not "2.BB". Keep that editor-only separator hidden and
 * generated, outside the converter-owned marker wrapper.
 */
function ensureListMarkerSeparator(block: HTMLElement): void {
  // After every piece of the number: a tracked item's number and its tab are in tracked changes of their own (#1961),
  // which hold no caret either, as the number's own marker holds none: else the browser put the caret, and the text typed
  // into a new item, before them.
  const parts = listNumberParts(block);
  for (const part of parts) part.setAttribute("contenteditable", "false");
  const marker = parts.pop();
  if (!marker) return;
  const next = marker.nextElementSibling as HTMLElement | null;
  if (next?.hasAttribute("data-editor-list-separator")) return;

  const separator = block.ownerDocument.createElement("span");
  separator.setAttribute("data-editor-list-separator", "");
  separator.setAttribute("data-list-marker", "true");
  separator.setAttribute("aria-hidden", "true");
  separator.style.display = "none";
  separator.textContent = " ";
  marker.after(separator);
}

/**
 * Inline chrome the CONVERTER generates that is not part of a paragraph's run text: list
 * number/bullet markers, footnote/endnote citation markers
 * (`<a class="footnote-ref"><sup>1</sup></a>`), the paginated notes' own numbers, and the note
 * backrefs (`↩`).
 *
 * The session's run text contains none of it. A citation is a zero-width
 * `w:footnoteReference` — the displayed number is computed by the renderer from document order —
 * so every character of chrome the editor fails to exclude shifts its content-offset space away
 * from the session's. Each omission has its own failure mode: excluded from offsets but not from
 * serialization and the display number gets COMMITTED as literal text (destroying the citation
 * run); left editable and the user can delete a marker outright, orphaning the note.
 */
/**
 * The paginated view's note numbers open their note's first paragraph, as Word's reference mark
 * run does (issue #1130); the session holds that mark as a zero-width w:footnoteRef/w:endnoteRef.
 */
const NOTE_NUMBER_SELECTOR = ".footnote-number, .endnote-number";

/**
 * A tracked deletion rendered inline (`<del>`) and the pilcrow shown for a deleted paragraph mark
 * are not run text either: the session reads only live `w:t`, so counting them put every offset to
 * their right past the session's (issue #1278). A move source (`<del class="rev-move-from">`) is
 * removed text too. One directly in the paragraph makes the block read-only (see `wireBlock`); the
 * session leaves one nested in a hyperlink or other inline container out of its text whether its
 * runs hold `w:t`, as Word writes it, or `w:delText` (issue #1282), so the editor does as well.
 */
const RENDERED_TEXT_DELETION_SELECTOR = 'del[class*="-del"], del[class*="move-from"]';
/** A note citation as the page draws it: the number of a footnote or an endnote. */
const NOTE_CITATION_SELECTOR = "a.footnote-ref, a.endnote-ref";
/** The pilcrow the renderer draws at the end of a paragraph whose mark is a pending deletion. */
const DELETED_PARAGRAPH_MARK_SELECTOR = 'span[class*="para-mark-del"]';
const RENDERED_DELETION_SELECTOR = RENDERED_TEXT_DELETION_SELECTOR + ", " + DELETED_PARAGRAPH_MARK_SELECTOR;

/** A text box drawn in a paragraph. Its paragraphs are stories of their own, each with an anchor of its own, so the
 *  paragraph's text does not count theirs: every offset past a text box was off by its text, and text typed after one
 *  was refused (#1961). Find reaches them through their own anchors (`textBoxStories`). */
const TEXT_BOX_SELECTOR = "[data-docx-textbox]";

const GENERATED_CHROME_SELECTOR =
  '[data-list-marker], a.footnote-ref, a.endnote-ref, a[class$="-backref"], a.comment-marker, '
  + NOTE_NUMBER_SELECTOR + ", " + RENDERED_DELETION_SELECTOR + ", " + TEXT_BOX_SELECTOR;

/** The paragraphs of the text boxes drawn in `block` (`TEXT_BOX_SELECTOR`). */
function textBoxStories(block: HTMLElement): HTMLElement[] {
  return Array.from(block.querySelectorAll<HTMLElement>(`${TEXT_BOX_SELECTOR} [data-anchor]`));
}

/** Whether `block` is a text box's paragraph (`textBoxStories`), not a block of its own. */
function isTextBoxStory(block: HTMLElement): boolean {
  return !!block.parentElement?.closest(TEXT_BOX_SELECTOR);
}

/** The text nodes of text box paragraph `story`, in order, but those of the page's chrome in it, as a note citation. */
function storyTextNodes(story: HTMLElement): Text[] {
  const nodes: Text[] = [];
  const walker = story.ownerDocument.createTreeWalker(story, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    let el = node.parentElement;
    while (el && el !== story && !isGeneratedChrome(el)) el = el.parentElement;
    if (el === story) nodes.push(node as Text);
  }
  return nodes;
}

/** A range over characters [start, start + length) of text box paragraph `story`'s text (`storyTextNodes`). */
function storyRange(story: HTMLElement, start: number, length: number): Range | null {
  const range = story.ownerDocument.createRange();
  let at = 0;
  let started = false;
  for (const node of storyTextNodes(story)) {
    const n = node.data.length;
    if (!started && start <= at + n) { range.setStart(node, start - at); started = true; }
    if (started && start + length <= at + n) { range.setEnd(node, start + length - at); return range; }
    at += n;
  }
  return null;
}

function isGeneratedChrome(node: Node | null | undefined): boolean {
  return node?.nodeType === 1 && !!(node as Element).matches?.(GENERATED_CHROME_SELECTOR);
}

/**
 * A paginated note's number is chrome inside an editable paragraph, and the browser deletes a
 * non-editable island as a unit when a caret deletion reaches it: Backspace just after it, Delete
 * just before it, a word deletion that spans it. Nothing in the session re-creates the number (it
 * is the renderer's, not run text), so refuse those deletions, as Word refuses to backspace over a
 * reference mark. A deletion that replaces a selection is allowed; the repaint that commits it
 * restores the number (see `DocxEditor.replaceNode`). A rendered deletion is not removed either
 * (the session already holds it as deleted, so that would only drop it from view); as in Word, a
 * character Backspace or Delete steps over it and removes the live character beyond it instead,
 * where that is safe (see `deleteLiveCharacterBeyond`). A word or line deletion that reaches one
 * is refused.
 */
function guardChromeDeletion(block: HTMLElement, ev: InputEvent): void {
  if (!ev.inputType.startsWith("delete")) return;
  const islands = block.querySelectorAll(NOTE_NUMBER_SELECTOR + ", " + RENDERED_DELETION_SELECTOR);
  if (islands.length === 0) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (selection && !selection.isCollapsed) return;
  const targets = typeof ev.getTargetRanges === "function" ? ev.getTargetRanges() : [];
  for (const target of targets) {
    const range = block.ownerDocument.createRange();
    range.setStart(target.startContainer, target.startOffset);
    range.setEnd(target.endContainer, target.endOffset);
    const reached = Array.from(islands).filter((island) => range.intersectsNode(island));
    if (reached.length > 0) {
      ev.preventDefault();
      if (!reached.some((island) => island.matches(NOTE_NUMBER_SELECTOR))) {
        deleteLiveCharacterBeyond(block, ev.inputType);
      }
      return;
    }
  }
}

/**
 * Content that is not plain text and not chrome either (a tab is one character of the content
 * offsets, the rest take none): stepping over a deletion must not also cross one of these to
 * reach a character on its far side.
 */
const STEP_BLOCKER_SELECTOR =
  'br, img, svg, picture, canvas, video, object, [data-docx-tab], [data-field], [contenteditable="false"]';

/** Embedded media: a picture or drawing. Unlike a tab, field or line break it takes no offset in the
 *  block's text, so a check on the text beside the caret cannot see one. */
const EMBEDDED_OBJECT_SELECTOR = "img, svg, picture, canvas, video, object";

/** True when embedded media lies before (`"before"`) or after (`"after"`) the caret in `block`.
 *  Backspace and Delete join paragraphs only at the edge of the block's text; beside a picture
 *  they must delete it, as the browser does, not join and leave it behind. */
function objectBesideCaret(block: HTMLElement, side: "before" | "after"): boolean {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection || selection.rangeCount === 0) return false;
  const caret = selection.getRangeAt(0);
  return Array.from(block.querySelectorAll(EMBEDDED_OBJECT_SELECTOR)).some((object) => {
    if (isInMarker(object)) return false;
    // -1: the object starts before the caret; 0 or 1: at it, or after it.
    const order = caret.comparePoint(object, 0);
    return side === "after" ? order >= 0 : order < 0;
  });
}

/**
 * Remove the live character before (Backspace) or after (Delete) the collapsed caret, measured in
 * content offsets, which rendered deletions do not occupy, so the step skips over them. Only a
 * single-character deletion is stepped, and only across chrome: when a line break, tab, image,
 * field or note citation (see `citationBesideCaret`) also lies between the caret and that
 * character, or there is no character beyond the deletion, nothing is removed. The caret stays where the removed character was.
 */
function deleteLiveCharacterBeyond(block: HTMLElement, inputType: string): void {
  const backward = inputType === "deleteContentBackward";
  if (!backward && inputType !== "deleteContentForward") return;
  const caret = caretOffsetIn(block);
  if (caret === null) return;
  const end = backward ? caret : caret + 1;
  if (end < 1 || end > blockContentText(block).length) return;
  // contentPositionIn resolves an offset to the earliest text node reaching it, so the
  // character just before `end` is the one before this position in this node.
  const { node, offset } = contentPositionIn(block, end);
  if (node.nodeType !== 3 /* TEXT_NODE */ || offset < 1) return;
  const text = node.textContent ?? "";
  let from = offset - 1;
  let to = offset;
  if (/[\uDC00-\uDFFF]/.test(text[from]) && /[\uD800-\uDBFF]/.test(text[from - 1] ?? "")) from--;
  else if (/[\uD800-\uDBFF]/.test(text[from]) && /[\uDC00-\uDFFF]/.test(text[to] ?? "")) to++;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection || selection.rangeCount === 0) return;
  const at = selection.getRangeAt(0);
  const gap = block.ownerDocument.createRange();
  if (backward) {
    gap.setStart(node, to);
    gap.setEnd(at.startContainer, at.startOffset);
  } else {
    gap.setStart(at.startContainer, at.startOffset);
    gap.setEnd(node, from);
  }
  const between = gap.cloneContents();
  if (between.querySelector("a.footnote-ref, a.endnote-ref")) return;
  between.querySelectorAll(GENERATED_CHROME_SELECTOR).forEach((chrome) => chrome.remove());
  if (between.querySelector(STEP_BLOCKER_SELECTOR)) return;
  editStarts.set(block, contentOffsetOf(block, node, from));
  node.textContent = text.slice(0, from) + text.slice(to);
  selection.collapse(node, from);
  block.dispatchEvent(new InputEvent("input", { inputType, bubbles: true, composed: true }));
}

/** Whether the character of `block` just after (`forward`) or just before the collapsed `caret` is a direction mark. */
function markBesideCaret(block: HTMLElement, caret: Range, forward: boolean): boolean {
  const side = block.ownerDocument.createRange();
  side.selectNodeContents(block);
  if (forward) side.setStart(caret.startContainer, caret.startOffset);
  else side.setEnd(caret.startContainer, caret.startOffset);
  const text = side.toString();
  return BIDI_MARK_RE.test(forward ? text.slice(0, 1) : text.slice(-1));
}

/** Move the collapsed caret of `selection` past the direction marks next to it in `direction` (see `modify`), up to the
 *  first step that would cross anything else, or leave `block`. Whether it moved. */
function stepPastDirectionMarks(block: HTMLElement, selection: Selection, direction: "forward" | "backward" | "left" | "right"):
  boolean {
  const crossed = block.ownerDocument.createRange();
  let moved = false;
  for (let steps = 0; steps < 8; steps++) {
    const before = selection.getRangeAt(0).cloneRange();
    selection.modify("move", direction, "character");
    const after = selection.rangeCount ? selection.getRangeAt(0) : null;
    const order = after && block.contains(after.startContainer) ? before.compareBoundaryPoints(Range.START_TO_START, after) : 0;
    if (order !== 0) {
      crossed.setStart(order < 0 ? before.startContainer : after!.startContainer, order < 0 ? before.startOffset : after!.startOffset);
      crossed.setEnd(order < 0 ? after!.startContainer : before.startContainer, order < 0 ? after!.startOffset : before.startOffset);
    }
    if (order === 0 || stripBidi(crossed.toString()) || crossed.cloneContents().querySelector(STEP_BLOCKER_SELECTOR)) {
      selection.removeAllRanges();
      selection.addRange(before);
      return moved;
    }
    moved = true;
  }
  return moved;
}

/** An arrow key moves the caret as the browser moves it, but past the direction marks it crosses on the way: they show as
 *  nothing (the converter writes them, and one holds the caret on the line a Shift+Enter starts before a field atom or a
 *  shown deletion), so with a mark next in the key's direction, the editor steps past the marks and then once more. A step
 *  that would leave the block is the browser's. */
function moveAcrossDirectionMarks(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  const start = selection.getRangeAt(0).cloneRange();
  const host = start.startContainer.nodeType === 1 ? start.startContainer as Element : start.startContainer.parentElement;
  const rtl = !!host && block.ownerDocument.defaultView!.getComputedStyle(host).direction === "rtl";
  const direction = ev.key === "ArrowRight" ? "right" : "left";
  if (!markBesideCaret(block, start, (ev.key === "ArrowRight") !== rtl) || !stepPastDirectionMarks(block, selection, direction)) return;
  selection.modify("move", direction, "character");
  const after = selection.rangeCount ? selection.getRangeAt(0) : null;
  if (after && block.contains(after.startContainer)) {
    ev.preventDefault();
    // A step into a tab's empty box or the box's layout wrapper, from the mark that holds the caret after the tab, is at
    // the tab's start: there, where text before it shows it, or the next step would only move the caret into that text
    // (#1928).
    const landed = after.startContainer.nodeType === 1 ? after.startContainer as Element : after.startContainer.parentElement;
    const inTab = !!landed && (!!landed.closest("[data-docx-tab]")
      || (landed.childElementCount === 1 && landed.firstElementChild!.hasAttribute("data-docx-tab")));
    const at = inTab ? caretOffsetIn(block) : null;
    if (at !== null) collapseAtContentOffset(block, selection, at);
    return;
  }
  selection.removeAllRanges();
  selection.addRange(start);
}

/** Backspace and Delete act on what lies beyond the direction marks next to the caret (see `moveAcrossDirectionMarks`):
 *  the caret steps past them first, and the key then takes the character, break or field there as it would without them. */
function deleteAcrossDirectionMarks(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "Backspace" && ev.key !== "Delete")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  const forward = ev.key === "Delete";
  if (markBesideCaret(block, selection.getRangeAt(0), forward)) stepPastDirectionMarks(block, selection, forward ? "forward" : "backward");
}

/** The text nodes the editor made to hold the caret on a line before content that holds no place for it, each with the
 *  direction mark that does (see `insertLineBreakAtCaret`). Text typed on that line joins the node, before the mark or
 *  after it. The mark stays in the page, which the browser's own typing and undo record (#1933); it is the page's, and a
 *  commit that serializes the paragraph leaves it out wherever it is, as a copy or a cut of it does
 *  (`withoutCaretHolderMarks`), where a mark the user entered stays. */
const caretHolders = new WeakMap<Text, string>();

/** Whether `el` holds a link it held at its last commit (`markCommitted`): one of the document's, not a paste's. A note
 *  citation's link to its note is the page's chrome, not a link of the document's (issue #1958). */
function holdsDocumentLink(el: HTMLElement): boolean {
  const kept = committedElements.get(el);
  return !!kept && Array.from(el.querySelectorAll("a[href]")).some((link) => kept.has(link) && !isGeneratedChrome(link));
}

/** Whether `range` holds the mark of a caret holder (see `caretHolders`). */
function holdsCaretHolderMark(range: Range): boolean {
  return textNodesIn(range).some((node) => {
    const mark = caretHolders.get(node);
    if (!mark) return false;
    const from = node === range.startContainer ? range.startOffset : 0;
    const to = node === range.endContainer ? range.endOffset : node.data.length;
    return node.data.slice(from, to).includes(mark);
  });
}

/** The text nodes `range` reaches, in document order, as `Range.cloneContents` copies them. */
function textNodesIn(range: Range): Text[] {
  const common = range.commonAncestorContainer;
  if (common.nodeType === 3) return [common as Text];
  const walker = (common.ownerDocument ?? document).createTreeWalker(common, NodeFilter.SHOW_TEXT,
    { acceptNode: (node) => range.intersectsNode(node) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT });
  const nodes: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) nodes.push(node as Text);
  return nodes;
}

/** Take the caret holders' marks out of `clone`, a copy of `range`'s contents (#1933): the page's own, never the text's. */
function withoutCaretHolderMarks(range: Range, clone: Node): void {
  const originals = textNodesIn(range);
  const walker = (clone.ownerDocument ?? document).createTreeWalker(clone, NodeFilter.SHOW_TEXT);
  const copies: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) copies.push(node as Text);
  if (copies.length !== originals.length) return;
  originals.forEach((original, at) => {
    const mark = caretHolders.get(original);
    if (mark) copies[at].data = copies[at].data.replace(mark, "");
  });
}

/** Where the edit being made to each block starts, in its text (see `restoreCaretHolder` and `noteEdit`). */
const editStarts = new WeakMap<HTMLElement, number>();

/** Note where an edit of `block` starts, before the browser makes it; not one another handler made instead. */
function noteEditStart(block: HTMLElement, ev: InputEvent): void {
  const target = !ev.defaultPrevented && typeof ev.getTargetRanges === "function" ? ev.getTargetRanges()[0] : undefined;
  if (target && block.contains(target.startContainer)) editStarts.set(block, contentOffsetOf(block, target.startContainer, target.startOffset));
  else editStarts.delete(block);
}

/** Each block's text after its last edit and, for each character of it, its place in the committed text, or -1 for one
 *  entered since. The texts before and after an edit are the same whichever of two equal words beside each other it took
 *  (issue #2037); this tells which stayed. */
const editedTexts = new WeakMap<HTMLElement, { text: string; places: number[] }>();

/** Bring `block`'s entry in `editedTexts` up to date with an edit just made, which starts at `start` where that is known, and
 *  return its places. The browser's own undo and redo say nothing of where they work, so after one (`history`) the entry is
 *  made anew from the texts. */
function noteEdit(block: HTMLElement, start?: number, history = false): number[] {
  const text = blockContentText(block);
  const committed = committedTexts.get(block) ?? "";
  const last = (!history && editedTexts.get(block)) || { text: committed, places: Array.from({ length: committed.length }, (_, i) => i) };
  const [head, tail] = wholeCharacters(last.text, text, ...sameEnds(last.text, text, start));
  const places = [...last.places.slice(0, head), ...new Array<number>(text.length - head - tail).fill(-1),
    ...last.places.slice(last.text.length - tail)];
  // Text that went and was entered again in the same place is the same text.
  for (let at = places.indexOf(-1); at >= 0; at = places.indexOf(-1, at)) {
    const start = at;
    while (places[at] === -1) at++;
    const from = (places[start - 1] ?? -1) + 1;
    if (text.slice(start, at) === committed.slice(from, places[at] ?? committed.length))
      for (let i = start; i < at; i++) places[i] = from + i - start;
  }
  editedTexts.set(block, { text, places });
  return places;
}

/** A deletion that leaves a line break right before content that holds no place for the caret (a field atom, a shown
 *  deletion, a note or comment mark) took the direction mark that held the caret there, or the text that did: the browser
 *  then puts the caret at the end of the line before, and text typed next lands before the break (issues #1912, #1914).
 *  A direction mark holds the caret after the break again, as Shift+Enter leaves it. */
function restoreCaretHolder(block: HTMLElement, ev: InputEvent): void {
  const start = editStarts.get(block);
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (start === undefined || !ev.inputType.startsWith("delete") || !selection?.isCollapsed || !selection.rangeCount) return;
  if (blockContentText(block)[start - 1] !== "\n") return;
  const { node, offset } = contentPositionIn(block, start);
  if (node.nodeType === 3) {
    // A mark still after the break holds the caret: it goes after it.
    const data = (node as Text).data;
    let past = offset;
    while (past < data.length && BIDI_MARK_RE.test(data[past])) past++;
    if (past > offset) {
      selection.collapse(node, past);
      return;
    }
  }
  holdCaretBeforeIsland(block, selection, node, offset);
}

/** The first node of `block` after (`node`, `offset`), past text that holds nothing but direction marks, or null. A link
 *  is looked into: what comes next is what it starts with, such as a tracked deletion (issue #1926). */
function nodeAfter(block: HTMLElement, node: Node, offset: number): Node | null {
  const tail = block.ownerDocument.createRange();
  tail.selectNodeContents(block);
  tail.setStart(node, offset);
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_ALL);
  for (let n: Node | null = walker.nextNode(); n; n = walker.nextNode()) {
    if (!tail.intersectsNode(n) || n.contains(node)) continue;
    if (n.nodeType === 3 && !stripBidi((n as Text).data.slice(n === tail.startContainer ? tail.startOffset : 0))) continue;
    if (n.nodeName === "A" && n.firstChild) continue;
    return n;
  }
  return null;
}

/** Put the caret at (`node`, `offset`) of `block` in a direction mark that holds it there, when what comes next is
 *  content that holds no place for the caret (a field atom, a shown deletion, a note or comment mark), with nothing
 *  editable before it. Chromium would put a caret right there elsewhere, and text typed next would land on the line
 *  before a break, before a tab just typed, or after the deletion (issues #1912, #1914, #1926, #1928). Returns whether
 *  it did. */
function holdCaretBeforeIsland(block: HTMLElement, selection: Selection, node: Node, offset: number): boolean {
  // What follows: nothing editable before an island.
  const next = nodeAfter(block, node, offset);
  const island = next?.nodeType === 1 ? next as Element : next?.parentElement ?? null;
  if (!island?.closest('[contenteditable="false"]') || !block.contains(island)) return false;
  if (node.nodeType === 3 && stripBidi((node as Text).data.slice(offset))) return false;
  // One already there holds it (the caret came back to it, before the mark or after it).
  for (const kept of node.nodeType === 1 ? [node.childNodes[offset], node.childNodes[offset - 1]] : []) {
    if (kept instanceof Text && caretHolders.has(kept)) {
      selection.collapse(kept, kept.length);
      return true;
    }
  }
  const rtl = block.ownerDocument.defaultView!.getComputedStyle(node.nodeType === 1 ? node as Element : node.parentElement!).direction === "rtl";
  const mark = rtl ? "\u200F" : "\u200E";
  const holder = block.ownerDocument.createTextNode(mark);
  caretHolders.set(holder, mark);
  if (node.nodeType === 3) (node as Text).splitText(offset).before(holder);
  else node.insertBefore(holder, node.childNodes[offset] ?? null);
  selection.collapse(holder, 1);
  return true;
}

/** Let the browser choose visual direction (including bidi), then cross a tab's empty layout
 *  wrapper if that step did not advance in the document's content text. */
function moveAcrossTab(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  const at = caretOffsetIn(block);
  if (!selection?.isCollapsed || !selection.rangeCount || at === null) return;
  const text = blockContentText(block);
  if (text[at] !== "\t" && text[at - 1] !== "\t") return;
  const before = selection.getRangeAt(0).cloneRange();
  selection.modify("move", ev.key === "ArrowRight" ? "right" : "left", "character");
  ev.preventDefault();
  const after = caretOffsetIn(block);
  if (after === null) return; // Native movement may leave this editing host.
  const order = before.compareBoundaryPoints(Range.START_TO_START, selection.getRangeAt(0));
  const source = before.startContainer.nodeType === 1 ? before.startContainer as Element : before.startContainer.parentElement!;
  const rtl = block.ownerDocument.defaultView!.getComputedStyle(source).direction === "rtl";
  const step = order < 0 ? 1 : order > 0 ? -1 : (ev.key === "ArrowRight") !== rtl ? 1 : -1;
  // The step crosses the tab and no more: past it, Chromium's step can take a field atom after it too.
  const crossed = after !== at + step && text[step > 0 ? at : at - 1] === "\t";
  collapseAtContentOffset(block, selection, crossed ? at + step : after);
}

/** Collapse `selection` at content offset `offset` of `block` so that typing lands there, also
 *  just after a tab, whose empty box Chromium would otherwise type before. */
function collapseAtContentOffset(block: HTMLElement, selection: Selection, offset: number): void {
  let { node, offset: at } = contentPositionIn(block, offset);
  // A DOM point after the empty tab still types before it in Chromium while inside the flex
  // wrapper. Lift an end boundary out of its trailing wrappers into the surrounding content.
  while (node !== block && node.nodeType === 1 && at === node.childNodes.length && node.parentNode) {
    at = Array.prototype.indexOf.call(node.parentNode.childNodes, node) + 1;
    node = node.parentNode;
  }
  // Right before content that holds no place for the caret, as a field atom or a shown deletion, a direction mark holds
  // it: Chromium would type before the tab (issue #1928).
  if (holdCaretBeforeIsland(block, selection, node, at)) return;
  // A terminal empty box has no native caret stop after it. The same unstamped BR Chromium
  // uses for an empty line supplies one; atomText excludes this placeholder from saved text.
  if (node === block && at === block.childNodes.length) block.append(block.ownerDocument.createElement("br"));
  selection.collapse(node, at);
}

/**
 * End moves the caret to its line's end as the browser does, and on across the tabs the browser stops before there (issue
 * #1940): the text before a tab is drawn in a layout wrapper with the tab's empty box, End does not leave the wrapper, and
 * the caret stayed before the tab, so text typed then went in before it, even with more text after the tab on that line.
 * While the caret stops right before a tab on its own line, it crosses the tab and the browser ends the line again from
 * there: the line's end is still the browser's own, also at a soft wrap, where the caret stays drawn at the end of the
 * line and not at the start of the next.
 */
function moveToLineEnd(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.key !== "End" || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  ev.preventDefault();
  selection.modify("move", "forward", "lineboundary");
  const text = blockContentText(block);
  // Each character's box, a field atom's own when the character is inside one; a tab's box is drawn with no height.
  const box = (offset: number) => contentRangeIn(block, offset, 1)?.getClientRects()[0] ?? fieldBox(block, offset, false);
  const sameLine = (a: DOMRect | null | undefined, b: DOMRect | null | undefined) => !!a && !!b
    && (a.top + a.bottom) / 2 >= b.top - 1 && (a.top + a.bottom) / 2 <= b.bottom + 1;
  for (let at = caretOffsetIn(block); at !== null && text[at] === "\t";) {
    // The tab is on the caret's line, the line of the character before the caret, unless the caret starts a line.
    if (at > 0 && text[at - 1] !== "\n" && !sameLine(box(at), box(at - 1))) break;
    collapseAtContentOffset(block, selection, at + 1);
    const crossed = selection.getRangeAt(0).cloneRange();
    selection.modify("move", "forward", "lineboundary");
    const next = caretOffsetIn(block);
    // Past a tab that ends the block there is no line end to go to, and the browser's step goes back before the tab.
    if (next === null || next <= at) {
      selection.removeAllRanges();
      selection.addRange(crossed);
      break;
    }
    at = next;
  }
}

/**
 * Backspace just after, or Delete just before, a rendered tab/break removes that atom, and so does a word
 * deletion (Ctrl+Backspace, Ctrl+Delete) that starts there: a tab is the whitespace between words.
 * The browser does not: the tab is an empty box inside the converter's tab-layout wrapper, and
 * Chromium moves the text after it into the wrapper instead, or, for Ctrl+Delete, deletes the word
 * BEFORE the caret, so the commit would move the tab or remove the wrong text. The tab is one
 * character of the session's text (issue #1387), so removing its box is exactly the edit the commit
 * then sends. Breaks need the same treatment: the converter's bidi mark after a BR can otherwise
 * consume Backspace while leaving the break in the document.
 */
function deleteAdjacentWhitespaceAtom(block: HTMLElement, ev: InputEvent): void {
  const backward = ev.inputType === "deleteContentBackward" || ev.inputType === "deleteWordBackward";
  const forward = ev.inputType === "deleteContentForward" || ev.inputType === "deleteWordForward";
  if (ev.defaultPrevented || (!backward && !forward)) return;
  if (!block.ownerDocument.defaultView?.getSelection()?.isCollapsed) return;
  // A note citation beside the caret takes the key (`deleteAdjacentFieldAtom`): the tab past it is not the key's.
  if (citationBesideCaret(block, backward)) return;
  const caret = caretOffsetIn(block);
  if (caret === null) return;
  const at = backward ? caret - 1 : caret;
  const text = blockContentText(block)[at];
  if (text !== "\t" && text !== "\n") return;
  const atom = Array.from(block.querySelectorAll<HTMLElement>(
    "[data-docx-tab], br, [data-page-break], [data-column-break]",
  )).find((box) => !isInMarker(box) && box.parentNode && atomText(box) === text
    && contentOffsetOf(block, box.parentNode, Array.prototype.indexOf.call(box.parentNode.childNodes, box)) === at);
  // With pre-wrap, Chromium writes a typed line break as an LF in the text. A direction mark beside it (one holds the
  // caret on the line a Shift+Enter starts before a field atom or a shown deletion) would take the key and leave the
  // break.
  const { node: lf, offset: past } = contentPositionIn(block, at + 1);
  const inText = !atom && text === "\n" && lf.nodeType === 3 && !isInMarker(lf) && lf.textContent?.[past - 1] === "\n";
  if (!atom && !inText) return;
  ev.preventDefault();
  editStarts.set(block, at);
  if (atom) atom.remove();
  else (lf as Text).deleteData(past - 1, 1);
  placeCaretAtOffset(block, at);
  block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/** The box a field atom occupies: the atom, or a link holding nothing else (a `w:hyperlink` around the field). */
function atomBox(block: HTMLElement, atom: HTMLElement): HTMLElement {
  const link = atom.parentElement?.closest<HTMLElement>("a[href]");
  if (!link || !block.contains(link) || link.textContent !== atom.textContent) return atom;
  // Text alone does not tell: another field showing nothing, or a picture, in the link is not the atom's to take.
  const other = Array.from(link.querySelectorAll(STEP_BLOCKER_SELECTOR)).some((e) => e !== atom && !atom.contains(e));
  return other ? atom : link;
}

/** A hidden code marker: what the code of a field shown as no atom holds that the session counts, a link's merged address
 *  (issue #1899). It shows nothing and is not deleted on its own: removed alone, it would take the address from the code. */
function isCodeMarker(field: Element): boolean {
  return (field as HTMLElement).dataset.field === "code";
}

/** The link in `block` whose field's code `marker` holds, or null: the anchor around it, also one the page shows with no
 *  target, as a link to a merged script address. */
function linkOfCode(block: HTMLElement, marker: HTMLElement): HTMLElement | null {
  const link = marker.parentElement?.closest<HTMLElement>("a");
  return link && block.contains(link) ? link : null;
}

/** Whether `content` shows anything: text, or content that is no text but shows (a tab, a picture, an atom), code markers
 *  aside. Generated chrome is not counted. */
function showsAnything(content: DocumentFragment): boolean {
  content.querySelectorAll(GENERATED_CHROME_SELECTOR + ', [data-field="code"]').forEach((node) => node.remove());
  return !!stripBidi(content.textContent ?? "") || !!content.querySelector(STEP_BLOCKER_SELECTOR);
}

/** Whether `content` shows nothing, not even a note citation or a comment marker, which `showsAnything` passes, as a
 *  link's result holds them, not its code: two code markers outside any link with such content between them are parts of
 *  one link's address. A tracked deletion can be in it: a part of the address deleted. */
function showsNothingAtAll(content: DocumentFragment): boolean {
  return !content.querySelector("a.footnote-ref, a.endnote-ref, a.comment-marker") && !showsAnything(content);
}

/** The links of `el` whose field's code its code markers hold, each as the pieces the page shows it in (`linkPieces`),
 *  with its markers in order and whether it showed text, as recorded at the block's last commit (`markCommitted`). */
const committedCodeLinks = new WeakMap<HTMLElement, [HTMLElement[], HTMLElement[], boolean][]>();

/** The pieces the page shows `link` of `el` in, in order. The converter splits a link around the anchor a note citation,
 *  a comment marker or a picture's own link in its text renders as, each piece a link to its target (issue #1878), and
 *  marks them `data-link-piece`, `first` and then `next`, so separate links to one target are not taken for one. */
function linkPieces(el: HTMLElement, link: HTMLElement): HTMLElement[] {
  const pieces = [link];
  if (link.dataset.linkPiece !== "first") return pieces;
  const anchors = Array.from(el.querySelectorAll<HTMLElement>("a"));
  for (const next of anchors.slice(anchors.indexOf(link) + 1)) {
    if (next.dataset.linkPiece === "first") break;
    if (next.dataset.linkPiece === "next") pieces.push(next);
  }
  return pieces;
}

/** The code markers `keepCodeMarkers` last dropped from a block, a list for each link whose shown text the edit took all
 *  of; the session can keep them (`keepAddressesTheSessionKept`). */
const droppedCodeMarkers = new WeakMap<HTMLElement, HTMLElement[][]>();

/** The content between `first` and `second`, a node after it. */
function contentBetween(first: Node, second: Node): DocumentFragment {
  const range = first.ownerDocument!.createRange();
  range.setStartAfter(first);
  range.setEndBefore(second);
  return range.cloneContents();
}

/** What `link` shows: whether it holds any text or content that shows, its code markers aside. */
function linkShows(link: HTMLElement): boolean {
  const content = link.ownerDocument.createRange();
  content.selectNodeContents(link);
  return showsAnything(content.cloneContents());
}

/**
 * Keep the code markers of a link that still shows text, whatever took them (issue #1899): removed alone, a marker takes
 * the link's merged address from its field's code. A key, a word or line deletion, a selection from before the link into
 * its display text or a drag can each take the hidden marker with the text beside it, so the markers a link lost are put
 * back at its start, in their order, before the edit is read. So are markers with text typed before or between them,
 * which shows in the link and so goes at the start of its display text. A link the page shows in pieces, split around a
 * note citation or a comment marker in its text (`linkPieces`), keeps them while any piece shows text, at the start of
 * its first piece left. A link whose shown text the edit took, all it had, or which the edit took itself, loses its
 * markers too, and the edit takes its address with its text: the session takes the field whole, as any link's, or keeps
 * the address with the field when the field stays, holding a citation or a tracked change the edit leaves. Markers the
 * session kept that way stand outside any link, together, text typed between them going after them; an edit taking some
 * of them drops the rest, and the session keeps the address again.
 */
function keepCodeMarkers(el: HTMLElement): void {
  const records = committedCodeLinks.get(el) ?? [];
  // Chromium can put an equal copy in a marker's place as it edits around it (issue #1887): the copy is the marker then,
  // and the original, put back too, would count the address twice. A copy is a marker the last commit did not record.
  const fields = committedFields.get(el) ?? [];
  const recorded = new Set(fields.map(([field]) => field));
  // A copy a link took at an earlier edit, still unrecorded, is that link's marker now, no other's to take.
  const held = new Set(records.flatMap(([, markers]) => markers));
  const copies = liveFields(el).filter((field) => isCodeMarker(field) && !recorded.has(field) && !held.has(field));
  const dropped: HTMLElement[][] = [];
  droppedCodeMarkers.set(el, dropped);
  for (const [pieces, markers, showed] of records) {
    markers.forEach((marker, i) => {
      const copy = el.contains(marker) ? -1 : copies.findIndex((other) => fieldKey(other) === fieldKey(marker));
      if (copy < 0) return;
      markers[i] = copies.splice(copy, 1)[0];
      // At the marker's recorded place, as the addresses put back are ordered (`keepAddressesTheSessionKept`).
      const entry = fields.find(([field]) => field === marker);
      if (entry) entry[0] = markers[i];
    });
    // Markers outside a link stay while the edit leaves them all, together: text typed between them goes after them, as
    // the session puts it after the address. Taken in part, the rest go with them.
    if (!pieces.length && markers.every((marker) => el.contains(marker))) {
      const apart = markers.some((marker, i) => i && showsAnything(contentBetween(markers[i - 1], marker)));
      if (apart) markers[0].after(...markers.slice(1));
      continue;
    }
    // (in the block, whether or not the page still holds it: a command over several blocks flushes one the page showed
    // again before it, as a whole story or with its pages laid out again, from the element it had)
    const live = pieces.filter((piece) => el.contains(piece));
    const link = live[0];
    if (link && (live.some(linkShows) || !showed)) {
      if (markers.every((marker) => link.contains(marker))) {
        const head = link.ownerDocument.createRange();
        head.setStart(link, 0);
        head.setEndAfter(markers[markers.length - 1]);
        if (!showsAnything(head.cloneContents())) continue;
      }
      for (const marker of markers) marker.remove();
      link.prepend(...markers);
    } else {
      for (const marker of markers) if (el.contains(marker)) marker.remove();
      for (const piece of live) if (!piece.textContent) piece.remove();
      dropped.push(markers);
    }
  }
}

/**
 * Backspace (`backward`), Enter or Delete with the caret beside a link's code markers, nothing between that shows, not
 * even a note citation, as a link before them can show, but a hidden comment marker can be, acts past
 * them (issue #1899), as at any link's edge: the markers show nothing, the browser would delete one as a character, and
 * a split between the address and the display text would cut the field, so Enter at the start of the display text
 * splits before the link. The caret moves on the key press, before the browser reads the selection for its deletion
 * (and its target ranges, which a tracked deletion beside the link is guarded by).
 */
function stepOverCodeMarkers(block: HTMLElement, backward: boolean): void {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.rangeCount || !selection.isCollapsed) return;
  const at = selection.getRangeAt(0);
  const passed = liveFields(block).filter(isCodeMarker).filter((marker) => {
    if ((at.comparePoint(marker, 0) < 0) !== backward) return false;
    const gap = block.ownerDocument.createRange();
    if (backward) gap.setStartAfter(marker), gap.setEnd(at.startContainer, at.startOffset);
    else gap.setStart(at.startContainer, at.startOffset), gap.setEndBefore(marker);
    const between = gap.cloneContents();
    return !between.querySelector("a.footnote-ref, a.endnote-ref") && !showsAnything(between);
  });
  if (passed.length === 0) return;
  const past = block.ownerDocument.createRange();
  if (backward) past.setStartBefore(passed[0]);
  else past.setStartAfter(passed[passed.length - 1]);
  collapseTo(block, past);
}

/** The links of `block` whose field's code its code markers hold, by offsets in its text: where their markers start
 *  (`from`) and end (`to`), and where the link ends, at the end of its last piece (`linkPieces`). */
function codeLinkSpans(block: HTMLElement): { from: number; to: number; end: number }[] {
  const links = new Set(liveFields(block).filter(isCodeMarker).map((marker) => linkOfCode(block, marker)));
  return Array.from(links).flatMap((link) => {
    if (!link) return [];
    const markers = liveFields(link).filter(isCodeMarker);
    const last = markers[markers.length - 1];
    const piece = linkPieces(block, link).pop()!;
    return [{ from: elementOffset(block, markers[0]), to: elementOffset(block, last) + stripBidi(fieldText(last)).length,
      end: elementOffset(block, piece) + blockContentText(piece).length }];
  });
}

/**
 * The parts of `[start, end)` of `block`'s text that an edit across blocks replaces: all of it but the code markers of a
 * link whose shown text is not all in it (issue #1899), which stay with the text the link keeps. Ascending; a part can be
 * empty, so what lies between two parts is always kept text.
 */
function partsOutsideKeptCode(block: HTMLElement, start: number, end: number): [number, number][] {
  const parts: [number, number][] = [[start, end]];
  for (const { from, to, end: linkEnd } of codeLinkSpans(block)) {
    if (to <= start || from >= end || (start <= from && end >= linkEnd)) continue;
    const [first, last] = [Math.max(start, from), Math.min(end, to)];
    const k = parts.findIndex(([a, b]) => a <= first && last <= b);
    if (k >= 0) parts.splice(k, 1, [parts[k][0], first], [last, parts[k][1]]);
  }
  return parts;
}

/** Where an edit of `[start, end)` of `block`'s text starts: at a link's code markers when it starts among them or just
 *  after them, at the start of the display text, and holds all the link shows (issue #1899), so the field goes whole, as
 *  when the edit starts before the link; else at `start`. */
function startTakingWholeLinks(block: HTMLElement, start: number, end: number): number {
  return codeLinkSpans(block).reduce((at, { from, to, end: linkEnd }) => (from < at && at <= to && end >= linkEnd ? from : at), start);
}

/**
 * Backspace just after, or Delete just before, a field atom takes that box and nothing else (issue #1886); beside a note
 * citation they do nothing, as beside a note's number (see `guardChromeDeletion`), for the session keeps the citation
 * (issue #1899). The browser's own deletion beside a non-editable box can take the boxes after it and the text beyond
 * them, even with the box alone selected, or, in a right-to-left paragraph, only the invisible direction mark the
 * converter writes beside a field: a citation between two links' code markers went with the second link and the rest of
 * the paragraph. So an atom's box goes as a tab's does (see `deleteAdjacentWhitespaceAtom`): removed, the caret where it
 * was. A citation's box taken from the page alone hid a citation the saved document holds, and the citations after it
 * then took the notes before theirs once another block was shown again, as `renumberNoteChrome` pairs the page's
 * citations with the session's notes in order.
 */
function deleteAdjacentFieldAtom(block: HTMLElement, ev: InputEvent): void {
  const backward = ev.inputType === "deleteContentBackward" || ev.inputType === "deleteWordBackward";
  const forward = ev.inputType === "deleteContentForward" || ev.inputType === "deleteWordForward";
  if (ev.defaultPrevented || (!backward && !forward)) return;
  const atom = fieldBesideCaret(block, backward);
  if (!atom) {
    if (citationBesideCaret(block, backward)) ev.preventDefault();
    return;
  }
  ev.preventDefault();
  const box = atomBox(block, atom);
  // The caret goes where the box was: an image beside it takes no offset, so an offset could put the caret past it.
  const where = block.ownerDocument.createRange();
  where.setStartBefore(box);
  editStarts.set(block, contentOffsetOf(block, where.startContainer, where.startOffset));
  box.remove();
  collapseTo(block, where);
  block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/** Put the caret at `range`'s start; the selection gets a copy, so `range` does not follow the caret. */
function collapseTo(block: HTMLElement, range: Range): void {
  const selection = block.ownerDocument.defaultView?.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range.cloneRange());
  selection?.collapseToStart();
}

/** The field atom just before (`backward`) or just after the collapsed caret, with nothing between them that shows or
 *  takes the key: an image beside an atom takes no offset, so the offsets alone would name the atom past it. */
function fieldBesideCaret(block: HTMLElement, backward: boolean): HTMLElement | undefined {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const caret = caretOffsetIn(block);
  if (!selection?.isCollapsed || !selection.rangeCount || caret === null) return undefined;
  const at = selection.getRangeAt(0);
  return liveFields(block).find((field) => {
    const from = elementOffset(block, field), n = stripBidi(fieldText(field)).length;
    if (n === 0 || (backward ? from + n !== caret : from !== caret)) return false;
    const box = atomBox(block, field), gap = block.ownerDocument.createRange();
    if (backward) {
      if (at.comparePoint(box, 0) >= 0) return false;
      gap.setStartAfter(box);
      gap.setEnd(at.startContainer, at.startOffset);
    } else {
      if (at.comparePoint(box, 0) < 0) return false;
      gap.setStart(at.startContainer, at.startOffset);
      gap.setEndBefore(box);
    }
    const between = gap.cloneContents();
    // A note's citation is chrome that shows: like an image, it stands between the caret and the atom.
    if (between.querySelector("a.footnote-ref, a.endnote-ref, " + NOTE_NUMBER_SELECTOR)) return false;
    between.querySelectorAll(GENERATED_CHROME_SELECTOR).forEach((chrome) => chrome.remove());
    return !stripBidi(between.textContent ?? "") && !between.querySelector(STEP_BLOCKER_SELECTOR);
  });
}

/** The note citation just before (`backward`) or just after the collapsed caret, nothing between them that shows: a
 *  comment marker, which the editor hides, is stepped over, as by `stepOverCodeMarkers`. */
function citationBesideCaret(block: HTMLElement, backward: boolean): HTMLElement | undefined {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return undefined;
  const at = selection.getRangeAt(0);
  return Array.from(block.querySelectorAll<HTMLElement>("a.footnote-ref, a.endnote-ref")).find((citation) => {
    if ((at.comparePoint(citation, 0) < 0) !== backward) return false;
    const gap = block.ownerDocument.createRange();
    if (backward) gap.setStartAfter(citation), gap.setEnd(at.startContainer, at.startOffset);
    else gap.setStart(at.startContainer, at.startOffset), gap.setEndBefore(citation);
    const between = gap.cloneContents();
    between.querySelectorAll("a.comment-marker").forEach((marker) => marker.remove());
    return !stripBidi(between.textContent ?? "") && !between.querySelector(STEP_BLOCKER_SELECTOR + ", " + GENERATED_CHROME_SELECTOR);
  });
}

/** A click inside a field atom puts the caret beside it, on the side clicked, and a double click selects it (issue
 *  #1886). With the caret inside the non-editable atom, typing went nowhere. */
function keepCaretBesideFields(ev: MouseEvent): void {
  const block = ev.currentTarget as HTMLElement;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.rangeCount) return;
  let atom = fieldOf(selection.anchorNode);
  while (atom?.parentElement?.closest("[data-field]")) atom = fieldOf(atom.parentElement);
  if (!atom || !block.contains(atom) || !atom.contains(selection.focusNode)) return;
  const box = atomBox(block, atom);
  if (ev.detail >= 2) {
    const range = block.ownerDocument.createRange();
    range.selectNode(box);
    selection.removeAllRanges();
    selection.addRange(range);
    return;
  }
  const rect = box.getBoundingClientRect();
  const rtl = block.ownerDocument.defaultView!.getComputedStyle(box).direction === "rtl";
  const after = (ev.clientX > rect.left + rect.width / 2) !== rtl;
  const parent = box.parentNode!;
  selection.collapse(parent, Array.prototype.indexOf.call(parent.childNodes, box) + (after ? 1 : 0));
}

/** Take a selection holding a field atom by script, each atom's whole box with it, and put the caret where the
 *  selection began, as `deleteAdjacentFieldAtom` takes an atom: what was taken and where, or null, changing nothing, when
 *  the selection is collapsed or holds no atom. */
function takeSelectionHoldingFields(block: HTMLElement): TakenSelection | null {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0).cloneRange() : null;
  // Only a selection within the block: one reaching other paragraphs is theirs too, and only this block commits.
  const boxes = range && !range.collapsed && block.contains(range.startContainer) && block.contains(range.endContainer)
    ? liveFields(block).filter((field) => range.intersectsNode(field)).map((field) => atomBox(block, field)) : [];
  if (!range || boxes.length === 0) return null;
  // An end inside an atom's box takes the whole box.
  for (const box of boxes) {
    if (box.contains(range.startContainer)) range.setStartBefore(box);
    if (box.contains(range.endContainer)) range.setEndAfter(box);
  }
  // Taking it cuts in two each element the selection starts or ends in below what holds both, a link among them: the
  // element ancestors of each end up to there, outermost first, unless the end is inside the other end's node.
  const cuts = (end: Node, other: Node): Element[] => {
    const elements: Element[] = [];
    for (let node: Node | null = end; !end.contains(other) && node && node !== range.commonAncestorContainer;
      node = node.parentNode) if (node.nodeType === 1) elements.unshift(node as Element);
    return elements;
  };
  const cut: [Element[], Element[]] = [cuts(range.startContainer, range.endContainer),
    cuts(range.endContainer, range.startContainer)];
  editStarts.set(block, contentOffsetOf(block, range.startContainer, range.startOffset));
  const taken = range.extractContents();
  // A link built around an atom goes with it.
  for (const box of boxes) if (box.isConnected && !box.textContent) box.remove();
  // The caret goes where the selection began, on its side of a shown deletion or an image there.
  collapseTo(block, range);
  return { taken, at: range, cut };
}

/** Delete what is selected within `block`, as the Delete key does, and leave the caret there, for a command that deletes
 *  by script. The browser's own deletion then fires no `beforeinput`, so what the editor does on one is done here: where
 *  the deletion starts is noted (see `restoreCaretHolder`), and a field goes with its whole box. The browser would also take a
 *  space beside a word selected by a double click; selecting the same text again by script stops that. */
function deleteSelectionIn(block: HTMLElement, selected: Range, inputType: string): void {
  editStarts.set(block, contentOffsetOf(block, selected.startContainer, selected.startOffset));
  if (takeSelectionHoldingFields(block)) {
    block.dispatchEvent(new InputEvent("input", { inputType, bubbles: true, composed: true }));
    return;
  }
  const { startContainer, startOffset, endContainer, endOffset } = selected;
  block.ownerDocument.defaultView?.getSelection()?.setBaseAndExtent(startContainer, startOffset, endContainer, endOffset);
  block.ownerDocument.execCommand("delete");
}

/** A selection `takeSelectionHoldingFields` took: its content, where it was, and the elements taking it cut in two where
 *  it started and where it ended, outermost first, each keeping its part outside the selection: their copies, holding
 *  the rest, go along the content's first and last edges. */
type TakenSelection = { taken: DocumentFragment; at: Range; cut: [Element[], Element[]] };

/**
 * ArrowRight over a link built around an atom stops inside the link, past the atom, where the page shows the caret just
 * after the link, and Shift+ArrowRight from there selects nothing but the link's edge; the browser's own typing over
 * that selection inserted nothing (issue #1886). A selection that holds nothing, with one end inside such a link, is
 * collapsed to its other end, outside the link; false, changing nothing, for any other selection.
 */
function collapseEmptySelectionAtAtomLink(block: HTMLElement): boolean {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
  if (!selection || !range || range.collapsed || !block.contains(range.startContainer) || !block.contains(range.endContainer)) {
    return false;
  }
  const contents = range.cloneContents();
  contents.querySelectorAll(GENERATED_CHROME_SELECTOR).forEach((chrome) => chrome.remove());
  if (stripBidi(contents.textContent ?? "") || contents.querySelector(STEP_BLOCKER_SELECTOR)) return false;
  const atomLink = (node: Node): boolean => {
    const link = (node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest<HTMLElement>("a[href]");
    const atom = link && block.contains(link) ? link.querySelector<HTMLElement>("[data-field]") : null;
    return !!atom && atomBox(block, atom) === link;
  };
  const endInLink = atomLink(range.endContainer);
  if (!endInLink && !atomLink(range.startContainer)) return false;
  if (endInLink) selection.collapse(range.startContainer, range.startOffset);
  else selection.collapse(range.endContainer, range.endOffset);
  return true;
}

/** What a composition over a selection holding field atoms took, and the block's entry in `editedTexts` before that, until
 *  the composition ends. */
const composedOver = new WeakMap<HTMLElement, TakenSelection & { edited?: { text: string; places: number[] } }>();

/** An IME composition over a selection holding a field atom composed nothing (issue #1886): the browser does not
 *  compose over a non-editable box. The selection goes first, so the composition starts at a caret; a composition
 *  cancelled, committing no text, puts it back (`restoreCancelledComposition`). */
function composeBesideFields(ev: CompositionEvent): void {
  const block = ev.currentTarget as HTMLElement;
  composedOver.delete(block);
  if (collapseEmptySelectionAtAtomLink(block)) return;
  const edited = editedTexts.get(block);
  const taken = takeSelectionHoldingFields(block);
  if (taken) composedOver.set(block, { ...taken, edited });
}

/** A composition that ends committing no text leaves what `composeBesideFields` took where it was, selected. Each
 *  element taking it cut in two is one again, as a link whose display text it took some of: its copy joins it, so the
 *  link keeps all of its text, its code marker too. */
function restoreCancelledComposition(ev: CompositionEvent): void {
  const block = ev.currentTarget as HTMLElement;
  const taken = composedOver.get(block);
  composedOver.delete(block);
  if (!taken || ev.data) return;
  const { taken: content, at, cut: [before, after] } = taken;
  // The copies along each edge, outermost first. An empty text in the innermost marks the selection's edge, and goes with
  // that copy's content, also from a copy holding nothing, as one taken from the end of the element it was cut from.
  const along = (depth: number, child: "firstChild" | "lastChild") => {
    const copies: (Node | null)[] = [];
    for (let node = content[child]; copies.length < depth; node = node?.[child] ?? null) copies.push(node);
    return copies;
  };
  const [head, tail] = [along(before.length, "firstChild"), along(after.length, "lastChild")];
  const [start, end] = ([[head, "prepend"], [tail, "append"]] as const).map(([copies, how]) => {
    const mark = block.ownerDocument.createTextNode("");
    (copies.filter((copy): copy is Element => copy instanceof Element).pop() ?? content)[how](mark);
    return mark;
  });
  at.collapse(true);
  at.insertNode(content);
  rejoin(head, before, "append");
  rejoin(tail, after, "prepend");
  const placed = start.isConnected && end.isConnected;
  if (placed) at.setStartBefore(start), at.setEndAfter(end);
  start.remove();
  end.remove();
  // The text is as it was before the composition.
  if (taken.edited) editedTexts.set(block, taken.edited);
  else editedTexts.delete(block);
  if (!placed) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(at);
}

/** Join each copy a taken range made of an element it cut in two back into that element, `originals[i]` for `copies[i]`,
 *  its content after the element's (`append`, where the range started) or before it (`prepend`, where it ended). An
 *  element no longer in the page leaves its copy, and those within it, as they are. */
function rejoin(copies: (Node | null)[], originals: Element[], how: "append" | "prepend"): void {
  for (const [i, copy] of copies.entries()) {
    const original = originals[i];
    if (!(copy instanceof Element) || !original.isConnected || original.localName !== copy.localName) return;
    original[how](...Array.from(copy.childNodes));
    copy.remove();
  }
}

/** Typing, pasting, cutting or deleting over a selection holding a field atom is done by script (issue #1886): with a
 *  link built around an atom on each side of the selection, the browser's own edit took everything after the selection
 *  in the paragraph and inserted nothing. The selection is taken, then the typed or pasted text, the clipboard's plain
 *  text as `pasteFieldsAsShown` inserts it, goes in at the caret. */
function editSelectionHoldingFields(block: HTMLElement, ev: InputEvent): void {
  // An edit the browser makes whatever a script does (a spelling correction) is left to it: done by script too, it
  // would be made twice.
  if (ev.defaultPrevented || ev.isComposing || !ev.cancelable) return;
  const typed = ev.inputType === "insertText" || ev.inputType === "insertReplacementText"
    || ev.inputType === "insertFromPaste";
  if (!typed && !ev.inputType.startsWith("delete")) return;
  const text = typed ? ev.data ?? ev.dataTransfer?.getData("text/plain") ?? "" : "";
  if (typed && !text) return;
  if (!(typed && collapseEmptySelectionAtAtomLink(block)) && !takeSelectionHoldingFields(block)) return;
  ev.preventDefault();
  if (typed) block.ownerDocument.execCommand("insertText", false, text);
  else block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/**
 * A rendered field — PAGE / NUMPAGES in a running story, stamped `[data-field]` by the editor
 * render profile. Fields are ATOMIC for editing (`contenteditable=false`, the caret lands on
 * either side), and their content length is the field's CACHED result — the text the session
 * holds in the result run — even after the page view substituted the per-page number into the
 * DOM. Counting the substituted text instead would shift every offset after the field and make
 * the commit diff rewrite the field runs.
 */
function fieldOf(node: Node | null): HTMLElement | null {
  const el = node && node.nodeType === 1 ? (node as Element) : node?.parentElement ?? null;
  return (el?.closest?.("[data-field]") as HTMLElement | null) ?? null;
}

function isField(node: Node): node is HTMLElement {
  return node.nodeType === 1 && (node as HTMLElement).hasAttribute("data-field");
}

/** A rendered tab: an empty box in the DOM, but one character, `"\t"`, of the session's text
 *  (issue #1387). Like a field it is atomic to the offset helpers, which place the caret on either
 *  side of it, never inside. Arrow movement also skips empty tab-layout wrappers. */
function isTab(node: Node): node is HTMLElement {
  return node.nodeType === 1 && (node as HTMLElement).hasAttribute("data-docx-tab");
}

/** Range.cloneContents keeps the selected descendants in document order, including partial ancestors: `visit` gets
 *  each element of `clone` with its live counterpart, for what the clone loses with its editing host. */
function eachClonedElement(range: Range, clone: ParentNode,
  visit: (copy: HTMLElement, original: HTMLElement) => void): void {
  const common = range.commonAncestorContainer;
  const source = (common.ownerDocument ?? document).createTreeWalker(common, NodeFilter.SHOW_ELEMENT,
    { acceptNode: node => range.intersectsNode(node) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT });
  clone.querySelectorAll<HTMLElement>("*").forEach(copy => visit(copy, source.nextNode() as HTMLElement));
}

/** Attributes that hold text the page does not show, or a key to it: a field's counted text, its hidden code text
 *  included (a merged address, a nested result), which a field the editor has not adopted still holds, the key an
 *  adopted one holds instead (see `FieldTexts`), and a heading's whole text, which a running STYLEREF reads. They
 *  stay out of the clipboard (issue #1886): an editor receiving the HTML that keeps `data-*` attributes would get the
 *  hidden merge values, or the part of a heading the selection left out. */
const HIDDEN_TEXT_ATTRIBUTES = ["data-field-cached", "data-field-text", "data-styleref-text"] as const;

/** What the editor's field-text keeper watches: every element added under the container, and a `data-field-cached` set. */
const FIELD_TEXT_KEEPER_SCOPE: MutationObserverInit = { childList: true, subtree: true, attributes: true, attributeFilter: ["data-field-cached"] };

/** A list marker's text, its tab a tab character. */
function listNumberText(marker: HTMLElement): string {
  const copy = marker.cloneNode(true) as HTMLElement;
  copy.querySelectorAll("[data-docx-tab]").forEach((tab) => { tab.textContent = "\t"; });
  return stripBidi(copy.textContent ?? "");
}

/** `root` and its descendants without {@link HIDDEN_TEXT_ATTRIBUTES}. */
function withoutHiddenText<T extends ParentNode>(root: T): T {
  for (const name of HIDDEN_TEXT_ATTRIBUTES) {
    if (root instanceof Element) root.removeAttribute(name);
    root.querySelectorAll(`[${name}]`).forEach((el) => el.removeAttribute(name));
  }
  return root;
}

/** Chromium's final, unstamped BR holds the caret on an empty line; it is not another break. */
function isPlaceholderBreak(node: HTMLElement): boolean {
  if (node.tagName !== "BR" || node.hasAttribute("data-docx-break")) return false;
  let current: Node = node;
  while (current.parentElement) {
    if (current.nextSibling) return false;
    if (current.parentElement.getAttribute("contenteditable") === "true") return true;
    current = current.parentElement;
  }
  return false;
}

/**
 * A deletion that leaves a paragraph showing nothing but fields that show nothing makes Chromium hold the caret with a BR
 * before them, as when Backspace takes the only character shown beside such a field; counted, it was a line break the
 * session gained, then or once text was typed beside it (issue #1886). Right after such a deletion the BR goes to the
 * paragraph's end, where it is the caret's placeholder break, the caret staying where it was in the text. Only a lone
 * break moves: a line break the paragraph keeps comes with another.
 */
function keepPlaceholderBreakLast(block: HTMLElement, ev: Event): void {
  if (!(ev as InputEvent).inputType?.startsWith("delete") || liveFields(block).length === 0) return;
  const breaks = block.querySelectorAll("br");
  const placeholder = breaks.length === 1 ? breaks[0] : null;
  if (!placeholder || placeholder.hasAttribute("data-docx-break") || isPlaceholderBreak(placeholder)) return;
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let text = walker.nextNode(); text; text = walker.nextNode()) {
    if (!isInMarker(text) && stripBidi(text.textContent ?? "").trim()) return;
  }
  const caret = caretOffsetIn(block);
  block.append(placeholder);
  if (caret !== null) placeCaretAtOffset(block, caret);
}

/** Native text of an atomic node, else null. Every offset and commit helper reads this rule. */
function atomText(node: Node): string | null {
  if (isField(node)) return fieldText(node);
  if (isTab(node)) return "\t";
  if (node.nodeType === 1) {
    const el = node as HTMLElement;
    if (el.tagName === "BR") return isPlaceholderBreak(el) ? "" : "\n";
    if (el.hasAttribute("data-page-break") || el.hasAttribute("data-column-break")) return "\n";
    // A symbol-font glyph the converter mapped to Unicode (#1707) stands for the characters the run
    // stores, which the session counts and which an edit beside it must keep.
    const symbol = el.getAttribute("data-docx-symbol-text");
    if (symbol !== null) return symbol;
  }
  return null;
}

/** The text a field counts for: the cached result the session holds, else what it shows. */
const fieldText = countedText;

/** Freeze a field's rendered result as its cached text (once), off the DOM in `fieldTexts`, and keep the caret out of it. */
function adoptFields(block: HTMLElement, fieldTexts: FieldTexts): void {
  for (const field of Array.from(block.querySelectorAll<HTMLElement>("[data-field]"))) {
    fieldTexts.keep(field);
    field.setAttribute("contenteditable", "false");
    // Right after an empty non-editable box, as a link's code marker is (issue #1899), the browser composed an IME's
    // first text twice; after one holding an element, even an empty one, it composes as anywhere else.
    if (!field.firstChild) field.append(block.ownerDocument.createElement("span"));
  }
}

/** A link in a field, now a non-editable island, would follow a click, which a link in the editable flow does not
 *  (issue #1875). Listening on the block rather than on each link keeps this true of a field the browser replaces with a
 *  copy of itself, and listening while the event goes down to the link, not on its way back up, keeps it true of a page
 *  handler that stops the event at the link (issue #1887). A keyboard activation of the link is a click too. */
const stopFieldLink = (ev: Event): void => {
  if ((ev.target as Element | null)?.closest?.("[data-field] a[href]")) ev.preventDefault();
};

/** A field copied in the editor keeps its marker, whose cached text (a field's hidden code text included) the editor
 *  counts, and would commit as typed text. Such a paste is the clipboard's plain text, what the field shows; its HTML
 *  is never inserted (issue #1875). */
function pasteFieldsAsShown(ev: InputEvent): void {
  const data = ev.inputType === "insertFromPaste" ? ev.dataTransfer : null;
  if (ev.defaultPrevented || !data?.getData("text/html").includes("data-field")) return;
  ev.preventDefault();
  document.execCommand("insertText", false, data.getData("text/plain"));
}

/** Whether `bridge` can make one undo step of several edits, and undo a step: telling which picture an edit removed tries
 *  each candidate in a step of its own and undoes it (issue #1906), so a bridge that cannot would keep every one tried. */
const undoesSteps = (bridge: DocxEditorExports["DocxSessionBridge"]): boolean =>
  !!(bridge.BeginTransaction && bridge.CommitTransaction && bridge.RollbackTransaction);

/** A selection holding a field atom or a picture is not dragged (issues #1886, #1906). The browser would drop the atom
 *  as the text it shows, a copy that is no field, and the field would be left where it was or rewritten as text. It
 *  would drop a picture as a copy the session never receives, while the picture's removal from where it was is saved.
 *  Cut and paste moves the text a field shows. */
function keepAtomsFromDrag(ev: DragEvent): void {
  const selection = window.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
  const block = ev.currentTarget as HTMLElement;
  // A link holding a field (an atom or a merged address's code marker) or a picture is dragged by itself, selected or not.
  const source = ev.target instanceof Element ? ev.target : (ev.target as Node | null)?.parentElement ?? null;
  // A selection can reach past the block the drag starts in.
  const common = range?.commonAncestorContainer;
  const reach = common?.nodeType === 1 ? common as Element : common?.parentElement;
  if (source?.closest("[data-field]") || source?.closest(EMBEDDED_OBJECT_SELECTOR)
    || source?.closest("a[href]")?.querySelector(`[data-field], ${EMBEDDED_OBJECT_SELECTOR}`)
    || (range && !range.collapsed && (liveFields(block).some((field) => range.intersectsNode(field))
      || Array.from(reach?.querySelectorAll(EMBEDDED_OBJECT_SELECTOR) ?? []).some((picture) => range.intersectsNode(picture))))) {
    ev.preventDefault();
  }
}

/** Each field atom of a block, with where its counted text lies in the block's committed text, as [atom, offset,
 *  length]. Kept off the DOM, so the block's markup is only the render's (an in-place image repaint compares it). */
const committedFields = new WeakMap<HTMLElement, [HTMLElement, number, number][]>();

/** The outermost fields of `el` that are part of its text. A field inside generated chrome, such as a rendered tracked
 *  deletion, is not: the committed text leaves it out. */
function liveFields(el: HTMLElement): HTMLElement[] {
  return Array.from(el.querySelectorAll<HTMLElement>("[data-field]"))
    .filter((field) => !field.parentElement!.closest("[data-field]") && !isInMarker(field));
}

/** Where `element` (a field's counted text, or a picture) starts in `el`'s text, without the converter's direction marks. */
function elementOffset(el: HTMLElement, element: Element): number {
  return contentOffsetOf(el, element.parentNode!, Array.prototype.indexOf.call(element.parentNode!.childNodes, element));
}

/** Each picture of a block that is part of its text, with where it stands in the block's committed text, as [picture,
 *  offset]. A picture takes no offset in the text, so a commit that compares the text alone cannot see one go (issue
 *  #1906). */
const committedPictures = new WeakMap<HTMLElement, [Element, number][]>();

/** The outermost embedded objects of `el` that are part of its text. One inside generated chrome, such as a rendered
 *  tracked deletion, is not. */
function livePictures(el: HTMLElement): Element[] {
  return Array.from(el.querySelectorAll(EMBEDDED_OBJECT_SELECTOR))
    .filter((object) => !object.parentElement!.closest(EMBEDDED_OBJECT_SELECTOR) && !isInMarker(object));
}

const pictureSize = (picture: Element) => [picture.getAttribute("width"), picture.getAttribute("height"),
  (picture as HTMLElement).style?.width ?? null, (picture as HTMLElement).style?.height ?? null];
const pastedPictureSizes = new WeakMap<Element, ReturnType<typeof pictureSize>>();

/** What a picture shows, to tell it from another: its element, image, size and text alternative. Not the rest of its
 *  style, which can follow what is beside it: a paragraph showing only pictures aligns the last of them. */
const pictureKey = (picture: Element): string => JSON.stringify([picture.localName,
  ...["src", "data", "alt", "aria-label"].map((name) => picture.getAttribute(name)),
  ...(pastedPictureSizes.get(picture) ?? pictureSize(picture))]);

/** A floating picture the paginator moved out of its paragraph into the page (see `DRAWING_HOST_ATTRIBUTE`). */
const PROMOTED_DRAWING_SELECTOR = '[data-docx-drawing-anchor="true"]';

/**
 * The recorded pictures (`committed`) the edit took out of `el`. An element can be swapped for a copy of itself during an
 * edit, as Chromium does a field atom's (issue #1887), so a recorded picture whose element is gone is still there when a
 * new element equal to it stands in the block; each such element stands for one, the first.
 */
function removedPictures(el: HTMLElement, committed: [Element, number][]): [Element, number][] {
  const now = livePictures(el);
  const copies = now.filter((picture) => !committed.some(([recorded]) => recorded === picture));
  return committed.filter(([picture]) => {
    if (now.includes(picture)) return false;
    const copy = copies.findIndex((other) => other.isEqualNode(picture));
    if (copy >= 0) copies.splice(copy, 1);
    return copy < 0;
  });
}

/** The elements a block held at its last commit (`markCommitted`). An element since is the browser's: a paste's, a drop's or
 *  a host's `insertHTML` markup, or a copy the browser made of one it held. */
const committedElements = new WeakMap<HTMLElement, WeakSet<Element>>();

/** A stretch of a block's text that an element new since its last commit holds (see `insertedMarkup`): where it is in
 *  the block's text, as [start, end), and the bold, italic and link the page shows it in. */
interface InsertedText { start: number; end: number; bold: boolean; italic: boolean; href: string | null }

/** The text within [from, to) of `el`'s text that sits in an element new since the block's last commit, with the
 *  formatting the page shows it in (issue #1911). A link counts only when it is new too: text typed into a link the
 *  document has is the session's to place. */
function insertedMarkup(el: HTMLElement, from: number, to: number): InsertedText[] {
  const kept = committedElements.get(el);
  const view = el.ownerDocument.defaultView;
  const out: InsertedText[] = [];
  if (!kept || !view || from >= to) return out;
  const isNew = (node: Element | null): boolean => {
    for (let at = node; at && at !== el; at = at.parentElement) if (!kept.has(at)) return true;
    return false;
  };
  let at = 0;
  const walk = (node: Node): void => {
    if (at >= to) return;
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      at += stripBidi(atom).length;
      return;
    }
    if (node.nodeType === 3 /* TEXT_NODE */) {
      if (isInMarker(node)) return;
      const start = at;
      at += stripBidi(typedText(node)).length;
      const parent = node.parentElement;
      if (at <= from || !parent || !isNew(parent)) return;
      const style = view.getComputedStyle(parent);
      const link = parent.closest("a[href]");
      out.push({
        start: Math.max(start, from), end: Math.min(at, to), bold: fontWeightIsBold(style.fontWeight),
        italic: style.fontStyle === "italic" || style.fontStyle === "oblique",
        href: link && el.contains(link) && !kept.has(link) ? link.getAttribute("href") : null,
      });
      return;
    }
    node.childNodes.forEach(walk);
  };
  walk(el);
  return out;
}

/** Where the text inserted between `old` and `next` is in `next`, as [from, to): where the two differ, widened over the
 *  text the insertion repeats (a word pasted beside the same word could be either), and never inside a character written
 *  as two UTF-16 units, so an edit made from it cannot split one. */
function insertedRange(old: string, next: string): [number, number] {
  let head = 0;
  while (head < old.length && head < next.length && old[head] === next[head]) head++;
  let tail = 0;
  while (tail < old.length && tail < next.length && old[old.length - 1 - tail] === next[next.length - 1 - tail]) tail++;
  const grown = Math.max(0, next.length - old.length);
  let from = Math.max(0, Math.min(head, next.length - tail - grown));
  let to = Math.min(next.length, Math.max(next.length - tail, head + grown));
  const splits = (at: number) => at > 0 && at < next.length && /[\uD800-\uDBFF]/.test(next[at - 1]) && /[\uDC00-\uDFFF]/.test(next[at]);
  if (splits(from)) from--;
  if (splits(to)) to++;
  return [from, to];
}

/** Blocks whose last commit took markup a paste, a drop or a host's `insertHTML` put there (see `commitTextChange`). */
const pastedInto = new WeakSet<HTMLElement>();

/** The base64 image of a picture the session can insert (a `data:` PNG, JPEG, GIF, BMP, TIFF or WebP image), else null. */
function insertableImage(picture: Element): string | null {
  const image = /^data:image\/(?:png|jpe?g|gif|bmp|tiff?|webp)(?:;[^,;]*)*;base64,([\w+/=\s]+)$/i.exec(picture.getAttribute("src") ?? "");
  return image ? image[1].replace(/\s/g, "") : null;
}

/** What a pasted link points at, as the session can take it: a web or mail address, or a bookmark of the document. The
 *  browser resolves every address against the page the editor runs in (its base address, else its own), so a link to a
 *  bookmark it copies, or a relative address, arrives as that page's address: one with a fragment is a link to the bookmark
 *  the fragment names, and any other address of that page's site is the host's, not one the clipboard gave. Null for
 *  anything else. */
function pastedLinkTarget(href: string, page: Document): { kind: "external" | "internal"; target: string } | null {
  try {
    const pages = [page.baseURI, page.location?.href ?? page.baseURI].map((address) => new URL(address));
    const url = new URL(href.trim(), pages[0]);
    const bare = (address: URL) => address.href.slice(0, address.href.length - address.hash.length);
    if (url.hash.length > 1 && pages.some((address) => bare(address) === bare(url))) {
      return { kind: "internal", target: decodeURIComponent(url.hash.slice(1)) };
    }
    if (pages.some((address) => address.origin !== "null" && address.origin === url.origin)) return null;
    return /^(https?|mailto):$/.test(url.protocol) ? { kind: "external", target: href.trim() } : null;
  } catch {
    return null;
  }
}

/** The pictures of `el` that are new since its last commit (`committed`, as `markCommitted` recorded them), with where
 *  each stands in its text: what a paste, a drop or a host's `insertHTML` put there. A copy the browser made of a recorded
 *  picture that is gone is that picture (see `removedPictures`). */
function addedPictures(el: HTMLElement, committed: [Element, number][]): [Element, number][] {
  const recorded = committed.map(([picture]) => picture);
  const gone = recorded.filter((picture) => !el.contains(picture));
  return livePictures(el).filter((picture) => {
    if (recorded.includes(picture)) return false;
    const copy = gone.findIndex((other) => other.isEqualNode(picture));
    if (copy >= 0) gone.splice(copy, 1);
    return copy < 0;
  }).map((picture) => [picture, elementOffset(el, picture)]);
}

/** A block's committed text (`markCommitted`), off the DOM, where a copy the browser makes would carry the hidden code
 *  text in it (issue #1898). */
const committedTexts = new WeakMap<HTMLElement, string>();

/** How many note citations each block showed at its last commit (`markCommitted`). */
const committedCitations = new WeakMap<HTMLElement, number>();

/** The note citations `el` shows. */
const citationsIn = (el: HTMLElement) => el.querySelectorAll("a.footnote-ref, a.endnote-ref").length;

/** Whether an edit since `el`'s last commit took a note citation off the page, as a word deletion takes the citation
 *  inside the word with it. The session keeps the citation, so the page shows fewer than the session holds (#1924). The
 *  count tells, not the elements: the editor's own deletion of a selection holding a citation shows it again anew. */
function lostCitation(el: HTMLElement): boolean {
  return citationsIn(el) < (committedCitations.get(el) ?? 0);
}

/** Record `el`'s text as committed, with where each field atom's counted text and each picture lies in it. */
function markCommitted(el: HTMLElement): void {
  committedElements.set(el, new WeakSet(Array.from(el.querySelectorAll("*"))));
  committedCitations.set(el, citationsIn(el));
  const text = blockContentText(el);
  committedTexts.set(el, text);
  editedTexts.delete(el);
  const fields = liveFields(el);
  committedFields.set(el, fields.map((field) => [field, elementOffset(el, field), stripBidi(fieldText(field)).length]));
  const links = new Map<HTMLElement, HTMLElement[]>();
  // Markers outside any link, of a link the session kept showing nothing (`keepAddressesTheSessionKept`): each run of
  // them with nothing between (`showsNothingAtAll`) is one link's, the parts of its address; a citation between them
  // starts another's.
  const bare: HTMLElement[][] = [];
  let last: HTMLElement | null = null;
  for (const marker of fields.filter(isCodeMarker)) {
    const link = linkOfCode(el, marker);
    if (link) links.set(link, [...(links.get(link) ?? []), marker]);
    else if (last && showsNothingAtAll(contentBetween(last, marker))) bare[bare.length - 1].push(marker);
    else bare.push([marker]);
    last = link ? null : marker;
  }
  committedCodeLinks.set(el, [...Array.from(links, ([link, markers]): [HTMLElement[], HTMLElement[], boolean] => {
    const pieces = linkPieces(el, link);
    return [pieces, markers, pieces.some(linkShows)];
  }), ...bare.map((markers): [HTMLElement[], HTMLElement[], boolean] => [[], markers, false])]);
  // Removal compares both the removed picture and its surviving neighbours with the session's offsets.
  // Convert them here, while the padding and the recorded text still describe the same commit.
  const { leading, trailing } = paddedEdges(el, text);
  committedPictures.set(el, livePictures(el).map((picture) =>
    [picture, Math.max(0, Math.min(elementOffset(el, picture), text.length - trailing) - leading)]));
}

/** What a field is apart from its element: its kind, type and counted text. */
const fieldKey = (field: HTMLElement): string =>
  JSON.stringify([field.dataset.field, field.dataset.fieldType, stripBidi(fieldText(field))]);

/**
 * The recorded fields (`committed`, with `old` the text they were recorded in) that the edit left in `el`, whose text is
 * now `next`. Chromium sometimes swaps an atom's element for a copy of it during a key press that changes nothing, so an
 * atom is not told by its element alone (issue #1887). A recorded field is still there when its element is, else when an
 * element no recorded field accounts for has its kind, type and counted text. Nothing in the editor makes a field (a
 * paste is the clipboard's text), so such an element is a copy of a recorded one: of the only recorded field alike it
 * that is gone, when it is the only such copy. Of several, the position picks the one a copy is, where the text before
 * it or after it is as it was, and the others are the ones the edit removed. With edits on both sides of each, alike
 * copies are not told apart, and those fields count as removed.
 */
function survivingFields(el: HTMLElement, committed: [HTMLElement, number, number][], old: string, next: string):
  Map<HTMLElement, HTMLElement> {
  const alive = new Map(committed.map(([field]) => [field, field] as const).filter(([field]) => el.contains(field)));
  const copies = liveFields(el).filter((field) => !alive.has(field));
  for (const [field, at, n] of committed) {
    if (alive.has(field)) continue;
    const key = fieldKey(field);
    const asItWas = (copy: HTMLElement) => {
      const to = elementOffset(el, copy);
      return old.slice(0, at) === next.slice(0, to) || old.slice(at + n) === next.slice(to + n);
    };
    const alike = copies.filter((candidate) => fieldKey(candidate) === key);
    const gone = committed.filter(([other]) => !alive.has(other) && fieldKey(other) === key);
    const copy = alike.length === 1 && gone.length === 1 ? alike[0] : alike.find(asItWas);
    if (!copy) continue;
    alive.set(field, copy);
    copies.splice(copies.indexOf(copy), 1);
  }
  return alive;
}

/**
 * The edit that turned `old`, the committed text of `el`, into `next`, as [start, length, text] spans of `old` in
 * ascending order (issue #1886). Each field atom the edit left (`alive`, recorded field to its element now) divides both
 * texts, and each part between atoms that changed gives spans of its own (`changedSpans`; `places` is as in `editedTexts`).
 * Diffed as one span, edits on both sides of an atom would cover it and rewrite the field as plain text, its hidden code
 * with it, and literal text alike an atom's counted text could be matched with the atom instead of itself. Null when no
 * atom is left, or the atoms left are not where their recorded order and text put them in `next`.
 */
function editSpans(el: HTMLElement, old: string, next: string, committed: [HTMLElement, number, number][],
  alive: Map<HTMLElement, HTMLElement>, lead: number, places: number[]): [number, number, string][] | null {
  const kept = committed.filter(([field]) => alive.has(field)).sort((a, b) => a[1] - b[1]);
  if (!kept.length) return null;
  const spans: [number, number, string][] = [];
  let from = 0, to = 0;
  // `lead`: the page characters before the session's text (`paddedEdges`), which `old` and `next` leave out.
  for (const part of [...kept.map(([field, at, n]) => [at, elementOffset(el, alive.get(field)!) - lead, n]), [old.length, next.length, 0]]) {
    const [at, now, n] = part;
    if (at < from || now < to || old.slice(at, at + n) !== next.slice(now, now + n)) return null;
    const was = old.slice(from, at), is = next.slice(to, now);
    const gone = committed.filter(([field, start, length]) => !alive.has(field) && start >= from && start + length <= at)
      .map(([, start, length]): [number, number] => [start - from, length]);
    spans.push(...changedSpans(was, is, gone, places.slice(to, now).map((place) => place - from))
      .map(([start, length, text]): [number, number, string] => [from + start, length, text]));
    from = at + n;
    to = now + n;
  }
  return spans;
}

/**
 * The edit that turned `was` into `is`, as [start, length, text] spans of `was`: one between each two characters that stayed
 * (`places`: for each character of `is`, its place in `was`, or a negative number), from the first changed character to the
 * last, covering whole the atoms the edit took out (`gone`).
 */
function changedSpans(was: string, is: string, gone: [number, number][], places: number[]): [number, number, string][] {
  const spans: [number, number, string][] = [];
  let from = 0, to = 0; // where the text after the last character that stayed starts, in each
  for (let now = 0; now <= is.length; now++) {
    const at = now < is.length ? places[now] : was.length;
    if (now < is.length && !(at >= from && was[at] === is[now] && !gone.some(([start, n]) => at >= start && at < start + n))) continue;
    const taken = gone.filter(([start]) => start >= from && start <= at);
    if (at > from || now > to || taken.length) {
      const old = was.slice(from, at), next = is.slice(to, now);
      const [p, s] = wholeCharacters(old, next, ...sameEnds(old, next, Math.min(...taken.map(([start]) => start - from)),
        Math.max(0, ...taken.map(([start, n]) => start + n - from))));
      if (taken.length || p + s < Math.max(old.length, next.length)) spans.push([from + p, old.length - p - s, next.slice(p, next.length - s)]);
    }
    from = at + 1;
    to = now + 1;
  }
  return spans;
}

/** How many characters two texts start and end with alike: no more than `first` at the start, and none before `last` at
 *  the end. */
function sameEnds(was: string, is: string, first = Infinity, last = 0): [number, number] {
  const length = Math.min(was.length, is.length);
  let p = 0;
  while (p < length && p < first && was[p] === is[p]) p++;
  let s = 0;
  while (s < length - p && s < was.length - last && was[was.length - 1 - s] === is[is.length - 1 - s]) s++;
  return [p, s];
}

/** A common prefix of `p` and suffix of `s` characters of two texts, shortened so neither cuts a character written as two
 *  UTF-16 units (an emoji): the engine takes no edit that starts or ends inside one. */
function wholeCharacters(was: string, is: string, p: number, s: number): [number, number] {
  const splits = (text: string, at: number) => at > 0 && at < text.length
    && /[\uD800-\uDBFF]/.test(text[at - 1]) && /[\uDC00-\uDFFF]/.test(text[at]);
  while (p > 0 && (splits(was, p) || splits(is, p))) p--;
  while (s > 0 && (splits(was, was.length - s) || splits(is, is.length - s))) s--;
  return [p, s];
}

/** True if `node` is, or is inside, generated chrome (not editable content). */
function isInMarker(node: Node | null): boolean {
  let el: Element | null = node && node.nodeType === 1 ? (node as Element) : node?.parentElement ?? null;
  while (el) {
    if (isGeneratedChrome(el)) return true;
    el = el.parentElement;
  }
  return false;
}

/**
 * Unicode bidi formatting marks the HTML converter injects to preserve visual order: LRM/RLM/ALM,
 * the embedding/override controls, and the isolates (see WmlToHtmlConverter — a paragraph/run gets
 * a leading U+200E or U+200F). They are presentation-only — NOT part of the paragraph's run text the
 * session holds — so the editor must exclude them from its content-offset space, the same way it
 * excludes generated list markers. Otherwise every caret offset is shifted by the leading mark and a
 * caret at end-of-line overshoots the session's text length, so SplitParagraph/ApplyFormat reject the
 * offset (symptom: Enter at the end of a Google-Docs-exported paragraph is silently dropped).
 */
// LRM, RLM, ALM; the embedding/override controls (LRE RLE PDF LRO RLO); the isolates (LRI RLI FSI PDI).
const BIDI_MARK_CLASS = "\u200E\u200F\u061C\u202A-\u202E\u2066-\u2069";
const BIDI_MARKS_RE_G = new RegExp(`[${BIDI_MARK_CLASS}]`, "g");
const BIDI_MARK_RE = new RegExp(`[${BIDI_MARK_CLASS}]`);
function stripBidi(s: string): string {
  return s.replace(BIDI_MARKS_RE_G, "");
}

/** Raw string index in `s` for content offset `n` (content = chars excluding bidi marks). */
function domOffsetForContentOffset(s: string, n: number): number {
  let content = 0;
  for (let i = 0; i < s.length; i++) {
    if (content >= n) return i;
    if (!BIDI_MARK_RE.test(s[i])) content++;
  }
  return s.length;
}

/**
 * Content-text offset of (container, offset) within `block`, EXCLUDING generated list-marker
 * text and injected bidi marks. This is the offset DocxSession ops expect (the paragraph's run
 * text, not the rendered number/bullet or bidi marks the converter injects).
 */
function contentOffsetOf(block: HTMLElement, container: Node, offset: number): number {
  let count = 0;
  let done = false;
  const walk = (node: Node): void => {
    if (done) return;
    // A field or tab inside a rendered deletion is deleted text: the walk below skips it like any other.
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      // Atomic: a point inside a field or tab resolves to its end; it counts its text either way.
      const inside = node === container || node.contains(container);
      if (!inside || offset > 0 || node !== container) count += stripBidi(atom).length;
      if (inside) done = true;
      return;
    }
    if (node.nodeType === 3 /* TEXT_NODE */) {
      if (node === container) {
        if (!isInMarker(node)) count += stripBidi((node.textContent ?? "").slice(0, offset)).length;
        done = true; return;
      }
      if (!isInMarker(node)) count += stripBidi(node.textContent ?? "").length;
    } else {
      if (node === container) {
        // Element container: `offset` is a child index — count content up to that child.
        const kids = Array.from(node.childNodes);
        for (let i = 0; i < offset && i < kids.length; i++) walk(kids[i]);
        done = true;
        return;
      }
      node.childNodes.forEach(walk);
    }
  };
  walk(block);
  return count;
}

/** Content-text offset of the collapsed caret within `block` (excludes markers), or null. */
function caretOffsetIn(block: HTMLElement): number | null {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!block.contains(range.startContainer)) return null;
  return contentOffsetOf(block, range.startContainer, range.startOffset);
}

/**
 * The content of `block` that takes no room in its text and holds no caret, in document order: a tracked deletion shown
 * inline, a picture, a field that shows no text, a note citation. One offset in the text names every side of such
 * content, so the side the caret is on is told by these elements (`deletedTextSideOf`, `islandsAt`).
 */
function islandsIn(block: HTMLElement): Element[] {
  const pictures = new Set(livePictures(block));
  const blankFields = new Set<Element>(liveFields(block).filter((field) => !stripBidi(fieldText(field)).length));
  return Array.from(block.querySelectorAll(
    `${RENDERED_TEXT_DELETION_SELECTOR}, ${NOTE_CITATION_SELECTOR}, ${EMBEDDED_OBJECT_SELECTOR}, [data-field]`,
  )).filter((island) => island.matches(RENDERED_TEXT_DELETION_SELECTOR) || pictures.has(island) || blankFields.has(island)
    // A deleted citation is part of its deletion.
    || (island.matches(NOTE_CITATION_SELECTOR) && !island.parentElement?.closest(RENDERED_TEXT_DELETION_SELECTOR)));
}

/**
 * Which side of content that takes no room in the content offsets the text the user typed sits on, for an insertion of
 * `length` characters at content offset `start` of the block's current text: a rendered tracked deletion (issue #1290),
 * a picture or a field that counts no text (issue #1898), a note citation (issue #1940), each of which the session's
 * `deletedTextSide` places beside.
 * The offset alone names both sides of such content, and the commit runs on blur, when the caret is gone; where the
 * typed characters landed in the DOM still says. Undefined when none touches the insertion, or one touches each side.
 */
function deletedTextSideOf(block: HTMLElement, start: number, length: number): "before" | "after" | undefined {
  // A note citation shows its number, and the session passes one only as the first thing at an offset: it decides only
  // where nothing else that takes no room touches the typed text (issue #1940).
  const islands = islandsIn(block);
  const citations = islands.filter((island) => island.matches(NOTE_CITATION_SELECTOR));
  return sideOf(block, islands.filter((island) => !citations.includes(island)), start, length)
    ?? sideOf(block, citations, start, length) ?? promotedPictureSide(block);
}

/** In page view, the side of the picture that a paragraph showing nothing else holds and the page draws outside it
 *  (`HOSTS_PROMOTED_DRAWING_ATTRIBUTE`): text typed into the paragraph, and a split of it, goes after the picture, as the
 *  caret is after a paragraph's only picture where the paragraph shows it (#1961). */
function promotedPictureSide(block: HTMLElement): "after" | undefined {
  return block.hasAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE) ? "after" : undefined;
}

/** The side `deletedTextSideOf` reads from the content `noRoom`. */
function sideOf(block: HTMLElement, noRoom: Element[], start: number, length: number): "before" | "after" | undefined {
  let before = false;
  let after = false;
  // Content at the typed text's edge decides. Failing that, whitespace may separate the content from the typed text: an
  // empty paragraph's placeholder space can sit between them, on either side. A space of the document's can too, so
  // content a space away does not outweigh content at the edge, as a second picture past a space does not.
  let atEdgeBefore = false;
  let atEdgeAfter = false;
  const text = blockContentText(block);
  const blank = (from: number, to: number) => from <= to && trimSpaces(text.slice(from, to)).length === 0;
  for (const node of noRoom) {
    const parent = node.parentNode;
    if (!parent) continue;
    const at = contentOffsetOf(block, parent, Array.prototype.indexOf.call(parent.childNodes, node));
    if (at === start) atEdgeAfter = true;
    else if (at === start + length) atEdgeBefore = true;
    if (blank(at, start)) after = true;
    else if (blank(start + length, at)) before = true;
  }
  if (atEdgeBefore !== atEdgeAfter) return atEdgeBefore ? "before" : "after";
  return before === after ? undefined : before ? "before" : "after";
}

/** True when nothing in `block` would serialize as inline markdown: no bold, italic, link or
 *  line break, so its text can go in as a plain span insertion without losing anything. */
function holdsOnlyPlainText(block: HTMLElement, allowBreaks = false): boolean {
  const segs: InlineSeg[] = [];
  collectInlineSegments(block, segs);
  return segs.every((seg) => !seg.bold && !seg.italic && seg.href === null && (allowBreaks || seg.text !== "\n"));
}

/** The text `part` of `block` shows, as a copy gives it (issue #1886): each field the text it shows, a symbol the glyph
 *  it shows and capitals as shown, read from the page, so nothing it hides (hidden text, a field's hidden code), no
 *  generated chrome and no placeholder break. */
function shownTextIn(block: HTMLElement, part: Range): string {
  const view = block.ownerDocument.defaultView!;
  let out = "";
  const walk = (node: Node): void => {
    if (!part.intersectsNode(node) || isInMarker(node)) return;
    if (node.nodeType === 3 /* TEXT_NODE */) {
      const text = node.textContent ?? "";
      const shown = text.slice(node === part.startContainer ? part.startOffset : 0,
        node === part.endContainer ? part.endOffset : text.length);
      // Capitals the page shows (`w:caps` is `text-transform: uppercase`) are the text a copy gives, in the run's language
      // (a Turkish i is İ).
      const parent = node.parentElement;
      const transform = parent ? view.getComputedStyle(parent).textTransform : "none";
      const lang = parent?.closest("[lang]")?.getAttribute("lang") || undefined;
      out += stripBidi(transform === "uppercase" ? inLanguage(lang, (l) => shown.toLocaleUpperCase(l))
        : transform === "lowercase" ? inLanguage(lang, (l) => shown.toLocaleLowerCase(l)) : shown);
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    const style = view.getComputedStyle(el);
    if (isPlaceholderBreak(el) || style.display === "none" || style.visibility === "hidden") return;
    if (el.hasAttribute("data-docx-tab")) out += "\t";
    else if (el.tagName === "BR" || el.hasAttribute("data-page-break") || el.hasAttribute("data-column-break")) out += "\n";
    else el.childNodes.forEach(walk);
  };
  block.childNodes.forEach(walk);
  return out;
}

/** `convert` in `lang`, or with no language when the browser takes no such tag (Word's `x-none`). */
function inLanguage(lang: string | undefined, convert: (lang: string | undefined) => string): string {
  try {
    return convert(lang);
  } catch {
    return convert(undefined);
  }
}

/** Visible content text of `block`, excluding generated list-marker text (the same content
 *  caretOffsetIn/contentOffsetOf count). */
function blockContentText(block: Node, shown = false): string {
  let out = "";
  const walk = (node: Node): void => {
    // `shown`: a field is the text it shows (its children), as a copy gives it, not the text it counts (issue #1875).
    const atom = shown && isField(node) ? null : atomText(node);
    if (atom !== null && !isInMarker(node)) {
      out += stripBidi(atom);
    } else if (node.nodeType === 3 /* TEXT_NODE */) {
      if (!isInMarker(node)) out += stripBidi(typedText(node));
    } else {
      node.childNodes.forEach(walk);
    }
  };
  walk(block);
  return out;
}

/** For each text node the user typed or pasted a U+00A0 into, its text and where in it those U+00A0s are. */
const enteredNbsp = new WeakMap<Text, { text: string; at: number[] }>();

/** The text of an input whose `beforeinput` carried a U+00A0: older Chromium builds give a paste's `input` event no data. */
let enteringNbsp = "";

/** Where in `node` the U+00A0s the user entered are. An edit since they were recorded keeps those before and after the
 *  text it changed, moved with it. */
function enteredNbspIn(node: Text): number[] {
  const entry = enteredNbsp.get(node);
  if (!entry || entry.text === node.data) return entry?.at ?? [];
  const [was, now] = [entry.text, node.data];
  let head = 0;
  while (head < was.length && head < now.length && was[head] === now[head]) head++;
  let tail = 0;
  while (tail < was.length - head && tail < now.length - head && was[was.length - 1 - tail] === now[now.length - 1 - tail]) tail++;
  entry.at = entry.at.filter(i => i < head || i >= was.length - tail).map(i => i < head ? i : i + now.length - was.length);
  entry.text = now;
  return entry.at;
}

/** Record the U+00A0s the user enters, typed or pasted: see {@link typedText}. Called on `beforeinput`, whose paste data
 *  every Chromium gives, and on `input`, when the entered text sits just before the caret. Every edit of a text node
 *  holding one moves the record along at once, so edits on both its sides are each read against the text before them. */
function noteEnteredNbsp(block: HTMLElement, event: Event): void {
  const input = event as InputEvent;
  const data = input.data || input.dataTransfer?.getData("text/plain") || "";
  if (event.type === "beforeinput") {
    enteringNbsp = data.includes("\u00a0") ? data : "";
    return;
  }
  const entered = data || enteringNbsp;
  enteringNbsp = "";
  const selection = window.getSelection();
  if (!selection?.rangeCount) return;
  const range = selection.getRangeAt(0);
  const holder = range.endContainer.nodeType === 3 ? range.endContainer : range.endContainer.childNodes[range.endOffset - 1];
  if (!(holder instanceof Text) || !block.contains(holder) || !(entered.includes("\u00a0") || enteredNbsp.has(holder))) return;
  const end = holder === range.endContainer ? range.endOffset : holder.length;
  const at = new Set(enteredNbspIn(holder));
  for (let i = Math.max(0, end - entered.length); i < end; i++)
    if (holder.data[i] === "\u00a0" && entered[entered.length - end + i] === "\u00a0") at.add(i);
  enteredNbsp.set(holder, { text: holder.data, at: [...at].sort((a, b) => a - b) });
}

/**
 * A text node's text, its typed spaces as spaces. The document's text is all in runs' spans, which keep spaces as they
 * are; text typed outside them, as after a field at the paragraph's end, is in the paragraph's own context, which
 * collapses spaces, so Chromium writes U+00A0 for a typed space there to show it (issue #1898). The two are the same
 * length, so offsets hold. A U+00A0 the user typed or pasted stays one.
 */
function typedText(node: Node): string {
  const text = node.textContent ?? "";
  if (!text.includes("\u00a0")) return text;
  const holder = node.parentElement?.closest('span, [contenteditable="true"]');
  if (!holder || holder.tagName === "SPAN") return text;
  const kept = node instanceof Text ? enteredNbspIn(node) : [];
  return text.replace(/\u00a0/g, (nbsp, at: number) => kept.includes(at) ? nbsp : " ");
}

/**
 * Map a DOM caret offset (from caretOffsetIn) into the run-text offset the session holds after a
 * commit. A paragraph the session holds empty renders a placeholder space, typing lands after it,
 * and its commit writes `serializeInlineMarkdown(el)`, which `.trim()`s leading and trailing
 * whitespace, so the session's text is shorter than the DOM text (see `trimBounds`). Without this
 * adjustment the caret offset overshoots the committed length, SplitParagraph returns
 * OffsetOutOfRange, and splitAtCaret silently drops the Enter (no new paragraph). Subtracting the
 * leading whitespace before the caret and clamping to the trimmed length keeps the split offset
 * consistent with what was committed.
 */
function trimmedSplitOffset(block: HTMLElement, domOffset: number): number {
  const { leading, trimmedLen } = trimBounds(block);
  return Math.max(0, Math.min(domOffset - Math.min(domOffset, leading), trimmedLen));
}

/**
 * How many characters at each end of a block's committed text (`markCommitted`) the session does not hold, where a commit
 * that rewrote the paragraph from its start (`commitText`) dropped them: the spaces its text started and ended with, but
 * one it kept at the end. A block drawn since has none recorded (`paddingOf`).
 */
const committedPadding = new WeakMap<HTMLElement, { start: number; end: number }>();

/** `block`'s padding, for `holdsNoText`: as a commit recorded it (`committedPadding`), else as the block is drawn. A
 *  paragraph the session holds empty is drawn as one placeholder no-break space; any other text, spaces included, is the
 *  session's, the document's spaces or spaces typed since (issue #1940). */
function paddingOf(block: HTMLElement): { start: number; end: number } {
  return committedPadding.get(block) ?? { start: committedTexts.get(block) === "\u00a0" ? 1 : 0, end: 0 };
}

/** How many spaces `text` starts with: tabs and line breaks are text, not padding. */
function leadingSpaceCount(text: string): number {
  return text.length - text.replace(LEADING_SPACES, "").length;
}

/** Whether the session holds none of `block`'s committed text `old`: it is empty, or all of it padding (`paddingOf`),
 *  as the placeholder an empty paragraph is drawn with. */
function holdsNoText(block: HTMLElement, old: string): boolean {
  return trimSpaces(old).length === 0 && old.length <= paddingOf(block).start;
}

/**
 * Whether the next commit of block `el`, whose committed text is `old`, rewrites the paragraph from its start, rather than
 * replacing spans of its text (`commitText`): the session holds none of its text (`holdsNoText`), and the paragraph holds
 * nothing a rewrite would lose: a field (even one whose cached result is empty), a picture once its placeholder became the
 * caret's break (`placeholderSpaceToBreak`), the head of a paragraph the page view split, or a link of the document's whose
 * text is only white space (#1933). Every offset a command sends before that commit is measured the same way
 * (`trimBounds`, issue #1940).
 */
function rewritesFromStart(el: HTMLElement, old: string): boolean {
  const pictured = livePictures(el).length > 0 || el.hasAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE);
  // A plain, empty paragraph can take literal text and breaks through the span API.
  // Markdown would trim spaces at the edges and before line breaks (#1961).
  // Keep the markdown path for authored direction marks, which offsets ignore.
  if (!old && !BIDI_MARK_RE.test(el.textContent ?? "") && holdsOnlyPlainText(el, true)) return false;
  return holdsNoText(el, old) && !liveFields(el).length && (!pictured || old.length > 0)
    && el.dataset.docxSplitParagraph !== "true" && !holdsDocumentLink(el);
}

/** How many of the spaces `text`, `block`'s text as committed or as the page shows it, starts and ends with were dropped by
 *  a commit that rewrote the paragraph from its start (`committedPadding`): the session's text is `text` without them. Only
 *  what such a commit recorded: a lone no-break space a paragraph is drawn with is its placeholder only where its commit
 *  rewrites it from its start (`rewritesFromStart`); in a paragraph whose commits go by spans it is the document's own, as
 *  a link's text or a note reference's place in the text. */
function paddedEdges(block: HTMLElement, text: string): { leading: number; trailing: number } {
  const padding = committedPadding.get(block);
  if (!padding) return { leading: 0, trailing: 0 };
  const leading = Math.min(padding.start, leadingSpaceCount(text));
  const rest = text.slice(leading);
  return { leading, trailing: Math.min(padding.end, rest.length - rest.replace(TRAILING_SPACES, "").length) };
}

/**
 * How far `block`'s DOM content text is offset from, and longer than, the text the session holds once it is committed.
 * A block whose next commit rewrites it from its start (`rewritesFromStart`) loses the spaces its text starts and ends
 * with, but one it keeps at the end. Any other block's commit goes by spans, and leaves out only its padding (`paddedEdges`):
 * every other space it shows is the session's, as the space after a footnote's number (issue #1925), a paragraph of the
 * document's spaces, spaces typed at the start of a list item, or spaces typed after a paragraph's only picture or field
 * (issue #1940).
 */
function trimBounds(block: HTMLElement): { leading: number; trimmedLen: number } {
  const content = blockContentText(block);
  if (rewritesFromStart(block, committedTexts.get(block) ?? "")) {
    const leading = leadingSpaceCount(content);
    // Mirrors serializeInlineMarkdown: trailing whitespace dropped, plus the one trailing space a commit keeps.
    return { leading, trimmedLen: content.slice(leading).replace(TRAILING_SPACES, "").length + (keepsTrailingSpace(block) ? 1 : 0) };
  }
  const { leading, trailing } = paddedEdges(block, content);
  return { leading, trimmedLen: content.length - leading - trailing };
}

/**
 * Map a DOM content SPAN into the run-text space the session holds after a commit — the span
 * analogue of {@link trimmedSplitOffset}, and for the same reason.
 *
 * A block rendered with edge whitespace produces a span longer than the text the commit stores:
 * an empty header/footer story renders as a lone NBSP placeholder, so typing into it leaves a
 * trailing NBSP that `serializeInlineMarkdown(...).trim()` removes (JS `trim()` treats U+00A0 as
 * whitespace). "Select all, then Bold" then asks `ApplyFormat` for [0, len+1) — one past the
 * committed end — and the op is REJECTED with OffsetOutOfRange, so the format silently does
 * nothing. The demo's format buttons preventDefault on mousedown to keep the selection alive,
 * which is exactly the path that computes the span before `syncBlock` commits, so this is the
 * ordinary case rather than an edge one.
 */
function trimmedSpan(
  block: HTMLElement,
  span: { start: number; length: number },
): { start: number; length: number } {
  const { leading, trimmedLen } = trimBounds(block);
  const start = Math.max(0, Math.min(span.start - Math.min(span.start, leading), trimmedLen));
  const end = Math.max(start, Math.min(span.start + span.length - leading, trimmedLen));
  return { start, length: end - start };
}

/**
 * DOM (node, offset) for content offset `offset` within `el` — the same content-offset
 * space as contentOffsetOf (marker text and injected bidi marks excluded). Clamps past-end
 * offsets to the end of the last text node (or the element itself when it has none), so a
 * caller can always build a Range from the result.
 */
function contentPositionIn(el: HTMLElement, offset: number): { node: Node; offset: number } {
  let remaining = offset;
  let result: { node: Node; offset: number } | null = null;
  let lastText: Node | null = null;
  const walk = (node: Node): void => {
    if (result) return;
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      // Never land inside a field or tab: an offset at its start sits before it, anything up to
      // its length sits after it.
      const len = stripBidi(atom).length;
      const parent = node.parentNode;
      if (parent && remaining <= len) {
        const index = Array.prototype.indexOf.call(parent.childNodes, node);
        result = { node: parent, offset: index + (remaining > 0 ? 1 : 0) };
        return;
      }
      remaining -= len;
      return;
    }
    if (node.nodeType === 3 /* TEXT_NODE */) {
      if (isInMarker(node)) return;
      const raw = node.textContent ?? "";
      const len = stripBidi(raw).length;
      lastText = node;
      if (remaining <= len) {
        result = { node, offset: domOffsetForContentOffset(raw, remaining) };
        return;
      }
      remaining -= len;
    } else {
      node.childNodes.forEach(walk);
    }
  };
  walk(el);
  if (result) return result;
  if (lastText) return { node: lastText, offset: ((lastText as Node).textContent ?? "").length };
  return { node: el, offset: el.childNodes.length };
}

/**
 * Resolve a viewport coordinate to a DOM caret. Firefox exposes the standards-track
 * caretPositionFromPoint; Chromium/WebKit expose caretRangeFromPoint. Keeping the compatibility
 * shim here lets the editor bridge native mouse selection across its intentionally-independent
 * per-paragraph editing hosts without changing their commit boundaries.
 */
function caretPointFromClient(
  doc: Document,
  clientX: number,
  clientY: number,
): DomSelectionPoint | null {
  const caretDoc = doc as Document & {
    caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
    caretRangeFromPoint?: (x: number, y: number) => Range | null;
  };
  const position = caretDoc.caretPositionFromPoint?.(clientX, clientY);
  if (position) return { node: position.offsetNode, offset: position.offset };
  const range = caretDoc.caretRangeFromPoint?.(clientX, clientY);
  return range ? { node: range.startContainer, offset: range.startOffset } : null;
}

/**
 * Set a possibly-backward pair of points as one normalized DOM Range. Chromium's
 * Selection.setBaseAndExtent() exposes cross-contenteditable endpoints but clips toString() and
 * the effective contents to the originating host; addRange() carries the complete cross-block
 * contents. Direction is immaterial to editor commands, which consume normalized start/end.
 */
function setSelectionBetween(anchor: DomSelectionPoint, focus: DomSelectionPoint): boolean {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || !anchor.node.isConnected || !focus.node.isConnected) return false;
  try {
    const probe = document.createRange();
    probe.setStart(anchor.node, anchor.offset);
    probe.collapse(true);
    const focusIsBefore = probe.comparePoint(focus.node, focus.offset) < 0;
    const range = document.createRange();
    const start = focusIsBefore ? focus : anchor;
    const end = focusIsBefore ? anchor : focus;
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    sel.removeAllRanges();
    sel.addRange(range);
    return true;
  } catch {
    return false;
  }
}

/** The viewport box of a caret at `p` (an empty element's own box when it draws no caret). */
function caretRect(p: DomSelectionPoint): DOMRect | null {
  try {
    const range = document.createRange();
    range.setStart(p.node, p.offset);
    range.collapse(true);
    const rect = range.getClientRects()[0];
    if (rect) return rect;
    const el = p.node.nodeType === 1 ? (p.node as Element) : p.node.parentElement;
    return el?.getBoundingClientRect() ?? null;
  } catch {
    return null;
  }
}

/**
 * Whether the collapsed caret in `block` is on the block's first line (`down` false) or its last (`down` true), read from
 * the characters' boxes, not the caret's: at a soft line wrap one point both ends a line and starts the next, and its box
 * is the line before's. Going up, the character after the caret tells its line, and going down the one before it, or the
 * other one at the block's edge or after a line break; the empty line after a break the text ends with is the last. A
 * block without characters is one line. Without layout it is no edge, and the browser's own step stands.
 * The page does not say which of the two lines a caret right at a soft wrap shows on, so it is taken for the one that
 * makes the browser take the step: at worst one more press reaches the next paragraph, and no line is skipped.
 */
function caretOnEdgeLine(block: HTMLElement, down: boolean): boolean {
  const caret = caretOffsetIn(block);
  if (caret === null) return false;
  const text = blockContentText(block);
  if (!text.length) return true;
  if (text.endsWith("\n") && caret === text.length) return down;
  if (down && text.endsWith("\n")) return false;
  const at = down ? (caret > 0 && text[caret - 1] !== "\n" ? caret - 1 : caret) : Math.min(caret, text.length - 1);
  const box = (offset: number, last: boolean) => contentRangeIn(block, offset, 1)?.getClientRects()[0] ?? fieldBox(block, offset, last);
  // In a field atom the caret's line is the field's last when the caret is after it and its first when before it; the
  // block's edge line is its last going down and its first going up.
  const [mine, edge] = [box(at, at < caret), box(down ? text.length - 1 : 0, down)];
  if (!mine || !edge) return false;
  return Math.min(mine.bottom, edge.bottom) - Math.max(mine.top, edge.top) > Math.min(mine.height, edge.height) / 2;
}

/** The box of the field shown as one atom whose counted text holds content `offset` of `block`, on the line its text
 *  ends on (`last`) or starts on. The range helpers map every offset inside such a field to one of its edges, so the
 *  one-character range at its last character has no box of its own. */
function fieldBox(block: HTMLElement, offset: number, last: boolean): DOMRect | null {
  const field = liveFields(block).find((candidate) => {
    const at = elementOffset(block, candidate);
    return offset >= at && offset < at + stripBidi(fieldText(candidate)).length;
  });
  const boxes = field?.getClientRects();
  return boxes?.length ? boxes[last ? boxes.length - 1 : 0] : null;
}

/** True when carets at `a` and `b` sit on the same line (their boxes overlap vertically). */
function sameLine(a: DomSelectionPoint, b: DomSelectionPoint): boolean {
  const ra = caretRect(a), rb = caretRect(b);
  if (!ra || !rb) return false;
  return Math.min(ra.bottom, rb.bottom) - Math.max(ra.top, rb.top) > Math.min(ra.height, rb.height) / 2;
}

/** Place the caret at content offset `offset` within `el`, skipping marker text. */
function placeCaretAtOffset(el: HTMLElement, offset: number): void {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  // A remount can detach the block between a caller's lookup and this call; addRange on a
  // detached node throws "the given range isn't in document".
  if (!sel || !el.isConnected) return;
  el.focus();
  const range = document.createRange();
  // contentPositionIn clamps a past-end offset to the end of the last text node, and never
  // lands inside marker chrome or a field — the same rules every other offset helper uses.
  const pos = contentPositionIn(el, offset);
  try {
    range.setStart(pos.node, pos.offset);
  } catch {
    range.selectNodeContents(el);
    range.collapse(false);
  }
  range.collapse(true);
  sel.removeAllRanges();
  sel.addRange(range);
}

/** What Enter just before it moves into the new paragraph with the text after it, and what the caret goes before at the
 *  start of a block that starts with it (`placeCaretAtStart`): a tracked deletion shown inline, a note citation. */
const LEADING_ISLAND_SELECTOR = `${RENDERED_TEXT_DELETION_SELECTOR}, ${NOTE_CITATION_SELECTOR}`;

/**
 * The side of the content at the caret's offset in `block`, or a selection's start, that takes no room in the text and
 * holds no caret (`islandsAt`: a tracked deletion shown inline, a picture, a field that shows nothing, a note citation)
 * a split there keeps it on. The offset names every side of that content (issue #1958). With the caret before all of it,
 * "before" takes it into the new paragraph with the text after it, as Enter before a deletion does (issue #1926); with any
 * of it before the caret, "after" keeps it all at the end of the paragraph, as Enter after a footnote's citation keeps the
 * citation in Word: a paragraph mark cannot go between two of them, and each stays with the text it follows. With none of
 * it at the caret, the side of a picture page view draws outside the paragraph (`promotedPictureSide`), else undefined.
 */
function splitSideAt(block: HTMLElement): "before" | "after" | undefined {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const caret = selection?.rangeCount ? selection.getRangeAt(0) : null;
  if (!caret || !block.contains(caret.startContainer)) return undefined;
  const { here, before } = islandsAt(block, caret);
  return !here.length ? promotedPictureSide(block) : before ? "after" : "before";
}

/**
 * Place the caret at the start of `block`'s text before the tracked deletion or the note citation it starts with, as
 * Word does after Enter just before it (issues #1926, #1940): offset 0 alone does not tell that side from the other, and
 * in a block whose text is all deleted it named the block's end. A list item's number stays before it. Where something
 * that takes no place in the text comes first (a picture, a field that shows nothing), or the deletion or citation is
 * inside an insertion, whose start the session cannot put text before, the caret goes to offset 0 as before.
 */
function placeCaretAtStart(block: HTMLElement): void {
  const island = block.querySelector(LEADING_ISLAND_SELECTOR);
  const parent = island?.parentNode;
  const selection = block.ownerDocument.defaultView?.getSelection();
  const before = (other: Element) => !!(other.compareDocumentPosition(island!) & Node.DOCUMENT_POSITION_FOLLOWING);
  if (!island || !parent || !selection || !block.isConnected || island.closest("ins")
    || contentOffsetOf(block, parent, Array.prototype.indexOf.call(parent.childNodes, island)) !== 0
    || livePictures(block).some(before) || liveFields(block).some(before)) return placeCaretAtOffset(block, 0);
  block.focus();
  if (!holdCaretBeforeIsland(block, selection, parent, Array.prototype.indexOf.call(parent.childNodes, island)))
    placeCaretAtOffset(block, 0);
}

// ─── M5: formatting controls ────────────────────────────────────────────────

export type FormatKey = "bold" | "italic" | "underline" | "strike" | "code" | "superscript" | "subscript";

/** Paragraph alignment passed to DocxEditor.setAlignment. */
export type EditorAlignment = "left" | "center" | "right" | "justify";

/** The selection's content-text {start,length} within `block` (excludes markers), or null. */
function selectionSpanIn(block: HTMLElement): { start: number; length: number } | null {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (range.collapsed) return null;
  if (!block.contains(range.startContainer) || !block.contains(range.endContainer)) return null;
  const start = contentOffsetOf(block, range.startContainer, range.startOffset);
  const end = contentOffsetOf(block, range.endContainer, range.endOffset);
  // Normalized into the committed run-text space: every consumer feeds this straight to a
  // DocxSession op, which rejects a span that overshoots the committed length.
  const span = trimmedSpan(block, { start: Math.min(start, end), length: Math.abs(end - start) });
  return span.length > 0 ? span : null;
}

/**
 * A DOM Range over the content text spanning [start, start+length) within `el` (skips markers),
 * or null when the block is detached or the offsets do not resolve. Building the range is kept
 * separate from selecting it so a caller that only wants to PAINT a span (find preview) does not
 * have to touch the selection — and therefore focus — at all.
 */
function contentRangeIn(el: HTMLElement, start: number, length: number): Range | null {
  // The block may have been swapped out of the document by a re-render before this runs
  // (e.g. a focus-stealing toolbar control firing twice). addRange on a detached range
  // throws "the given range isn't in document" — skip rather than warn.
  if (!el.isConnected) return null;
  const doc = el.ownerDocument;
  const range = doc.createRange();
  const from = contentPositionIn(el, start);
  const to = contentPositionIn(el, start + length);
  try {
    range.setStart(from.node, from.offset);
    range.setEnd(to.node, to.offset);
  } catch {
    return null;
  }
  return range;
}

/** The islands of `block` (`islandsIn`: shown deletions, pictures, fields that show no text, note citations) at the
 *  offset `caret` starts at, and how many of them stand before it. They take no place in the text, so that offset
 *  alone does not tell which side of one the caret is on. The offsets are the session's: the spaces the page shows
 *  before the text that the session does not hold (`trimBounds`) are left out. */
function islandsAt(block: HTMLElement, caret: Range): { here: Element[]; before: number } {
  const { leading } = trimBounds(block);
  const unpadded = (offset: number) => Math.max(0, offset - leading);
  const at = unpadded(contentOffsetOf(block, caret.startContainer, caret.startOffset));
  const here = islandsIn(block).filter((island) => unpadded(elementOffset(block, island)) === at);
  return { here, before: here.filter((island) => caret.comparePoint(island, 0) < 0).length };
}

/** How many of `block`'s islands at the collapsed `caret`'s offset stand before it (`islandsAt`). */
function islandsBefore(block: HTMLElement, caret: Range): number {
  return islandsAt(block, caret).before;
}

/** Put the collapsed caret of `block` at content offset `at`; given `islands` (`islandsBefore`), with that many of the
 *  islands there before it. The offset names every side of the islands at it, and offset 0 lands after a picture the
 *  paragraph starts with: a caret that lands with another count moves just after the last of its islands, or before
 *  the first when it had none. One that lands right stays, so nothing else at the offset is crossed. */
function placeCaretPast(block: HTMLElement, at: number, islands?: number): void {
  selectRange(block, at, 0);
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (islands === undefined || !selection?.rangeCount) return;
  const { here, before } = islandsAt(block, selection.getRangeAt(0));
  const island = before === islands ? undefined : islands ? here[islands - 1] : here[0];
  if (island) selection.collapse(island.parentNode!, Array.prototype.indexOf.call(island.parentNode!.childNodes, island) + (islands ? 1 : 0));
}

/** Restore a content-text selection spanning [start, start+length) within `el` (skips markers). */
function selectRange(el: HTMLElement, start: number, length: number): void {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || !el.isConnected) return;
  el.focus();
  const range = contentRangeIn(el, start, length);
  if (!range) return;
  sel.removeAllRanges();
  sel.addRange(range);
}

// ─── Find painting ──────────────────────────────────────────────────────────
//
// A find box has to show WHERE the hits are while the user is still typing into it, so it cannot
// express "the current match" as a selection: putting a caret in a contenteditable block focuses
// that block, and the next keystroke lands in the document instead of the search field. These
// highlights paint the same information with no focus and no DOM mutation — the CSS Custom
// Highlight API takes plain Ranges over the live text and styles them from the stylesheet.

/** Every match currently on screen. */
const FIND_HIGHLIGHT = "docxodus-find";
/** The one the find bar's counter is pointing at. */
const FIND_HIGHLIGHT_ACTIVE = "docxodus-find-active";
/** Ranges are cheap, but a pathological query ("e" in a book) is not worth painting in full. */
const FIND_PAINT_LIMIT = 500;

const findHighlightStyledDocuments = new WeakSet<Document>();
/**
 * Which editor last painted into the shared registry. Only that instance may clear it, so a
 * second surface on the page cannot wipe the first one's find painting when its own find bar
 * closes. Two live searches still share one painting — the newer one wins, which is what a
 * single visible "current match" should mean.
 */
let findPaintOwner: object | null = null;

function ensureFindHighlightStyles(doc: Document): void {
  if (findHighlightStyledDocuments.has(doc)) return;
  findHighlightStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusFindHighlight = "true";
  style.textContent = `
::highlight(${FIND_HIGHLIGHT}) { background-color: rgba(15, 118, 110, .16); }
::highlight(${FIND_HIGHLIGHT_ACTIVE}) { background-color: rgba(15, 118, 110, .38); }
`;
  (doc.head ?? doc.documentElement).appendChild(style);
}

/** The highlight registry is global to the document, so two editors on one page share it. */
interface HighlightRegistry {
  set(name: string, highlight: unknown): void;
  delete(name: string): void;
}

function highlightRegistry(): HighlightRegistry | null {
  if (typeof CSS === "undefined") return null;
  const registry = (CSS as unknown as { highlights?: HighlightRegistry }).highlights;
  const ctor = (globalThis as unknown as { Highlight?: unknown }).Highlight;
  return registry && typeof ctor === "function" ? registry : null;
}

function makeHighlight(ranges: Range[]): unknown {
  const ctor = (globalThis as unknown as {
    Highlight: new (...ranges: Range[]) => unknown;
  }).Highlight;
  return new ctor(...ranges);
}

/**
 * True when `el`'s immediate parent is a paragraph-border `<div>` the full render wrapped it in
 * (CreateBorderDivs groups visibly-bordered paragraphs into a div). The body wrapper div has no
 * border. Splitting/merging such a block must re-render the whole document so the converter can
 * re-group the border boxes — an in-place node swap would leave the new (often borderless)
 * paragraph stranded inside the stale border div, drawing the rule's line under its text.
 */
function inBorderWrapper(el: HTMLElement): boolean {
  const style = el.parentElement?.getAttribute("style") ?? "";
  return /border-(top|bottom|left|right):\s*(?!none)[^;]+/i.test(style);
}

/**
 * Where a selection's format is read: the first character it covers. A range that starts at the
 * end of a text node (as the selection the editor restores after formatting part of a paragraph
 * does: "Hello from |" .. "world|"), or between elements, begins in the next text node, not the
 * one before. A collapsed caret stays where it is: it takes the format of the text before it.
 */
function selectionFormatNode(range: Range): Node {
  if (range.collapsed) return range.startContainer;
  const root = range.commonAncestorContainer;
  const scope = root.nodeType === 3 ? root.parentNode : root;
  if (!scope) return range.startContainer;
  const walker = (scope.ownerDocument ?? document).createTreeWalker(scope, NodeFilter.SHOW_TEXT);
  for (let t = walker.nextNode(); t; t = walker.nextNode()) {
    if (!range.intersectsNode(t)) continue;
    const from = t === range.startContainer ? range.startOffset : 0;
    const to = t === range.endContainer ? range.endOffset : (t.textContent ?? "").length;
    if (to > from) return t;
  }
  return range.startContainer;
}

/** Whether the current selection's start already carries `key`, read from computed style. */
function selectionHasFormat(key: FormatKey, fallback: HTMLElement): boolean {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  let el: HTMLElement | null = fallback;
  if (sel && sel.rangeCount > 0) {
    const n = selectionFormatNode(sel.getRangeAt(0));
    el = n.nodeType === 3 ? n.parentElement : (n as HTMLElement);
  }
  if (!el || typeof getComputedStyle !== "function") return false;
  const cs = getComputedStyle(el);
  switch (key) {
    case "bold": return fontWeightIsBold(cs.fontWeight);
    case "italic": return cs.fontStyle === "italic" || cs.fontStyle === "oblique";
    case "underline":
    case "strike": {
      // Decorations propagate through inline descendants without being CSS-inherited. A run
      // can carry its underline on an outer span and its independent strike on an inner one.
      const line = key === "underline" ? "underline" : "line-through";
      for (let node: HTMLElement | null = el; node; node = node.parentElement) {
        if (getComputedStyle(node).textDecorationLine.includes(line)) return true;
        if (node === fallback) break;
      }
      return false;
    }
    case "code": return /mono|courier|consolas/i.test(cs.fontFamily);
    case "superscript": return cs.verticalAlign === "super" || !!el.closest("sup");
    case "subscript": return cs.verticalAlign === "sub" || !!el.closest("sub");
    default: return false;
  }
}

/** Build the full ConvertDocxToHtmlComplete arg list (revisionPresentation = last arg). */
function completeArgs(
  bytes: Uint8Array,
  cssPrefix: string,
  fabricate: boolean,
  paginated: boolean,
  scale: number,
  renderTrackedChanges: boolean,
  comments: boolean,
): any[] {
  return [
    // Comment mode 1 = Inline: the commented runs are wrapped in highlight spans and the
    // reference becomes an (editor-hidden) marker, which is what the comment gutter positions
    // its bubbles against. -1 renders no comment markup at all.
    bytes, "Document", cssPrefix, fabricate, "", comments ? 1 : -1, "comment-",
    /* paginationMode */ paginated ? 1 : 0, /* paginationScale */ scale, "page-",
    false, 0, "annot-",
    // Footnotes/endnotes ON: they are document content, and the editor makes the rendered note
    // paragraphs editable. Must stay in step with DocxSessionOps.RenderHtml (the remount path),
    // whose output has to match this first paint byte-for-byte.
    /* renderFootnotesAndEndnotes */ true, /* renderHeadersAndFooters */ paginated,
    renderTrackedChanges, true, true, false, null, /* stampAnchors */ true,
    /* revisionPresentation: Docxodus (block renders keep it) */ 0,
  ];
}

export class DocxEditor {
  private readonly exports: DocxEditorExports;
  private container: HTMLElement;
  private readonly handle: number;
  private readonly options: Required<
    Omit<DocxEditorOptions, "onEdit" | "onEditFailed" | "onMove" | "onStoryChange" | "onCommentsChange" | "showRevisions">
  > &
    Pick<DocxEditorOptions, "onEdit" | "onEditFailed" | "onMove" | "onStoryChange" | "onCommentsChange" | "showRevisions">;
  /** Map a block's current bare unid → its full kind:scope:unid (DocxSession anchor). */
  private readonly unidToFullId = new Map<string, string>();
  /** The element whose [data-anchor] descendants are the editable blocks (container or page container). */
  private editRoot: HTMLElement;
  /** The most recently focused editable block — the target for ribbon/format commands. */
  private activeBlock: HTMLElement | null = null;
  /** Failures a multi-span commit holds until its batch is rolled back (see `commitTextChange`). */
  private heldFailures: EditResultLite["error"][] | null = null;
  private closed = false;
  /**
   * Re-entrancy guard for node replacement. Replacing a contenteditable block that still holds
   * focus removes the focused node, which fires a SYNCHRONOUS `blur` → re-enters commitBlock; the
   * interleaved second replaceWith then throws NotFoundError ("node ... no longer a child") and the
   * structural edit (split/merge/format) is lost. While this flag is set, commitBlock no-ops.
   */
  private replacing = false;
  /**
   * A pristine copy of the paginated note number each wired block opened with, keyed by the block.
   * The number is chrome the converter derives from the whole note, so a single-block repaint
   * cannot re-create it, and a selection replaced across it removes it from the live block; the
   * swap in {@link replaceNode} restores it from here.
   */
  private readonly noteNumbers = new WeakMap<HTMLElement, HTMLElement>();

  /** Editor-owned block-move chrome. It is deliberately outside the rendered unit tree. */
  private blockDragHandle: HTMLElement | null = null;
  private blockDropIndicator: HTMLElement | null = null;
  private blockMoveMenu: HTMLElement | null = null;
  private blockMoveLive: HTMLElement | null = null;
  private blockDragSource: HTMLElement | null = null;
  /** Whether hover or focus currently wants a handle for `blockDragSource`.
   *  Tracked apart from the handle's `display`, which the viewport clip also drives: a handle
   *  withdrawn because its block scrolled out of view has to come back when it scrolls in. */
  private blockHandleWanted = false;
  private blockDragCleanup: Array<() => void> = [];
  /** Block boxes measured at drag start — see `BlockDropZone`. Empty when no drag is in flight. */
  private dropZones: BlockDropZone[] = [];
  /** Combined scroll offset when `dropZones` was measured, and the scroller measured against. */
  private dropZoneOrigin = 0;
  private dropZoneScroller: HTMLElement | null = null;
  private blockDragging = false;
  private blockDragPointerDown = false;
  /** Anchors the current drag source may legally move next to, per the engine's own rules.
   *  Null when the bridge predates ValidMoveTargets — then every block is offered, as before. */
  private blockMoveTargets: Map<string, { before: boolean; after: boolean }> | null = null;
  /** Memoized `ValidMoveTargets` answers, keyed by source anchor and dropped whenever an edit
   *  lands. The legal-target set is a property of the document, so hovering back and forth over
   *  the same blocks between edits must not re-ask the engine. */
  private blockMoveTargetCache = new Map<string, Map<string, { before: boolean; after: boolean }> | null>();
  /** Cancels the pending idle prefetch of the hovered block's targets — see `showBlockHandle`. */
  private blockMoveTargetPrefetch: (() => void) | null = null;
  /** Why the last move was refused, verbatim from the engine — diagnostics, not announcement copy. */
  lastMoveError: string | null = null;

  /**
   * The last real (non-collapsed) text selection inside an editable block. A toolbar control that
   * must take focus to be used — the font-size combobox — blurs the block and collapses the live
   * selection, so without this an operation triggered from such a control could only target the
   * whole paragraph (S-1 smoke-test finding 3). Refreshed whenever a non-empty selection sits in a
   * block, and cleared when a caret is collapsed inside a block (so it never goes stale).
   */
  private lastSelection: { unid: string; span: { start: number; length: number } } | null = null;

  /** Where a collapsed caret last sat in an editable block, its content offset in that block as the page showed it then
   *  and the islands at that offset it was after (`islandsBefore`), for the same controls: a format they apply to the
   *  whole paragraph puts the caret back there (`showFormatted`), read through that block, which a commit on blur may
   *  have drawn again since. */
  private lastCaret: { unid: string; offset: number; islands: number; block: HTMLElement } | null = null;

  /** The column a run of ArrowUp/ArrowDown steps keeps (issue #1940): the caret's x where the run began, the point the last
   *  step left the caret at, and that point's x then (`left`), so a caret moved since, or a page laid out anew (a zoom, a
   *  resize), starts a new run (`verticalColumn`). `node` is null just after a step the browser takes itself, between the
   *  lines of one paragraph, until the point it lands at is read (`followVerticalGoal`, or the next step). Keep the
   *  key event until then because a host can still cancel the step as the event bubbles. */
  private verticalGoal: { x: number; node: Node; offset: number; left: number }
    | { x: number; node: null; key: KeyboardEvent } | null = null;

  /**
   * Stable bookmark for a selection spanning independent editable blocks. Native controls such as
   * a font-size combobox can take focus and collapse the live DOM selection; block ids + content
   * offsets let the command restore that same range before applying. This is the multi-block
   * counterpart to lastSelection above.
   */
  private lastCrossBlockSelection: CrossBlockSelectionBookmark | null = null;

  /** State for the mouse-selection bridge between independent contenteditable block hosts. */
  private dragSelection: CrossBlockDragSelection | null = null;

  /**
   * Which end of a selection the editor made across blocks (drag, Shift+click, Shift+arrows,
   * Ctrl+A) is fixed and which moves. Such a selection is set with addRange, which forgets its
   * direction, so Shift+arrow keys would otherwise always move its end. Valid only while the live
   * range still spans exactly these two points (see {@link selectionEnds}).
   */
  private extendedSelection: { anchor: DomSelectionPoint; focus: DomSelectionPoint } | null = null;

  /** The docked header/footer bands, when `options.headerFooter` is on. */
  private region: HeaderFooterRegion | null = null;

  /** The comment gutter, when `options.comments` is on. */
  private gutter: CommentGutter | null = null;

  /** Story host the caret is in (page view / band), published for chrome via `onStoryChange`. */
  private activeStory: BandWhich | null = null;

  /** Page geometry + fit-to-width zoom for the mounted document. Re-attached on every mount. */
  private readonly viewport: DocumentViewport;

  /** Why the last reconcile() fell back to a full remount (null = it patched). For
   *  diagnostics/specs; not part of the public API. */
  private lastReconcileFallback: string | null = null;

  private constructor(
    container: HTMLElement,
    exports: DocxEditorExports,
    handle: number,
    options: DocxEditor["options"],
  ) {
    this.container = container;
    this.exports = exports;
    this.handle = handle;
    this.options = options;
    this.editRoot = container;
    container.addEventListener("copy", this.onCopy);
    container.addEventListener("cut", this.onCut);
    container.addEventListener("paste", this.onPasteOverBlocks);
    this.fieldTextKeeper?.observe(container, FIELD_TEXT_KEEPER_SCOPE);
    this.viewport = new DocumentViewport(container, {
      columnWidth: options.columnWidth,
      fitToWidth: options.fitToWidth,
      scale: options.scale,
    });
    if (typeof document !== "undefined") {
      document.addEventListener("selectionchange", this.onSelectionChange);
      // A copy or cut of a selection that starts outside every block (dragged from the page margin) is fired at the
      // document, not the container; the handlers take only a selection in the editor, and one event once.
      document.addEventListener("copy", this.onCopy);
      document.addEventListener("cut", this.onCut);
      document.addEventListener("mousedown", this.onMouseDown, true);
      document.addEventListener("mousemove", this.onMouseMove, true);
      document.addEventListener("mouseup", this.onMouseUp, true);
    }
  }

  /** The counted text of this editor's field markers, off the DOM (issue #1898). */
  private readonly fieldTexts = new FieldTexts();

  /** Every field marker that lands in the container, in a block the editor wires or not (a read-only editor's, a header or
   *  footer a page shows, a move's source), keeps its counted text off the DOM from the first task it is there (issue
   *  #1898). A copy, which is an event, comes after that. */
  private readonly fieldTextKeeper = typeof MutationObserver === "undefined" ? null
    : new MutationObserver((records) => this.keepFieldTextsOf(records));

  private keepFieldTextsOf(records: MutationRecord[]): void {
    for (const record of records) {
      for (const node of record.type === "attributes" ? [record.target] : Array.from(record.addedNodes)) {
        if (node.nodeType === 1) this.fieldTexts.keepIn(node as Element);
      }
    }
  }

  /** Keep what landed in the container this task off the page now, not in the keeper's callback after it: a host can
   *  read the page in the task that rendered it, and a closing editor's keeper runs no more. */
  private keepFieldTextsNow(): void {
    if (this.fieldTextKeeper) this.keepFieldTextsOf(this.fieldTextKeeper.takeRecords());
  }

  /** Native copy treats flex tab-layout wrappers as line boundaries and omits their empty tab.
   *  Normalize only the clipboard clone; retain inline formatting in the rich representation. */
  private readonly onCopy = (ev: ClipboardEvent): void => {
    const selection = this.container.ownerDocument.defaultView?.getSelection();
    if (this.closed || ev.defaultPrevented || !ev.clipboardData || !selection?.rangeCount || selection.isCollapsed) return;
    const range = selection.getRangeAt(0);
    if (!this.container.contains(range.startContainer) || !this.container.contains(range.endContainer)) return;
    // The editor writes the clipboard where the browser's own copy would be wrong: a tab is a layout box to it; across
    // paragraphs it puts a blank line between them; beside a field it writes the text the page hides (a field's
    // counted text, a paragraph's committed text) into the HTML's attributes (issue #1886); and it copies the mark that
    // holds the caret after a Shift+Enter (#1933).
    const blocks = this.blocksInRange(range);
    if (this.reachesUneditedParagraphs(range)) return;
    if (blocks.length < 2 && !blocks.some((block) => liveFields(block).length > 0)
      && !range.cloneContents().querySelector("[data-docx-tab]") && !holdsCaretHolderMark(range)) return;
    const { text, html } = this.clipboardPayload(range, blocks, true);
    ev.clipboardData.setData("text/plain", text);
    ev.clipboardData.setData("text/html", html);
    ev.preventDefault();
  };

  /** Whether `range` reaches a paragraph the editor does not edit, a page's continuation of a paragraph or a moved
   *  paragraph's source, whose text its own copy would leave out: the browser copies or cuts such a selection, as
   *  before. */
  private reachesUneditedParagraphs(range: Range): boolean {
    const edited = '[data-anchor][contenteditable="true"]';
    return Array.from(this.container.querySelectorAll<HTMLElement>("p, h1, h2, h3, h4, h5, h6"))
      .some((p) => range.intersectsNode(p) && !p.closest(edited));
  }

  /** The editable blocks `range` reaches, in document order. */
  private blocksInRange(range: Range): HTMLElement[] {
    return Array.from(this.container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((block) => range.intersectsNode(block));
  }

  /**
   * What a copy or cut of `range`, reaching `blocks`, puts on the clipboard. The HTML is the selection with its
   * formatting written into each element's style (the copy leaves the stylesheet behind), a tab as a tab character,
   * without the caret's placeholder breaks or the text the page hides. The text is a line for each block when the
   * selection spans several, each field the text it shows, with its list number when `numbers` (a copy, not a cut,
   * whose text pasted back would repeat it); in one block, the selection's own text, or as `crossBlockText` gives it
   * for a cut.
   */
  private clipboardPayload(range: Range, blocks: HTMLElement[], numbers: boolean): { text: string; html: string } {
    const clone = this.container.ownerDocument.createElement("div");
    clone.append(range.cloneContents());
    withoutCaretHolderMarks(range, clone);
    // Range.cloneContents keeps selected descendants in document order, including partial
    // ancestors. Read styles and placeholder status from their live counterparts before the
    // clone loses its editing host and the document's class-based stylesheet.
    const inlineTextStyle = (copy: HTMLElement, original: Element): CSSStyleDeclaration => {
      const style = this.container.ownerDocument.defaultView!.getComputedStyle(original);
      for (const key of ["direction", "unicode-bidi", "white-space", "font-family", "font-size", "font-weight", "font-style", "font-variant", "font-kerning", "letter-spacing", "color", "background-color", "text-decoration", "text-transform", "vertical-align"])
        copy.style.setProperty(key, style.getPropertyValue(key));
      return style;
    };
    const common = range.commonAncestorContainer;
    inlineTextStyle(clone, common.nodeType === 1 ? common as Element : common.parentElement!);
    // A copy within one block is text of one paragraph, and a paste puts it in the paragraph it lands in. Under a block,
    // the paste reads its line breaks (a Shift+Enter's newline, a <br>) as spaces (#1933).
    if (blocks.length < 2) clone.style.display = "inline";
    eachClonedElement(range, clone, (copy, original) => {
      if (isPlaceholderBreak(original)) { copy.remove(); return; }
      const display = inlineTextStyle(copy, original).display;
      if (display.includes("flex") || display === "none") copy.style.display = display;
    });
    const context = (common.nodeType === 1 ? common as Element : common.parentElement!)
      .closest<HTMLAnchorElement>("a[href]");
    if (context) {
      const link = context.cloneNode(false) as HTMLAnchorElement;
      inlineTextStyle(link, context);
      link.append(...Array.from(clone.childNodes));
      clone.append(link);
    }
    clone.querySelectorAll<HTMLElement>("span").forEach(span => {
      if (span.style.display.includes("flex")) {
        span.style.display = "inline";
        span.style.removeProperty("width");
      }
    });
    clone.querySelectorAll<HTMLElement>("[data-docx-tab]").forEach(tab => {
      tab.textContent = "\t";
      tab.style.cssText = "display: inline; white-space: pre;";
    });
    withoutHiddenText(clone);
    const html = clone.outerHTML;
    if (blocks.length > 1 || !numbers) return { text: this.crossBlockText(range, blocks, numbers), html };
    clone.style.position = "fixed";
    clone.style.left = "-100000px";
    clone.style.whiteSpace = "pre-wrap";
    clone.setAttribute("aria-hidden", "true");
    this.container.ownerDocument.body.append(clone);
    try {
      return { text: stripBidi(clone.innerText), html };
    } finally { clone.remove(); }
  }

  /** Track the last meaningful selection so focus-stealing toolbar controls can still target it. */
  private readonly onSelectionChange = (): void => {
    if (this.closed) return;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0) return; // no selection info — keep the cache as-is
    this.followVerticalGoal(sel);
    const range = sel.getRangeAt(0);
    const startBlock = this.editableBlockOf(range.startContainer);
    const endBlock = this.editableBlockOf(range.endContainer);
    const block = startBlock ?? endBlock;
    if (!block) return; // selection is outside the editor (e.g. a toolbar field) — keep the cache
    this.lastCaret = null;
    if (range.collapsed) {
      this.lastSelection = null; // an explicit caret in a block — drop any stale selection
      this.lastCrossBlockSelection = null;
      const unid = block.getAttribute("data-anchor");
      if (unid && block.contains(range.startContainer))
        this.lastCaret = { unid, offset: contentOffsetOf(block, range.startContainer, range.startOffset),
          islands: islandsBefore(block, range), block };
      return;
    }
    if (
      startBlock && endBlock && startBlock !== endBlock &&
      this.ownerRoot(startBlock) === this.ownerRoot(endBlock)
    ) {
      const startUnid = startBlock.getAttribute("data-anchor");
      const endUnid = endBlock.getAttribute("data-anchor");
      if (startUnid && endUnid) {
        this.lastSelection = null;
        this.lastCrossBlockSelection = {
          startUnid,
          startOffset: contentOffsetOf(startBlock, range.startContainer, range.startOffset),
          endUnid,
          endOffset: contentOffsetOf(endBlock, range.endContainer, range.endOffset),
        };
      }
      return;
    }
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    this.lastCrossBlockSelection = null;
    const span = selectionSpanIn(block);
    if (span) this.lastSelection = { unid, span };
  };

  /** Start tracking a normal primary-button text drag inside one editable block. */
  private readonly onMouseDown = (event: MouseEvent): void => {
    this.verticalGoal = null;    // a click ends a run of vertical steps, wherever it puts the caret
    if (this.closed || !this.options.editable || event.button !== 0) return;
    if (this.extendSelectionByClick(event)) { this.clearDragSelection(); return; }
    const target = event.target instanceof Node ? event.target : null;
    const origin = this.editableBlockOf(target);
    // A list item's number is no place for the caret, and text typed after a click on it went nowhere: the caret goes to
    // the start of the item's text instead (issue #1928).
    if (origin && target instanceof Element && target.closest("[data-list-marker]")) {
      event.preventDefault();
      placeCaretAtStart(origin);
      return;
    }
    if (!origin || isInMarker(target)) return;
    const anchor = caretPointFromClient(document, event.clientX, event.clientY);
    if (!anchor || this.editableBlockOf(anchor.node) !== origin) return;
    this.clearDragSelection();
    this.dragSelection = {
      anchor,
      origin,
      crossedBlockBoundary: false,
      focus: null,
      frame: null,
    };
  };

  /**
   * Apply the latest cross-block endpoint after the browser finishes its native mousemove
   * selection update. Firefox rewrites Selection back into the originating contenteditable after
   * event dispatch even when mousemove is cancelled; writing in requestAnimationFrame wins that
   * race and happens before paint. Coalescing also avoids rebuilding a Range for every raw pointer
   * event when the mouse is moving faster than the display can refresh.
   */
  private queueDragSelection(drag: CrossBlockDragSelection, focus: DomSelectionPoint): void {
    drag.focus = focus;
    if (drag.frame !== null) return;
    const view = this.container.ownerDocument.defaultView;
    if (!view) {
      setSelectionBetween(drag.anchor, focus);
      return;
    }
    drag.frame = view.requestAnimationFrame(() => {
      drag.frame = null;
      if (this.dragSelection !== drag || !drag.focus) return;
      setSelectionBetween(drag.anchor, drag.focus);
    });
  }

  /** Cancel a queued repaint and discard the current gesture. */
  private clearDragSelection(): void {
    const drag = this.dragSelection;
    if (drag && drag.frame !== null) {
      this.container.ownerDocument.defaultView?.cancelAnimationFrame(drag.frame);
    }
    this.dragSelection = null;
  }

  /**
   * Browsers fence native mouse selection at a contenteditable host boundary. Once a drag reaches
   * another block in the same OOXML story, take over just that gesture and create the cross-block
   * Selection the editor's existing multi-block command path consumes. Intra-block selection stays
   * entirely native, and separate hosts remain intact for safe per-anchor commits.
   */
  private readonly onMouseMove = (event: MouseEvent): void => {
    const drag = this.dragSelection;
    if (!drag) return;
    if ((event.buttons & 1) === 0) {
      this.clearDragSelection();
      return;
    }
    const focus = caretPointFromClient(document, event.clientX, event.clientY);
    if (!focus || isInMarker(focus.node)) return;
    const focusBlock = this.editableBlockOf(focus.node);
    if (!focusBlock || this.ownerRoot(focusBlock) !== this.ownerRoot(drag.origin)) return;
    if (focusBlock !== drag.origin) drag.crossedBlockBoundary = true;
    if (!drag.crossedBlockBoundary) return;
    event.preventDefault();
    this.queueDragSelection(drag, focus);
  };

  /** Commit the final cross-block endpoint before releasing the gesture state. */
  private readonly onMouseUp = (event: MouseEvent): void => {
    const drag = this.dragSelection;
    if (!drag) return;
    if (drag.crossedBlockBoundary) {
      const focus = caretPointFromClient(document, event.clientX, event.clientY);
      const focusBlock = focus ? this.editableBlockOf(focus.node) : null;
      if (focus && focusBlock && this.ownerRoot(focusBlock) === this.ownerRoot(drag.origin)) {
        event.preventDefault();
        setSelectionBetween(drag.anchor, focus);
        this.extendedSelection = { anchor: drag.anchor, focus };
      }
    }
    this.clearDragSelection();
  };

  /** The editable block (contenteditable [data-anchor]) containing `node`, if any, within this editor.
   *  Fenced by `container`, not `editRoot`, so header/footer band blocks — which live outside the
   *  body edit root by design — also register. The fence still rejects other editors on the page. */
  private editableBlockOf(node: Node | null): HTMLElement | null {
    if (!node) return null;
    const start = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement;
    const block = start?.closest<HTMLElement>('[data-anchor][contenteditable="true"]') ?? null;
    return block && this.container.contains(block) ? block : null;
  }

  /**
   * The root owning `el`'s sibling block list: its header/footer band's story container, else the
   * body edit root. Keeps a multi-block selection from spanning a band and the body, whose block
   * lists belong to different OOXML parts.
   */
  private ownerRoot(el: HTMLElement): HTMLElement {
    return this.region?.blockRootOf(el) ?? this.editRoot;
  }

  /** True when `el` is a header/footer band block rather than a body block. */
  private isBandBlock(el: HTMLElement): boolean {
    return !!this.region?.contains(el);
  }

  /**
   * Repaint after an edit to `block` that would otherwise remount the whole document: a band
   * repaints only itself (a story is one to three paragraphs), leaving the body DOM — and the
   * user's place in it — untouched; a body edit reconciles incrementally. `forceRemount` is
   * for ops whose repaint provably needs whole-document context the reconciler cannot see:
   * list membership/level changes (sibling numbering shifts without sibling XML changing)
   * and border-div regrouping (HR insert, clearBorders).
   */
  private refreshAfter(block: HTMLElement, focusIndex: number, caretAtEnd = false, forceRemount = false): void {
    const band = this.region?.bandOf(block);
    if (band) {
      this.region!.refresh(this.region!.whichOf(band));
      return;
    }
    if (forceRemount) this.remount(focusIndex, caretAtEnd);
    else this.reconcile(focusIndex, caretAtEnd);
  }

  /** Open a document, render it into `container`, and wire up editing. */
  static open(
    container: HTMLElement,
    bytes: Uint8Array,
    exports: DocxEditorExports,
    options: DocxEditorOptions = {},
  ): DocxEditor {
    const opts = DocxEditor.resolveOptions(options);
    const editor = DocxEditor.openSession(container, bytes, exports, opts);
    try {
      editor.refreshAnchorMap();
      if (opts.headerFooter) editor.createRegion();
      // First paint goes through the session-attached editor render when the bundle has it, so
      // the comment markup (and everything else in the profile) is exactly what a remount will
      // produce; older bundles take the bytes path with the same profile.
      const fullHtml = editor.renderFullHtml(bytes);
      if (opts.paginated) editor.mountPaginated(fullHtml);
      else editor.mountHtml(fullHtml);
      editor.finishMount();
      return editor;
    } catch (error) {
      editor.close();
      throw error;
    }
  }

  /**
   * Open a document without holding the main thread for the whole mount (issue #776).
   *
   * {@link open} renders and wires the entire document in one synchronous task, which on a
   * long document is the largest single block of a reading-and-editing session. This variant
   * pays only the session open up front, then mounts the document in windows of body units,
   * yielding to the event loop between them: the chrome — stylesheet, section wrappers with
   * their page geometry, footnote and endnote sections — comes from one cheap engine render
   * that sees no body content, and each window from the engine's block renderer, which lays
   * units out exactly as the full render does (the plan's border-box grouping is never split).
   * The DOM that results is the one {@link open} produces; blocks already mounted are editable
   * while later windows are still landing, and edits made meanwhile are honoured because every
   * window renders from the live session.
   *
   * Paginated mounts assemble the windows off-screen and paginate once at the end, since
   * pagination is a one-shot flow over the whole document; the main thread is still free
   * between windows, and `onProgress` lets a host show the fill.
   *
   * A bundle that predates the windowed renders mounts synchronously, exactly like {@link open}.
   */
  static async openAsync(
    container: HTMLElement,
    bytes: Uint8Array,
    exports: DocxEditorExports,
    options: DocxEditorOpenAsyncOptions = {},
  ): Promise<DocxEditor> {
    const bridge = exports.DocxSessionBridge;
    if (
      typeof bridge.RenderEditorChromeHtml !== "function"
      || typeof bridge.RenderEditorRangeHtml !== "function"
      || typeof bridge.ListRenderedBlocks !== "function"
    ) {
      return DocxEditor.open(container, bytes, exports, options);
    }
    const opts = DocxEditor.resolveOptions(options);
    const editor = DocxEditor.openSession(container, bytes, exports, opts);
    try {
      editor.refreshAnchorMap();
      if (opts.headerFooter) editor.createRegion();
      await editor.mountWindowed(
        Math.max(1, Math.floor(options.windowSize ?? 24)),
        options.onProgress,
      );
      editor.finishMount();
      return editor;
    } catch (error) {
      editor.close();
      throw error;
    }
  }

  private static resolveOptions(options: DocxEditorOptions): DocxEditor["options"] {
    return {
      cssPrefix: options.cssPrefix ?? "docx-",
      fabricateClasses: options.fabricateClasses ?? false,
      editable: options.editable ?? true,
      paginated: options.paginated ?? false,
      scale: options.scale ?? 1,
      columnWidth: options.columnWidth ?? "section",
      fitToWidth: options.fitToWidth ?? true,
      headerFooter: options.headerFooter ?? false,
      blockDrag: options.blockDrag ?? false,
      trackedChanges: options.trackedChanges ?? TrackedChangeMode.Accept,
      showRevisions: options.showRevisions,
      revisionAuthor: options.revisionAuthor ?? "docxodus",
      revisionIdentities: options.revisionIdentities?.map(identity => ({...identity})) ?? null,
      comments: options.comments ?? true,
      commentAuthor: options.commentAuthor ?? options.revisionAuthor ?? "Reviewer",
      onEdit: options.onEdit,
      onEditFailed: options.onEditFailed,
      onMove: options.onMove,
      onStoryChange: options.onStoryChange,
      onCommentsChange: options.onCommentsChange,
    };
  }

  private static openSession(
    container: HTMLElement,
    bytes: Uint8Array,
    exports: DocxEditorExports,
    opts: DocxEditor["options"],
  ): DocxEditor {
    // NOT persistAnchorIds: that setting applies to every Save on the session, so it put the
    // projector's Unid bookkeeping into the bytes the USER downloads — ~6x the file size for
    // attributes no renderer reads. Only the remount's re-render needs id stability across a
    // save/re-render hop, and it asks for that per call via SaveWithAnchorIds.
    // emitMarkdownPatch off: the editor re-renders from HTML, never from markdown patches,
    // so paying a whole-document re-projection per op would be dead weight.
    requireRevisionIdentitySupport(exports.DocxSessionBridge, opts.revisionIdentities);
    const handle = exports.DocxSessionBridge.OpenSession(bytes, JSON.stringify({
      emitMarkdownPatch: false,
      trackedChanges: trackedChangeWireName(opts.trackedChanges),
      revisionAuthor: opts.revisionAuthor,
      revisionIdentities: opts.revisionIdentities,
    }));
    return new DocxEditor(container, exports, handle, opts);
  }

  /** The steps every mount ends with once the body is in the DOM. */
  private finishMount(): void {
    this.syncRegionToBody();
    this.setupBlockDrag();
    if (this.options.comments) this.createGutter();
  }

  /**
   * The windowed mount behind {@link openAsync}: chrome first, then body units in plan order,
   * a group-aligned window per task. See {@link openAsync} for the contract.
   */
  private async mountWindowed(
    windowSize: number,
    onProgress?: (mounted: number, total: number) => void,
  ): Promise<void> {
    const bridge = this.exports.DocxSessionBridge;
    // The full render stamps source anchor ids on every unit; the windows must too, or the DOM
    // would differ from open()'s by exactly that attribute.
    const profile = JSON.stringify({ ...JSON.parse(this.editorRenderProfile()), stampAnchors: true });
    const chrome = bridge.RenderEditorChromeHtml!(this.handle, profile);
    if (chrome.trimStart().startsWith("{")) {
      throw new Error((JSON.parse(chrome) as { error?: string }).error ?? "chrome render failed");
    }
    const parsed = new DOMParser().parseFromString(chrome, "text/html");
    // The chrome renders an empty carrier paragraph where each section break and note reference
    // was; those are not units and go before anything lands. Everything else inside a section
    // wrapper is chrome that stays — page view puts the endnotes section in the last one.
    parsed.body.querySelectorAll<HTMLElement>(`[data-section-index] > [data-anchor="${CHROME_CARRIER_ANCHOR}"]`)
      .forEach((el) => el.remove());
    const styles = Array.from(parsed.querySelectorAll("style")).map((s) => s.outerHTML).join("");
    const flow = document.createElement("div");
    flow.className = "docx-body-flow";
    flow.innerHTML = parsed.body.innerHTML;
    const hosts = new Map<number, HTMLElement>();
    flow.querySelectorAll<HTMLElement>("[data-section-index]").forEach((el) =>
      hosts.set(Number(el.getAttribute("data-section-index")), el));
    const attachNow = !this.options.paginated;
    // A flow mount wires blocks as they land — the chrome's own (footnote and endnote
    // paragraphs) now, each window's as it arrives — the way open() wires everything under
    // the flow. A paginated mount hands the paginator unwired HTML and wires the page clones
    // afterwards, exactly as open() does; wiring first would leave the paginator's
    // contenteditable="false" stamp on every band paragraph.
    const wireNow = attachNow && this.options.editable;
    if (wireNow) this.wireBlocks(flow);
    if (attachNow) {
      this.region?.detachPages();
      this.container.innerHTML = styles;
      this.readoptGutter();
      this.container.appendChild(flow);
      this.editRoot = flow;
    }

    const plan = JSON.parse(this.renderPlanJson()) as RenderPlan & { error?: string };
    if (plan.error) throw new Error(plan.error);
    const units = plan.body;
    const sectionOf = new Map(units.map((u) => [unidOf(u.id), u.section ?? 0]));
    const mounted = new Set<string>();
    const place = (el: HTMLElement, sameHostAs?: HTMLElement): HTMLElement => {
      // Per-block converter output carries the XHTML xmlns; a full render only has it on the
      // document root, and open()'s DOM is the contract.
      el.removeAttribute("xmlns");
      const unit = el.hasAttribute("data-anchor") ? el : el.querySelector<HTMLElement>("[data-anchor]");
      const unid = unit?.getAttribute("data-anchor") ?? "";
      const host = sameHostAs ?? hosts.get(sectionOf.get(unid) ?? 0) ?? hosts.values().next().value ?? flow;
      // Units precede the chrome a section wrapper already holds (page view's endnotes section).
      host.insertBefore(el, host.querySelector(":scope > section.endnotes"));
      if (wireNow) {
        // wireBlocks wires a root's descendants; the node itself may be the unit.
        if (el.hasAttribute("data-anchor")) this.wireBlock(el);
        this.wireBlocks(el);
      }
      unit && mounted.add(unid);
      el.querySelectorAll("[data-anchor]").forEach((n) => mounted.add(n.getAttribute("data-anchor")!));
      return host;
    };
    for (let start = 0; start < units.length;) {
      let end = Math.min(start + windowSize, units.length);
      // Never cut through a border box: extend to the end of the group the window stopped in.
      while (end < units.length && units[end].group !== undefined && units[end].group === units[end - 1].group) end++;
      const window = units.slice(start, end);
      const rendered = JSON.parse(bridge.RenderEditorRangeHtml!(
        this.handle, JSON.stringify(window.map((u) => u.id)), profile,
      )) as string[] | { error?: string };
      if (!Array.isArray(rendered)) throw new Error(rendered.error ?? "window render failed");
      for (const html of rendered) {
        // One rendered node can parse into several elements: the HTML parser closes a paragraph
        // at a block-level child (page view's page-break marker div), exactly as it does for the
        // full render's string, so every element it produced lands in order in the unit's section.
        let host: HTMLElement | undefined;
        for (const el of Array.from(new DOMParser().parseFromString(html, "text/html").body.children)) {
          host = place(el as HTMLElement, host);
        }
      }
      // A unit the range render could not place (a box that would have straddled the window)
      // still lands, on its own, through the per-block renderer.
      for (const unit of window) {
        if (mounted.has(unidOf(unit.id))) continue;
        const el = this.renderInto(unit.id);
        if (el) place(el);
      }
      start = end;
      onProgress?.(start, units.length);
      if (start < units.length) await yieldToEventLoop();
    }

    if (attachNow) {
      this.stampPlanState();
      if (this.region) this.dockBands(flow);
      this.viewport.attach(flow, true);
    } else {
      // Pagination is a one-shot flow over the whole document: hand it the assembled document
      // the way open() hands it the full render — head content (the meta tags, the title and
      // the stylesheet, which the paginator keeps in the flow) followed by the body.
      this.mountPaginated(parsed.head.innerHTML + flow.innerHTML);
    }
  }

  /**
   * Open a fresh, blank document (a "New document" — single empty paragraph, Normal style,
   * US-Letter section) and wire up editing. The seed bytes come from the WASM bridge so the
   * result opens cleanly in Word too.
   */
  static openBlank(
    container: HTMLElement,
    exports: DocxEditorExports,
    options: DocxEditorOptions = {},
  ): DocxEditor {
    return DocxEditor.open(container, exports.DocxSessionBridge.CreateBlankDocx(), exports, options);
  }

  /** Lossless DOCX bytes reflecting all edits. */
  save(): Uint8Array {
    this.assertOpen();
    return this.exports.DocxSessionBridge.Save(this.handle);
  }

  /** Monotonic committed document version, when supported by the loaded engine. */
  get version(): number | null {
    this.assertOpen();
    const value = this.exports.DocxSessionBridge.GetVersion?.(this.handle);
    return value ? (JSON.parse(value) as { version: number }).version : null;
  }

  /** Release the underlying WASM session. The editor is unusable afterward. */
  close(): void {
    if (this.closed) return;
    this.closed = true;
    this.container.removeEventListener("copy", this.onCopy);
    this.container.removeEventListener("cut", this.onCut);
    this.container.removeEventListener("paste", this.onPasteOverBlocks);
    if (typeof document !== "undefined") {
      document.removeEventListener("selectionchange", this.onSelectionChange);
      document.removeEventListener("copy", this.onCopy);
      document.removeEventListener("cut", this.onCut);
      document.removeEventListener("mousedown", this.onMouseDown, true);
      document.removeEventListener("mousemove", this.onMouseMove, true);
      document.removeEventListener("mouseup", this.onMouseUp, true);
    }
    this.clearDragSelection();
    this.clearFindMatches();
    this.teardownBlockDrag();
    this.gutter?.dispose();
    this.gutter = null;
    try {
      this.region?.detachPages();
    } finally {
      // Detaching runs the host's story callback; whatever it throws, the editor lets go of what it holds.
      this.viewport.dispose();
      this.keepFieldTextsNow();
      this.fieldTextKeeper?.disconnect();
      this.fieldTexts.release();
      this.exports.DocxSessionBridge.CloseSession(this.handle);
    }
  }

  /**
   * Switch between continuous and paginated rendering WITHOUT losing edits. Re-renders from the
   * LIVE session, so every committed edit (and the undo/redo history) survives the toggle — unlike
   * re-opening the original bytes, which silently discards session edits. No-op if already `value`.
   */
  setPaginated(value: boolean): void {
    this.assertOpen();
    if (this.options.paginated === value) return;
    this.options.paginated = value;
    this.remount();
  }

  /** The editor's current DOM (for inspection/tests). */
  get root(): HTMLElement {
    return this.container;
  }

  /**
   * Move a fully rendered candidate into the host's stable public surface.
   * Internal editor chrome that binds directly to the container is recreated there;
   * document blocks and their listeners move with the DOM nodes.
   */
  adoptContainer(container: HTMLElement): void {
    this.assertOpen();
    if (container === this.container) return;
    this.teardownBlockDrag();
    this.gutter?.dispose();
    this.gutter = null;
    const previous = this.container;
    previous.removeEventListener("copy", this.onCopy);
    previous.removeEventListener("cut", this.onCut);
    previous.removeEventListener("paste", this.onPasteOverBlocks);
    // Disconnecting drops the records of what landed in the old container this task, so what moves is kept here.
    this.fieldTextKeeper?.disconnect();
    container.replaceChildren(...Array.from(previous.childNodes));
    this.fieldTexts.keepIn(container);
    this.container = container;
    this.fieldTextKeeper?.observe(container, FIELD_TEXT_KEEPER_SCOPE);
    container.addEventListener("copy", this.onCopy);
    container.addEventListener("cut", this.onCut);
    container.addEventListener("paste", this.onPasteOverBlocks);
    this.viewport.adoptHost(container);
    this.setupBlockDrag();
    if (this.options.comments) this.createGutter();
  }

  /**
   * The zoom the viewport is currently applying (1 = 100%). Below 1 the page is wider than the
   * host and has been scaled to fit rather than reflowed — the honest thing to show a user who
   * is wondering why a phone shows the whole page.
   */
  get zoom(): number {
    return this.viewport.scale;
  }

  /**
   * The live `DocxSession` handle backing this editor — the model of record.
   *
   * Surfaced because chrome around the editor (the anchor rail) reports it as engine
   * state, and reaching into the private field from a host page only worked because
   * the bundle erases TypeScript's visibility.
   */
  get sessionHandle(): number {
    return this.handle;
  }

  /**
   * Repaint from the live session after it was mutated OUTSIDE the editor's own
   * commands — a host driving {@link sessionHandle} directly (an agent pipeline,
   * `raw.replaceXml`, a batch import). Continuous mode patches incrementally from
   * the render plan (a Unid-preserving single-block mutation repaints just that
   * block); paginated mode — or anything the reconciler cannot prove — remounts.
   * The editor cannot observe external mutations, so the host owns calling this
   * once per mutation batch.
   */
  refresh(): void {
    this.assertOpen();
    this.reconcile();
  }

  /** Move one top-level body block relative to another and repaint from the live session. */
  moveBlock(
    sourceAnchorId: string,
    targetAnchorId: string,
    position: "before" | "after",
  ): boolean {
    this.assertOpen();
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.MoveBlock !== "function") return false;
    const res = this.parseEdit(
      bridge.MoveBlock(this.handle, sourceAnchorId, targetAnchorId, position),
    );
    if (!res.success) {
      // The engine's message names an OOXML construct ("a section-break paragraph"); the live
      // region is read aloud, so announce the outcome and keep the raw reason for debugging.
      this.lastMoveError = res.error?.message ?? null;
      this.announceBlockMove("This block cannot be moved there.");
      return false;
    }
    if (
      (res.created?.length ?? 0) === 0 &&
      (res.modified?.length ?? 0) === 0 &&
      (res.removed?.length ?? 0) === 0
    ) {
      this.announceBlockMove("The block is already in that position.");
      return true;
    }

    // A tracked move creates the moved block; any other created block is a paragraph a table needed.
    const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
    const destination = (tracked && res.created?.[0]) || res.modified?.[0];
    // Both modes reconcile. A direct move relocates the existing element, so the reconciler moves
    // the exact DOM node it already has. Review rendering additionally rewrites the SOURCE in
    // place — it becomes the move-from half — and that is visible to the diff because the plan
    // signs every unit with a content hash, so the source diffs as an in-place substitution.
    // This used to remount, which on a real charter is seconds for a one-block change.
    this.reconcile();

    const moved = destination
      ? this.bodyUnitNodes().find((el) => el.getAttribute("data-anchor") === destination.unid)
      : null;
    if (moved) {
      moved.classList.add("docx-block-move-flash");
      moved.addEventListener("animationend", () => moved.classList.remove("docx-block-move-flash"), {
        once: true,
      });
      const focusTarget = EDITABLE_TAGS.has(moved.tagName)
        ? moved
        : moved.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]');
      if (focusTarget) {
        this.activeBlock = focusTarget;
        focusTarget.focus({ preventScroll: true });
      }
    }
    this.options.onMove?.({
      sourceAnchorId,
      destinationAnchorId: destination?.id ?? sourceAnchorId,
    });
    this.announceBlockMove("Block moved.");
    return true;
  }

  /** Resolve any rendered descendant to its top-level body move unit (tables stay whole). */
  private blockUnitOf(target: EventTarget | Node | null): HTMLElement | null {
    const node = target instanceof Node ? target : null;
    const el = node?.nodeType === Node.ELEMENT_NODE
      ? node as HTMLElement
      : node?.parentElement;
    if (!el || !this.editRoot.contains(el)) return null;
    // Climb rather than scan: this runs on every pointer move over the document, and listing
    // every anchored node to find the one containing the pointer is linear in the document.
    let unit: HTMLElement | null = null;
    for (
      let candidate = el.closest<HTMLElement>("[data-anchor]");
      candidate && this.editRoot.contains(candidate);
      candidate = candidate.parentElement?.closest<HTMLElement>("[data-anchor]") ?? null
    ) {
      unit = candidate;
    }
    if (!unit || unit.closest("section.footnotes, section.endnotes")) return null;
    return unit;
  }

  private isMovableBlockUnit(unit: HTMLElement | null): unit is HTMLElement {
    if (!unit || !this.anchorIdOf(unit)) return false;
    // A source representation of an existing tracked move/deletion is evidence, not a new
    // editable block. Its accepted counterpart remains draggable.
    if (unit.matches("[class$='row-del'], [class*='row-del ']") ||
        unit.querySelector("tr[class$='row-del'], tr[class*='row-del '], del[class$='move-from'], del[class*='move-from ']")
    ) return false;
    return unit.tagName === "TABLE" || EDITABLE_TAGS.has(unit.tagName);
  }

  private currentBlockDragSource(): HTMLElement | null {
    if (this.isMovableBlockUnit(this.blockDragSource) && this.blockDragSource.isConnected)
      return this.blockDragSource;
    const fromActive = this.blockUnitOf(this.activeBlock);
    if (this.isMovableBlockUnit(fromActive)) {
      this.blockDragSource = fromActive;
      return fromActive;
    }
    return null;
  }

  /**
   * The rectangle the floating handle may occupy: the window, narrowed by every ancestor that
   * clips its overflow.
   *
   * The handle is `position: fixed`, so it is placed in viewport coordinates and no ancestor's
   * overflow clips it for us. But the editor is routinely mounted inside a bounded scroller —
   * the ribbon puts its surface in one, inside a clipped card — and a block scrolled out of that
   * scroller has to take its handle with it rather than leave it parked over the host's chrome.
   *
   * Gated on the computed `overflow` rather than on whether an element scrolls right now, so the
   * answer does not depend on how much content happens to be loaded.
   */
  private blockHandleClipRect(): { top: number; right: number; bottom: number; left: number } {
    const view = this.container.ownerDocument.defaultView;
    const clip = {
      top: 0,
      left: 0,
      right: view?.innerWidth ?? Number.MAX_SAFE_INTEGER,
      bottom: view?.innerHeight ?? Number.MAX_SAFE_INTEGER,
    };
    for (let el: HTMLElement | null = this.editRoot; el; el = el.parentElement) {
      const style = view?.getComputedStyle(el);
      if (!style || (style.overflowX === "visible" && style.overflowY === "visible")) continue;
      const box = el.getBoundingClientRect();
      if (style.overflowY !== "visible") {
        clip.top = Math.max(clip.top, box.top);
        clip.bottom = Math.min(clip.bottom, box.bottom);
      }
      if (style.overflowX !== "visible") {
        clip.left = Math.max(clip.left, box.left);
        clip.right = Math.min(clip.right, box.right);
      }
    }
    return clip;
  }

  private showBlockHandle(unit: HTMLElement): void {
    const handle = this.blockDragHandle;
    if (!handle || !this.isMovableBlockUnit(unit)) return;
    const changed = unit !== this.blockDragSource;
    this.blockDragSource = unit;
    this.blockHandleWanted = true;
    // A block the engine will not move anywhere — one owning a section break, or already carrying
    // revision markup a tracked move would have to re-wrap — gets no handle rather than a handle
    // that always fails. Asking costs an engine round trip, so hovering only ever CONSUMES a
    // cached answer and schedules the ask for idle time; the drag start and the menu ask for
    // real. Merely moving the pointer across the document must not run document-scale work.
    const known = this.blockMoveTargetsFor(unit, { cachedOnly: true });
    if (known?.size === 0) {
      handle.style.display = "none";
      return;
    }
    if (changed && known === undefined) this.prefetchBlockMoveTargets(unit);
    const rect = unit.getBoundingClientRect();
    // The handle belongs to the editor's viewport, not the window's. A block scrolled out of that
    // viewport gets no handle at all: clamping one back into view would leave a grip sitting next
    // to a block that is not there — and clamping to the WINDOW, as this used to, parked it on
    // whatever chrome the host draws above the editor.
    const clip = this.blockHandleClipRect();
    if (
      rect.bottom <= clip.top || rect.top >= clip.bottom
      || rect.right <= clip.left || rect.left >= clip.right
    ) {
      // A gesture in flight owns the handle: it is the drag's own source element, and an open
      // move menu is anchored to it and hands focus back to it on Escape. Withdrawing it
      // mid-gesture is the same mistake as leaving it behind — mirror `hideBlockHandle`'s guard
      // and leave it where the gesture put it.
      if (!this.blockDragging && this.blockMoveMenu?.style.display !== "block")
        handle.style.display = "none";
      return;
    }
    handle.style.display = "flex";
    // A block only partly in view keeps its handle, pulled to the edge it is disappearing past.
    const top = rect.top
      + (unit.tagName === "TABLE" ? 6 : Math.max(0, (rect.height - BLOCK_HANDLE_HEIGHT) / 2));
    // A list item's number hangs left of its paragraph's box: the handle goes left of the number, which a click puts the
    // caret beside (#1928), rather than over it, where a click on the number opened the move menu (issue #1940). A hidden
    // number (w:vanish) is drawn with no height and moves nothing.
    const number = listMarkerOf(unit)?.getBoundingClientRect();
    const left = number && number.width > 0 && number.height > 0 ? Math.min(rect.left, number.left) : rect.left;
    handle.style.left = `${clampToRange(
      left - (BLOCK_HANDLE_WIDTH + BLOCK_HANDLE_GAP),
      clip.left,
      clip.right - BLOCK_HANDLE_WIDTH,
    )}px`;
    handle.style.top = `${clampToRange(top, clip.top, clip.bottom - BLOCK_HANDLE_HEIGHT)}px`;
    const preview = blockPreviewText(unit);
    handle.setAttribute("aria-label", preview ? `Move block: ${preview}` : "Move block");
  }

  private hideBlockHandle(): void {
    if (this.blockDragging || this.blockMoveMenu?.style.display === "block") return;
    this.blockHandleWanted = false;
    if (this.blockDragHandle) this.blockDragHandle.style.display = "none";
  }

  private positionBlockHandle(): void {
    const source = this.currentBlockDragSource();
    if (source && this.blockHandleWanted) this.showBlockHandle(source);
  }

  /** Draw the drop line on `zone`'s requested edge, or take it away when there is no target. */
  private paintDropIndicator(data: Record<string | symbol, unknown>): void {
    const indicator = this.blockDropIndicator;
    const zone = data.zone as BlockDropZone | undefined;
    if (!indicator) return;
    if (!zone) {
      this.hideDropIndicator();
      return;
    }
    const y = Math.round(this.dropEdgeY(zone, data.position === "after" ? "after" : "before")
      + this.dropZoneShift()) - 1;
    // Position before revealing, so the entry fade never plays at a stale spot.
    indicator.style.transform = `translate3d(${Math.round(zone.left)}px, ${y}px, 0)`;
    indicator.style.width = `${Math.max(24, Math.round(zone.width))}px`;
    indicator.style.display = "block";
  }

  /**
   * Where to draw the line for an insertion on `position` of `zone` — the MIDDLE of the gap to
   * the neighbour on that side, not the zone's own border-box edge. A paragraph's `w:spacing`
   * becomes a CSS margin, which sits outside the box, so drawing on the edge underlines the
   * block's last line instead of reading as a gap between two blocks. Falls back to the raw edge
   * at the ends of the flow, and degrades to the same value when blocks are contiguous.
   */
  private dropEdgeY(zone: BlockDropZone, position: "before" | "after"): number {
    const neighbour = this.dropZones[zone.index + (position === "after" ? 1 : -1)];
    // At the ends of the flow there is nothing to bisect against, so half the block's own
    // margin stands in for half the gap — the same position, one contributor instead of two.
    if (!neighbour) {
      return position === "after"
        ? zone.bottom + zone.marginAfter / 2
        : zone.top - zone.marginBefore / 2;
    }
    return position === "after"
      ? (zone.bottom + neighbour.top) / 2
      : (neighbour.bottom + zone.top) / 2;
  }

  private hideDropIndicator(): void {
    if (this.blockDropIndicator) this.blockDropIndicator.style.display = "none";
  }

  private announceBlockMove(message: string): void {
    const live = this.blockMoveLive;
    if (!live) return;
    live.textContent = "";
    this.container.ownerDocument.defaultView?.setTimeout(() => { live.textContent = message; }, 0);
  }

  /**
   * Ask the engine which anchors the current source may move next to. One call per drag source,
   * so the UI offers only drops MoveBlock will accept — a document with section breaks is
   * partitioned into regions, and drawing an indicator across one only to fail the drop was the
   * behaviour this replaces. Null (no bridge support) keeps the previous offer-everything path.
   */
  private refreshBlockMoveTargets(source: HTMLElement | null): void {
    this.blockMoveTargets = source ? this.blockMoveTargetsFor(source) ?? null : null;
  }

  /**
   * This block's legal destinations, from the memo when it is there. Returns `undefined` — not
   * `null` — for "not asked yet", so a caller can tell an unknown answer from the engine's
   * "no bridge support, offer everything" one.
   */
  private blockMoveTargetsFor(
    source: HTMLElement,
    options: { cachedOnly?: boolean } = {},
  ): Map<string, { before: boolean; after: boolean }> | null | undefined {
    const bridge = this.exports.DocxSessionBridge;
    const sourceId = this.anchorIdOf(source);
    if (!sourceId || typeof bridge.ValidMoveTargets !== "function") return null;
    if (this.blockMoveTargetCache.has(sourceId)) return this.blockMoveTargetCache.get(sourceId);
    if (options.cachedOnly) return undefined;

    let targets: Map<string, { before: boolean; after: boolean }> | null;
    try {
      const parsed = JSON.parse(bridge.ValidMoveTargets(this.handle, sourceId)) as Array<
        { anchorId: string; before: boolean; after: boolean }
      >;
      targets = new Map(parsed.map((t) => [t.anchorId, { before: t.before, after: t.after }]));
    } catch {
      targets = null;
    }
    this.blockMoveTargetCache.set(sourceId, targets);
    return targets;
  }

  /**
   * Ask for the hovered block's destinations off the interaction path, and hide the handle if
   * the answer comes back empty and that block is still the one under the pointer. The handle
   * therefore appears immediately on hover and withdraws a beat later on the rare immovable
   * block, instead of every hover paying for the query up front.
   */
  private prefetchBlockMoveTargets(source: HTMLElement): void {
    const view = this.container.ownerDocument.defaultView;
    if (!view) return;
    this.blockMoveTargetPrefetch?.();
    const run = (): void => {
      this.blockMoveTargetPrefetch = null;
      // The pointer has moved on (or the DOM was repainted) — the answer is no longer wanted.
      if (this.closed || !source.isConnected || this.blockDragSource !== source) return;
      if (this.blockMoveTargetsFor(source)?.size === 0 && this.blockDragHandle)
        this.blockDragHandle.style.display = "none";
    };
    const idle = (view as unknown as {
      requestIdleCallback?: (cb: () => void, opts?: { timeout: number }) => number;
      cancelIdleCallback?: (id: number) => void;
    });
    if (idle.requestIdleCallback && idle.cancelIdleCallback) {
      const id = idle.requestIdleCallback(run, { timeout: 500 });
      this.blockMoveTargetPrefetch = () => idle.cancelIdleCallback!(id);
    } else {
      const id = view.setTimeout(run, 0);
      this.blockMoveTargetPrefetch = () => view.clearTimeout(id);
    }
  }

  /**
   * Whether `unit` is a legal destination for the current drag source — for a SPECIFIC side when
   * one is given. A cross-block range or a section break between the blocks can make one side
   * legal and the other not, so "this target is reachable" is not enough to pick a position.
   */
  private isValidMoveTarget(unit: HTMLElement, position?: "before" | "after"): boolean {
    if (!this.blockMoveTargets) return true; // no bridge support: engine stays the only gate
    const id = this.anchorIdOf(unit);
    const sides = id ? this.blockMoveTargets.get(id) : undefined;
    if (!sides) return false;
    return position ? sides[position] : sides.before || sides.after;
  }

  /** Measure every movable block once, at drag start. See `BlockDropZone`. */
  private captureDropZones(): void {
    const view = this.container.ownerDocument.defaultView;
    this.dropZoneScroller = this.scrollContainer();
    this.dropZoneOrigin = this.scrollOffsetSum();
    this.dropZones = [];
    const boxes: HTMLElement[] = [];
    for (const unit of this.bodyUnitNodes()) {
      const anchorId = this.isMovableBlockUnit(unit) ? this.anchorIdOf(unit) : null;
      if (!anchorId) continue;
      const box = this.unitWrapperOf(unit);
      const rect = box.getBoundingClientRect();
      boxes.push(box);
      this.dropZones.push({
        unit, anchorId, index: this.dropZones.length,
        top: rect.top, bottom: rect.bottom, left: rect.left, width: rect.width,
        marginBefore: 0, marginAfter: 0,
      });
    }
    // Only the flow's two ends ever consult a margin, so only they are worth a style read.
    const ends = new Set([0, this.dropZones.length - 1].filter((i) => i >= 0 && i < boxes.length));
    for (const i of ends) {
      const style = view?.getComputedStyle(boxes[i]);
      this.dropZones[i].marginBefore = parseFloat(style?.marginTop ?? "0") || 0;
      this.dropZones[i].marginAfter = parseFloat(style?.marginBottom ?? "0") || 0;
    }
  }

  private scrollOffsetSum(): number {
    const view = this.container.ownerDocument.defaultView;
    return (view?.scrollY ?? 0) + (this.dropZoneScroller?.scrollTop ?? 0);
  }

  /** How far the measured boxes have travelled since capture, from scrolling (drag autoscroll). */
  private dropZoneShift(): number {
    return this.dropZoneOrigin - this.scrollOffsetSum();
  }

  /**
   * Where a drop at `clientY` lands, or null when nothing there is legal.
   *
   * Resolution is by VERTICAL GEOMETRY over the measured blocks, not by which element the pointer
   * is over: the drag handle floats in the page margin, so a drag straight down the gutter — the
   * natural gesture — never crosses a paragraph box, and element hit testing gave those drags no
   * indicator and no drop at all. The nearest block by vertical distance is the target; the half
   * the pointer is in picks the side, snapped to the other side when only that one is legal
   * (a section break or a cross-block range usually makes exactly one side illegal). When neither
   * side is legal — the pointer is in a region this block cannot reach — there is no drop, and
   * nothing is drawn.
   */
  private resolveDropAt(clientY: number): { zone: BlockDropZone; position: "before" | "after" } | null {
    const y = clientY - this.dropZoneShift();
    let best: BlockDropZone | null = null;
    let bestGap = Infinity;
    for (const zone of this.dropZones) {
      const gap = y < zone.top ? zone.top - y : y > zone.bottom ? y - zone.bottom : 0;
      if (gap < bestGap) {
        best = zone;
        bestGap = gap;
      }
      if (gap === 0) break; // inside this block; zones are in document order and never overlap
    }
    if (!best || best.unit === this.blockDragSource) return null;
    const preferred = y < (best.top + best.bottom) / 2 ? "before" : "after";
    if (this.isValidMoveTarget(best.unit, preferred)) return { zone: best, position: preferred };
    const other = preferred === "before" ? "after" : "before";
    return this.isValidMoveTarget(best.unit, other) ? { zone: best, position: other } : null;
  }

  private closeBlockMoveMenu(restoreFocus = false): void {
    if (!this.blockMoveMenu || !this.blockDragHandle) return;
    this.blockMoveMenu.style.display = "none";
    this.blockDragHandle.setAttribute("aria-expanded", "false");
    this.blockDragHandle.setAttribute("aria-pressed", "false");
    if (restoreFocus) this.blockDragHandle.focus({ preventScroll: true });
  }

  private openBlockMoveMenu(): void {
    const menu = this.blockMoveMenu;
    const handle = this.blockDragHandle;
    const source = this.currentBlockDragSource();
    if (!menu || !handle || !source) return;
    this.refreshBlockMoveTargets(source);
    menu.querySelectorAll<HTMLButtonElement>("button[data-move]").forEach((button) => {
      button.disabled = !this.blockMoveDestination(source, button.dataset.move ?? "");
    });
    const rect = handle.getBoundingClientRect();
    menu.style.display = "block";
    menu.style.left = `${Math.max(4, rect.right + 6)}px`;
    menu.style.top = `${Math.max(4, rect.top)}px`;
    handle.setAttribute("aria-expanded", "true");
    handle.setAttribute("aria-pressed", "true");
    menu.querySelector<HTMLButtonElement>("button:not(:disabled)")?.focus({ preventScroll: true });
  }

  /**
   * Resolve a move-menu action to the block it should land against, considering only destinations
   * the engine accepts. "Top"/"bottom" therefore mean the ends of the source's own movable region
   * — on a document with section breaks that is the section, not the document, which is what makes
   * the commands work at all there instead of always failing.
   */
  private blockMoveDestination(
    source: HTMLElement,
    action: string,
  ): { target: HTMLElement; position: "before" | "after" } | null {
    const units = this.bodyUnitNodes().filter((el) => this.isMovableBlockUnit(el));
    const index = units.indexOf(source);
    if (index < 0) return null;

    // Only pairs the engine accepts: a target can be reachable on one side and refused on the
    // other, so the SIDE is part of what makes a candidate valid.
    const position: "before" | "after" = action === "up" || action === "top" ? "before" : "after";
    const side = position === "before" ? units.slice(0, index) : units.slice(index + 1);
    const candidates = side.filter((el) => this.isValidMoveTarget(el, position));
    if (candidates.length === 0) return null;

    if (action === "up") return { target: candidates[candidates.length - 1], position };
    if (action === "down") return { target: candidates[0], position };
    if (action === "top") return { target: candidates[0], position };
    if (action === "bottom") return { target: candidates[candidates.length - 1], position };
    return null;
  }

  private runBlockMoveMenuAction(action: string): void {
    const source = this.currentBlockDragSource();
    if (!source) return;
    const destination = this.blockMoveDestination(source, action);
    this.closeBlockMoveMenu();
    if (!destination) return;
    const sourceId = this.anchorIdOf(source);
    const targetId = this.anchorIdOf(destination.target);
    if (sourceId && targetId) this.moveBlock(sourceId, targetId, destination.position);
  }

  /** The nearest ancestor that actually scrolls the document flow, for drag autoscroll. */
  private scrollContainer(): HTMLElement | null {
    const view = this.container.ownerDocument.defaultView;
    for (let el: HTMLElement | null = this.editRoot; el; el = el.parentElement) {
      const overflowY = view?.getComputedStyle(el).overflowY ?? "visible";
      if ((overflowY === "auto" || overflowY === "scroll") && el.scrollHeight > el.clientHeight)
        return el;
    }
    return null;
  }

  /** Mount one floating handle; PDD owns pointer dragging while the menu owns keyboard moves. */
  private setupBlockDrag(): void {
    if (!this.options.blockDrag || this.options.paginated || this.closed || this.blockDragHandle)
      return;
    const doc = this.container.ownerDocument;
    ensureBlockDragStyles(doc);

    const handle = doc.createElement("div");
    handle.className = "docx-block-handle";
    handle.textContent = "⠿";
    handle.tabIndex = 0;
    handle.setAttribute("role", "button");
    handle.setAttribute("contenteditable", "false");
    handle.setAttribute("aria-haspopup", "menu");
    handle.setAttribute("aria-expanded", "false");
    handle.setAttribute("aria-pressed", "false");

    const indicator = doc.createElement("div");
    indicator.className = "docx-block-drop-indicator";
    const menu = doc.createElement("div");
    menu.className = "docx-block-move-menu";
    menu.setAttribute("role", "menu");
    menu.innerHTML = `
      <button type="button" role="menuitem" data-move="up">Move up</button>
      <button type="button" role="menuitem" data-move="down">Move down</button>
      <button type="button" role="menuitem" data-move="top">Move to top</button>
      <button type="button" role="menuitem" data-move="bottom">Move to bottom</button>`;
    const live = doc.createElement("div");
    live.className = "docx-block-live-region";
    live.setAttribute("role", "status");
    live.setAttribute("aria-live", "polite");
    this.container.append(handle, indicator, menu, live);
    this.blockDragHandle = handle;
    this.blockDropIndicator = indicator;
    this.blockMoveMenu = menu;
    this.blockMoveLive = live;

    const onPointerMove = (event: PointerEvent): void => {
      // Keep the floating draggable stationary between pointerdown and native dragstart.
      // Repositioning it under the pointer during the browser's drag threshold cancels
      // drag initiation before PDD can receive dragstart.
      if (this.blockDragging || this.blockDragPointerDown) return;
      const unit = this.blockUnitOf(event.target);
      if (this.isMovableBlockUnit(unit)) this.showBlockHandle(unit);
    };
    const onFocusIn = (event: FocusEvent): void => {
      const unit = this.blockUnitOf(event.target);
      if (this.isMovableBlockUnit(unit)) this.showBlockHandle(unit);
    };
    const onPointerLeave = (event: PointerEvent): void => {
      const next = event.relatedTarget instanceof Node ? event.relatedTarget : null;
      if (next && (handle.contains(next) || menu.contains(next))) return;
      this.hideBlockHandle();
    };
    const onViewportChange = (): void => this.positionBlockHandle();
    this.container.addEventListener("pointermove", onPointerMove);
    this.container.addEventListener("focusin", onFocusIn);
    this.container.addEventListener("pointerleave", onPointerLeave);
    doc.addEventListener("scroll", onViewportChange, true);
    doc.defaultView?.addEventListener("resize", onViewportChange);
    this.blockDragCleanup.push(
      () => this.container.removeEventListener("pointermove", onPointerMove),
      () => this.container.removeEventListener("focusin", onFocusIn),
      () => this.container.removeEventListener("pointerleave", onPointerLeave),
      () => doc.removeEventListener("scroll", onViewportChange, true),
      () => doc.defaultView?.removeEventListener("resize", onViewportChange),
    );

    const onHandleClick = (): void => {
      if (menu.style.display === "block") this.closeBlockMoveMenu();
      else this.openBlockMoveMenu();
    };
    const onHandlePointerDown = (): void => { this.blockDragPointerDown = true; };
    const onPointerUp = (): void => { this.blockDragPointerDown = false; };
    const onHandleKeydown = (event: KeyboardEvent): void => {
      if (event.key !== "Enter" && event.key !== " ") return;
      event.preventDefault();
      onHandleClick();
    };
    const onMenuClick = (event: MouseEvent): void => {
      const button = (event.target as Element | null)?.closest<HTMLButtonElement>("button[data-move]");
      if (button && !button.disabled) this.runBlockMoveMenuAction(button.dataset.move ?? "");
    };
    const onMenuKeydown = (event: KeyboardEvent): void => {
      if (event.key === "Escape") { event.preventDefault(); this.closeBlockMoveMenu(true); }
    };
    handle.addEventListener("click", onHandleClick);
    handle.addEventListener("pointerdown", onHandlePointerDown);
    handle.addEventListener("keydown", onHandleKeydown);
    menu.addEventListener("click", onMenuClick);
    menu.addEventListener("keydown", onMenuKeydown);
    doc.addEventListener("pointerup", onPointerUp, true);
    doc.addEventListener("pointercancel", onPointerUp, true);
    this.blockDragCleanup.push(
      () => handle.removeEventListener("click", onHandleClick),
      () => handle.removeEventListener("pointerdown", onHandlePointerDown),
      () => handle.removeEventListener("keydown", onHandleKeydown),
      () => menu.removeEventListener("click", onMenuClick),
      () => menu.removeEventListener("keydown", onMenuKeydown),
      () => doc.removeEventListener("pointerup", onPointerUp, true),
      () => doc.removeEventListener("pointercancel", onPointerUp, true),
    );

    this.blockDragCleanup.push(draggable({
      element: handle,
      canDrag: () => !!this.currentBlockDragSource(),
      getInitialData: () => {
        const source = this.currentBlockDragSource();
        return { type: BLOCK_DRAG_TYPE, sourceAnchorId: source ? this.anchorIdOf(source) : undefined };
      },
      // The browser would otherwise ghost the 26px grip, which says nothing about what is moving.
      onGenerateDragPreview: ({ nativeSetDragImage }) => {
        const source = this.currentBlockDragSource();
        setCustomNativeDragPreview({
          nativeSetDragImage,
          getOffset: pointerOutsideOfPreview({ x: "14px", y: "10px" }),
          render: ({ container }) => {
            const chip = doc.createElement("div");
            chip.className = "docx-block-drag-preview";
            chip.textContent = (source && blockPreviewText(source)) || "Move block";
            container.appendChild(chip);
            return () => chip.remove();
          },
        });
      },
      onDragStart: () => {
        const source = this.currentBlockDragSource();
        this.blockDragging = true;
        handle.classList.add("docx-block-dragging");
        // After the preview snapshot, so the chip is not dimmed too.
        source?.classList.add("docx-block-drag-source");
        this.closeBlockMoveMenu();
        this.refreshBlockMoveTargets(source);
        this.captureDropZones();
      },
      onDrop: () => {
        this.blockDragging = false;
        this.blockDragPointerDown = false;
        this.dropZones = [];
        handle.classList.remove("docx-block-dragging");
        // Cleared by selector rather than from a captured reference: a completed move may have
        // re-rendered the block, and the node that carries the class outlives either handle on it.
        doc.querySelectorAll(".docx-block-drag-source")
          .forEach((el) => el.classList.remove("docx-block-drag-source"));
        this.hideDropIndicator();
      },
    }));
    // ONE drop target for the whole flow. Which block a drop belongs to is decided by
    // `resolveDropAt` from the pointer's vertical position, so the gutter the handle is dragged
    // down counts as being over the document — see that method.
    this.blockDragCleanup.push(dropTargetForElements({
      element: this.editRoot,
      canDrop: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
      getData: ({ input }) => {
        const hit = this.resolveDropAt(input.clientY);
        return hit
          ? { type: BLOCK_DRAG_TYPE, targetAnchorId: hit.zone.anchorId, position: hit.position, zone: hit.zone }
          : { type: BLOCK_DRAG_TYPE };
      },
      onDragEnter: ({ self }) => this.paintDropIndicator(self.data),
      onDrag: ({ self }) => this.paintDropIndicator(self.data),
      onDragLeave: () => this.hideDropIndicator(),
    }));
    this.blockDragCleanup.push(monitorForElements({
      canMonitor: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
      onDrop: ({ source, location }) => {
        this.hideDropIndicator();
        const drop = location.current.dropTargets[0]?.data;
        const sourceId = source.data.sourceAnchorId;
        const targetId = drop?.targetAnchorId;
        const position = drop?.position === "after" ? "after" : "before";
        if (typeof sourceId === "string" && typeof targetId === "string")
          this.moveBlock(sourceId, targetId, position);
        else
          // Released outside any valid target. Say so — a silent no-op reads as a broken drag.
          this.announceBlockMove("Move cancelled — the block was not dropped on a valid position.");
      },
    }));
    // Register on the element that actually scrolls. editRoot is the document flow — in the
    // ribbon surface the scroller is an ancestor of it, and registering the flow made Pragmatic
    // log "attached to an element that appears not to be scrollable" on every document open
    // while doing nothing.
    const scroller = this.scrollContainer();
    if (scroller) {
      this.blockDragCleanup.push(autoScrollForElements({
        element: scroller,
        canScroll: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
        getAllowedAxis: () => "vertical",
      }));
    }
    this.blockDragCleanup.push(autoScrollWindowForElements({
      canScroll: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
      getAllowedAxis: () => "vertical",
    }));
  }

  private teardownBlockDrag(): void {
    this.blockMoveTargetPrefetch?.();
    this.blockMoveTargetPrefetch = null;
    this.blockMoveTargetCache.clear();
    this.dropZones = [];
    this.dropZoneScroller = null;
    for (const cleanup of this.blockDragCleanup.splice(0)) cleanup();
    this.blockDragHandle?.remove();
    this.blockDropIndicator?.remove();
    this.blockMoveMenu?.remove();
    this.blockMoveLive?.remove();
    this.blockDragHandle = null;
    this.blockDropIndicator = null;
    this.blockMoveMenu = null;
    this.blockMoveLive = null;
    this.blockDragSource = null;
    this.blockHandleWanted = false;
    this.blockDragging = false;
    this.blockDragPointerDown = false;
  }

  // ─── internals ───────────────────────────────────────────────────────

  private assertOpen(): void {
    if (this.closed) throw new Error("DocxEditor is closed");
  }

  /**
   * Rebuild unid → full-anchor-id from the live session projection.
   *
   * Unids are CONTENT-ADDRESSED, so blocks with identical content in DIFFERENT parts collide —
   * e.g. a document with empty default/first/even header stories has one unid for several
   * header parts. A collision must resolve to the BODY entry: body blocks carry only
   * `data-anchor` (the bare unid) and have nothing else to resolve through, whereas a
   * header/footer band block carries its full anchor in `data-hf-anchor` and is resolved from
   * that (see `anchorIdOf`). Letting a non-body scope win here would silently redirect a body
   * edit into a header part.
   */
  private refreshAnchorMap(): void {
    const bridge = this.exports.DocxSessionBridge;
    // ListAnchors returns the same {anchorIndex} object WITHOUT the markdown payload —
    // marshaling the full projection (a couple hundred KB on a real document) made
    // this refresh the single biggest term of every incremental repaint.
    const raw =
      typeof bridge.ListAnchors === "function"
        ? bridge.ListAnchors(this.handle)
        : bridge.Project(this.handle);
    const proj = JSON.parse(raw) as {
      anchorIndex: Record<string, AnchorTargetLite>;
    };
    this.unidToFullId.clear();
    const bodyOwned = new Set<string>();
    for (const [fullId, target] of Object.entries(proj.anchorIndex)) {
      const isBody = target.scope === "body";
      if (!isBody && bodyOwned.has(target.unid)) continue;
      this.unidToFullId.set(target.unid, fullId);
      if (isBody) bodyOwned.add(target.unid);
    }
  }

  /**
   * The full `kind:scope:unid` anchor for a rendered block. A header/footer band block carries
   * its own — the unid map cannot disambiguate one, since several parts' story paragraphs can
   * share a content-addressed unid (a real Word document with empty default/first/even stories
   * does exactly that, and a unid-keyed lookup would land the edit in the wrong header part).
   */
  private anchorIdOf(el: HTMLElement): string | undefined {
    const stamped = el.getAttribute("data-hf-anchor");
    if (stamped) return stamped;
    const unid = el.getAttribute("data-anchor");
    return unid ? this.unidToFullId.get(unid) : undefined;
  }

  /** Build the header/footer region (called once, before the first mount). */
  private createRegion(): void {
    this.region = new HeaderFooterRegion(
      this.exports.DocxSessionBridge,
      this.handle,
      {
        wireBlock: (el) => this.wireBlock(el),
        renderBlock: (anchorId) => this.renderInto(anchorId),
        refreshAnchorMap: () => this.refreshAnchorMap(),
        bodyAnchorIdOf: (unid) => this.unidToFullId.get(unid),
        remount: () => {
          if (!this.closed) this.remount();
        },
        onActiveChange: (_host, which) => {
          this.activeStory = which;
          this.options.onStoryChange?.(which);
        },
        parseEdit: (json) => this.parseEdit(json),
        keepFieldText: this.fieldTexts.keep,
      },
    );
  }

  /** Build the comment gutter over the container (called once, after the first mount). */
  private createGutter(): void {
    ensureCommentGutterStyles(this.container.ownerDocument);
    this.gutter = new CommentGutter(
      {
        container: this.container,
        commentAuthor: this.options.commentAuthor,
        listComments: () => this.listComments(),
        addComment: (markdown, author, target) => this.addComment(markdown, author, target),
        addCommentReply: (parent, markdown, author) => this.addCommentReply(parent, markdown, author),
        updateComment: (anchorId, markdown) => this.updateComment(anchorId, markdown),
        removeComment: (anchorId) => this.removeComment(anchorId),
        setCommentResolved: (anchorId, resolved) => this.setCommentResolved(anchorId, resolved),
        commentTarget: () => this.commentTarget(),
      },
      { onChange: (info) => this.options.onCommentsChange?.(info) },
    );
  }

  /**
   * Point the bands at the section governing the current focus (or the first body block).
   * Called after every mount, and on focus of a body block, so a multi-section document shows
   * the stories that actually apply where the caret is.
   */
  private syncRegionToBody(fromBlock?: HTMLElement): void {
    if (!this.region) return;
    const block = fromBlock ?? this.editableList()[0];
    const unid = block?.getAttribute("data-anchor");
    const id = unid ? this.unidToFullId.get(unid) : undefined;
    this.region.syncToBody(id ?? null);
  }

  /**
   * Insert the bands around `bodyRoot` and make `bodyRoot` the edit root. Band blocks must stay
   * OUT of the edit root: `editableList()`/`blockIndex()` enumerate it to compute remount focus
   * indices, and band blocks in that list would shift every index.
   */
  private dockBands(bodyRoot: HTMLElement): void {
    if (!this.region) return;
    bodyRoot.before(this.region.headerBand);
    bodyRoot.after(this.region.footerBand);
    this.region.refreshAll();
  }

  /**
   * Continuous (non-paginated) mount: inject the converter's styles + body, wire blocks.
   *
   * The body always gets its own `.docx-body-flow` wrapper — not only when bands are docked.
   * It is the sheet: the element the viewport gives page geometry to and zooms, and the one
   * the bands dock around. Without it the container would have to be both the scrolling host
   * and the scaled page, which are different boxes.
   */
  private mountHtml(fullHtml: string): void {
    this.region?.detachPages();
    const parsed = new DOMParser().parseFromString(fullHtml, "text/html");
    const styles = Array.from(parsed.querySelectorAll("style"))
      .map((s) => s.outerHTML)
      .join("");
    this.container.innerHTML = styles;
    this.readoptGutter();
    const flow = document.createElement("div");
    flow.className = "docx-body-flow";
    flow.innerHTML = parsed.body.innerHTML;
    this.container.appendChild(flow);
    this.editRoot = flow;
    if (this.options.editable) this.wireBlocks(flow);
    this.stampPlanState();
    if (this.region) this.dockBands(flow);
    this.viewport.attach(flow, true);
    this.keepFieldTextsNow();
  }

  /** Paginated mount: flow blocks into page boxes via pagination.ts, wire the page clones. */
  private mountPaginated(fullHtml: string): void {
    this.region?.detachPages();
    // Pagination writes into its own wrapper so the container can also hold the comment gutter
    // (and so pagination's innerHTML reset can never eat it).
    this.container.innerHTML = "";
    this.readoptGutter();
    const target = document.createElement("div");
    target.className = "docx-body-flow";
    this.container.appendChild(target);
    // Fragmented paragraphs intentionally have only one addressable head and
    // are therefore unsuitable for the editor's one-block editing model.
    paginateHtml(fullHtml, target, {
      scale: this.options.scale,
      cssPrefix: "page-",
      fragmentParagraphs: false,
      // The editor owns a separate comment gutter; keep its physical page substrate unchanged.
      commentColumnPlacement: "margin",
      // Moved glyph boxes would part from text typed into them.
      alignBaselinesToWord: false,
    });
    // pagination.ts measures the hidden #pagination-staging subtree ONCE, then flows CLONES of its
    // blocks into the visible page boxes. Leaving staging in the live DOM is a trap: every
    // data-anchor exists twice (staging + page-box copy), so document.querySelector('[data-anchor]')
    // is ambiguous (hits the hidden copy first), and the staging copy goes stale because edits land
    // only on the page-box copy — a future reflow-from-staging would silently revert them. Staging
    // is a transient measurement scaffold; drop it so the page-box copies are the single source of
    // truth. A remount (setPaginated, list/undo edits) rebuilds staging fresh from the live session.
    this.container.querySelector("#pagination-staging, .page-staging")?.remove();
    const pageRoot = target.querySelector<HTMLElement>("#pagination-container") ?? target;
    this.editRoot = pageRoot;
    if (this.options.editable) this.wireBlocks(pageRoot);
    // The page boxes render their own header/footer margins as inert clones; the region turns
    // the clicked one into the live story in place (Word's edit-in-the-margin), so there is
    // still exactly one addressable node per story paragraph at any time.
    if (this.region) this.region.attachPages(pageRoot);
    // Page boxes already carry the section's dimensions, so the viewport contributes only the
    // fit zoom — a full page is far wider than a phone, and clipping it is not an option.
    this.viewport.attach(pageRoot, false);
    this.keepFieldTextsNow();
  }

  private wireBlocks(root: HTMLElement): void {
    root.querySelectorAll<HTMLElement>("[data-anchor]").forEach((el) => this.wireBlock(el, true));
  }

  /**
   * A paragraph that shows nothing but fields renders a placeholder space after them that the session does not hold
   * (issue #1887), as does one that shows nothing but line breaks or a floating picture (issue #1940). It becomes the
   * break Chromium itself holds the caret with on a line that shows nothing, which no offset or commit counts
   * (`isPlaceholderBreak`), so the block's text is the session's from the start (issue #1886): text typed after the
   * fields, the break or the picture is measured right by every command before it is committed, its leading spaces
   * included, and nothing has to take the space out by script later, which put the browser's own undo history out of
   * step with the page. An empty paragraph with inline formatting keeps its placeholder so typing inherits that formatting. Its text goes in from its start
   * (`rewritesFromStart`), which drops it, and every offset a command sends before then is measured without it
   * (`trimBounds`).
   */
  private placeholderSpaceToBreak(el: HTMLElement): void {
    if (!/[\u00a0 ]$/.test(stripBidi(el.textContent ?? ""))) return; // the placeholder is the last thing drawn
    const text = blockContentText(el);
    const before = text.slice(0, -1);
    if (!/[\u00a0 ]$/.test(text) || !(liveFields(el).length > 0 || /^\n+$/.test(before)
      || (before === "" && (livePictures(el).length > 0 || el.hasAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE)
        || holdsOnlyPlainText(el))))) return;
    const fullId = this.anchorIdOf(el);
    if (!fullId) return;
    let space: Text | null = null;
    const walker = el.ownerDocument.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (fieldOf(node) || isInMarker(node) || !stripBidi(node.textContent ?? "")) continue;
      space = node as Text;
    }
    if (!space || !/^[\u00a0 ]$/.test(stripBidi(space.data)) || this.sessionTextOf(fullId) !== text.slice(0, -1)) return;
    const original = space.data;
    const placeholder = el.ownerDocument.createElement("br");
    // Keep the caret in the empty run so typed text inherits its font and
    // the first span remains the run the user can select.
    const inRun = !before && original.length === 1 && space.parentElement?.tagName === "SPAN";
    if (inRun) space.replaceWith(placeholder);
    else {
      space.data = original.replace(/[\u00a0 ]/, "");
      el.append(placeholder);
    }
    if (isPlaceholderBreak(placeholder) && blockContentText(el) === before) return;
    if (inRun) placeholder.replaceWith(space);
    else placeholder.remove();
    space.data = original;
  }

  private wireBlock(el: HTMLElement, laidOut = false): void {
    // The paginator gives every line its font's unrounded height before it lays pages out. A block
    // rendered afresh after an edit has not had that pass; without it, it would advance at
    // Chromium's whole-pixel pitch while the rest of the page does not (issue #1151).
    if (this.options.paginated && el.isConnected) {
      applyUnroundedNormalLineHeights(el);
      if (!laidOut) reflowBesideDrawings(el);
      resolveTabStops(unresolvedTabs(el));
    }
    if (!EDITABLE_TAGS.has(el.tagName)) return;
    if (
      el.closest("tr[class$='row-del'], tr[class*='row-del ']") ||
      el.querySelector(":scope > del[class$='move-from'], :scope > del[class*='move-from ']")
    ) {
      el.setAttribute("contenteditable", "false");
      return;
    }
    const unid = el.getAttribute("data-anchor");
    // Only blocks the markdown projection addresses are editable via the text path. This INCLUDES
    // table-cell paragraphs (the projection indexes them), so cell text IS editable. Table-aware
    // key handling keeps structural edits safe while still providing Word-style cell navigation
    // (see onKeydown). Anything the projection does not index (unstamped content) stays read-only.
    // A band block is authoritative via its stamped `data-hf-anchor` even when the unid map
    // resolves that unid to a different part (content-addressed unids collide across parts).
    const fullId = this.anchorIdOf(el);
    if (!unid || !fullId) return;
    el.setAttribute("contenteditable", "true");
    ensureListMarkerSeparator(el);
    // Generated chrome (list number/bullet, footnote/endnote citation markers, note backrefs) is
    // not editable content — keep the caret out so offsets stay aligned with the run text, and so
    // a citation marker can't be deleted directly (which would orphan its note definition).
    el.querySelectorAll<HTMLElement>(GENERATED_CHROME_SELECTOR)
      .forEach((m) => m.setAttribute("contenteditable", "false"));
    const noteNumber = el.querySelector<HTMLElement>(NOTE_NUMBER_SELECTOR);
    if (noteNumber) this.noteNumbers.set(el, noteNumber.cloneNode(true) as HTMLElement);
    // Page-number fields are atomic, and remember their cached result so per-page substitution
    // in the page view never shifts the offset space (see `fieldText`).
    adoptFields(el, this.fieldTexts);
    for (const type of ["click", "auxclick"]) el.addEventListener(type, stopFieldLink, true);
    this.placeholderSpaceToBreak(el);
    // Baseline for the commit diff: CONTENT text (list markers + injected bidi marks excluded),
    // matching the session's flat run-text offset space.
    markCommitted(el);
    // A single no-break space can also be the paragraph's entire authored text. Only this ambiguous
    // baseline needs a session lookup. Record zero padding so commands and typing keep that character.
    if (committedTexts.get(el) === "\u00a0" && this.sessionTextOf(fullId) === "\u00a0") {
      committedPadding.set(el, { start: 0, end: 0 });
    }
    el.addEventListener("focus", () => {
      this.activeBlock = el;
      // Follow the caret's section so a cover-page-plus-body document shows the stories that
      // actually apply. Focusing a BAND block must not re-sync: it has no governing section of
      // its own, and re-resolving would clobber the user's kind selection.
      if (this.region && !this.isBandBlock(el)) this.syncRegionToBody(el);
      this.region?.noteFocus(el);
    });
    el.addEventListener("blur", event => this.commitBlock(el, event.relatedTarget));
    const settle = () => {
      this.settleCodeMarkers(el);
      // The text after a tab stays on its stop while the text before it changes.
      const tabbed = this.options.paginated ? tabbedParagraph(el) : null;
      if (tabbed) resolveTabStops([tabbed]);
    };
    el.addEventListener("input", (ev) => {
      this.dropPicturesFromElsewhere(el, ev as InputEvent);
      noteEnteredNbsp(el, ev);
      keepPlaceholderBreakLast(el, ev);
      restoreCaretHolder(el, ev as InputEvent);
      noteEdit(el, editStarts.get(el), (ev as InputEvent).inputType?.startsWith("history"));
      editStarts.delete(el);
      noteTypedSpace(el, ev);
      // Once the edit is done: a command that fires this event (Shift+Enter's line break, a deletion of its own) goes on.
      if (!(ev as InputEvent).isComposing) queueMicrotask(settle);
      reflowBesideDrawings(el);
    });
    el.addEventListener("beforeinput", (ev) => {
      noteEnteredNbsp(el, ev);
      editSelectionHoldingFields(el, ev as InputEvent);
      guardChromeDeletion(el, ev as InputEvent);
      deleteAdjacentWhitespaceAtom(el, ev as InputEvent);
      deleteAdjacentFieldAtom(el, ev as InputEvent);
      pasteFieldsAsShown(ev as InputEvent);
      noteEditStart(el, ev as InputEvent);
    });
    el.addEventListener("keydown", (ev) => this.onKeydown(el, ev as KeyboardEvent));
    el.addEventListener("dragstart", keepAtomsFromDrag);
    el.addEventListener("mouseup", keepCaretBesideFields);
    el.addEventListener("compositionstart", composeBesideFields);
    el.addEventListener("compositionend", restoreCancelledComposition);
    // A composition's last input comes while it composes: its code markers and tabs settle as it ends, after what it
    // took is put back.
    el.addEventListener("compositionend", () => queueMicrotask(settle));
    // A band block re-rendered by an incremental swap is a fresh DOM node; re-adopt it (with the
    // anchor its caller already stamped) so the band chrome can still address it.
    const stamped = el.getAttribute("data-hf-anchor");
    if (stamped && this.region?.contains(el)) this.region.adoptBlock(el, stamped);
  }

  /**
   * Replace `oldEl` with `newNodes`, suppressing the re-entrant blur→commit that removing a focused
   * block fires (see `replacing`), AND tolerating the case where a synchronous blur during focus
   * transfer detaches `oldEl` between the caller's checks and here. `replaceWith` then throws
   * NotFoundError ("node … no longer a child … moved in a blur event handler") — `isConnected`
   * alone doesn't catch this race. The session is already updated, so a skipped/failed visual swap
   * leaves correct content (the typed DOM); the next commit or remount reconciles it. This is why
   * the catch is silent rather than rethrowing — there's no lost data, only a deferred re-render.
   * Returns true if the swap happened.
   */
  private replaceNode(oldEl: HTMLElement, ...newNodes: Node[]): boolean {
    const prev = this.replacing;
    this.replacing = true;
    try {
      if (!oldEl.parentNode) return false;
      // The block's table or note keeps its signature through a swap of the block alone, and that signature describes it
      // before the change: an undo would match it and leave the change on screen.
      this.dropStaleSignatures(oldEl);
      // A paginated note's number is chrome inside its first paragraph, drawn from the whole
      // note's context; a single-block render of that paragraph has none. A text edit never
      // changes it, so the paragraph that replaces the numbered one keeps it. The copy kept at
      // wiring covers a block whose selection was replaced across the number.
      const number = oldEl.querySelector(NOTE_NUMBER_SELECTOR) ?? this.noteNumbers.get(oldEl);
      const first = newNodes.find((node): node is HTMLElement => node.nodeType === 1);
      if (number && first && !first.querySelector(NOTE_NUMBER_SELECTOR)) {
        first.prepend(number.cloneNode(true));
      }
      oldEl.replaceWith(...newNodes);
      return true;
    } catch {
      return false;
    } finally {
      this.replacing = prev;
    }
  }

  /** Commit a block edit on blur: diff → run-preserving session op → re-render only this block. */
  private commitBlock(el: HTMLElement, focusTarget: EventTarget | null): void {
    try {
      this.commitBlockNow(el, focusTarget);
    } finally {
      this.reportFinishedCommit();
    }
  }

  private commitBlockNow(el: HTMLElement, focusTarget: EventTarget | null): void {
    if (this.closed || this.replacing) return;
    const unid = el.getAttribute("data-anchor");
    if (!unid) return;
    const fullId = this.anchorIdOf(el);
    if (!fullId) return;

    const result = this.commitOrRestore(el, fullId);
    if (!result?.success) return; // no change, or refused and restored
    this.dropStaleSignatures(el);

    const newAnchor = result.modified?.[0]?.id ?? fullId;
    const newUnid = result.modified?.[0]?.unid ?? unid;
    if (this.remountSplitParagraph(el, undefined, focusTarget)) {
      this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
      return;
    }

    if (this.keepsListItemAsShown(el)) {
      if (this.keepAddressesTheSessionKept(el, newAnchor)) {
        markCommitted(el);
        this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
      } else this.showAgain(el, result.modified?.[0], false, null);
      return;
    }

    // Re-render ONLY this block from the live session for canonical HTML. Swapping the
    // just-blurred node here is safe (verified — focus stays on the newly-clicked block).
    const html = this.renderBlockHtml(newAnchor);
    if (html.charCodeAt(0) !== 0x7b /* not an error object */) {
      const fresh = new DOMParser().parseFromString(html, "text/html").body.firstElementChild as HTMLElement | null;
      if (fresh && this.remountSplitParagraph(el, fresh, focusTarget)) {
        this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
        return;
      }
      const inBand = this.isBandBlock(el);
      if (fresh && this.replaceNode(el, fresh)) {
        // Band blocks resolve through `data-hf-anchor`; their unid can collide with another
        // part's, so writing it into the map would corrupt that entry (see anchorIdOf).
        if (inBand) {
          this.region!.adoptBlock(fresh, newAnchor);
        } else {
          this.unidToFullId.delete(unid);
          this.unidToFullId.set(newUnid, newAnchor);
        }
        this.wireBlock(fresh);
        if (this.activeBlock === el) this.activeBlock = fresh; // keep ribbon target valid
        // The throwaway render numbers citation markers from 1 — repair in place.
        this.maybeRenumberNotes(fresh);
        if (inBand) this.region!.afterStoryEdit(fresh);
      }
    }

    this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
  }

  // ─── M2: structural editing ──────────────────────────────────────────

  private onKeydown(el: HTMLElement, ev: KeyboardEvent): void {
    if (this.closed) return;
    // Any key but a vertical step ends a run of steps, so the next one starts from the caret's own column.
    const vertical = (ev.key === "ArrowUp" || ev.key === "ArrowDown")
      && !ev.shiftKey && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.isComposing;
    if (!vertical) this.verticalGoal = null;
    if (this.crossBlockKey(el, ev) || this.moveCaretAcrossBlocks(el, ev)) return;
    if (vertical) this.keepColumnThroughBrowserStep(el, ev);
    moveAcrossDirectionMarks(el, ev);
    deleteAcrossDirectionMarks(el, ev);
    moveAcrossTab(el, ev);
    moveToLineEnd(el, ev);
    // Common formatting / history shortcuts.
    if ((ev.ctrlKey || ev.metaKey) && !ev.altKey) {
      const k = ev.key.toLowerCase();
      const fmt: Record<string, FormatKey> = { b: "bold", i: "italic", u: "underline" };
      if (fmt[k]) { ev.preventDefault(); this.format(fmt[k]); return; }
      if (k === "z") { ev.preventDefault(); ev.shiftKey ? this.redo() : this.undo(); return; }
      if (k === "y") { ev.preventDefault(); this.redo(); return; }
    }
    // Inside a table cell, Backspace at the cell's start does not merge across the cell
    // boundary (mid-text Backspace still deletes normally). Enter splits the cell paragraph
    // WITHIN the same cell — the engine keeps the new w:p in the w:tc, so the grid is unchanged.
    // Tab navigation is handled explicitly below; at the final cell it uses the existing safe
    // whole-table row insertion path to match Word's add-a-row behavior.
    const inTableCell = !!el.closest("table");

    // Plain Tab / Shift+Tab moves between table cells. Outside tables it retains list
    // nest/un-nest behavior. Modified Tab chords remain available to the browser/platform.
    if (ev.key === "Tab" && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.isComposing) {
      if (inTableCell) {
        ev.preventDefault();
        this.navigateTableCell(el, ev.shiftKey);
        return;
      }
      // In a list item, as in Word: Tab at the item's start (or over a selection) and Shift+Tab
      // change the level; Tab with the caret inside the text types a tab.
      const sel = el.ownerDocument.defaultView?.getSelection();
      const caretInText = !!sel?.isCollapsed && (caretOffsetIn(el) ?? 0) > 0;
      if (isListBlock(el) && (ev.shiftKey || !caretInText)) {
        ev.preventDefault();
        this.activeBlock = el;
        this.setListLevel(ev.shiftKey ? -1 : 1);
        return;
      }
      // Anywhere else Tab types a tab character (Word's), instead of moving the focus out of
      // the document. Shift+Tab has nothing to do outside a list and a table.
      ev.preventDefault();
      if (!ev.shiftKey) this.insertTabAtCaret(el);
      return;
    }
    // Shift+Enter inserts an intra-paragraph line break (a real w:br on commit),
    // not a paragraph split. Deterministic across browsers and allowed in cells
    // (a line break changes no table structure).
    if (ev.key === "Enter" && ev.shiftKey && !ev.isComposing) {
      ev.preventDefault();
      this.insertLineBreakAtCaret(el);
      return;
    }
    // Beside a link's code markers the key acts past them: at the start of the display text of a link that opens the
    // paragraph, Backspace is then at the paragraph's start, and Enter at the start of any link's display text splits
    // before the link. (Shift+Enter, above, is a line break in the display text.)
    if ((ev.key === "Backspace" || ev.key === "Delete" || ev.key === "Enter") && !ev.isComposing) {
      stepOverCodeMarkers(el, ev.key !== "Delete");
    }
    if (ev.key === "Enter" && !ev.shiftKey && !ev.isComposing) {
      ev.preventDefault();
      // Splits at the caret — in a cell this stacks a second paragraph within the same
      // w:tc (grid unchanged); in the body it splits the paragraph as before.
      this.splitAtCaret(el);
    } else if (ev.key === "Backspace") {
      const sel = typeof window !== "undefined" ? window.getSelection() : null;
      // An empty paragraph shows a placeholder space the caret can sit after: it is at its start.
      // A tab or a line break is content, not placeholder padding.
      const atStart = (caretOffsetIn(el) === 0 || trimSpaces(blockContentText(el)).length === 0)
        && !objectBesideCaret(el, "before") && !citationBesideCaret(el, true);
      if (sel && sel.isCollapsed && atStart) {
        // A paginated note's first paragraph opens with its number, which is not run text, and
        // the note is its own story: there is nothing before the text to delete or merge into.
        if (el.querySelector(NOTE_NUMBER_SELECTOR)) {
          ev.preventDefault();
          return;
        }
        // In a table cell the paragraph joins the one before it in the same cell; at the cell's
        // first paragraph there is nothing to join (as in Word, the cell boundary stays).
        const prev = this.joinableNeighbour(el, -1);
        if (inTableCell && !prev) {
          ev.preventDefault();
          return;
        }
        if (prev) {
          ev.preventDefault();
          // The previous paragraph's mark is already a pending deletion (a tracked join waiting
          // for review), so the two are joined already. As in Word, Backspace steps over the
          // struck pilcrow and removes the live character before it, instead of joining again.
          if (prev.querySelector(DELETED_PARAGRAPH_MARK_SELECTOR)) {
            placeCaretAtOffset(prev, blockContentText(prev).length);
            deleteLiveCharacterBeyond(prev, "deleteContentBackward");
            return;
          }
          this.mergeWithPrevious(prev, el);
        }
      }
    } else if (ev.key === "Delete" && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.shiftKey) {
      // Delete at a paragraph's end joins the next paragraph to it, as in Word (in a table cell,
      // only the next paragraph of the same cell). Anywhere else the browser deletes as usual.
      const sel = typeof window !== "undefined" ? window.getSelection() : null;
      const at = sel?.isCollapsed ? caretOffsetIn(el) : null;
      // Beside a note citation the browser's own deletion is left to its guard (`deleteAdjacentFieldAtom`), which keeps it.
      // The end of a part the page view splits off is not the paragraph's while the session holds text past it.
      if (at === null || trimSpaces(blockContentText(el).slice(at)).length > 0 || objectBesideCaret(el, "after")
        || citationBesideCaret(el, false) || (el.dataset.docxSplitParagraph === "true"
          && trimSpaces(this.sessionTextOf(this.anchorIdOf(el) ?? "")?.slice(at) ?? "").length > 0)) return;
      const next = this.joinableNeighbour(el, 1);
      if (!next || next.querySelector(NOTE_NUMBER_SELECTOR)) {
        if (inTableCell) ev.preventDefault();
        return;
      }
      // A pending deletion of either paragraph mark (a tracked join) is left to the browser's own
      // editing, as Backspace leaves the struck pilcrow.
      if (el.querySelector(DELETED_PARAGRAPH_MARK_SELECTOR) || next.querySelector(DELETED_PARAGRAPH_MARK_SELECTOR)) return;
      // So is a paragraph with a shown deletion: the caret may sit before deleted text, which is not
      // the paragraph's end.
      if (el.querySelector(RENDERED_TEXT_DELETION_SELECTOR)) return;
      ev.preventDefault();
      this.mergeWithPrevious(el, next);
    }
  }

  /** The editable paragraph before (`step` -1) or after (+1) `el` that Backspace or Delete may join
   *  it with: inside a table cell only one of the same cell, and never a table cell's paragraph
   *  from outside the table. */
  private joinableNeighbour(el: HTMLElement, step: -1 | 1): HTMLElement | null {
    // Among its story's blocks: page view shows a header or footer opened in place among the body's (#1961).
    const all = this.storyBlocks(el);
    const i = all.indexOf(el);
    const other = i < 0 ? null : all[i + step] ?? null;
    if (!other) return null;
    const cell = el.closest("td, th");
    return cell ? (other.closest("td, th") === cell ? other : null) : (other.closest("td, th") ? null : other);
  }

  /** Editable cells in visual document order, excluding cells from any nested table. */
  private tableCellsFor(el: HTMLElement): { cells: HTMLElement[]; index: number } | null {
    const cell = el.closest<HTMLElement>("td, th");
    const table = cell?.closest<HTMLTableElement>("table");
    if (!cell || !table) return null;
    const cells = Array.from(table.querySelectorAll<HTMLElement>("td, th"))
      .filter((candidate) => candidate.closest("table") === table);
    const index = cells.indexOf(cell);
    return index >= 0 ? { cells, index } : null;
  }

  /** First addressable paragraph in a cell, fenced against nested-table descendants. */
  private editableInCell(cell: HTMLElement): HTMLElement | null {
    return Array.from(
      cell.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    ).find((block) => block.closest("td, th") === cell) ?? null;
  }

  /** Word-style cell navigation: Shift+Tab goes back, Tab goes forward, and Tab at the
   *  final cell appends a row before entering its first cell. The first cell is a hard
   *  boundary for Shift+Tab so focus never leaks out of the editor table. */
  private navigateTableCell(el: HTMLElement, backwards: boolean): void {
    const state = this.tableCellsFor(el);
    if (!state) return;
    const adjacent = state.cells[state.index + (backwards ? -1 : 1)];
    if (adjacent) {
      const target = this.editableInCell(adjacent);
      if (target) placeCaretAtOffset(target, 0);
      return;
    }
    if (backwards) return;

    // The current block may contain uncommitted typing. insertTableRow flushes it before the
    // structural edit, then reconcile/remount restores focus by block index. Resolve the new
    // adjacent cell from that fresh DOM rather than retaining a node from the replaced table.
    this.activeBlock = el;
    this.insertTableRow("below");
    const fresh = this.activeBlock ? this.tableCellsFor(this.activeBlock) : null;
    if (!fresh) return;
    const target = fresh.cells[fresh.index + 1];
    const block = target ? this.editableInCell(target) : null;
    if (block) placeCaretAtOffset(block, 0);
  }

  /** Shift+Enter: insert an intra-paragraph line break at the caret. Delegates to the
   *  native `insertLineBreak` command, which inserts a <br> AND positions the caret
   *  after it correctly (handling the browser's bogus trailing-<br> rule) so typing
   *  continues on the new line. Commits (on blur) as a w:br via the "  \n" hard break
   *  the serializer emits for a <br>. */
  private insertLineBreakAtCaret(block: HTMLElement): void {
    if (typeof document !== "undefined" && typeof document.execCommand === "function") {
      const selection = block.ownerDocument.defaultView?.getSelection();
      const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
      const before = blockContentText(block).length;
      const start = range ? contentOffsetOf(block, range.startContainer, range.startOffset) : 0;
      const end = range ? contentOffsetOf(block, range.endContainer, range.endOffset) : 0;
      const breaks = new Set(Array.from(block.querySelectorAll("br")));
      // What follows the caret: the text fields that show nothing count, and whether anything shows.
      const hidden = liveFields(block).filter((field) => !stripBidi(field.textContent ?? "") && elementOffset(block, field) >= end)
        .reduce((n, field) => n + stripBidi(fieldText(field)).length, 0);
      const tail = block.ownerDocument.createRange();
      tail.selectNodeContents(block);
      if (range) tail.setStart(range.endContainer, range.endOffset);
      const showsNothingAfter = !stripBidi(tail.toString()).trim();
      document.execCommand("insertLineBreak");
      // Where the new line would hold no place for the caret, Chromium inserts a second break to hold it: a BR, or with
      // pre-wrap a literal LF. At the paragraph's end that break is the caret's placeholder, which the paragraph's end
      // holds, so a terminal LF becomes a BR. Before fields that show nothing it was counted as another line break (issue
      // #1898), so it goes. Before content that shows but takes no caret, as a field atom or a tracked deletion, it was
      // counted too (issues #1912, #1914): a direction mark holds the caret there instead, a character the page shows as
      // nothing and every offset and commit leaves out, as it leaves out the marks the converter writes.
      if (blockContentText(block).length !== before - (end - start) + 2) return;
      const added = Array.from(block.querySelectorAll("br")).filter((br) => !breaks.has(br) && !br.hasAttribute("data-docx-break"));
      let extra: ChildNode = added[1];
      if (added.length !== 2) {
        const { node, offset } = contentPositionIn(block, start + 2);
        if (node.nodeType !== 3 || node.textContent?.[offset - 1] !== "\n") return;
        extra = (node as Text).splitText(offset - 1).splitText(1).previousSibling!;
      }
      if (showsNothingAfter && end + hidden === before) {
        if (extra.nodeType === 3) extra.replaceWith(extra = block.ownerDocument.createElement("br"));
        if (!isPlaceholderBreak(extra as HTMLElement)) {
          extra.remove();
          if (!Array.from(block.querySelectorAll("br")).some(isPlaceholderBreak)) block.append(block.ownerDocument.createElement("br"));
        }
        placeCaretAtOffset(block, start + 1);
        return;
      }
      const rtl = extra.parentElement && getComputedStyle(extra.parentElement).direction === "rtl";
      const mark = rtl ? "\u200F" : "\u200E";
      const holder = block.ownerDocument.createTextNode(mark);
      caretHolders.set(holder, mark);
      extra.replaceWith(holder);
      selection?.collapse(holder, 1);
    }
  }

  /** Enter: split the block at the caret into two paragraphs. Text selected within the block is deleted first, as in Word
   *  (issue #2004), and one undo brings back both. */
  private splitAtCaret(el: HTMLElement): void {
    if (this.refusesText(el)) return;
    const rawOffset = caretOffsetIn(el);
    // Content at the split that holds no caret stays on the side of the caret it was on: after it, at the end of this
    // paragraph (issue #1958); before it, it goes into the new one, and the caret goes back to its side there (issues
    // #1926, #1940).
    let side = splitSideAt(el);
    const placeCaret = (block: HTMLElement) => {
      if (side !== "before") return placeCaretAtOffset(block, 0);
      placeCaretAtStart(block);
      // Before a picture or a field that shows nothing the new paragraph starts with too (#1961): offset 0 is after one.
      const selection = block.ownerDocument.defaultView?.getSelection();
      if (selection?.rangeCount && islandsBefore(block, selection.getRangeAt(0)) > 0) placeCaretPast(block, 0, 0);
    };
    const unid = el.getAttribute("data-anchor");
    if (rawOffset == null || !unid) return;
    let fullId = this.anchorIdOf(el);
    if (!fullId) return;
    const idx = this.blockIndex(el); // capture before the op (for list remount focus)
    // Whether this paragraph is rendered inside a border <div> — captured before the DOM mutates.
    const wrappedInBorder = inBorderWrapper(el);
    fullId = this.syncBlock(el, fullId); // flush any uncommitted typing first
    if (!fullId) return;
    // The session commits trimmed text, so map the DOM caret offset into the trimmed run-text
    // offset (else an overshoot — e.g. a placeholder leading space — is rejected and Enter is lost), measured after the
    // sync.
    const split = (id: string) => this.parseEdit(this.exports.DocxSessionBridge.SplitParagraph(
      this.handle, id, trimmedSplitOffset(el, caretOffsetIn(el) ?? rawOffset), side ?? ""));
    const range = window.getSelection()!.getRangeAt(0);
    let res: EditResultLite | null;
    if (range.collapsed || !el.contains(range.endContainer)) res = split(fullId);
    else {
      // What holds no caret just after the selection goes into the new paragraph with the text it starts. With nothing
      // there, text that stays as a tracked deletion is usually kept at the end of this one.
      const end = range.cloneRange();
      end.collapse(false);
      const { here, before } = islandsAt(el, end);
      side ??= here.length > before ? "before" : "after";
      res = this.splitOverSelection(el, fullId, range.cloneRange(), split);
    }
    if (!res?.success) return;
    const first = res.modified?.[0];
    const second = res.created?.[0];
    if (!first || !second) return;

    // Splitting a list item makes a continuing list item, and splitting a bordered paragraph (e.g.
    // a horizontal rule) yields a new paragraph whose border status differs — both need a whole-
    // document re-render so numbering continues / border <div>s regroup correctly. An in-place node
    // swap would leave the new paragraph inside the old border div (the rule's line under its text).
    if (this.affectsList(res) || wrappedInBorder || this.spansPages(el)) {
      // A header or footer is drawn again whole, which leaves the caret at its end: the new paragraph is found there.
      const band = this.region?.bandOf(el);
      this.refreshAfter(el, idx + 1, false);
      const created = band ? band.querySelector<HTMLElement>(`[data-hf-anchor="${second.id}"]`) : this.activeBlock;
      if (created && (side === "before" || band)) placeCaret(created);
      this.options.onEdit?.({ anchorId: second.id, unid: second.unid });
      return;
    }

    const [firstEl, secondEl] = this.renderTwo(first.id, second.id);
    if (!firstEl || !secondEl) return;

    // el is the focused block — replaceNode guards the re-entrant blur→commit and tolerates a
    // node detached mid-focus-transfer; replacing with both new blocks at once keeps them adjacent.
    const inBand = this.isBandBlock(el);
    if (!this.replaceNode(el, firstEl, secondEl)) return;
    // Band blocks resolve through `data-hf-anchor` (their unids can collide across parts).
    if (inBand) {
      this.region!.adoptBlock(firstEl, first.id);
      this.region!.adoptBlock(secondEl, second.id);
    } else {
      this.unidToFullId.delete(unid);
      this.unidToFullId.set(first.unid, first.id);
      this.unidToFullId.set(second.unid, second.id);
    }
    this.wireBlock(firstEl);
    this.wireBlock(secondEl);
    if (inBand) this.region!.afterStoryEdit(secondEl);
    placeCaret(secondEl);
    this.options.onEdit?.({ anchorId: second.id, unid: second.unid });
  }

  /** Delete `selected` from `el` (block `fullId`) and `split` it there, in one undo step. When the session refuses, as inside
   *  a content control, both are taken back and the paragraph is shown again with the selection, then the host hears why.
   *  A bridge without transactions takes nothing back, and needs an undo for each. */
  private splitOverSelection(el: HTMLElement, fullId: string, selected: Range, split: (id: string) => EditResultLite): EditResultLite | null {
    const bridge = this.exports.DocxSessionBridge;
    const start = contentOffsetOf(el, selected.startContainer, selected.startOffset);
    const length = contentOffsetOf(el, selected.endContainer, selected.endOffset) - start;
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    const tx = undoesSteps(bridge) ? bridge.BeginTransaction!(this.handle) : undefined;
    let res: EditResultLite | null = null;
    try {
      deleteSelectionIn(el, selected, "deleteContentForward");
      stepOverCodeMarkers(el, true); // as onKeydown does for a caret
      const id = this.syncBlock(el, fullId, []);
      if (id) res = split(id);
      return res;
    } finally {
      this.heldFailures = outer;
      if (tx !== undefined) {
        if (res?.success) bridge.CommitTransaction!(tx);
        else {
          bridge.RollbackTransaction!(tx);
          // (a refused deletion has already put another element in its place)
          this.showAgain(el.isConnected ? el : this.activeBlock ?? el, undefined, true, start, false);
          if (this.activeBlock) selectRange(this.activeBlock, start, length);
        }
      }
      for (const error of refused) this.reportEditFailure(error);
    }
  }

  /** Backspace at block start: merge this block into the previous one. */
  private mergeWithPrevious(prev: HTMLElement, el: HTMLElement): void {
    const prevUnid = prev.getAttribute("data-anchor");
    const thisUnid = el.getAttribute("data-anchor");
    if (!prevUnid || !thisUnid) return;
    let prevId = this.anchorIdOf(prev);
    let thisId = this.anchorIdOf(el);
    if (!prevId || !thisId) return;

    const prevIdx = this.blockIndex(prev); // capture before the op
    // Either side rendered inside a border <div> means the merge changes border grouping — captured
    // before the DOM mutates so the post-merge branch can force a full re-render.
    const wrappedInBorder = inBorderWrapper(prev) || inBorderWrapper(el);
    prevId = this.syncBlock(prev, prevId);
    thisId = this.syncBlock(el, thisId);
    if (!prevId || !thisId) return;
    const caret = (prev.textContent ?? "").length; // merge boundary

    const res = this.parseEdit(this.exports.DocxSessionBridge.MergeParagraphs(this.handle, prevId, thisId));
    if (!res.success) return;
    const merged = res.modified?.[0];
    if (!merged) return;

    // Merging list items renumbers the list, and merging across a border <div> boundary changes the
    // border grouping — both need a whole-document re-render (caret at the merge boundary). So does a
    // tracked merge, which removes nothing: both paragraphs stay until the deleted paragraph mark
    // is accepted, so the second must not be dropped from the page.
    if (this.affectsList(res) || wrappedInBorder || !res.removed?.length
      || this.spansPages(prev) || this.spansPages(el)) {
      this.refreshAfter(el, prevIdx, true);
      this.options.onEdit?.({ anchorId: merged.id, unid: merged.unid });
      return;
    }

    const mergedEl = this.renderInto(merged.id);
    if (!mergedEl) return;

    // prev may be focused — replaceNode guards re-entrancy and tolerates a detached node.
    const inBand = this.isBandBlock(prev);
    if (!this.replaceNode(prev, mergedEl)) return;
    el.remove();
    // Band blocks resolve through `data-hf-anchor` (their unids can collide across parts).
    if (inBand) {
      this.region!.adoptBlock(mergedEl, merged.id);
    } else {
      this.unidToFullId.delete(prevUnid);
      this.unidToFullId.delete(thisUnid);
      this.unidToFullId.set(merged.unid, merged.id);
    }
    this.wireBlock(mergedEl);
    if (inBand) this.region!.afterStoryEdit(mergedEl);
    placeCaretAtOffset(mergedEl, caret);
    this.options.onEdit?.({ anchorId: merged.id, unid: merged.unid });
  }

  /** The text the editor keeps off the page for `node` (issue #1898): a field marker's counted text, or a block's
   *  committed text. Tests read it here. */
  private hiddenTextOf(node: HTMLElement): string | undefined {
    return node.matches("[data-field]") ? countedText(node) : committedTexts.get(node);
  }

  /**
   * Apply the block's pending edit to the session with full inline-formatting fidelity: the pictures it took out (issue
   * #1906), then its text.
   * Diffs the committed content text (markers + bidi excluded) against the current content text
   * and rewrites only the changed span via ReplaceTextAtSpan — every untouched run keeps its exact
   * rPr, and typed text inherits the boundary run's formatting. Returns the parsed EditResult, or
   * null when there is no change. Empty/whitespace-only baselines (e.g. the placeholder space the
   * converter renders for an empty paragraph, whose DOM text doesn't line up with the session's
   * empty run text) are rebuilt via ReplaceText — there is no inline formatting to preserve there.
   */
  private commitTextChange(el: HTMLElement, fullId: string): EditResultLite | null {
    // `old` mirrors the session's flat run-text: bidi marks stripped, as blockContentText strips
    // them, so the baseline stays in the session's offset space.
    // contenteditable keeps a typed trailing space as U+00A0 so it stays visible; the document
    // wants an ordinary space there (Word's own), and the two are the same length, so the
    // offset space is unchanged. Both sides are normalized the same way, so an untouched
    // placeholder (the NBSP an empty paragraph renders as) never reads as an edit \u2014 a blur that
    // committed "" over a paragraph another op just filled would wipe that op's work.
    const committed = stripBidi(committedTexts.get(el) ?? "");
    const old = committed.replace(/\u00a0$/, " ");
    keepCodeMarkers(el);
    let next = blockContentText(el).replace(/\u00a0$/, " ");
    // The no-break space `old` ended in is the same character where `next` still has it with text typed after it, as at
    // the end of a link whose text it is: read apart, the edit would start at it and take it, and the text typed after
    // it would join its run (#1933).
    const last = committed.length - 1;
    if (committed.endsWith("\u00a0") && next.length > committed.length && next[last] === "\u00a0") {
      next = `${next.slice(0, last)} ${next.slice(last + 1)}`;
    }
    // (A field atom typed over with its own counted text leaves the text as it was, but the field goes.)
    const fields = committedFields.get(el) ?? [];
    const alive = survivingFields(el, fields, old, next);
    const gone = fields.filter(([field]) => !alive.has(field));
    const pictures = removedPictures(el, committedPictures.get(el) ?? []);
    // What a paste, a drop or a host's insertHTML put in beyond its text: pictures, and formatting and links on the text
    // it inserted (issue #1911).
    const added = addedPictures(el, committedPictures.get(el) ?? []);
    // (Text pasted over the same text, as bold `Bold` over a plain `Bold`, leaves the text as it was: the range is the
    // whole block, and only its markup the session does not have counts.)
    const marked = insertedMarkup(el, ...insertedRange(old, next));
    if (old === next && !gone.length && !pictures.length && !added.length && !marked.length) return null;
    if (this.refusesText(el)) return { success: false };
    if (!pictures.length && !added.length && !marked.length) return this.commitText(el, fullId, old, next, fields, alive, gone);
    // A list item is not redrawn after a commit while revisions are hidden; one that took a paste is, so the page shows
    // what the session kept of it.
    if (added.length || marked.length) pastedInto.add(el);

    // The pictures the edit took out go first, in one undo step with its text: they take no offset, so the text's
    // offsets still hold after them. A refusal is reported once the step is rolled back, so the host never sees the
    // pictures removed before it. What the text alone does not carry of a paste follows it, in the same step; a part of
    // it the session refuses is reported, and the text stays.
    const bridge = this.exports.DocxSessionBridge;
    const tx = undoesSteps(bridge) ? bridge.BeginTransaction!(this.handle) : undefined;
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    let made = false;
    try {
      // A paragraph that was empty takes its text from its start: the session's text is the page's without the
      // placeholder space before it.
      const shift = rewritesFromStart(el, old) ? leadingSpaceCount(next) : paddedEdges(el, next).leading;
      let result: EditResultLite | null = null;
      if (pictures.length) {
        result = this.removePictures(el, fullId, pictures);
        if (!result?.success) return result ?? { success: false };
        fullId = result.modified?.[0]?.id ?? fullId;
      }
      result = this.commitText(el, fullId, old, next, fields, alive, gone) ?? result;
      if (result && !result.success) return result;
      fullId = result?.modified?.[0]?.id ?? fullId;
      result = this.commitInsertedMarkup(el, fullId, shift, marked, added) ?? result;
      made = !!result?.success;
      // A paste of which the session took nothing, a picture or a link over the same text refused, leaves nothing to save:
      // the page is shown again without it, and the refusal is reported once.
      return result ?? (added.length || refused.length ? { success: false } : null);
    } finally {
      this.heldFailures = outer;
      if (tx !== undefined) {
        if (made) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      for (const error of refused) this.reportEditFailure(error);
    }
  }

  /**
   * Remove from the session `removed`, the pictures the edit took out of `el` (block `fullId`) with their committed
   * offsets, first to last; the last removal's result, or null when one could not be told. A picture takes no offset, so
   * its offset says only which of the pictures the session lists there it may be, and the order the session lists them
   * in is not theirs in the paragraph: each is tried, and the one is the one whose removal leaves the paragraph, as the
   * session renders it, showing the pictures the page still shows, in order and each at its offset (issue #1906); a
   * page that shows one elsewhere than the session holds it has none that does. Pictures that look alike side by side
   * can each do: then any one of them is the one only when the session would remove each of them and the edit took out
   * as many of them. Nothing else is guessed: the session's own refusal of one is reported, else that the picture could
   * not be told.
   */
  private removePictures(el: HTMLElement, fullId: string, removed: [Element, number][]): EditResultLite | null {
    const bridge = this.exports.DocxSessionBridge;
    let images: ImageOccurrence[] = [];
    try {
      if (bridge.ListImages && bridge.RemoveImage && undoesSteps(bridge)) {
        images = JSON.parse(bridge.ListImages(this.handle, ProjectionScopes.All));
      }
    } catch { /* none told */ }
    const listed = fullId;
    // A shown deletion is not the paragraph's, and the page view moves a floating picture out of its paragraph into the
    // page: neither the page's paragraph nor the session's render counts one.
    const paged = !!this.options.paginated;
    const counted = (picture: Element) => !picture.closest(RENDERED_TEXT_DELETION_SELECTOR)
      && !(paged && picture.closest(PROMOTED_DRAWING_SELECTOR));
    // A picture as the paragraph shows it: what it shows, and where it stands in the text.
    const placed = (picture: Element, offset: number) => JSON.stringify([pictureKey(picture), offset]);
    // The pictures of block `id` as the session renders it, or null when it cannot.
    const rendered = (id: string) => {
      const html = this.renderBlockHtml(id);
      if (html.charCodeAt(0) === 0x7b /* error object */) return null;
      const box = el.ownerDocument.createElement("template");
      box.innerHTML = `<div>${html}</div>`;
      const root = box.content.firstElementChild as HTMLElement;
      return livePictures(root).filter(counted).map((picture) => placed(picture, elementOffset(root, picture)));
    };
    let shown = (committedPictures.get(el) ?? []).filter(([picture]) => counted(picture));
    // The head of a paragraph the page view splits shows the first of its pictures; the session renders them all. The
    // rest, on later pages, the edit did not touch: they must stay as the session held them, so a picture alike at the
    // same offset on the next page is not taken for one the head lost.
    const rest = el.dataset.docxSplitParagraph === "true" ? (rendered(fullId) ?? []).slice(shown.length) : [];
    const shows = (id: string, want: string[]) => {
      const now = rendered(id);
      return !!now && now.length === want.length + rest.length && [...want, ...rest].every((key, k) => key === now[k]);
    };
    let result: EditResultLite | null = null;
    for (const [k, [picture, at]] of removed.entries()) {
      // The pictures beside it, alike and at its offset, that the page cannot tell it from.
      const key = placed(picture, at);
      const index = shown.findIndex(([other]) => other === picture);
      let first = index, last = index;
      while (first > 0 && placed(...shown[first - 1]) === key) first--;
      while (index >= 0 && last < shown.length - 1 && placed(...shown[last + 1]) === key) last++;
      shown = shown.filter(([other]) => other !== picture);
      const want = shown.map(([other, offset]) => placed(other, offset));
      const candidates = images.filter((image) => image.anchorId === listed && image.span.start === at);
      let refusal: EditResultLite["error"] | undefined;
      let made: EditResultLite | null = null;
      const fit: ImageOccurrence[] = [];
      for (const image of candidates) {
        const attempt = bridge.BeginTransaction!(this.handle);
        const tried = this.parseEdit(bridge.RemoveImage!(this.handle, image.id), { expectRejection: true });
        const fits = tried.success && shows(tried.modified?.[0]?.id ?? fullId, want);
        // A lone candidate that fits stays removed; otherwise each is undone, and the one told is removed again.
        if (fits && candidates.length === 1) {
          bridge.CommitTransaction!(attempt);
          made = tried;
        } else bridge.RollbackTransaction!(attempt);
        if (fits) fit.push(image);
        else if (!tried.success) refusal = tried.error;
      }
      // Pictures the page shows alike can still differ in the document (a link around one, a crop, a title, another
      // author's insertion), so of several that fit, one is removed only when the edit took out as many of them; and one
      // of them the session would not remove, so that fewer fit than look alike, may be the one the edit took.
      const alike = removed.slice(k).filter(([other, offset]) => placed(other, offset) === key).length;
      if (!(fit.length >= last - first + 1 && (fit.length === 1 || (fit.length > 1 && fit.length <= alike)))) {
        this.reportEditFailure((!fit.length && refusal) || { code: "image_not_found", anchorId: listed,
          message: "The editor could not tell which picture the edit removed, so the paragraph keeps it" });
        return null;
      }
      result = made ?? this.parseEdit(bridge.RemoveImage!(this.handle, fit[0].id));
      if (!result.success) return result;
      images = images.filter((other) => other !== fit[0]);
      fullId = result.modified?.[0]?.id ?? fullId;
    }
    return result;
  }

  /** The pictures a paste or drop put in a block that the session cannot insert (one whose image is elsewhere, a web,
   *  `file:` or `blob:` address, or not a PNG, JPEG, GIF, BMP, TIFF or WebP image the clipboard holds itself) are taken out
   *  as the paste lands, before the page shows them, and reported (issue #1911); the rest of the paste stays. They showed
   *  until the paragraph committed, then went without a word. The others are inserted when it commits
   *  (`commitInsertedMarkup`). */
  private dropPicturesFromElsewhere(el: HTMLElement, ev: InputEvent): void {
    if (ev.inputType !== "insertFromPaste" && ev.inputType !== "insertFromDrop") return;
    const away = addedPictures(el, committedPictures.get(el) ?? []).filter(([picture]) => insertableImage(picture) === null);
    if (!away.length) return;
    for (const [picture] of away) picture.remove();
    this.reportEditFailure({ code: "image_insert_not_supported", anchorId: this.anchorIdOf(el) ?? undefined,
      message: `${away.length} pasted picture${away.length > 1 ? "s were" : " was"} not kept: the editor can insert only a picture `
        + "whose image the clipboard holds itself, as a PNG, JPEG, GIF, BMP, TIFF or WebP image" });
  }

  /**
   * Give the session what a paste, a drop or a host's `insertHTML` brought beyond its text, once that text is committed to
   * block `fullId` (issue #1911): the bold and italic the page shows on the inserted text where the session's runs differ
   * (the text took the formatting beside it, as typed text does), its links (see `pastedLinkTarget`), and its pictures, each
   * inserted where it stands at the size the page shows it. `marked` and `added` are in the page's text of block `el`,
   * whose offset `shift` is the session's offset 0. The text stays whatever the session refuses of the rest, which is
   * reported; a picture it refuses leaves the page too. The last edit made, or null when none was.
   */
  private commitInsertedMarkup(el: HTMLElement, fullId: string, shift: number, marked: InsertedText[],
    added: [Element, number][]): EditResultLite | null {
    const bridge = this.exports.DocxSessionBridge;
    let result: EditResultLite | null = null;
    let id = fullId;
    const make = (json: string, what: string): boolean => {
      const made = this.parseEdit(json, { expectRejection: true });
      if (made.success) {
        result = made;
        id = made.modified?.[0]?.id ?? id;
      } else {
        this.reportEditFailure(made.error && { ...made.error, anchorId: made.error.anchorId ?? id,
          message: `The pasted ${what} was not kept: ${made.error.message}` });
      }
      return made.success;
    };
    // The session's runs, to apply only what differs; a bridge that cannot read them gets the bold and italic the page
    // shows applied as such.
    let runs: FormattingInspection["runs"] | null = null;
    try {
      if (marked.length && bridge.GetFormatting) runs = (JSON.parse(bridge.GetFormatting(this.handle, id)) as FormattingInspection).runs ?? [];
    } catch { runs = []; /* none read: the formatting is left as the text took it */ }
    for (const key of ["bold", "italic"] as const) {
      const spans: { start: number; end: number; on: boolean }[] = [];
      for (const piece of marked) {
        for (let at = piece.start - shift; at < piece.end - shift; at++) {
          const run = runs?.find((r) => at >= r.span.start && at < r.span.start + r.span.length);
          const current = runs === null ? false : run ? !!run.effective[key] : null;
          if (current === null || current === piece[key]) continue;
          const last = spans[spans.length - 1];
          if (last && last.end === at && last.on === piece[key]) last.end++;
          else spans.push({ start: at, end: at + 1, on: piece[key] });
        }
      }
      for (const span of spans) {
        make(bridge.ApplyFormat(this.handle, id, JSON.stringify({ start: span.start, length: span.end - span.start }),
          JSON.stringify({ [key]: span.on })), key === "bold" ? "bold" : "italic");
      }
    }
    const links: { start: number; end: number; href: string }[] = [];
    for (const piece of marked) {
      const last = links[links.length - 1];
      if (piece.href === null) continue;
      if (last && last.end === piece.start && last.href === piece.href) last.end = piece.end;
      else links.push({ start: piece.start, end: piece.end, href: piece.href });
    }
    let linked: HyperlinkInfo[] = [];
    try {
      if (links.length && bridge.ListHyperlinks) linked = JSON.parse(bridge.ListHyperlinks(this.handle, 63)) as HyperlinkInfo[];
    } catch { /* none read */ }
    for (const link of links) {
      const start = link.start - shift, length = link.end - link.start;
      const target = pastedLinkTarget(link.href, el.ownerDocument);
      // Text already in a link keeps that link; a pasted link to somewhere else is reported.
      const within = linked.find((other) => other.anchorId === id && other.span.start < start + length && start < other.span.start + other.span.length);
      if (within) {
        if (!sameAddress(target?.target, within.target)) {
          this.reportEditFailure({ code: "invalid_hyperlink_target", anchorId: id, message: `The pasted link to ${link.href} `
            + `was not kept: its text is in a link to ${within.target ?? "another place"}` });
        }
        continue;
      }
      if (!target || !bridge.AddHyperlink) {
        this.reportEditFailure({ code: "invalid_hyperlink_target", anchorId: id, message: `The pasted link to ${link.href} `
          + "was not kept: only links to web and mail addresses, and to bookmarks of the document, are" });
        continue;
      }
      make(bridge.AddHyperlink(this.handle, id, start, length, target.kind, target.target), "link");
    }
    // A picture takes no offset, so each goes in at its offset in the text, first to last; the session puts a picture after
    // the pictures already at its offset, so one pasted just before a picture the paragraph holds would land after it.
    const kept = committedPictures.get(el) ?? [];
    for (const [picture, at] of added) {
      const image = insertableImage(picture);
      const beforeKept = kept.some(([other]) => el.contains(other) && elementOffset(el, other) === at
        && !!(picture.compareDocumentPosition(other) & Node.DOCUMENT_POSITION_FOLLOWING));
      const why = !image || !bridge.InsertImage
        ? "the editor can insert only a picture whose image the clipboard holds itself, as a PNG, JPEG, GIF, BMP, TIFF or WebP image"
        : beforeKept ? "it would go after the picture beside it, not before" : null;
      if (why) {
        picture.remove();
        this.reportEditFailure({ code: "image_insert_not_supported", anchorId: id, message: `The pasted picture was not kept: ${why}` });
        continue;
      }
      // The size the page shows it at (its style's, its attributes', or its image's own), in points.
      const style = el.ownerDocument.defaultView!.getComputedStyle(picture);
      const width = parseFloat(style.width), height = parseFloat(style.height);
      const size = (picture as HTMLImageElement).complete && width > 0 && height > 0
        ? { widthPoints: width * 0.75, heightPoints: height * 0.75, preserveAspect: false } : {};
      if (!make(bridge.InsertImage!(this.handle, id, Math.max(0, at - shift), image!,
        JSON.stringify({ altText: picture.getAttribute("alt") || null, ...size })), "picture")) picture.remove();
    }
    return result;
  }

  /** Commit the text of the block's edit (see `commitTextChange`): `old` and `next` are its committed and current
   *  text, `fields` its recorded field atoms, `alive` those the edit left and `gone` those it took out. */
  private commitText(el: HTMLElement, fullId: string, old: string, next: string,
    fields: [HTMLElement, number, number][], alive: Map<HTMLElement, HTMLElement>,
    gone: [HTMLElement, number, number][]): EditResultLite | null {
    if (old === next && !gone.length) return null;

    // A baseline the session holds none of (`holdsNoText`) means the paragraph was (or rendered as)
    // empty, so the typed text replaces it wholesale — unless it holds a field whose cached result is empty (a PAGE
    // field in a tool-generated footer) or a picture (issue #1906): that is content, and the
    // span path below keeps it while inserting the typed text beside it. A field inside a
    // rendered tracked deletion is not the paragraph's content (issue #1887). An empty split
    // head likewise needs a span insertion so the authored break and the content on later
    // pages survive. A paragraph showing only a floating picture renders the placeholder space,
    // which the session does not hold; where it is still drawn (`placeholderSpaceToBreak` usually makes
    // it the caret's break), the text goes in at its start, and the picture stays.
    const pictured = livePictures(el).length > 0 || this.hostsPromotedDrawing(fullId);
    if (rewritesFromStart(el, old)) {
      // The spaces its text starts and ends with, but one kept at the end, are then not the session's (`committedPadding`),
      // until the block is drawn again.
      const ending = next.length - next.replace(TRAILING_SPACES, "").length;
      committedPadding.set(el, { start: leadingSpaceCount(next), end: ending - (ending && keepsTrailingSpace(el) ? 1 : 0) });
      // A paragraph whose only text is deleted renders that placeholder too, and with the markup
      // hidden nothing on the page shows the deleted text. Tracked mode refuses the rewrite when
      // the paragraph holds a bookmark; an untracked rewrite would discard a shown deletion. The
      // typed text then goes in as a plain insertion at its start, which cannot carry a line
      // break or inline formatting.
      const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
      const typed = trimSpaces(next) + (keepsTrailingSpace(el) ? " " : "");
      // The side of a shown deletion, or of other content that holds no caret (`islandsIn`), the
      // text was typed on. A whole-paragraph rewrite would put it after the deletion whichever side
      // that was, so plain text goes in as a span insertion on its own side; a line break or inline
      // formatting still needs the rewrite.
      const typedText = typed.replace(TRAILING_SPACES, "");
      const side = deletedTextSideOf(el, next.indexOf(typedText), typedText.length);
      const besideIsland = side !== undefined && holdsOnlyPlainText(el);
      // Line breaks alone go in as a span insertion too: as markdown, a paragraph's only break is lost.
      const breaksOnly = /^\n+$/.test(typedText);
      if (!pictured && !besideIsland && !breaksOnly && (tracked || !el.querySelector(RENDERED_TEXT_DELETION_SELECTOR))) {
        // So are the breaks the text ends with (issue #1928): they go in after the rest, in the same undo step. Only those
        // the markdown sent leaves off are added: a space typed on the line after them keeps them in it (issue #1940).
        const markdown = serializeInlineMarkdown(el);
        const sent = trimTrailing(markdown, "  \n");
        const breaks = "\n".repeat((markdown.length - sent.length) / 3);
        const bridge = this.exports.DocxSessionBridge;
        const tx = breaks && undoesSteps(bridge) ? bridge.BeginTransaction!(this.handle) : undefined;
        let whole = this.parseEdit(bridge.ReplaceText(this.handle, fullId, sent), { expectRejection: true });
        const held = whole.success && breaks ? this.sessionTextOf(whole.modified?.[0]?.id ?? fullId) : null;
        if (held !== null) {
          whole = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, whole.modified?.[0]?.id ?? fullId, held.length, 0, breaks),
            { expectRejection: true });
        }
        if (tx !== undefined) {
          if (whole.success) bridge.CommitTransaction!(tx);
          else bridge.RollbackTransaction?.(tx);
        }
        if (whole.success || whole.error?.code !== "tracked_operation_unsupported") {
          if (!whole.success) this.reportEditFailure(whole.error);
          return whole;
        }
      }
      return this.parseEdit(
        this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, fullId, 0, 0, typed, side ?? ""),
      );
    }

    // A paragraph committed from its start and not drawn again since still shows the spaces that commit dropped
    // (`paddedEdges`): the session holds its text without them, so the edit is measured without them too (issue #1940).
    // `lead` is where the session's text starts on the page.
    const was = paddedEdges(el, old), now = paddedEdges(el, next), lead = now.leading;
    if (was.leading || was.trailing || now.leading || now.trailing) {
      old = old.slice(was.leading, old.length - was.trailing);
      next = next.slice(now.leading, next.length - now.trailing);
      fields = fields.map(([field, at, n]) => [field, at - was.leading, n]);
      gone = gone.map(([field, at, n]) => [field, at - was.leading, n]);
      if (old === next && !gone.length) return null;
      committedPadding.set(el, { start: now.leading, end: now.trailing });
    }

    // The edit as spans of the committed text, each to be replaced by text of `next`: within each part between the field
    // atoms the edit left, so no span reaches into an atom still there (issue #1886); or, with atoms not in their recorded
    // order, one span. An atom the edit took out goes whole: the diff is bounded to cover it, so no character of its counted
    // text is matched with the same character beside it or typed in its place.
    const places = noteEdit(el).slice(now.leading).map((place) => place - was.leading);
    const spans = editSpans(el, old, next, fields, alive, lead, places)
      ?? changedSpans(old, next, gone.map(([, at, n]) => [at, n]), alive.size ? [] : places);
    if (!spans.length) return null;

    // One span is the commit. Several go in one undo step, the last first, so the offsets of the others still hold.
    if (spans.length === 1) return this.commitSpan(el, fullId, old, next, old, fields, alive, ...spans[0], spans[0][0] + lead);
    const bridge = this.exports.DocxSessionBridge;
    const tx = bridge.BeginTransaction?.(this.handle);
    let text = old, id = fullId, result: EditResultLite | null = null;
    // The page shows every span made; a span's place in it is its place in `old` moved by the spans before it.
    let moved = 0;
    const live = spans.map(([, len, middle]) => { const at = moved; moved += middle.length - len; return at; });
    // A refused span is reported once the batch is rolled back, so the host never sees the spans made before it; and the
    // batch ends, committed or rolled back, whatever the host's handler does. Within an enclosing step (pictures removed
    // first), the step reports it, once it too is rolled back.
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    let made = false;
    try {
      for (const [k, [start, len, middle]] of Array.from(spans.entries()).reverse()) {
        result = this.commitSpan(el, id, old, next, text, fields, alive, start, len, middle, start + live[k] + lead);
        if (!result?.success) return result;
        id = result.modified?.[0]?.id ?? id;
        text = text.slice(0, start) + middle + text.slice(start + len);
      }
      made = true;
      return result;
    } finally {
      this.heldFailures = outer;
      if (tx !== undefined) {
        if (made) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      for (const error of refused) this.reportEditFailure(error);
    }
  }

  /**
   * Commit one span of a block's edit (see `commitTextChange`): replace `len` characters at `start` of the text the
   * session holds, `held`, with `middle`, keeping field atoms whole. `old` and `next` are the block's committed and
   * current text, and `fields`/`alive` its recorded field atoms and those the edit left.
   */
  private commitSpan(el: HTMLElement, fullId: string, old: string, next: string, held: string,
    fields: [HTMLElement, number, number][], alive: Map<HTMLElement, HTMLElement>,
    start: number, len: number, middle: string, shown = start): EditResultLite | null {
    // Where the span's text is on the page, which a shown deletion beside it is measured against.
    const onPage = shown - start;
    // An edit the diff puts partly inside an atom still there (only a one-span diff can) is text typed or deleted beside
    // it: it moves to the atom's edge where it gives the same text, covers every atom taken out and touches no atom still
    // there; else it widens to cover the atom.
    const fits = (from: number) => fields.every(([field, at, n]) => !alive.has(field) ? from <= at && from + len >= at + n
      : len === 0 ? !(from > at && from < at + n) : from + len <= at || from >= at + n);
    for (const [field, at, n] of fields) {
      const partly = len === 0 ? start > at && start < at + n
        : start < at + n && start + len > at && !(start <= at && start + len >= at + n);
      if (!alive.has(field) || !partly) continue;
      const edge = [at - len, at + n].find((edge) => edge >= 0 && fits(edge)
        && old.slice(0, edge) + next.slice(edge, edge + middle.length) + old.slice(edge + len) === next);
      const from = edge ?? Math.min(start, at), to = edge === undefined ? Math.max(start + len, at + n) : edge + len;
      middle = next.slice(from, next.length - (old.length - to));
      start = from;
      len = to - from;
    }

    // A replacement that starts at a field atom or covers one goes in as two edits in one undo step: the text first, a
    // plain insertion beside the field while it stands, then the deletion of the field's text wherever the insertion
    // left it (before the text, or after it when the engine put the text after the field). Replaced as one, the text
    // would go where the span starts: in the field's code, or in the result of a field that shows nothing.
    const bridge = this.exports.DocxSessionBridge;
    if (len > 0 && middle && bridge.BeginTransaction
      && fields.some(([, at, n]) => at === start || (at >= start && at + n <= start + len))) {
      const tx = bridge.BeginTransaction(this.handle);
      const inserted = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, fullId, start, 0, middle,
        deletedTextSideOf(el, start + onPage, middle.length) ?? ""), { expectRejection: true });
      const id = inserted.modified?.[0]?.id ?? fullId;
      const text = inserted.success ? this.sessionTextOf(id) : null;
      const before = held.slice(0, start), cut = held.slice(start, start + len), after = held.slice(start + len);
      const at = text === before + middle + cut + after ? start + middle.length : text === before + cut + middle + after ? start : -1;
      const result = at < 0 ? null
        : this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, at, len, ""), { expectRejection: true });
      if (result?.success) {
        bridge.CommitTransaction!(tx);
        return result;
      }
      bridge.RollbackTransaction?.(tx); // and the edit goes in as one replacement, as before
    }

    if (len === 0) {
      // A pure insertion. The engine inserts a NEW run at a run boundary (and steps outside a
      // field's chrome, so typing after "Page X of Y" never lands inside the NUMPAGES result) or
      // inside an ordinary text run, and inside a tracked insertion it splits another author's
      // insertion around the new text or extends the typist's own (issue #1318). It refuses an
      // offset inside a hyperlink, field or other inline container or a mixed-content run, as
      // does an older engine build. Then anchor a neighbour char so the span is non-empty and the
      // inserted text inherits an adjacent run's rPr (the LEFT run when there is one, matching
      // contenteditable; the first run at the very start). Under tracking that records the
      // neighbour as deleted and retyped: the accepted and rejected text are right, but the
      // markup has one extra pair of revisions.
      // Beside a shown deletion, the side the text was typed on decides where it goes (#1290).
      const side = deletedTextSideOf(el, start + onPage, middle.length) ?? "";
      const inserted = this.parseEdit(
        this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, fullId, start, 0, middle, side),
        { expectRejection: true }, // a refusal here only selects the fallback below
      );
      if (inserted.success) return inserted;
      // With no text held there is no neighbour to anchor on: the refusal stands, and is reported (review of #1966).
      if (!held) {
        this.reportEditFailure(inserted.error);
        return inserted;
      }
      // A whole character: an emoji is two UTF-16 units.
      const beside = Array.from(start > 0 ? held.slice(0, start) : held).at(start > 0 ? -1 : 0)!;
      middle = start > 0 ? beside + middle : middle + beside;
      len = beside.length;
      if (start > 0) start -= len;
    }

    return this.parseEdit(
      this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, fullId, start, len, middle),
    );
  }

  /**
   * Flush a block's current (uncommitted) text to the session; returns the live full id, or
   * undefined when the engine rejected the text, or the page could not be given back the addresses the session kept
   * (`keepAddressesTheSessionKept`). The block is then shown again from the session, and the
   * caller must stop: the operation it was about to run would act on text the document does not
   * hold, at offsets measured in the rejected DOM. The host hears of a block shown again, unless the caller collects it in
   * `shownAgain`, as a command in a transaction does: it keeps the flush as it stops and tells the host once the
   * transaction is over. A refused block is not collected, so the command can tell the two apart.
   */
  private syncBlock(el: HTMLElement, fullId: string, shownAgain?: HTMLElement[]): string | undefined {
    try {
      const result = this.commitOrRestore(el, fullId);
      if (!result) return fullId;
      if (!result.success) return undefined;
      this.dropStaleSignatures(el);
      const ref = result.modified?.[0];
      const id = ref?.id ?? fullId;
      if (!this.keepAddressesTheSessionKept(el, id)) {
        shownAgain?.push(el);
        this.showAgain(el, ref, true, caretOffsetIn(el), !shownAgain);
        return undefined;
      }
      const added = pastedInto.has(el) ? addedPictures(el, committedPictures.get(el) ?? []) : [];
      markCommitted(el);
      if (added.length) {
        // A paste left on screen still has clipboard sizing. Remember the session's rendered size
        // for later removal checks, including when a neighbouring picture is the one removed.
        const rendered = this.renderInto(id);
        const shown = committedPictures.get(el)!;
        const held = rendered ? livePictures(rendered) : [];
        if (rendered && shown.length === held.length) {
          for (const [picture] of added) {
            const i = shown.findIndex(([other]) => other === picture);
            const saved = held[i];
            if (saved && elementOffset(rendered, saved) === shown[i][1]
              && saved.getAttribute("src") === picture.getAttribute("src")
              && saved.getAttribute("alt") === picture.getAttribute("alt")) {
              pastedPictureSizes.set(picture, pictureSize(saved));
            }
          }
        }
      }
      return id;
    } finally {
      this.reportFinishedCommit();
    }
  }

  /**
   * Keep the code markers of `el`'s links as an edit takes them (`keepCodeMarkers`), so the block's text counts each
   * merged address wherever a command measures it before the block is committed (#1899). An edit that took all of a
   * link's shown text drops its markers, and the session may keep the address, as of a link holding a note citation: that
   * edit is committed at once, as a command's is, and the block shown again from the session, the caret where it was
   * (`keepAddressesTheSessionKept` counts the address the session kept before it), or, as on blur, a list item's page
   * given the address back. A header or footer band outside page view waits for the blur, as before an undo
   * (`flushActiveBlock`): the repaint after an undo does not reach it.
   */
  private settleCodeMarkers(el: HTMLElement): void {
    try {
      this.settleCodeMarkersNow(el);
    } finally {
      this.reportFinishedCommit();
    }
  }

  /** Whether a commit leaves list item `el` as the page shows it, not drawn again from the session: while revisions are
   *  hidden the page already shows what the user typed, and an item drawn alone can be numbered wrong. With them shown,
   *  the commit's tracked insertions and deletions show only once the item is drawn again (issues #1916, #1933), on blur
   *  (`commitBlock`) as when a link's code markers settle; an item that took a paste is drawn again too, so the page shows
   *  what the session kept of it (#1911), and so is one that lost a note citation the session keeps (#1924): the notes are
   *  numbered by pairing the page's citations with the session's notes in order, so every later citation took the number
   *  and the link of the note before its own. False for a block that is no list item. */
  private keepsListItemAsShown(el: HTMLElement): boolean {
    return isListBlock(el) && !this.renderTrackedChanges && !pastedInto.delete(el) && !lostCitation(el);
  }

  private settleCodeMarkersNow(el: HTMLElement): void {
    if (this.closed || this.replacing || !el.isConnected || !committedCodeLinks.get(el)?.length) return;
    keepCodeMarkers(el);
    if (this.isBandBlock(el) && !this.options.paginated) return;
    const unid = el.getAttribute("data-anchor");
    const fullId = droppedCodeMarkers.get(el)?.length && unid ? this.anchorIdOf(el) : undefined;
    const result = fullId ? this.commitOrRestore(el, fullId) : null;
    if (!unid || !fullId || !result?.success) return;
    this.dropStaleSignatures(el);
    const ref = result.modified?.[0];
    // A list item the page keeps as shown, given the addresses back, is not drawn again, as on blur (`commitBlock`).
    const kept = this.keepAddressesTheSessionKept(el, ref?.id ?? fullId);
    if (this.keepsListItemAsShown(el) && kept) {
      markCommitted(el);
      this.options.onEdit?.({ anchorId: ref?.id ?? fullId, unid: ref?.unid ?? unid });
      return;
    }
    this.showAgain(el, ref, true, caretOffsetIn(el));
  }

  /**
   * Put back the code markers `keepCodeMarkers` dropped from `el` for the edit just committed whose address the session
   * kept: it keeps the address of a link it leaves when an edit takes all of the link's text, as one holding a note
   * citation or a tracked change, which the editor cannot tell (#1899). Each link's markers go where the block as the
   * session renders it has them, so the block's text stays the session's after a commit that keeps the block's markup,
   * as a list item's or one made before a command's own edit (`syncBlock`), and each address is at the session's place
   * for it in the text, also where the text beside the link reads as the address; of the two sides of a note citation
   * there, the first, also at the start of the text. A caret in the block keeps its place in the text, before an
   * address put back where it is. Returns whether the page now holds the session's text: false where it could not be
   * given them, and the caller shows the block again from the session.
   */
  private keepAddressesTheSessionKept(el: HTMLElement, fullId: string): boolean {
    const dropped = droppedCodeMarkers.get(el) ?? [];
    droppedCodeMarkers.delete(el);
    if (!dropped.length) return true;
    const rendered = this.renderInto(fullId);
    if (!rendered) return false;
    let caret = el.contains(el.ownerDocument.activeElement) ? caretOffsetIn(el) : null;
    // In their order in the text.
    const recordedAt = new Map((committedFields.get(el) ?? []).map(([field, at]) => [field, at]));
    dropped.sort((a, b) => (recordedAt.get(a[0]) ?? 0) - (recordedAt.get(b[0]) ?? 0));
    const texts = dropped.map((markers) => markers.map((marker) => stripBidi(fieldText(marker))));
    const addresses = texts.map((parts) => parts.join(""));
    // Each one's place, or null where the session did not keep it. The text alone cannot tell where: an address that starts
    // another's, as `#harbor` does `#harbor/path`, or text before the link that reads as its address, reads the same in
    // more than one place (#1915). So the session's render of the block is read, its code markers in order: each is one the
    // page still shows, at its place past the addresses put back before it, or one of a dropped link's, whose markers follow
    // it there in turn, side by side; the other dropped links the session left out. Every marker the page shows must be one
    // of them. Where a marker the page shows and a dropped link's could each be the next, the one first in the text as last
    // committed, as a link right before another to the same address. A paragraph the page view splits at a break shows
    // only its head, the part holding its anchor, whose markers alone are read; one it splits where the page ends, as a long
    // note's, marked split all the same, shows only the text up to where the next page takes over, so markers past that
    // are the rest's, and so is one right there, unless a dropped link could go there too, which no
    // reading settles. A way leading nowhere is not followed
    // again.
    const markersOf = (block: HTMLElement) => liveFields(block).filter(isCodeMarker)
      .map((marker) => ({ marker, at: elementOffset(block, marker), text: stripBidi(fieldText(marker)) }));
    const head = rendered.hasAttribute("data-docx-break-paragraph")
      ? Array.from(rendered.children).find((part): part is HTMLElement => part.hasAttribute("data-anchor")) ?? rendered
      : rendered;
    const [held, shown] = [markersOf(head), markersOf(el)];
    const end = el.dataset.docxSplitParagraph === "true" && blockContentText(head, true).length > blockContentText(el, true).length
      ? blockContentText(el).length : Infinity;
    const places: (number | null)[] = dropped.map(() => null);
    const deadEnds = new Set<string>();
    const fits = (k: number, h: number) => {
      let from = held[k].at;
      return texts[h].every((part, n) => {
        if (held[k + n]?.text !== part || held[k + n].at !== from) return false;
        from += part.length;
        return true;
      });
    };
    const read = (k: number, i: number, g: number, shift: number): boolean => {
      const atEnd = k < held.length && held[k].at - shift === end;
      const open = atEnd && dropped.some((_, h) => h >= g && fits(k, h));
      const past = k === held.length || held[k].at - shift > end || (atEnd && !open && i === shown.length);
      // The dropped links not put back on the way here are left out.
      if (i === shown.length && past) {
        places.fill(null, g);
        return true;
      }
      const state = `${k},${i},${g}`;
      if (past || open || deadEnds.has(state)) return false;
      const { at, text } = held[k];
      const ways: [number, () => boolean][] = [];
      if (shown[i]?.at + shift === at && shown[i].text === text) {
        ways.push([recordedAt.get(shown[i].marker) ?? Infinity, () => read(k + 1, i + 1, g, shift)]);
      }
      dropped.forEach((markers, h) => {
        if (h < g || !fits(k, h)) return;
        ways.push([recordedAt.get(markers[0]) ?? 0, () => {
          places.fill(null, g);
          places[h] = at;
          return read(k + markers.length, i, h + 1, shift + addresses[h].length);
        }]);
      });
      if (ways.sort((a, b) => a[0] - b[0]).some(([, way]) => way())) return true;
      deadEnds.add(state);
      return false;
    };
    // None makes the page the session's: the block's text already differs from it.
    if (!read(0, 0, 0, 0)) return false;
    dropped.forEach((markers, g) => {
      const at = places[g];
      if (at === null || at === undefined) return;
      const range = el.ownerDocument.createRange();
      // With nothing before it, at the very start, past a list item's number: the text's own first place is past any note
      // citation and markers there, so inside a link starting there.
      const number = listNumberParts(el).pop();
      const { node, offset } = at > 0 ? contentPositionIn(el, at) : number
        ? { node: el, offset: Array.prototype.indexOf.call(el.childNodes, number) + 1 } : { node: el, offset: 0 };
      range.setStart(node, offset);
      // Not into a link ending there: the markers are of a link that shows nothing, which no other holds.
      for (let link = (node instanceof Element ? node : node.parentElement)?.closest("a"); link && el.contains(link);
        link = link.parentElement?.closest("a")) {
        const rest = el.ownerDocument.createRange();
        rest.setStart(range.startContainer, range.startOffset);
        rest.setEnd(link, link.childNodes.length);
        if (showsAnything(rest.cloneContents())) break;
        range.setStartAfter(link);
      }
      const markup = el.ownerDocument.createDocumentFragment();
      markup.append(...markers);
      range.insertNode(markup);
      if (caret !== null && caret > at) caret += addresses[g].length;
    });
    if (caret !== null) placeCaretAtOffset(el, caret);
    return true;
  }

  /**
   * Commit `el`'s pending edit (`commitTextChange`); a refused one restores the block from the session. A refusal is
   * reported once the block is restored, as `onEditFailed` promises, and a host handler that throws cannot keep it from
   * being restored.
   */
  private commitOrRestore(el: HTMLElement, fullId: string): EditResultLite | null {
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    let result: EditResultLite | null = null;
    try {
      result = this.commitTextChange(el, fullId);
      if (result && !result.success) this.restoreBlock(el, fullId);
      else if (!result) editedTexts.delete(el); // the text is as it was, so what is edited next starts from it
      return result;
    } finally {
      this.heldFailures = outer;
      // A commit made with parts of it refused (a paste's link or picture) is reported once the caller has finished it,
      // its baseline and page updated (`reportFinishedCommit`): a host handler that throws must not leave the baseline
      // behind the session, or the next commit would make the edit again (issue #1911).
      if (result?.success) this.refusedInCommit.push(...refused);
      else for (const error of refused) this.reportEditFailure(error);
    }
  }

  /** Refusals of parts of a commit that succeeded, waiting for its caller to finish it (see `commitOrRestore`). */
  private refusedInCommit: EditResultLite["error"][] = [];

  /** Report the refusals `commitOrRestore` kept for a commit its caller has now finished. */
  private reportFinishedCommit(): void {
    const refused = this.refusedInCommit;
    this.refusedInCommit = [];
    for (const error of refused) this.reportEditFailure(error);
  }

  /** Whether the page view moved a floating picture of block `fullId` out of it into the page (see `removePictures`). */
  private hostsPromotedDrawing(fullId: string): boolean {
    return !!this.options.paginated && Array.from(this.container.querySelectorAll(`[${DRAWING_HOST_ATTRIBUTE}]`))
      .some((drawing) => drawing.getAttribute(DRAWING_HOST_ATTRIBUTE)!.split(" ").includes(fullId));
  }

  /**
   * The session refused an edit to `el`, so re-render the block from the session to discard the
   * DOM the user typed but the document never accepted.
   */
  private restoreBlock(el: HTMLElement, fullId: string): void {
    const fresh = this.renderInto(fullId);
    if (fresh && this.remountSplitParagraph(el, fresh)) return;
    if (fresh && this.replaceNode(el, fresh)) {
      this.wireBlock(fresh);
      if (this.activeBlock === el) this.activeBlock = fresh;
    }
  }

  /** In page view, whether the page laid out part of block `el` beyond it: a paragraph split over pages, or one whose
   *  floating picture it moved into the page. Replacing such a block alone leaves stale pieces on later pages, or draws
   *  the picture again in the paragraph (issue #1906), so the page is reconciled instead. */
  private spansPages(el: HTMLElement): boolean {
    if (!this.options.paginated) return false;
    const id = this.anchorIdOf(el);
    return el.dataset.docxSplitParagraph === "true" || (!!id && this.hostsPromotedDrawing(id));
  }

  /** Whether `block` is the first part of a paragraph the page view splits across pages whose later part holds text: the
   *  session holds more of the paragraph's text than the block showed when it was last drawn or committed (text typed
   *  since is not the session's yet), or cannot say. A field counts what it shows there, not all the text it counts,
   *  as one whose result runs over the break shows the rest on the next page. A paragraph holding only a page break is
   *  split too, with nothing after it, and one whose picture the page placed outside it is not split. */
  private continuesOnNextPage(block: HTMLElement): boolean {
    if (block.dataset.docxSplitParagraph !== "true") return false;
    const id = this.anchorIdOf(block);
    const held = id ? this.sessionTextOf(id) : null;
    const unshown = liveFields(block).reduce((sum, field) => sum + Math.max(0, stripBidi(fieldText(field)).length - stripBidi(field.textContent ?? "").length), 0);
    return held === null
      || held.trim().length > (committedTexts.get(block) ?? blockContentText(block)).trim().length - unshown;
  }

  /** A block the page laid out beyond itself (see `spansPages`) is remounted, not replaced alone. */
  private remountSplitParagraph(old: HTMLElement, fresh?: HTMLElement, focusTarget: EventTarget | null = old): boolean {
    if (!this.options.paginated || (!this.spansPages(old) && !fresh?.hasAttribute("data-docx-break-paragraph"))) return false;
    const replacing = this.replacing;
    this.replacing = true;
    const target = focusTarget instanceof HTMLElement ? focusTarget.closest<HTMLElement>('[data-anchor]') : null;
    try { this.refreshAfter(old, target ? this.blockIndex(target) : -1); }
    finally { this.replacing = replacing; }
    return true;
  }

  /** Render a block by anchor and parse it into a detached element (null on error). */
  private renderInto(anchorId: string): HTMLElement | null {
    const html = this.renderBlockHtml(anchorId);
    if (html.charCodeAt(0) === 0x7b /* error object */) return null;
    return new DOMParser().parseFromString(html, "text/html").body.firstElementChild as HTMLElement | null;
  }

  private get renderTrackedChanges(): boolean {
    return this.options.showRevisions ?? this.options.trackedChanges === TrackedChangeMode.RenderInline;
  }

  private renderBlockHtml(anchorId: string): string {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorBlockHtml === "function") {
      return bridge.RenderEditorBlockHtml(this.handle, anchorId, this.editorRenderProfile());
    }
    if (typeof bridge.RenderBlockHtmlForReview === "function") {
      return bridge.RenderBlockHtmlForReview(
        this.handle, anchorId, this.options.cssPrefix, this.options.fabricateClasses,
        this.renderTrackedChanges,
      );
    }
    return bridge.RenderBlockHtml(
      this.handle, anchorId, this.options.cssPrefix, this.options.fabricateClasses,
    );
  }

  private renderPlanJson(): string {
    const bridge = this.exports.DocxSessionBridge;
    return typeof bridge.ListRenderedBlocks === "function"
      ? bridge.ListRenderedBlocks(this.handle, this.renderTrackedChanges)
      : bridge.ListBlocks!(this.handle);
  }

  /** Batch-render `idsJson` anchors through the richest endpoint the bundle carries; the JSON
   *  maps each anchor to its HTML (null when it failed to resolve), or carries `error`. */
  private renderBlocksJson(idsJson: string): string {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorBlocksHtml === "function") {
      return bridge.RenderEditorBlocksHtml(this.handle, idsJson, this.editorRenderProfile());
    }
    if (typeof bridge.RenderBlocksHtmlForReview === "function") {
      return bridge.RenderBlocksHtmlForReview(
        this.handle, idsJson, this.options.cssPrefix, this.options.fabricateClasses,
        this.renderTrackedChanges,
      );
    }
    return bridge.RenderBlocksHtml!(
      this.handle, idsJson, this.options.cssPrefix, this.options.fabricateClasses,
    );
  }

  /** Render two blocks in ONE batched bridge call when the bundle carries RenderBlocksHtml —
   *  the per-render shell/converter setup is paid once instead of twice, which matters on the
   *  Enter path (split renders both halves synchronously under the keystroke). Falls back to
   *  two per-block renders on older bundles. Output is renderInto-identical per block (both
   *  routes share the same extraction). */
  private renderTwo(a: string, b: string): [HTMLElement | null, HTMLElement | null] {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderBlocksHtml === "function") {
      try {
        const idsJson = JSON.stringify([a, b]);
        const json = this.renderBlocksJson(idsJson);
        const map = JSON.parse(json) as Record<string, string | null> & { error?: string };
        if (!map.error) {
          const parse = (h: string | null | undefined): HTMLElement | null =>
            h
              ? (new DOMParser().parseFromString(h, "text/html").body
                  .firstElementChild as HTMLElement | null)
              : null;
          const fa = parse(map[a]);
          const fb = parse(map[b]);
          if (fa && fb) return [fa, fb];
        }
      } catch {
        /* fall through to per-block renders */
      }
    }
    return [this.renderInto(a), this.renderInto(b)];
  }

  /** The editable block immediately before `el` within its own root, or null. */
  private previousEditable(el: HTMLElement): HTMLElement | null {
    const all = this.storyBlocks(el);
    const i = all.indexOf(el);
    return i > 0 ? all[i - 1] : null;
  }

  /**
   * Tab: a tab character (a real `w:tab`) at the caret, or in place of the selected text within
   * this block. Typing not yet committed goes first; the block is then re-rendered from the session
   * with the caret after the tab. One edit, one undo step.
   */
  private insertTabAtCaret(el: HTMLElement): void {
    if (this.closed || !el.isConnected || this.refusesText(el)) return;
    const unid = el.getAttribute("data-anchor");
    let fullId = this.anchorIdOf(el);
    if (!unid || !fullId) return;
    const sel = el.ownerDocument.defaultView?.getSelection();
    const range = sel?.rangeCount ? sel.getRangeAt(0) : null;
    if (!range || !el.contains(range.startContainer) || !el.contains(range.endContainer)) return;
    const from = contentOffsetOf(el, range.startContainer, range.startOffset);
    const to = contentOffsetOf(el, range.endContainer, range.endOffset);
    const span = trimmedSpan(el, { start: from, length: to - from });
    fullId = this.syncBlock(el, fullId);
    if (!fullId) return;
    const bridge = this.exports.DocxSessionBridge;
    let res = this.parseEdit(
      bridge.ReplaceTextAtSpan(this.handle, fullId, span.start, span.length, "\t"),
      { expectRejection: true },
    );
    // An empty paragraph has no run to insert into: give it the tab as its whole text.
    if (!res.success && trimSpaces(blockContentText(el)).length === 0) {
      res = this.parseEdit(bridge.ReplaceText(this.handle, fullId, "\t"), { expectRejection: true });
    }
    if (!res.success) {
      this.reportEditFailure(res.error);
      return;
    }
    const fresh = this.swapBlock(el, unid, res.modified?.[0]);
    if (!fresh?.isConnected) return;
    fresh.focus();
    const after = fresh.ownerDocument.defaultView?.getSelection();
    if (after) collapseAtContentOffset(fresh, after, span.start + 1);
  }

  /**
   * Read the result of a session mutation. Every editor mutation's result passes through here, so
   * this is where a rejection is reported (see {@link DocxEditorOptions.onEditFailed}), once, for
   * all of them. A caller probing an op it expects may be refused passes `expectRejection`.
   */
  /**
   * A paragraph wholly in the code of a field begun in an earlier paragraph (the converter marks it) shows nothing, and
   * text put there by typing, Tab, Enter, a picture or a replaced selection went into the field's code (issue #1886).
   * True, after reporting the refusal, when `el` is one. The paragraph stays editable, so joining it with a neighbour or
   * a selection across it acts as for any paragraph.
   */
  private refusesText(el: HTMLElement): boolean {
    if (!el.hasAttribute("data-docx-field-code")) return false;
    this.reportEditFailure({ code: "unsupported_inline_boundary",
      message: "This paragraph holds a field's code, which the editor does not edit", anchorId: this.anchorIdOf(el) ?? undefined });
    return true;
  }

  private parseEdit(json: string, opts?: { expectRejection?: boolean }): EditResultLite {
    let result: EditResultLite;
    try {
      result = JSON.parse(json) as EditResultLite;
    } catch {
      result = { success: false };
    }
    if (result.success) {
      this.invalidateBlockMoveTargets();
      this.gutter?.schedule();
    } else if (!opts?.expectRejection) {
      this.reportEditFailure(result.error);
    }
    return result;
  }

  private reportEditFailure(error: EditResultLite["error"]): void {
    if (this.heldFailures) {
      this.heldFailures.push(error);
      return;
    }
    const active = this.activeBlock;
    const failure: EditFailure = {
      code: error?.code,
      message: error?.message ?? "The engine rejected the edit, or returned an unreadable result",
      anchorId: error?.anchorId ?? (active ? this.anchorIdOf(active) ?? null : null),
    };
    if (this.options.onEditFailed) this.options.onEditFailed(failure);
    else console.warn(`[DocxEditor] the engine rejected an edit${failure.code ? ` (${failure.code})` : ""}: ${failure.message}`);
  }

  /**
   * Drop the memoized `ValidMoveTargets` answers. Which blocks a block may move next to is a
   * fact about the DOCUMENT, so it survives hovering but not editing — and the two places a
   * document changes are `parseEdit` (every mutation that returns an `EditResult`) and
   * undo/redo, which return a bare boolean and so cannot go through it.
   */
  private invalidateBlockMoveTargets(): void {
    this.blockMoveTargetCache.clear();
  }

  // ─── M5: formatting commands (ribbon) ────────────────────────────────

  // ─── Multi-block selection helpers (format a whole stack of paragraphs at once) ──────

  /**
   * Restore a cross-block selection after a native toolbar control took focus. The bookmark uses
   * stable anchor ids and content offsets, so it also survives incremental block swaps.
   */
  private restoreCrossBlockSelection(): boolean {
    const bookmark = this.lastCrossBlockSelection;
    const active = this.activeBlock;
    if (!bookmark || !active) return false;
    const all = Array.from(
      this.ownerRoot(active).querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    );
    const first = all.find((block) => block.getAttribute("data-anchor") === bookmark.startUnid);
    const last = all.find((block) => block.getAttribute("data-anchor") === bookmark.endUnid);
    if (!first || !last || first === last || all.indexOf(first) > all.indexOf(last)) return false;
    const start = contentPositionIn(first, bookmark.startOffset);
    const end = contentPositionIn(last, bookmark.endOffset);
    return setSelectionBetween(start, end);
  }

  // ─── Selections across blocks: made by keyboard and Shift+click, and typed over ────────────
  //
  // Every block is its own editing host, and a browser fences a selection at a host's edge: past
  // the mouse drag (onMouseMove), it cannot extend one into the next paragraph by Shift+click,
  // Shift+arrow keys or Ctrl+A, and typing over one edits only the host that has the focus. Here
  // the editor does those as Word does, and turns typing, Backspace, Delete, Enter, cut and paste
  // over such a selection into one engine edit (one undo step).

  /** The editable blocks a live selection spanning two or more blocks covers, or null. */
  private crossBlockSelection(): HTMLElement[] | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null;
    const range = sel.getRangeAt(0);
    const a = this.editableBlockOf(range.startContainer);
    const b = this.editableBlockOf(range.endContainer);
    if (!a || !b || a === b || this.ownerRoot(a) !== this.ownerRoot(b)) return null;
    const blocks = this.selectedBlocks();
    return blocks.length > 1 ? blocks : null;
  }

  /** The editable blocks of `el`'s story (the body, or one header/footer band), in order. */
  private storyBlocks(el: HTMLElement): HTMLElement[] {
    const root = this.ownerRoot(el);
    return Array.from(root.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((b) => this.ownerRoot(b) === root);
  }

  /** The fixed and the moving end of the live selection. */
  private selectionEnds(): { anchor: DomSelectionPoint; focus: DomSelectionPoint } | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || !sel.anchorNode || !sel.focusNode) return null;
    const kept = this.extendedSelection;
    if (kept && kept.anchor.node.isConnected && kept.focus.node.isConnected) {
      const range = sel.getRangeAt(0);
      const same = (p: DomSelectionPoint, node: Node, offset: number) => p.node === node && p.offset === offset;
      if ((same(kept.anchor, range.startContainer, range.startOffset) && same(kept.focus, range.endContainer, range.endOffset))
        || (same(kept.focus, range.startContainer, range.startOffset) && same(kept.anchor, range.endContainer, range.endOffset))) {
        return kept;
      }
    }
    return { anchor: { node: sel.anchorNode, offset: sel.anchorOffset }, focus: { node: sel.focusNode, offset: sel.focusOffset } };
  }

  /** Select from `anchor` to `focus` (in either order, across blocks) and remember which is which. */
  private selectBetween(anchor: DomSelectionPoint, focus: DomSelectionPoint): void {
    if (setSelectionBetween(anchor, focus)) this.extendedSelection = { anchor, focus };
  }

  /** The point where `block`'s text starts or ends. */
  private static blockEdge(block: HTMLElement, end: boolean): DomSelectionPoint {
    return contentPositionIn(block, end ? blockContentText(block).length : 0);
  }

  /**
   * Shift+arrow keys, Shift+Home/End and their Ctrl forms, as Word has them. Inside one block the
   * browser's own movement stands (words, lines, bidi); the editor steps in only where the browser
   * cannot go on: at a block's edge, moving on into the next or previous block, and once the
   * selection spans blocks, where it moves the selection's moving end with the same native step
   * taken from a caret at that end. Returns true when it handled the key.
   */
  private extendSelectionByKey(el: HTMLElement, ev: KeyboardEvent): boolean {
    if (!ev.shiftKey || ev.altKey || ev.metaKey) return false;
    const forward = ev.key === "ArrowRight" || ev.key === "ArrowDown" || ev.key === "End";
    const ctrl = ev.ctrlKey;
    let granularity: "character" | "word" | "line" | "paragraph" | "lineboundary" | null = null;
    if (ev.key === "ArrowLeft" || ev.key === "ArrowRight") granularity = ctrl ? "word" : "character";
    else if (ev.key === "ArrowUp" || ev.key === "ArrowDown") granularity = ctrl ? "paragraph" : "line";
    else if (ev.key === "Home" || ev.key === "End") granularity = "lineboundary";
    if (!granularity) return false;
    const sel = window.getSelection();
    const ends = this.selectionEnds();
    if (!sel || !ends) return false;
    const focusBlock = this.editableBlockOf(ends.focus.node);
    const anchorBlock = this.editableBlockOf(ends.anchor.node);
    if (!focusBlock || !anchorBlock || this.ownerRoot(focusBlock) !== this.ownerRoot(anchorBlock)) return false;
    const story = this.storyBlocks(focusBlock);

    // Ctrl+Shift+Home/End: to the start or end of the story.
    if (ctrl && granularity === "lineboundary") {
      const target = forward ? story[story.length - 1] : story[0];
      if (!target) return false;
      ev.preventDefault();
      this.selectBetween(ends.anchor, DocxEditor.blockEdge(target, forward));
      return true;
    }

    // Where the browser's own step takes a caret at the moving end (within that block).
    const across = anchorBlock !== focusBlock;
    const extend = sel as Selection & { modify?: (alter: string, direction: string, granularity: string) => void };
    if (typeof extend.modify !== "function") return false;
    let moved: DomSelectionPoint | null = null;
    try {
      sel.collapse(ends.focus.node, ends.focus.offset);
      extend.modify("move", forward ? "forward" : "backward", granularity);
      if (sel.focusNode) moved = { node: sel.focusNode, offset: sel.focusOffset };
    } catch {
      moved = null;
    }
    // (a line step on a block's last or first line goes to that line's end or start instead of
    // failing: still the edge, in Word the next paragraph's line)
    const stayed = !moved || (moved.node === ends.focus.node && moved.offset === ends.focus.offset)
      || this.editableBlockOf(moved.node) !== focusBlock
      || (granularity === "line" && sameLine(ends.focus, moved));
    // Put the selection back as it was before deciding.
    if (across) setSelectionBetween(ends.anchor, ends.focus);
    else sel.setBaseAndExtent(ends.anchor.node, ends.anchor.offset, ends.focus.node, ends.focus.offset);
    // One block, and the browser can move within it: its own extend does the rest.
    if (!across && !stayed) return false;

    let next: DomSelectionPoint | null = stayed ? null : moved;
    // Word's Ctrl+Shift+Down/Up at a paragraph's edge goes on to the next one's end/start.
    if (stayed && granularity !== "lineboundary") {
      const i = story.indexOf(focusBlock);
      const target = story[i + (forward ? 1 : -1)];
      if (!target) { ev.preventDefault(); return true; }    // at the story's edge: nothing more to take
      if (granularity === "line") next = this.pointOnLineOf(target, ends.focus, forward);
      next ??= DocxEditor.blockEdge(target, granularity === "paragraph" ? forward : !forward);
    }
    ev.preventDefault();
    if (next) this.selectBetween(ends.anchor, next);
    return true;
  }

  /**
   * ArrowUp on a block's first line, or ArrowDown on its last (`caretOnEdgeLine`), moves the caret on into the nearest point
   * of the line of the paragraph above or below, as in Word and as Shift+ArrowUp/Down already extend (issue #1928). Each
   * block is its own editing host, which the browser's own step never leaves; at a list item's start it put the caret
   * before the item's number instead. Anywhere else the browser's own step stands, with the column it keeps across
   * steps; so does a step in a table or a header or footer, and out of the body into a note or back. Returns true when
   * it moved the caret.
   */
  private moveCaretAcrossBlocks(el: HTMLElement, ev: KeyboardEvent): boolean {
    if ((ev.key !== "ArrowUp" && ev.key !== "ArrowDown") || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey
      || ev.isComposing || el.closest("table") || this.isBandBlock(el)) return false;
    const sel = el.ownerDocument.defaultView?.getSelection();
    const down = ev.key === "ArrowDown";
    if (!sel?.isCollapsed || !sel.focusNode || !el.contains(sel.focusNode) || !caretOnEdgeLine(el, down)) return false;
    // The nearest block of the same story (the anchor's scope: the body, or a note), past a note the page view lays out
    // between two body paragraphs.
    const scope = (block: HTMLElement) => this.anchorIdOf(block)?.split(":")[1];
    const story = this.storyBlocks(el);
    let at = story.indexOf(el) + (down ? 1 : -1);
    while (story[at] && scope(story[at]) !== scope(el)) at += down ? 1 : -1;
    const target = story[at];
    // A paragraph the page view splits across pages goes on in a fragment of its own, which is no block and takes no
    // caret: at that edge the caret stays, rather than skip the text there (`continuesOnNextPage`).
    if (!target || target.closest("table") || this.continuesOnNextPage(down ? el : target)) return false;
    ev.preventDefault();
    // In view, as the browser's own step brings the caret's line, so the point under the caret's x can be found there. A
    // step that goes on from where the last one left the caret keeps that run's column (`verticalColumn`), so a short
    // paragraph or line on the way does not pull the caret to its end for the rest of the run (issue #1940).
    const from = { node: sel.focusNode, offset: sel.focusOffset };
    const x = this.verticalColumn(from);
    target.scrollIntoView({ block: "nearest" });
    const point = this.pointOnLineOf(target, from, down, x) ?? DocxEditor.blockEdge(target, !down);
    const offset = contentOffsetOf(target, point.node, point.offset);
    const unid = target.getAttribute("data-anchor");
    // The block left commits as it loses the focus, which can draw the page again.
    target.focus({ preventScroll: true });
    const now = target.isConnected ? target : this.editableList().find((block) => block.getAttribute("data-anchor") === unid);
    // At offset 0 the caret goes before a tracked deletion or a note citation the text starts with, as at the start of
    // the line.
    if (now) offset === 0 ? placeCaretAtStart(now) : placeCaretAtOffset(now, offset);
    this.verticalGoal = null;
    const landed = now?.ownerDocument.defaultView?.getSelection();
    const landing = landed?.focusNode ? { node: landed.focusNode, offset: landed.focusOffset } : null;
    const left = landing ? caretRect(landing)?.left : undefined;
    if (x !== undefined && landing && left !== undefined)
      this.verticalGoal = { x, node: landing.node, offset: landing.offset, left };
    return true;
  }

  /** The column a vertical step from `from` keeps: the run's (`verticalGoal`), while the caret is where the run left it and
   *  the page shows that point where it did; else the caret's own x. */
  private verticalColumn(from: DomSelectionPoint): number | undefined {
    const here = caretRect(from)?.left;
    const goal = this.verticalGoal;
    if (!goal || here === undefined) return here;
    if (goal.node === null) return goal.key.defaultPrevented ? here : goal.x;
    return goal.node === from.node && goal.offset === from.offset && Math.abs(here - goal.left) < 1 ? goal.x : here;
  }

  /** Keep the run's column through a vertical step the browser takes itself, between the lines of one paragraph (issue
   *  #1940): the browser keeps a column only within the paragraph, so a short line there would narrow the run. Where the
   *  step lands is read when the selection changes (`followVerticalGoal`). */
  private keepColumnThroughBrowserStep(el: HTMLElement, key: KeyboardEvent): void {
    const sel = el.ownerDocument.defaultView?.getSelection();
    const x = sel?.isCollapsed && sel.focusNode && el.contains(sel.focusNode)
      ? this.verticalColumn({ node: sel.focusNode, offset: sel.focusOffset }) : undefined;
    this.verticalGoal = x === undefined ? null : { x, node: null, key };
  }

  /** On a selection change: a run of vertical steps keeps its column only while the caret stays where the last step left
   *  it. The point a step the browser took itself lands at becomes that place; any other change ends the run. */
  private followVerticalGoal(sel: Selection): void {
    const goal = this.verticalGoal;
    const node = sel.focusNode;
    if (!goal) return;
    if (!sel.isCollapsed || !node || !this.editableBlockOf(node)) {
      this.verticalGoal = null;
    } else if (goal.node === null) {
      const left = goal.key.defaultPrevented ? undefined : caretRect({ node, offset: sel.focusOffset })?.left;
      this.verticalGoal = left === undefined ? null : { x: goal.x, node, offset: sel.focusOffset, left };
    } else if (goal.node !== node || goal.offset !== sel.focusOffset) {
      this.verticalGoal = null;
    }
  }

  /** The point in `target`'s first (going down) or last (going up) line nearest the x of `from` (or `left`, read from it
   *  before the page scrolled). */
  private pointOnLineOf(target: HTMLElement, from: DomSelectionPoint, down: boolean, left?: number): DomSelectionPoint | null {
    const x = left ?? caretRect(from)?.left ?? null;    // (no layout: the caller falls back to the block's edge)
    const box = target.getBoundingClientRect();
    if (x === null || box.height === 0) return null;
    const y = down ? box.top + Math.min(4, box.height / 2) : box.bottom - Math.min(4, box.height / 2);
    const point = caretPointFromClient(document, Math.min(Math.max(x, box.left + 1), box.right - 1), y);
    return point && this.editableBlockOf(point.node) === target ? point : null;
  }

  /** Ctrl+A: the whole story the caret is in (the body, or the header or footer being edited). */
  private selectStory(el: HTMLElement): void {
    const story = this.storyBlocks(el);
    if (story.length < 2) return;    // one block: the browser's own select-all is the same thing
    this.selectBetween(DocxEditor.blockEdge(story[0], false), DocxEditor.blockEdge(story[story.length - 1], true));
  }

  /**
   * Shift+click in another block of the same story extends the selection to the click, from its
   * fixed end. Returns true when it took the click.
   */
  private extendSelectionByClick(event: MouseEvent): boolean {
    if (!event.shiftKey || event.button !== 0) return false;
    const ends = this.selectionEnds();
    const anchorBlock = ends ? this.editableBlockOf(ends.anchor.node) : null;
    if (!ends || !anchorBlock) return false;
    const point = caretPointFromClient(document, event.clientX, event.clientY);
    const target = point ? this.editableBlockOf(point.node) : null;
    if (!point || !target || this.ownerRoot(target) !== this.ownerRoot(anchorBlock)) return false;
    // Within the anchor's own block, and the selection all in it, the browser extends natively.
    if (target === anchorBlock && this.editableBlockOf(ends.focus.node) === anchorBlock) return false;
    event.preventDefault();
    this.selectBetween(ends.anchor, point);
    return true;
  }

  /**
   * Replace a selection that spans blocks with `text` (empty: just delete it), as Word does: the
   * first block keeps its start and takes the text, the blocks between go, the last block's
   * selected start goes and what is left of it joins the first. Lines of `text` after the first
   * become paragraphs of their own. One engine transaction, so one undo step. Returns false, with
   * nothing changed, when the selection does not span blocks or is one {@link crossBlockEditable}
   * leaves to the browser; true when it took the edit, whether or not the engine could make it.
   */
  private replaceCrossBlockSelection(text: string): boolean {
    const blocks = this.crossBlockSelection();
    if (!blocks || !this.crossBlockEditable(blocks)) return false;
    const bridge = this.exports.DocxSessionBridge;
    const targets = this.multiBlockTargets(blocks);
    const first = targets[0], last = targets[targets.length - 1];
    // Text that would go into a paragraph wholly in a field's code is refused there as typing is; the selection stays.
    if (text && this.refusesText(first.block)) return true;
    let firstSpan = first.span ?? { start: 0, length: blockContentText(first.block).length };
    // A selection starting at a link's display text, all of which it holds, takes the link's field whole (#1899).
    const wholeFrom = startTakingWholeLinks(first.block, firstSpan.start, firstSpan.start + firstSpan.length);
    firstSpan = { start: wholeFrom, length: firstSpan.length + firstSpan.start - wholeFrom };
    const lastSpan = last.span ?? { start: 0, length: blockContentText(last.block).length };
    const firstIndex = this.editableList().indexOf(first.block);
    const lines = text.split(/\r\n|\r|\n/);
    // A citation the selection starts after stays before what replaces it, and before the caret when nothing does (issue
    // #1958). The engine reads the side only where it inserts without replacing text.
    const side = splitSideAt(first.block) ?? "";
    const islands = side === "after" ? islandsBefore(first.block, window.getSelection()!.getRangeAt(0)) : 0;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true, stopped = -1;
    let caretIndex = firstIndex, caretOffset = firstSpan.start + lines[0].length;
    // A refusal is reported once the replacement is rolled back and the page shown again, so the host never sees what
    // the steps before it made, the pending edits of the blocks (a picture taken out among them) included.
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    try {
      // (typing not yet committed in any of them goes in first, so the spans match the session)
      const shownAgain: HTMLElement[] = [];
      const ids = targets.map((t) => (t.fullId ? this.syncBlock(t.block, t.fullId, shownAgain) : undefined));
      // Where the engine accepted the typing but the page could not be given back what the session kept, the typing
      // stays: only the replacement stops, the block shown again from the session, and the host hears of that block. A
      // block whose typing the engine refused rolls it all back. A refusal of part of a commit the engine made, as of a
      // paste's link, is no refusal of the typing: it is reported at the end either way.
      if (ids.some((id) => !id)) {
        if (targets.every((t, k) => !t.fullId || ids[k] || shownAgain.includes(t.block))) {
          stopped = targets.findIndex((t, k) => t.fullId && !ids[k]);
        }
        throw new Error("a block could not be committed");
      }
      const step = (json: string) => {
        const res = this.parseEdit(json);
        if (!res.success) throw new Error("the engine refused the edit");
        return res;
      };
      // A link's code markers in a span stay, while the link keeps text it shows past the span (#1899): the span is
      // replaced around them, its parts last first. What is kept is the text between the parts.
      const replaceAround = (block: HTMLElement, id: string, start: number, length: number, text: string) => {
        const parts = partsOutsideKeptCode(block, start, start + length);
        for (let k = parts.length - 1; k >= 0; k--) {
          const [from, to] = parts[k];
          if (to > from || (k === 0 && text)) {
            id = step(bridge.ReplaceTextAtSpan(this.handle, id, from, to - from, k === 0 ? text : "", side)).modified?.[0]?.id ?? id;
          }
        }
        const shown = blockContentText(block);
        return { id, kept: parts.slice(1).map(([from], k) => shown.slice(parts[k][1], from)).join("") };
      };
      let firstId = ids[0]!, lastId = ids[ids.length - 1]!;
      firstId = replaceAround(first.block, firstId, firstSpan.start, firstSpan.length, lines[0]).id;
      const addLines = (id: string) => {
        for (const line of lines.slice(1)) {
          const second = step(bridge.SplitParagraph(this.handle, id, caretOffset, side)).created?.[0]?.id;
          if (!second) throw new Error("the engine made no new paragraph");
          id = line ? step(bridge.ReplaceTextAtSpan(this.handle, second, 0, 0, line, "before")).modified?.[0]?.id ?? second : second;
          caretIndex++;
          caretOffset = line.length;
        }
        return id;
      };
      // Once joined, a citation that ends the first paragraph cannot be told from one that starts the rest of the last, so
      // after one the lines go in before the join. (Tracked, the merge is only recorded: the two stay apart.)
      const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
      const linesFirst = !tracked && side === "after";
      if (linesFirst) firstId = addLines(firstId);
      let keptInLast = "";
      if (lastSpan.length > 0) ({ id: lastId, kept: keptInLast } = replaceAround(last.block, lastId, 0, lastSpan.length, ""));
      if (ids.length > 2) {
        if (typeof bridge.DeleteRange === "function") step(bridge.DeleteRange(this.handle, ids[1]!, lastId));
        else for (const id of ids.slice(1, -1)) step(bridge.DeleteBlock(this.handle, id!));
      }
      // The two ends as the session holds them: it can keep a link's address the page no longer shows (#1899).
      const kept = this.sessionTextOf(firstId) ?? blockContentText(first.block).slice(0, firstSpan.start) + lines[0];
      const rest = this.sessionTextOf(lastId) ?? keptInLast + blockContentText(last.block).slice(lastSpan.start + lastSpan.length);
      let current = step(bridge.MergeParagraphs(this.handle, firstId, lastId)).modified?.[0]?.id ?? firstId;
      // MergeParagraphs puts a space between the two when neither side has one (right for
      // Backspace joining two paragraphs, which Word does the same way); deleting a selection
      // joins its two ends as they are. (Tracked, the merge is only recorded: nothing to take out.)
      // The space is taken out only where the merged paragraph has one: an engine that joins
      // without it leaves the text as it is.
      if (!tracked && kept && rest && !/\s$/.test(kept) && !/^\s/.test(rest)
        && this.sessionTextOf(current)?.[kept.length] === " ") {
        current = step(bridge.ReplaceTextAtSpan(this.handle, current, kept.length, 1, "", "")).modified?.[0]?.id ?? current;
      }
      if (!linesFirst) addLines(current);
    } catch {
      ok = false;
    } finally {
      this.heldFailures = outer;
      if (tx) {
        if (ok || stopped >= 0) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    this.extendedSelection = null;
    this.lastCrossBlockSelection = null;
    try {
      // A merge or a split can change list numbering and border grouping: the whole flow again.
      this.remount(ok ? caretIndex : firstIndex);
      const target = this.editableList()[ok ? caretIndex : firstIndex];
      if (target) placeCaretPast(target, ok ? caretOffset : firstSpan.start, ok && text ? 0 : islands);
      // (the blocks are the ones the selection held, in order: the stop left them as they were)
      const edited = ok ? target : this.editableList()[firstIndex + stopped];
      if ((ok || stopped >= 0) && edited) {
        this.options.onEdit?.({ anchorId: this.anchorIdOf(edited) ?? "", unid: edited.getAttribute("data-anchor") ?? "" });
      }
    } finally {
      for (const error of refused) this.reportEditFailure(error);
    }
    return true;
  }

  /**
   * Whether {@link replaceCrossBlockSelection} edits this selection. Not one reaching into a table
   * (cells are not merged into paragraphs) nor one in a header or footer (a band repaints on its
   * own, not through the body's remount): over those the browser's own editing runs, so a key is
   * never dropped.
   */
  private crossBlockEditable(blocks: HTMLElement[]): boolean {
    return !blocks.some((b) => b.closest("table") || this.isBandBlock(b));
  }

  /** The session's text of block `fullId` (`GetAnchorInfo`'s visibleText without the list number
   *  and the space that visibleText puts before a numbered paragraph's text), or null. */
  private sessionTextOf(fullId: string): string | null {
    try {
      const raw = this.exports.DocxSessionBridge.GetAnchorInfo?.(this.handle, fullId);
      if (raw === undefined) return null;
      const info = JSON.parse(raw) as { visibleText?: unknown; autoNumberPrefix?: unknown };
      const text = info.visibleText;
      if (typeof text !== "string") return null;
      const prefix = typeof info.autoNumberPrefix === "string" ? info.autoNumberPrefix : "";
      if (!prefix) return text;
      if (text === prefix) return "";
      return text.startsWith(prefix + " ") ? text.slice(prefix.length + 1) : null;
    } catch {
      return null;
    }
  }

  /** The text of `range` over `blocks`, a line for each block, each field the text it shows, and with `numbers` a list
   *  item's number before it when the range holds the item's start. An empty paragraph is an empty line: the space it
   *  renders as is not its text (issue #1886). */
  private crossBlockText(range: Range, blocks: HTMLElement[], numbers = false): string {
    return blocks.map((block) => {
      const part = document.createRange();
      part.selectNodeContents(block);
      const startsHere = block.contains(range.startContainer);
      if (startsHere) part.setStart(range.startContainer, range.startOffset);
      if (block.contains(range.endContainer)) part.setEnd(range.endContainer, range.endOffset);
      const text = shownTextIn(block, part);
      // A selection that ends where a list item starts holds none of it, its number included.
      const parts = numbers && !part.collapsed ? listNumberParts(block) : [];
      const number = parts.length && (!startsHere || contentOffsetOf(block, range.startContainer, range.startOffset) === 0)
        ? parts.map(listNumberText).join("") : "";
      const id = trimSpaces(text) ? undefined : this.anchorIdOf(block);
      return number + (id && this.sessionTextOf(id) === "" ? "" : text);
    }).join("\n");
  }

  /** Cut of a selection spanning blocks, or in a block holding a field: the browser's cut would remove the focused
   *  block's part only, and would write the text the page hides into the clipboard HTML (issue #1886). The clipboard
   *  gets the selection as a copy gives it, without list numbers, then the selection goes: by the editor across the
   *  blocks it edits, a field's box with it in one block, else by the browser's own deletion. */
  private readonly onCut = (ev: ClipboardEvent): void => {
    if (this.closed || ev.defaultPrevented || !ev.clipboardData) return;
    const selection = window.getSelection();
    const range = selection?.rangeCount && !selection.isCollapsed ? selection.getRangeAt(0) : null;
    if (!range || !this.container.contains(range.startContainer) || !this.container.contains(range.endContainer)) return;
    const blocks = this.blocksInRange(range);
    if (!blocks.length || (blocks.length < 2 && liveFields(blocks[0]).length === 0 && !holdsCaretHolderMark(range))
      || this.reachesUneditedParagraphs(range)) return;
    ev.preventDefault();
    const { text, html } = this.clipboardPayload(range, blocks, false);
    ev.clipboardData.setData("text/html", html);
    ev.clipboardData.setData("text/plain", text);
    const spanning = this.crossBlockSelection();
    if (spanning && this.crossBlockEditable(spanning)) this.replaceCrossBlockSelection("");
    else if (blocks.length === 1) deleteSelectionIn(blocks[0], range, "deleteByCut");
    else blocks[0].ownerDocument.execCommand("delete");
  };

  /** Paste over a selection spanning blocks: the selection goes, and the clipboard's text takes
   *  its place, a paragraph for each line. */
  private readonly onPasteOverBlocks = (ev: ClipboardEvent): void => {
    if (this.closed || ev.defaultPrevented || !ev.clipboardData) return;
    const blocks = this.crossBlockSelection();
    if (!blocks || !this.crossBlockEditable(blocks)) return;
    ev.preventDefault();
    this.replaceCrossBlockSelection(ev.clipboardData.getData("text/plain"));
  };

  /**
   * Keys over a selection spanning blocks, and the keys that make one (see
   * {@link extendSelectionByKey}, {@link selectStory}). Returns true when it handled the key.
   */
  private crossBlockKey(el: HTMLElement, ev: KeyboardEvent): boolean {
    if (ev.isComposing) return false;
    if (this.extendSelectionByKey(el, ev)) return true;
    const ctrl = ev.ctrlKey || ev.metaKey;
    if (ctrl && !ev.altKey && !ev.shiftKey && (ev.key ?? "").toLowerCase() === "a") {
      // (a story whose selection could not be typed over keeps the browser's own select-all)
      const story = this.storyBlocks(el);
      if (story.length < 2 || !this.crossBlockEditable(story)) return false;
      ev.preventDefault();
      this.selectStory(el);
      return true;
    }
    const blocks = this.crossBlockSelection();
    if (!blocks || !this.crossBlockEditable(blocks)) return false;
    const printable = !ctrl && !ev.altKey && typeof ev.key === "string" && [...ev.key].length === 1;
    let text: string | null = null;
    if (printable) text = ev.key;
    else if ((ev.key === "Backspace" || ev.key === "Delete") && !ev.altKey) text = "";
    else if (ev.key === "Enter" && !ctrl && !ev.altKey) text = ev.shiftKey ? "" : "\n";
    if (text === null) return false;
    ev.preventDefault();
    const shiftEnter = ev.key === "Enter" && ev.shiftKey;
    this.replaceCrossBlockSelection(text);
    if (shiftEnter && this.activeBlock) this.insertLineBreakAtCaret(this.activeBlock);
    return true;
  }

  /** Editable blocks the current selection covers, in document order. Uses Range.comparePoint
   *  (robust to a selection boundary that normalized onto a wrapper element rather than a block
   *  or text node — Range.intersectsNode misses the end block at a `(block, childCount)` boundary).
   *  A collapsed or single-block selection yields just the active block. */
  private selectedBlocks(): HTMLElement[] {
    let sel = typeof window !== "undefined" ? window.getSelection() : null;
    if ((!sel || sel.rangeCount === 0 || sel.isCollapsed) && this.lastCrossBlockSelection) {
      this.restoreCrossBlockSelection();
      sel = typeof window !== "undefined" ? window.getSelection() : null;
    }
    // Enumerate the ACTIVE block's own root — a band's story container, else the body edit root —
    // so a selection can never span a band and the body (different OOXML parts).
    const root = this.activeBlock ? this.ownerRoot(this.activeBlock) : this.editRoot;
    const all = Array.from(
      root.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    );
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
      const range = sel.getRangeAt(0);
      const hit = all.filter((b) => {
        try {
          const startsAfterEnd = range.comparePoint(b, 0) > 0; // block begins after the selection ends
          const endsBeforeStart = range.comparePoint(b, b.childNodes.length) < 0; // block ends before it starts
          return !startsAfterEnd && !endsBeforeStart;
        } catch {
          return false;
        }
      });
      if (hit.length > 1) return hit;
    }
    return this.activeBlock ? [this.activeBlock] : [];
  }

  /** The selection's span within `block`, clipped to the block (for inline ops across blocks):
   *  the first block runs selection-start→end-of-block, middle blocks are whole, the last block
   *  runs start-of-block→selection-end. Returns null for a whole-block apply. */
  private blockSpanForSelection(block: HTMLElement): { start: number; length: number } | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null;
    const range = sel.getRangeAt(0);
    const hasStart = block.contains(range.startContainer);
    const hasEnd = block.contains(range.endContainer);
    if (hasStart && hasEnd) return selectionSpanIn(block);
    // Partial/whole slices are normalized into the committed run-text space for the same reason
    // selectionSpanIn is (see trimmedSpan): a session op rejects a span past the committed end.
    const contentLen = blockContentText(block).length;
    if (hasStart) {
      const start = contentOffsetOf(block, range.startContainer, range.startOffset);
      return trimmedSpan(block, { start, length: Math.max(0, contentLen - start) });
    }
    if (hasEnd) {
      const end = contentOffsetOf(block, range.endContainer, range.endOffset);
      return trimmedSpan(block, { start: 0, length: end });
    }
    return trimmedSpan(block, { start: 0, length: contentLen }); // fully-spanned middle block
  }

  /** Apply an inline ApplyFormat op to each block's slice of the selection, then reconcile
   *  the DOM incrementally (see {@link finishMultiBlockOp} — a full remount costs a whole-
   *  document convert, seconds on a large doc, where per-block swaps are ~10 ms each).
   *  Returns false (caller falls back to the single-block path) for a 1-block selection. */
  private applyInlineOpAcrossBlocks(blocks: HTMLElement[], op: object): boolean {
    if (blocks.length <= 1) return false;
    const targets = this.multiBlockTargets(blocks);
    for (const t of targets) {
      if (!t.fullId || (t.span && t.span.length === 0)) continue;
      const synced = this.syncBlock(t.block, t.fullId);
      if (!synced) continue;
      const res = this.parseEdit(this.exports.DocxSessionBridge.ApplyFormat(
        this.handle, synced, t.span ? JSON.stringify(t.span) : "", JSON.stringify(op),
      ));
      if (res.success) t.res = res;
    }
    this.finishMultiBlockOp(targets, false);
    return true;
  }

  /** Apply a whole-block (paragraph-level) op to each selected block, then reconcile the DOM
   *  incrementally ({@link finishMultiBlockOp}). `forceRemount` is for ops whose rendering
   *  needs whole-document context (e.g. border-div regrouping after clearBorders). Returns
   *  false for a 1-block selection (caller uses the single-block path). */
  private applyParagraphOpAcrossBlocks(
    blocks: HTMLElement[],
    run: (fullId: string) => string,
    forceRemount = false,
  ): boolean {
    if (blocks.length <= 1) return false;
    const targets = this.multiBlockTargets(blocks);
    for (const t of targets) {
      if (!t.fullId) continue;
      const synced = this.syncBlock(t.block, t.fullId);
      if (!synced) continue;
      const res = this.parseEdit(run(synced));
      if (res.success) t.res = res;
    }
    this.finishMultiBlockOp(targets, forceRemount);
    return true;
  }

  /** Snapshot each selected block's identity + selection slice BEFORE any session op runs
   *  (ops never mutate the DOM, so spans captured here stay valid until the swap phase). */
  private multiBlockTargets(blocks: HTMLElement[]): Array<{
    block: HTMLElement;
    unid: string | null;
    fullId: string | undefined;
    span: { start: number; length: number } | null;
    res: EditResultLite | null;
  }> {
    // A link's code markers an edit took are put back first, so the spans count them as the session does (#1899).
    blocks.forEach(keepCodeMarkers);
    return blocks.map((b) => {
      const unid = b.getAttribute("data-anchor");
      return {
        block: b,
        unid,
        fullId: this.anchorIdOf(b),
        span: this.blockSpanForSelection(b),
        res: null,
      };
    });
  }

  /**
   * Reconcile the DOM after a multi-block op. Fidelity-identical to the single-block path by
   * construction: each edited block is swapped for its own session-attached single-block
   * render — exactly what format()/setFontSize()/applyParagraphFormat() do for one block —
   * so a multi-block apply is N single-block applies, not one whole-document re-render
   * (which froze the UI for the full-document convert time on every ribbon action). Falls
   * back to ONE full remount when the op touched a list item (numbering continuation needs
   * whole-document context) or the caller forced it. Restores the cross-block selection so
   * consecutive ribbon actions (center, then bold) keep targeting the same range.
   */
  private finishMultiBlockOp(
    targets: Array<{
      block: HTMLElement;
      unid: string | null;
      span: { start: number; length: number } | null;
      res: EditResultLite | null;
    }>,
    forceRemount: boolean,
  ): void {
    const edited = targets.filter((t) => t.res && t.unid);
    if (edited.length === 0) return;
    // Paginated mode: a multi-block format change can alter block heights, and page boxes
    // need a reflow — keep the (pre-existing) full remount there until M4 lands a scoped
    // re-paginate. Continuous mode reconciles incrementally.
    if (forceRemount || this.options.paginated || edited.some((t) => this.affectsList(t.res!))) {
      this.refreshAfter(edited[0].block, -1, false);
      return;
    }
    const swapped: Array<{ el: HTMLElement; span: { start: number; length: number } | null }> = [];
    for (const t of edited) {
      // A flush before it showed the page again (`showAgain`): the block is found again by its anchor, as `replaceAll` does.
      const block = t.block.isConnected ? t.block
        : this.editableList().find((shown) => shown.getAttribute("data-anchor") === t.unid) ?? t.block;
      const fresh = this.swapBlock(block, t.unid!, t.res!.modified?.[0]);
      swapped.push({ el: fresh ?? block, span: t.span });
    }
    const first = swapped[0];
    const last = swapped[swapped.length - 1];
    if (!first.el.isConnected || !last.el.isConnected) return;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel) return;
    const startOff = first.span?.start ?? 0;
    const endOff = last.span ? last.span.start + last.span.length : blockContentText(last.el).length;
    const startPos = contentPositionIn(first.el, startOff);
    const endPos = contentPositionIn(last.el, endOff);
    try {
      const range = document.createRange();
      range.setStart(startPos.node, startPos.offset);
      range.setEnd(endPos.node, endPos.offset);
      sel.removeAllRanges();
      sel.addRange(range);
    } catch {
      /* selection restore is best-effort — the edits themselves are already committed */
    }
  }

  /**
   * Toggle (or set) an inline format on the current selection in the active block.
   * A selection spanning multiple blocks applies to each. With no selection, applies to
   * the whole paragraph. Routes through DocxSession (`ApplyFormat`) so it is lossless and
   * supports underline/strike, not just markdown.
   */
  format(key: FormatKey, value?: boolean): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1) {
      const on0 = value ?? !selectionHasFormat(key, blocks[0]);
      const multiOp =
        key === "superscript" || key === "subscript"
          ? { vertAlign: on0 ? key : "" }
          : { [key]: on0 };
      if (this.applyInlineOpAcrossBlocks(blocks, multiOp)) return;
    }
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;

    const span = selectionSpanIn(block);
    const on = value ?? !selectionHasFormat(key, block);
    // Super/subscript map to the single-valued w:vertAlign; the rest are boolean toggles.
    const op =
      key === "superscript" || key === "subscript"
        ? { vertAlign: on ? key : "" }
        : { [key]: on };
    fullId = this.syncBlock(block, fullId); // don't clobber uncommitted typing
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle,
        fullId,
        span ? JSON.stringify(span) : "",
        JSON.stringify(op),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /**
   * Show `block` again from the session after a format applied to `span` of it, or with no span to the whole paragraph,
   * and put the selection back: the same text, or the collapsed caret where it was (where it last was when a control
   * the format came from took the focus, `lastCaret`), so the next character typed lands where the user left the
   * caret, not at the paragraph's start (issue #1927). A change that reaches a list, or one the caller `force`s, draws
   * the page again instead (`refreshAfter`, laying the pages out anew with `remount`), and the caret goes back the same
   * way.
   */
  private showFormatted(block: HTMLElement, unid: string, res: EditResultLite,
    span: { start: number; length: number } | null, force = false, remount = false): void {
    const live = span ? null : caretOffsetIn(block);
    const kept = !span && live === null && this.lastCaret?.unid === unid ? this.lastCaret : null;
    // Past the spaces the page shows before the text that the session does not hold (`trimBounds`), but not clamped at
    // the text's end as an offset sent to the session is: every space the paragraph ends with may be its own, and the
    // redraw puts an offset past its end at its end. Then past the islands at that offset the caret was after.
    const unpadded = (from: HTMLElement, offset: number) => Math.max(0, offset - trimBounds(from).leading);
    const caret = live !== null ? unpadded(block, live) : kept ? unpadded(kept.block, kept.offset) : null;
    const selection = block.ownerDocument.defaultView?.getSelection();
    const islands = live !== null && selection?.rangeCount ? islandsBefore(block, selection.getRangeAt(0)) : kept?.islands ?? 0;
    let fresh: HTMLElement | null;
    if (this.affectsList(res) || force) {
      this.refreshAfter(block, this.blockIndex(block), false, remount);
      fresh = this.activeBlock;
      if (fresh && caret !== null) placeCaretPast(fresh, caret, islands);
    } else fresh = this.swapBlock(block, unid, res.modified?.[0], true, caret, true, islands);
    if (fresh && span) selectRange(fresh, span.start, span.length);
    else if (caret === null) fresh?.focus();
  }

  /**
   * Set the font size (in points) of the current selection in the active block; with no
   * selection, applies to the whole paragraph. `pts <= 0` clears the explicit size. Routes
   * through DocxSession `ApplyFormat` (`w:sz`), so it is lossless and survives save.
   */
  setFontSize(pts: number): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, { fontSizePts: pts })) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    // Use the live selection; if the font-size combobox stole focus and collapsed it, fall back to
    // the last real selection cached for this block so a sub-range still sizes (finding 3).
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle,
        fullId,
        span ? JSON.stringify(span) : "",
        JSON.stringify({ fontSizePts: pts }),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /**
   * Set the font family of the current selection in the active block; with no selection,
   * applies to the whole paragraph. `""` clears the explicit font (inherits the style/default).
   * Routes through DocxSession `ApplyFormat` (`w:rFonts`), so it is lossless and survives save.
   * Multi-block + last-selection plumbing matches {@link setFontSize} (a focus-stealing font
   * dropdown still applies to the real sub-range).
   */
  setFontFamily(name: string): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, { fontFamily: name })) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle,
        fullId,
        span ? JSON.stringify(span) : "",
        JSON.stringify({ fontFamily: name }),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /** Set paragraph alignment (left/center/right/justify) on the active block. */
  setAlignment(alignment: EditorAlignment): void {
    this.applyParagraphFormat({ alignment });
  }

  /**
   * Insert an S-1-style horizontal rule (an empty paragraph with a bottom border) after the
   * active block. `weight` is the rule thickness in eighths of a point (default 12 ≈ 1.5pt).
   * Re-renders fully (a new block needs whole-document context to lay out).
   */
  insertHorizontalRule(weight = 12, style = "single", position: "above" | "below" = "below"): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.InsertHorizontalRule(
        this.handle,
        fullId,
        position === "above" ? "before" : "after",
        JSON.stringify({ style, size: weight, color: "auto" }),
      ),
    );
    if (!res.success) return;
    // Remount from the active block's index re-renders the new rule whether it landed just
    // above (at idx) or just below (at idx+1) the active block. Forced: a rule is a bordered
    // paragraph, and border-div grouping is whole-document render context.
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /**
   * Insert a `rows`×`cols` table after the active block. `options.cellContents` (row-major
   * markdown) seeds the cells, `options.borderless` makes an invisible layout table, and
   * `options.cellAlignment` aligns every cell. Re-renders fully (tables need document context).
   */
  insertTable(
    rows: number,
    cols: number,
    options?: {
      borderless?: boolean;
      cellContents?: string[];
      cellAlignment?: EditorAlignment;
      columnWidths?: number[];
    },
  ): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    // If the caret is on an empty paragraph (not a table cell), insert the table BEFORE it so the
    // empty paragraph becomes the editable line BELOW the table — no stray blank line above it, and
    // a reachable paragraph below (S-1 smoke-test findings 2 + 4). Otherwise insert after.
    const emptyHere =
      !block.closest("table") && blockContentText(block).replace(/[\s ]+/g, "").length === 0;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.InsertTable(
        this.handle,
        fullId,
        emptyHere ? "before" : "after",
        rows,
        cols,
        options ? JSON.stringify(options) : "",
      ),
    );
    if (!res.success) return;
    this.refreshAfter(block, idx, false);
  }

  // ─── Table row / column editing (active block must be inside a table cell) ──────────

  /** Run a table-structure op on the active cell's canonical tc anchor and re-render. */
  private tableEdit(run: (cellAnchor: string) => string): void {
    const block = this.activeBlock;
    const cell = block?.closest<HTMLElement>("td, th");
    if (this.closed || !block || !cell || !block.closest("table")) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    const paragraphId = this.anchorIdOf(block);
    const cellId = this.anchorIdOf(cell);
    if (!paragraphId || !cellId) return;
    const idx = this.blockIndex(block);
    if (!this.syncBlock(block, paragraphId)) return; // flush uncommitted cell text first
    const res = this.parseEdit(run(cellId));
    if (!res.success) return;
    this.refreshAfter(block, idx, false);
  }

  /** Insert a row above/below the active cell's row. No-op outside a table. */
  insertTableRow(where: "above" | "below"): void {
    this.tableEdit((a) =>
      this.exports.DocxSessionBridge.InsertTableRow(this.handle, a, where === "above" ? "before" : "after"),
    );
  }

  /** Insert a column left/right of the active cell's column. No-op outside a table. */
  insertTableColumn(where: "left" | "right"): void {
    this.tableEdit((a) =>
      this.exports.DocxSessionBridge.InsertTableColumn(this.handle, a, where === "left" ? "before" : "after"),
    );
  }

  /** Delete the active cell's row (deleting the last row removes the table). No-op outside a table. */
  deleteTableRow(): void {
    this.tableEdit((a) => this.exports.DocxSessionBridge.DeleteTableRow(this.handle, a));
  }

  /** Delete the active cell's column (deleting the last column removes the table). No-op outside a table. */
  deleteTableColumn(): void {
    this.tableEdit((a) => this.exports.DocxSessionBridge.DeleteTableColumn(this.handle, a));
  }

  /**
   * Indent/outdent the active block. On a LIST item this changes the list NESTING LEVEL
   * (`SetListLevel`) so numbering nests (e.g. 1, 2 → a sub-level) rather than the item just
   * shifting sideways with flat numbering. On a plain paragraph it adjusts the left indent by
   * `deltaTwips` (default ±720 = 0.5"), clamped at 0.
   */
  indent(deltaTwips = 720): void {
    if (this.activeBlock && isListBlock(this.activeBlock)) {
      this.setListLevel(deltaTwips >= 0 ? 1 : -1);
      return;
    }
    this.applyParagraphFormat({ indentDelta: deltaTwips });
  }

  /** Change the active list item's nesting level by `delta` (+1 deeper, −1 shallower). */
  private setListLevel(delta: number): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(this.exports.DocxSessionBridge.SetListLevel(this.handle, fullId, delta));
    if (!res.success) return;
    // A level change ripples through the whole list's numbering — re-render with full document
    // context (sibling numbers shift without sibling XML changing), keeping the caret in place.
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /** Toggle (or set) page-break-before on the active block. */
  pageBreakBefore(value = true): void {
    this.applyParagraphFormat({ pageBreakBefore: value });
  }

  /**
   * Toggle the active block between a bullet/numbered list item and a plain paragraph.
   * Clicking the same kind it already is removes the list; any other state applies the kind.
   */
  toggleList(kind: "bullet" | "decimal"): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;

    let membership: { format?: string } | null = null;
    try {
      membership = JSON.parse(this.exports.DocxSessionBridge.GetListMembership(this.handle, fullId));
    } catch { /* treat as not-a-list */ }
    const isThisKind =
      !!membership && typeof membership.format === "string" &&
      membership.format.toLowerCase().startsWith(kind === "bullet" ? "bullet" : "decimal");

    const idx = this.blockIndex(block); // capture before the op
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyListFormat(this.handle, fullId, isThisKind ? "none" : kind),
    );
    if (!res.success) return;
    // Numbering continuation across the list needs whole-document context — re-render fully
    // (sibling numbers shift without sibling XML changing).
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /** Clear all paragraph borders (e.g. remove an inserted horizontal rule) on the active block —
   *  or every block in a multi-block selection. The engine/wire already accept `clearBorders`;
   *  this surfaces it on the editor so an HR border is removable (S-1 smoke-test finding 1b). */
  clearParagraphBorders(): void {
    this.applyParagraphFormat({ clearBorders: true });
  }

  /**
   * Delete the active block (e.g. a stray empty paragraph left above/below a table). Routes
   * through DocxSession `DeleteBlock` + re-render, focusing the previous block. No-op when the
   * caret is inside a table (remove cells via the table toolbar's delete row/column instead) and
   * no-op when it is the only editable block (don't empty the document). Closes the S-1
   * smoke-test "no block-delete affordance" gap.
   */
  deleteBlock(): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    if (block.closest("table")) return; // cells are removed via the table toolbar, not here
    if (this.editableList().length <= 1) return; // never delete the last editable block
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    const res = this.parseEdit(this.exports.DocxSessionBridge.DeleteBlock(this.handle, fullId));
    if (!res.success) return;
    this.refreshAfter(block, Math.max(0, idx - 1), true);
  }

  /**
   * Cite a new footnote from the caret position in the active body block. The note definition is
   * created (writing the whole Word scaffold — part, reserved separator notes, settings
   * declaration, styles — on a document that has none yet) and its body renders as ordinary
   * editable `data-anchor` blocks in the notes section, so editing it afterwards needs no new op.
   *
   * Body blocks only: Word disallows a note reference inside a header/footer story or inside
   * another note, and the session rejects those with `AnchorWrongKind`. Reconciliation creates
   * the first notes section when needed and renumbers every affected citation in place.
   */
  insertFootnote(markdown = "New footnote."): void {
    this.insertNote("footnote", markdown);
  }

  /** Cite a new endnote from the caret — see {@link insertFootnote}; writes the endnotes part. */
  insertEndnote(markdown = "New endnote."): void {
    this.insertNote("endnote", markdown);
  }

  private insertNote(kind: "footnote" | "endnote", markdown: string): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    // A note reference is legal only in the main story: not in a header/footer band, and not
    // inside an existing note's body (both render as editable blocks here).
    if (this.isBandBlock(block) || block.closest(".footnotes, .endnotes")) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    // Offset first: syncBlock re-renders the block and would drop the live selection.
    const raw = caretOffsetIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const offset = trimmedSplitOffset(block, raw ?? (block.textContent ?? "").length);
    const bridge = this.exports.DocxSessionBridge;
    const call = kind === "footnote" ? bridge.InsertFootnote : bridge.InsertEndnote;
    if (!call) return; // bridge predates note authoring
    const res = this.parseEdit(call.call(bridge, this.handle, fullId, offset, markdown));
    if (!res.success) return;
    this.reconcile(idx, false);
  }

  /**
   * Add a native Word comment on the current selection in the active block — or on the whole
   * block when the selection is collapsed (a null span comments the paragraph). The definition,
   * threading parts, and body-side range markers are written by the session's `AddComment`
   * (issue #300); the re-render shows the marker chrome the converter already draws. The
   * annotation type legal review runs on, finally authorable from the shipped surface
   * (issue #580).
   */
  addComment(
    markdown = "New comment.",
    author = this.options.commentAuthor,
    target?: CommentTarget,
  ): CommentListEntry | null {
    let block = target?.block.isConnected ? target.block : this.activeBlock;
    let span = target ? target.span : null;
    if (target && !target.block.isConnected) {
      // The draft's block was swapped since it was captured — the click that posts a draft
      // blurs and commits the paragraph. Find the same paragraph by anchor rather than taking
      // whatever block is active now, and keep the span only while the text it was measured
      // on is unchanged; otherwise comment the whole paragraph rather than the wrong characters.
      const live = target.anchor === undefined ? null : this.blockByAnchor(target.anchor);
      if (live) block = live;
      if (!live || target.text === undefined || blockContentText(live) !== target.text) span = null;
    }
    if (this.closed || !block) return null;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.AddComment) return null; // bridge predates comment authoring
    let fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    const idx = this.blockIndex(block);
    // Span first: syncBlock re-renders the block and would drop the live selection. A target
    // captured earlier (the gutter's draft bubble) wins over whatever the selection is now.
    if (!target) span = selectionSpanIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return null;
    const res = this.parseEdit(
      bridge.AddComment(
        this.handle, fullId, span ? JSON.stringify(span) : "", author, "", "", markdown,
      ),
    );
    if (!res.success) return null;
    const created = res.created?.find((a) => a.kind === "cmt")?.id ?? null;
    // Comment markup lands inside the host paragraph, so it re-renders like any text edit; the
    // gutter then picks the new highlight up on its next layout.
    if (this.isBandBlock(block)) this.refreshAfter(block, idx, false);
    else this.reconcile(idx, false);
    const entry = created ? this.listComments().find((c) => c.anchorId === created) ?? null : null;
    return entry;
  }

  /** Reply to a thread root (or any comment) as a native Word reply (`commentsExtended`). */
  addCommentReply(parentAnchorId: string, markdown: string, author = this.options.commentAuthor): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.AddCommentReply) return false;
    const res = this.parseEdit(
      bridge.AddCommentReply(this.handle, parentAnchorId, author, "", "", markdown),
    );
    if (!res.success) return false;
    // A reply adds a reference run beside the parent's, so the host paragraph re-renders.
    this.reconcile();
    return true;
  }

  /** Replace a comment's body text; author/date are preserved. */
  updateComment(commentAnchorId: string, markdown: string): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.UpdateComment) return false;
    return this.parseEdit(bridge.UpdateComment(this.handle, commentAnchorId, markdown)).success;
  }

  /** Delete a comment: the definition and its range markers everywhere. */
  removeComment(commentAnchorId: string): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.RemoveComment) return false;
    const res = this.parseEdit(bridge.RemoveComment(this.handle, commentAnchorId));
    if (!res.success) return false;
    this.reconcile();
    return true;
  }

  /** What "New comment" would comment on right now: the active block and the selection in it. */
  commentTarget(): CommentTarget | null {
    const block = this.activeBlock;
    if (this.closed || !block || !block.isConnected) return null;
    let span = selectionSpanIn(block);
    const unid = block.getAttribute("data-anchor");
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    return { block, span, anchor: this.anchorIdOf(block), text: blockContentText(block) };
  }

  /** The live block for a full anchor id, or null when no mounted block resolves to it. */
  private blockByAnchor(anchor: string): HTMLElement | null {
    for (const el of Array.from(this.container.querySelectorAll<HTMLElement>("[data-anchor]"))) {
      if (this.anchorIdOf(el) === anchor) return el;
    }
    return null;
  }

  /** Open a draft comment bubble beside the selection (Word's "New Comment"). */
  beginComment(): boolean {
    return this.gutter?.beginDraft() ?? false;
  }

  cancelComment(): void {
    this.gutter?.cancelDraft();
  }

  /** Activate a thread by `cmt` anchor id or numeric comment id (null clears). */
  activateComment(id: string | null): void {
    this.gutter?.setActive(id, { scrollBubble: true, scrollAnchor: true });
  }

  /** Step to the next (+1) / previous (−1) thread in document order. */
  stepComment(direction: 1 | -1): CommentListEntry | null {
    return this.gutter?.step(direction) ?? null;
  }

  /** The active thread root's anchor id, or null. */
  get activeComment(): string | null {
    return this.gutter?.active ?? null;
  }

  /** Show or hide the comment gutter (the markup stays in the document). */
  showComments(visible: boolean): void {
    this.gutter?.setVisible(visible);
  }

  get commentsVisible(): boolean {
    return this.gutter?.isVisible ?? false;
  }

  /** Force the gutter to lay out now (tests). */
  layoutComments(): void {
    this.gutter?.layout();
  }

  /** The document's native comment threads (session truth), for review UIs — flat entries
   *  with `parentAnchorId` linking replies and `resolved` carrying thread state. */
  listComments(): CommentListEntry[] {
    if (this.closed) return [];
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.ListComments) return [];
    try {
      return JSON.parse(bridge.ListComments(this.handle)) as CommentListEntry[];
    } catch {
      return [];
    }
  }

  /** Resolve or reopen a comment thread by its `cmt` anchor id (from {@link listComments}).
   *  Resolution is thread metadata (`commentsExtended`), not body markup, so no re-render is
   *  needed — a review UI re-reads {@link listComments} for the new state. */
  setCommentResolved(commentAnchorId: string, resolved: boolean): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.SetCommentResolved) return false;
    return this.parseEdit(bridge.SetCommentResolved(this.handle, commentAnchorId, resolved)).success;
  }

  private applyParagraphFormat(op: {
    alignment?: EditorAlignment;
    indentDelta?: number;
    firstLineIndent?: number;
    hangingIndent?: number;
    spacingBefore?: number;
    spacingAfter?: number;
    lineSpacing?: number;
    lineSpacingRule?: "auto" | "exact" | "atLeast";
    pageBreakBefore?: boolean;
    clearBorders?: boolean;
  }): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    // A border change regroups the wrapping border <div>s, and a bordered paragraph's wrapper
    // carries its indentation and outer spacing — both are whole-document context. (A bordered
    // table cell is no such wrapper.)
    const rewraps = !!op.clearBorders
      || [block, ...blocks].some((b) => b.parentElement?.tagName === "DIV" && inBorderWrapper(b));
    if (
      blocks.length > 1 &&
      this.applyParagraphOpAcrossBlocks(
        blocks,
        (id) => this.exports.DocxSessionBridge.SetParagraphFormat(this.handle, id, JSON.stringify(op)),
        rewraps,
      )
    )
      return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.SetParagraphFormat(this.handle, fullId, JSON.stringify(op)),
    );
    if (!res.success) return;
    // A single-block swap can't restructure or restyle the wrapping border <div> — re-render fully
    // (like list edits) so the wrapper appears, disappears or takes its new spacing cleanly.
    this.showFormatted(block, unid, res, null, rewraps, true);
  }

  /** Set the paragraph style of the active block — or of every block in a multi-block selection
   *  (e.g. "Heading1", "Heading2", "Normal"). */
  setParagraphStyle(styleId: string): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (
      blocks.length > 1 &&
      this.applyParagraphOpAcrossBlocks(blocks, (id) =>
        this.exports.DocxSessionBridge.SetParagraphStyle(this.handle, id, styleId),
      )
    )
      return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(this.exports.DocxSessionBridge.SetParagraphStyle(this.handle, fullId, styleId));
    if (!res.success) return;
    this.showFormatted(block, unid, res, null, false, true);
  }

  /** Undo the last edit (incremental repaint; falls back to a full re-render). */
  undo(): void {
    if (this.closed || !this.flushActiveBlock()) return;
    const head = this.paragraphBeforeCaret();
    if (!this.exports.DocxSessionBridge.Undo(this.handle)) return;
    this.invalidateBlockMoveTargets();
    this.reconcile(-1, false, head);
  }

  /** Redo the last undone edit (incremental repaint; falls back to a full re-render). */
  redo(): void {
    if (this.closed || !this.flushActiveBlock()) return;
    const head = this.paragraphBeforeCaret();
    if (!this.exports.DocxSessionBridge.Redo(this.handle)) return;
    this.invalidateBlockMoveTargets();
    this.reconcile(-1, false, head);
  }

  /** The paragraph before the one holding the caret and the text the session holds in it, read before an undo or redo:
   *  an undone Enter joins the two, and the caret goes back to where that text ends (`blockAfterRepaint`, issue #1940). */
  private paragraphBeforeCaret(): { unid: string; text: string; islands: number } | null {
    const block = this.activeBlock;
    const blocks = block?.isConnected ? this.editableList() : [];
    const head = blocks[blocks.indexOf(block!) - 1];
    const unid = head?.getAttribute("data-anchor");
    const text = head ? this.sessionTextOf(this.anchorIdOf(head) ?? "") : null;
    if (!head || !unid || text === null) return null;
    // Note citations and shown deletions take no room in the text, so the offset of the split names both their sides. The
    // ones the caret was after stand before it once the two paragraphs are joined: those an Enter after them kept at the
    // end of the paragraph before (issue #1958), and those it took into the new paragraph that the caret, at its start,
    // is after (issue #1940).
    const sel = head.ownerDocument.defaultView?.getSelection();
    const caret = sel?.rangeCount && block!.contains(sel.focusNode) ? sel.getRangeAt(0) : null;
    const atStart = caret?.collapsed && contentOffsetOf(block!, caret.startContainer, caret.startOffset) === 0;
    const end = head.ownerDocument.createRange();
    end.selectNodeContents(head);
    end.collapse(false);
    return { unid, text, islands: atStart ? islandsBefore(head, end) + islandsBefore(block!, caret!) : 0 };
  }

  /**
   * Commit the active block's pending typing before Undo or Redo, as every other edit command does first. That typing is
   * the newest change, so Undo reverses it (Word's order) rather than an older edit, and a repaint that re-renders the
   * block's table cannot drop text the session never got. False when the session refused the text (the block is then
   * restored from it): the history op must not run. A header/footer band outside page view is left alone: the
   * incremental repaint after an undo does not cover the bands, so typing taken back there would stay on screen; it
   * stays pending and its blur commits it. Page view repaints by a remount, margin stories included. With `later`, a
   * block drawn again for a lost note citation is drawn when the caller runs the redraw it is handed, not here.
   */
  private flushActiveBlock(later?: (redraw: () => void) => void): boolean {
    const block = this.activeBlock;
    if (!block?.isConnected || (this.isBandBlock(block) && !this.options.paginated)) return true;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return true;
    // Typing that took a note citation off the page, which the session keeps, is committed here in place, so nothing draws
    // the block again: it is drawn again now, as a blur's commit draws it (#1924), or every later citation takes the number
    // and the link of the note before its own (#1940). The command that flushed acts elsewhere, so the block may change.
    const lost = lostCitation(block);
    if (this.syncBlock(block, fullId) === undefined) return false;
    const redraw = () => {
      if (!lost || !block.isConnected) return;
      const focused = block.contains(block.ownerDocument.activeElement), active = this.activeBlock;
      const unid = active?.getAttribute("data-anchor"), inBody = !!active && !this.isBandBlock(active);
      const selected = focused || !active ? null : selectionSpanIn(active);
      this.showAgain(block, undefined, focused, focused ? caretOffsetIn(block) : null);
      // Drawn after the caller's edit and without the caret, the block does not become the active one: the block the
      // edit left active, as a replacement it selected, is still the one Undo commits first. In page view the redraw can
      // draw the whole page again, that block with it: a body block is found again by its anchor, as a repaint puts the
      // caret back, and what was selected in it is selected again, where the repaint puts back only a caret. A header's
      // or footer's block is never looked for among the body's: the page's redraw closed the story it was in. The host
      // hears of the redraw (`showAgain`) and may move the focus to its own control: it keeps it, as after `swapBlock`.
      if (focused || !active) return;
      const shown = active.isConnected ? active
        : inBody ? this.editableList().find((el) => el.getAttribute("data-anchor") === unid) : undefined;
      if (!shown) return;
      this.activeBlock = shown;
      const now = shown.ownerDocument.activeElement;
      if (selected && shown !== active && (!now || now === shown.ownerDocument.body || this.container.contains(now)))
        selectRange(shown, selected.start, selected.length);
    };
    if (later) later(redraw);
    else redraw();
    return true;
  }

  // ─── Header/footer region commands (no-ops unless `headerFooter` is on) ───────────────

  /**
   * Select which story kind a band edits (`"default"` / `"first"` / `"even"`). A kind with no
   * existing part is created empty, so the band always presents something editable. `"first"`
   * sets the section's `w:titlePg`; `"even"` sets the document-global `w:evenAndOddHeaders`
   * (which also governs footers — the band surfaces that caveat inline). Under tracked changes
   * the engine refuses `"even"` (that setting has no revision form): the refusal reaches
   * `onEditFailed` and the band keeps the kind it showed.
   */
  setHeaderFooterKind(which: BandWhich, kind: HeaderFooterKind): void {
    this.assertOpen();
    this.region?.setKind(which, kind);
  }

  /** The story kind a band is currently editing, or null when the region is off. */
  headerFooterKind(which: BandWhich): HeaderFooterKind | null {
    return this.region?.kindOf(which) ?? null;
  }

  /**
   * Append a page-number field to the focused header/footer story paragraph (falling back to the
   * band's last paragraph — Word's convention). No-op outside a band.
   */
  insertPageNumber(field: "currentPage" | "totalPages" | "pageOfTotal" = "currentPage"): void {
    this.assertOpen();
    if (!this.region) return;
    const block = this.activeBlock;
    const band = block ? this.region.bandOf(block) : null;
    const anchorId = block?.getAttribute("data-hf-anchor");
    if (block && band && anchorId) {
      // Flush uncommitted typing first: the field appends to the SESSION paragraph, and the
      // story repaint that follows would otherwise blur-commit stale DOM text over it.
      const synced = this.syncBlock(block, anchorId);
      if (!synced) return;
      this.region.insertPageNumber(this.region.whichOf(band), synced, field);
      return;
    }
    // No band block focused — target the footer, where page numbers overwhelmingly live.
    this.region.insertPageNumberInBand("footer", field);
  }

  /**
   * Set the page numbering of the section the bands describe (`w:pgNumType`) — Word's *Format Page
   * Numbers…*: `start` restarts numbering at that number, `format` chooses `1, 2, 3` vs
   * `i, ii, iii` etc. Omitted fields are left unchanged. Requires the header/footer region
   * (`{ headerFooter: true }`); a no-op otherwise.
   *
   * Inserted page-number fields are plain, so they render through this. The editor's own view still
   * shows each field's cached result — Word recomputes on open — but `{ paginated: true }`
   * substitutes the real per-page number and so reflects the change immediately.
   */
  setPageNumbering(op: { start?: number; format?: NumberFormat }): void {
    this.assertOpen();
    this.region?.setPageNumbering(op);
  }

  /** Remove the section's page-numbering start/format: it reverts to continuing the previous
   *  section's numbering in Word's default `1, 2, 3`. */
  clearPageNumbering(): void {
    this.assertOpen();
    this.region?.clearPageNumbering();
  }

  /** This section's page numbering as the document currently states it — `{}` when the section
   *  sets neither (it continues the previous section in the default format). */
  pageNumbering(): { start?: number; format?: NumberFormat } {
    return this.region?.pageNumbering() ?? {};
  }

  // ─── Font group ──────────────────────────────────────────────────────

  /**
   * Apply one inline `FormatOp` to the selection: a sub-range of the active block, the whole
   * block when the caret is collapsed, or every block of a multi-block selection. The last real
   * selection is used when a focus-stealing control (a colour picker) collapsed the live one.
   */
  private applyInlineFormat(op: Record<string, unknown>): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, op)) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle, fullId, span ? JSON.stringify(span) : "", JSON.stringify(op),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /** Font colour as a hex triplet (with or without '#'); `""` clears the explicit colour. */
  setFontColor(hex: string): void {
    this.applyInlineFormat({ color: hex.replace(/^#/, "").toUpperCase() });
  }

  /** Word highlight colour name (`"yellow"`, `"green"`, …); `""` removes the highlight. */
  setHighlight(name: string): void {
    this.applyInlineFormat({ highlight: name });
  }

  setAllCaps(on: boolean): void {
    this.applyInlineFormat({ caps: on });
  }

  setSmallCaps(on: boolean): void {
    this.applyInlineFormat({ smallCaps: on });
  }

  /** Word's "Clear All Formatting": drop every direct run property on the selection. */
  clearFormatting(): void {
    this.applyInlineFormat({
      bold: false, italic: false, underline: false, strike: false, code: false, color: "",
      highlight: "", vertAlign: "", fontSizePts: 0, fontFamily: "", runStyle: "",
      caps: false, smallCaps: false,
    });
  }

  /** The caret's rendered font size in points (from computed style), or null. */
  fontSizeAtCaret(): number | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    let el: HTMLElement | null = this.activeBlock;
    if (sel && sel.rangeCount > 0) {
      const n = sel.getRangeAt(0).startContainer;
      const candidate = n.nodeType === 3 ? n.parentElement : (n as HTMLElement);
      if (candidate && this.container.contains(candidate)) el = candidate;
    }
    if (!el || typeof getComputedStyle !== "function") return null;
    const px = parseFloat(getComputedStyle(el).fontSize);
    return px > 0 ? Math.round(px * 0.75 * 2) / 2 : null;
  }

  /** Grow (+) or shrink (−) the selection's font size by `delta` points (Word's A↑ / A↓). */
  adjustFontSize(delta: number): void {
    const size = this.fontSizeAtCaret();
    if (size == null) return;
    this.setFontSize(Math.max(1, Math.round((size + delta) * 2) / 2));
  }

  // ─── Paragraph group ─────────────────────────────────────────────────

  /** Line spacing as a multiple of single (1, 1.15, 1.5, 2 …) — `w:spacing/@w:line` under `auto`. */
  setLineSpacing(multiple: number): void {
    this.applyParagraphFormat({ lineSpacing: Math.round(multiple * 240), lineSpacingRule: "auto" });
  }

  /** Space before/after the paragraph, in POINTS (Word's Paragraph dialog units). */
  setParagraphSpacing(op: { beforePt?: number; afterPt?: number }): void {
    const payload: { spacingBefore?: number; spacingAfter?: number } = {};
    if (op.beforePt != null) payload.spacingBefore = Math.max(0, Math.round(op.beforePt * 20));
    if (op.afterPt != null) payload.spacingAfter = Math.max(0, Math.round(op.afterPt * 20));
    if (Object.keys(payload).length === 0) return;
    this.applyParagraphFormat(payload);
  }

  /** First-line indent in twips (0 = none); removes any hanging indent. */
  setFirstLineIndent(twips: number): void {
    this.applyParagraphFormat({ firstLineIndent: Math.max(0, twips) });
  }

  /** Hanging indent in twips (0 = none); removes any first-line indent. */
  setHangingIndent(twips: number): void {
    this.applyParagraphFormat({ hangingIndent: Math.max(0, twips) });
  }

  /**
   * Make the active block (or every selected block) a list item of `kind` — the full Word
   * numbering gallery, not just bullets/decimal — or a plain paragraph with `"none"`.
   */
  setListFormat(kind: ListFormat): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (
      blocks.length > 1 &&
      this.applyParagraphOpAcrossBlocks(
        blocks,
        (id) => this.exports.DocxSessionBridge.ApplyListFormat(this.handle, id, kind),
        true,
      )
    )
      return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(this.exports.DocxSessionBridge.ApplyListFormat(this.handle, fullId, kind));
    if (!res.success) return;
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /** The active block's list format (`"bullet"`, `"decimal"`, …), or null when it is not a list item. */
  listFormatAtCaret(): string | null {
    const block = this.activeBlock;
    if (this.closed || !block || !isListBlock(block)) return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    try {
      const membership = JSON.parse(this.exports.DocxSessionBridge.GetListMembership(this.handle, fullId)) as { format?: string } | null;
      return membership?.format ?? null;
    } catch {
      return null;
    }
  }

  /** Paragraph formatting (direct + effective) of the active block, for ribbon state. */
  paragraphFormatting(): FormattingInspection | null {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.GetFormatting !== "function") return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    try {
      const parsed = JSON.parse(bridge.GetFormatting(this.handle, fullId)) as FormattingInspection | null;
      return parsed && typeof parsed === "object" && "effectiveParagraph" in parsed ? parsed : null;
    } catch {
      return null;
    }
  }

  // ─── Links, images, references ───────────────────────────────────────

  /** Wrap the selection in a hyperlink (external URL, or an internal bookmark name). */
  insertHyperlink(target: string, kind: "external" | "internal" = "external"): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.AddHyperlink !== "function") return false;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    if (!span) return false; // Word needs a range to link
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const res = this.parseEdit(
      bridge.AddHyperlink(this.handle, fullId, span.start, span.length, kind, target),
    );
    if (!res.success) return false;
    const fresh = this.swapBlock(block, unid, res.modified?.[0]);
    if (fresh) selectRange(fresh, span.start, span.length);
    return true;
  }

  /** The hyperlink the caret (or selection start) sits in, or null. */
  hyperlinkAtCaret(): HyperlinkInfo | null {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.ListHyperlinks !== "function") return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    let offset = 0;
    if (sel && sel.rangeCount > 0 && block.contains(sel.getRangeAt(0).startContainer)) {
      const r = sel.getRangeAt(0);
      offset = contentOffsetOf(block, r.startContainer, r.startOffset);
    }
    try {
      const links = JSON.parse(bridge.ListHyperlinks(this.handle, 63)) as HyperlinkInfo[];
      return (
        links.find(
          (l) => l.anchorId === fullId && offset >= l.span.start && offset <= l.span.start + l.span.length,
        ) ?? null
      );
    } catch {
      return null;
    }
  }

  /** Remove the hyperlink at the caret, keeping its text. */
  removeHyperlink(): boolean {
    const link = this.hyperlinkAtCaret();
    const bridge = this.exports.DocxSessionBridge;
    const block = this.activeBlock;
    if (!link || !block || typeof bridge.RemoveHyperlink !== "function") return false;
    const unid = block.getAttribute("data-anchor");
    const res = this.parseEdit(bridge.RemoveHyperlink(this.handle, link.id));
    if (!res.success) return false;
    if (unid) this.swapBlock(block, unid, res.modified?.[0]);
    return true;
  }

  /** Insert an inline image (base64 bytes) at the caret in the active body block. */
  insertImage(imageBase64: string, options: ImageInsertOptions = {}): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.InsertImage !== "function" || this.refusesText(block)) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    const raw = caretOffsetIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const offset = trimmedSplitOffset(block, raw ?? (block.textContent ?? "").length);
    const res = this.parseEdit(
      bridge.InsertImage(this.handle, fullId, offset, imageBase64, JSON.stringify(options)),
    );
    if (!res.success) return false;
    // Image parts are not in the block-render shell, so a single-block swap would drop the
    // picture; the full render is the only path that shows it.
    this.refreshAfter(block, idx, true, /* forceRemount */ true);
    return true;
  }

  /** Read a picked file and insert it as an inline image. */
  async insertImageFile(file: Blob, options: ImageInsertOptions = {}): Promise<boolean> {
    const bytes = new Uint8Array(await file.arrayBuffer());
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return this.insertImage(btoa(binary), options);
  }

  /** Insert a table of contents (a real TOC field) before the active block. */
  insertTableOfContents(options: TableOfContentsOptions = {}): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.InsertTableOfContents !== "function") return false;
    if (this.isBandBlock(block) || block.closest("table, .footnotes, .endnotes")) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const res = this.parseEdit(
      bridge.InsertTableOfContents(this.handle, fullId, "before", JSON.stringify(options)),
    );
    if (!res.success) return false;
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
    return true;
  }

  // ─── Table group (extended) ──────────────────────────────────────────

  /** Merge the active cell with `rowSpan`×`colSpan` neighbours (down and right). */
  mergeCells(rowSpan: number, colSpan: number): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.MergeCells !== "function") return;
    this.tableEdit((a) => bridge.MergeCells!(this.handle, a, rowSpan, colSpan, ""));
  }

  /** Split a merged cell back into its grid cells. */
  unmergeCells(): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.UnmergeCells !== "function") return;
    this.tableEdit((a) => bridge.UnmergeCells!(this.handle, a));
  }

  /** Set (or with `style: "none"` remove) the borders of the active cell's table. */
  setTableBorders(spec: TableBorderSpec): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetTableBorders !== "function") return;
    this.tableEdit((a) => bridge.SetTableBorders!(this.handle, a, JSON.stringify(spec)));
  }

  /** Shade the active cell (or its row/column/table) with a hex fill; `""` clears. */
  setCellShading(fill: string, scope: "cell" | "row" | "column" | "table" = "cell"): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetCellShading !== "function") return;
    this.tableEdit((a) => bridge.SetCellShading!(this.handle, a, fill.replace(/^#/, ""), scope));
  }

  /** Repeat the active cell's row at the top of every page the table spans. */
  setRepeatHeaderRow(repeat: boolean): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetRepeatHeaderRow !== "function") return;
    this.tableEdit((a) => bridge.SetRepeatHeaderRow!(this.handle, a, repeat));
  }

  /** Delete the whole table the caret is in. */
  deleteTable(): void {
    const block = this.activeBlock;
    const table = block?.closest<HTMLElement>("table");
    if (this.closed || !block || !table) return;
    const tableId = this.anchorIdOf(table);
    if (!tableId) return;
    const idx = this.blockIndex(block);
    const res = this.parseEdit(this.exports.DocxSessionBridge.DeleteBlock(this.handle, tableId));
    if (!res.success) return;
    this.refreshAfter(block, Math.max(0, idx - 1), true);
  }

  // ─── Review group ────────────────────────────────────────────────────

  /** How edits are being recorded right now. */
  get trackedChanges(): TrackedChangeMode {
    return this.options.trackedChanges;
  }

  /**
   * Switch tracked-changes mode mid-session (Word's "Track Changes" toggle). Undo history and
   * edits survive; the document re-renders, and unless `showRevisions` was set, revisions show
   * (or stop showing) inline with it.
   */
  setTrackedChanges(mode: TrackedChangeMode): void {
    this.assertOpen();
    if (this.options.trackedChanges === mode) return;
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetTrackedChanges !== "function") return;
    bridge.SetTrackedChanges(this.handle, mode);
    this.options.trackedChanges = mode;
    this.remount();
  }

  /** Whether the document's tracked revisions currently render inline. */
  get revisionsVisible(): boolean {
    return this.renderTrackedChanges;
  }

  /**
   * Show or hide the document's tracked revisions (Word's "All Markup" / "No Markup") without
   * changing how edits are recorded. The choice then holds across `setTrackedChanges`.
   */
  showRevisions(visible: boolean): void {
    this.assertOpen();
    const was = this.renderTrackedChanges;
    this.options.showRevisions = visible;
    if (was !== visible) this.remount();
  }

  setRevisionAuthor(author: string): void {
    this.assertOpen();
    this.options.revisionAuthor = author;
    this.exports.DocxSessionBridge.SetRevisionAuthor?.(this.handle, author);
  }

  /** Configure account ownership without changing the document or its history. */
  setRevisionIdentities(identities: readonly RevisionIdentity[] | null): void {
    this.assertOpen();
    const copied = identities?.map(identity => ({...identity})) ?? null;
    const bridge = this.exports.DocxSessionBridge;
    requireRevisionIdentitySupport(bridge, copied);
    bridge.SetRevisionIdentities?.(this.handle, JSON.stringify(copied));
    this.options.revisionIdentities = copied;
  }

  getRevisionAuthorNameStatus(author?: string | null): RevisionAuthorNameInfo {
    this.assertOpen();
    const query = this.exports.DocxSessionBridge.GetRevisionAuthorNameStatus;
    if (typeof query !== 'function') throw new Error('Revision author name queries require a renderer that supports them.');
    return JSON.parse(query(this.handle, author ?? '')) as RevisionAuthorNameInfo;
  }

  /** Every tracked revision in the document, from the session's registry. */
  listRevisions(): RevisionListEntry[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListRevisions !== "function") return [];
    try {
      const parsed = JSON.parse(bridge.ListRevisions(this.handle)) as RevisionListEntry[] | { error?: string };
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  acceptRevision(revisionId: string): boolean {
    return this.resolveRevision("AcceptRevision", revisionId);
  }

  rejectRevision(revisionId: string): boolean {
    return this.resolveRevision("RejectRevision", revisionId);
  }

  acceptAllRevisions(): boolean {
    return this.resolveRevision("AcceptAllRevisions");
  }

  rejectAllRevisions(): boolean {
    return this.resolveRevision("RejectAllRevisions");
  }

  private resolveRevision(
    op: "AcceptRevision" | "RejectRevision" | "AcceptAllRevisions" | "RejectAllRevisions",
    revisionId?: string,
  ): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed) return false;
    const idx = this.activeBlock ? this.blockIndex(this.activeBlock) : -1;
    let json: string;
    if (op === "AcceptRevision" || op === "RejectRevision") {
      const fn = bridge[op];
      if (typeof fn !== "function" || !revisionId) return false;
      json = fn(this.handle, revisionId);
    } else {
      const fn = bridge[op];
      if (typeof fn !== "function") return false;
      json = fn(this.handle);
    }
    const res = this.parseEdit(json);
    if (!res.success) return false;
    // Resolution rewrites markup across the document; the reconciler proves what it can.
    this.reconcile(idx, false);
    return true;
  }

  /** Rendered revision marks in document order — what Previous/Next step through. */
  revisionElements(): HTMLElement[] {
    return Array.from(
      this.container.querySelectorAll<HTMLElement>(
        'ins[class*="-ins"], del[class*="-del"], ins[class*="move-to"], del[class*="move-from"], ' +
          'tr[class*="row-ins"], tr[class*="row-del"]',
      ),
    ).filter((el) => !el.closest("#pagination-staging, .docx-comment-gutter"));
  }

  /** The registry entry a rendered revision mark belongs to (matched by block, then by text). */
  revisionAt(el: HTMLElement): RevisionListEntry | null {
    const block = el.closest<HTMLElement>("[data-anchor]");
    const unid = block?.getAttribute("data-anchor");
    const candidates = this.listRevisions().filter((r) => r.resolutionStatus === "supported"
      && r.diagnostic?.code !== "inert_move_range" && r.diagnostic?.code !== "empty_wrapper_range"
      && (r.text.length > 0 || !!r.anchorId || r.affectedAnchors.length > 0));
    if (!unid) return candidates[0] ?? null;
    const inBlock = candidates.filter(
      (r) => r.anchorId?.endsWith(unid) || r.affectedAnchors?.some((a) => a.unid === unid),
    );
    if (inBlock.length === 0) return null;
    const text = (el.textContent ?? "").trim();
    return inBlock.find((r) => text && r.text.trim() === text) ?? inBlock[0];
  }

  // ─── Find & replace ──────────────────────────────────────────────────

  /** Every occurrence of `query` in the editable blocks, in document order. */
  find(query: string, options: { matchCase?: boolean } = {}): EditorMatch[] {
    if (!query) return [];
    const needle = options.matchCase ? query : query.toLowerCase();
    const blocks = this.editableList().concat(
      Array.from(this.container.querySelectorAll<HTMLElement>('[data-hf-band] [data-anchor][contenteditable="true"]')),
    );
    const out: EditorMatch[] = [];
    // A text box's paragraphs are found through their own anchors, after the paragraph that draws the text box.
    for (const block of blocks.flatMap((shown) => [shown, ...textBoxStories(shown)])) {
      const text = isTextBoxStory(block) ? storyTextNodes(block).map((node) => node.data).join("") : blockContentText(block);
      const hay = options.matchCase ? text : text.toLowerCase();
      let from = 0;
      for (;;) {
        const at = hay.indexOf(needle, from);
        if (at < 0) break;
        out.push({ block, start: at, length: query.length });
        from = at + Math.max(1, query.length);
      }
    }
    return out;
  }

  /**
   * Select a match, focus its block and scroll it into view — the caret lands on the hit, so
   * typing continues in the document. A find box that is still being typed into wants
   * `showFindMatches` instead; this is the commit step (closing the bar, jumping in to edit).
   */
  selectMatch(match: EditorMatch): void {
    if (!match.block.isConnected) return;
    this.clearFindMatches();
    this.activeBlock = this.blockOfMatch(match);
    if (isTextBoxStory(match.block)) {
      const range = storyRange(match.block, match.start, match.length);
      const selection = match.block.ownerDocument.defaultView?.getSelection();
      if (range && selection) { selection.removeAllRanges(); selection.addRange(range); }
    } else selectRange(match.block, match.start, match.length);
    match.block.scrollIntoView({ block: "center", behavior: "smooth" });
  }

  /** The editable block `match` is in: its own, or for a text box's paragraph the one that draws the text box. */
  private blockOfMatch(match: EditorMatch): HTMLElement {
    return isTextBoxStory(match.block)
      ? match.block.closest<HTMLElement>('[data-anchor][contenteditable="true"]') ?? match.block
      : match.block;
  }

  /**
   * Paint `matches` and scroll the one at `activeIndex` into view WITHOUT moving focus or the
   * caret. This is what a find field calls on every keystroke: the document shows where the hits
   * are and rides to the current one, while the keyboard stays in the search box.
   *
   * Falls back to the document selection where the CSS Custom Highlight API is missing — still
   * without focusing the block, so the next character typed goes to the search field either way.
   */
  showFindMatches(matches: EditorMatch[], activeIndex: number): void {
    const active = matches[activeIndex];
    this.clearFindMatches();
    if (!active || !active.block.isConnected) return;
    this.activeBlock = this.blockOfMatch(active);
    const matchRange = (match: EditorMatch) => isTextBoxStory(match.block)
      ? storyRange(match.block, match.start, match.length) : contentRangeIn(match.block, match.start, match.length);
    const activeRange = matchRange(active);
    const registry = highlightRegistry();
    if (registry && activeRange) {
      ensureFindHighlightStyles(this.container.ownerDocument);
      const rest: Range[] = [];
      for (let i = 0; i < matches.length && rest.length < FIND_PAINT_LIMIT; i++) {
        if (i === activeIndex) continue;
        const range = matchRange(matches[i]);
        if (range) rest.push(range);
      }
      if (rest.length > 0) registry.set(FIND_HIGHLIGHT, makeHighlight(rest));
      registry.set(FIND_HIGHLIGHT_ACTIVE, makeHighlight([activeRange]));
      findPaintOwner = this;
    } else if (activeRange) {
      // No highlight registry (older Firefox/Safari): the document selection is the only paint
      // available. It is not registry-owned, so `clearFindMatches` leaves it — the next
      // `showFindMatches` or the closing `selectMatch` overwrites it.
      const sel = this.container.ownerDocument.defaultView?.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(activeRange);
    }
    active.block.scrollIntoView({ block: "center", behavior: "smooth" });
  }

  /** Drop the find painting (closing the find bar, or committing a match to the caret). */
  clearFindMatches(): void {
    if (findPaintOwner !== this) return;
    const registry = highlightRegistry();
    registry?.delete(FIND_HIGHLIGHT);
    registry?.delete(FIND_HIGHLIGHT_ACTIVE);
    findPaintOwner = null;
  }

  /**
   * Replace one match's text (formatting of the surrounding run is inherited). `focus: false`
   * leaves the keyboard where it is — a Replace button pressed from the find bar must not drag
   * the caret into the document mid-search.
   */
  replaceMatch(
    match: EditorMatch,
    replacement: string,
    options: { focus?: boolean } = {},
  ): boolean {
    let block = match.block;
    // A match whose block has left the page since it was found is stale: the block was drawn again, as a commit on leaving
    // it draws it, so its text may no longer be the text the match's offsets name.
    if (this.closed || !block.isConnected) return false;
    if (isTextBoxStory(block)) return this.replaceInTextBox(match, replacement, options.focus !== false);
    // The match in the session's offsets, read from the drawing it was found in: the one below can be replaced.
    const found = trimmedSpan(block, { start: match.start, length: match.length });
    // Typing still pending in another block reaches the session first, as before Undo: in page view the replacement
    // can redraw the page (`swapBlock`), which rebuilds that block from the session. The flush draws that block again if
    // it lost a note citation (#1940), which in page view can redraw the whole page: a header's or footer's match would go
    // with the story shown live there, and a story's block is not found again among the body's, so for one the block is
    // drawn again after the replacement instead.
    const inBand = this.isBandBlock(block);
    let redrawLater: (() => void) | undefined;
    if (this.activeBlock !== block && !this.flushActiveBlock(inBand ? (redraw) => { redrawLater = redraw; } : undefined)) {
      return false;
    }
    try {
      // A body paragraph the flush took off the page is found again in the block now shown for it, as `replaceAll` finds
      // its matches again. Its text in the session is unchanged, so the match keeps its session offsets, though not its
      // offsets in the page's text: the new drawing can lack padding the old one kept, as a commit in place keeps a
      // placeholder space.
      let redrawn = false;
      if (!block.isConnected && !inBand) {
        const anchor = block.getAttribute("data-anchor");
        block = this.editableList().find((shown) => shown.getAttribute("data-anchor") === anchor) ?? block;
        redrawn = true;
      }
      if (!block.isConnected) return false;
      const unid = block.getAttribute("data-anchor");
      if (!unid) return false;
      let fullId = this.anchorIdOf(block);
      if (!fullId) return false;
      fullId = this.syncBlock(block, fullId);
      if (!fullId) return false;
      const span = redrawn ? found : trimmedSpan(block, { start: match.start, length: match.length });
      if (span.length === 0) return false;
      const res = this.parseEdit(
        this.exports.DocxSessionBridge.ReplaceTextAtSpan(
          this.handle, fullId, span.start, span.length, replacement,
        ),
      );
      if (!res.success) return false;
      const fresh = this.swapBlock(block, unid, res.modified?.[0], options.focus !== false);
      if (fresh && options.focus !== false) selectRange(fresh, span.start, replacement.length);
      return true;
    } finally {
      redrawLater?.();
    }
  }

  /** Replace text box paragraph match `match` through the paragraph's own anchor (#1961), once typing pending anywhere is
   *  committed, then draw again the paragraph that draws the text box. */
  private replaceInTextBox(match: EditorMatch, replacement: string, focus: boolean): boolean {
    const story = match.block;
    const holder = this.blockOfMatch(match);
    if (holder === story || !this.flushActiveBlock() || !story.isConnected) return false;
    const storyId = this.anchorIdOf(story);
    const unid = holder.getAttribute("data-anchor");
    if (!storyId || !unid) return false;
    // The session's offsets are the text's without the direction marks the page adds.
    const text = storyTextNodes(story).map((node) => node.data).join("");
    const start = stripBidi(text.slice(0, match.start)).length;
    const length = stripBidi(text.slice(match.start, match.start + match.length)).length;
    if (length === 0) return false;
    const res = this.parseEdit(this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, storyId, start, length, replacement));
    if (!res.success) return false;
    this.swapBlock(holder, unid, undefined, focus);
    return true;
  }

  /** Replace every occurrence; returns how many were replaced. */
  replaceAll(
    query: string,
    replacement: string,
    options: { matchCase?: boolean; focus?: boolean } = {},
  ): number {
    if (this.closed || !query) return 0;
    // Group by block, in document order, a header's or footer's blocks first: in page view a replacement in a body
    // paragraph laid out over two pages draws the page again (`swapBlock`), which takes a story opened in place, and the
    // matches in it, off the page, while a story's replacement draws only that story.
    const byBlock = (): EditorMatch[][] => {
      const groups = new Map<HTMLElement, EditorMatch[]>();
      for (const m of this.find(query, options)) {
        const list = groups.get(m.block) ?? [];
        list.push(m);
        groups.set(m.block, list);
      }
      const inStory = (list: EditorMatch[]) => Number(this.isBandBlock(list[0].block));
      return [...groups.values()].sort((a, b) => inStory(b) - inStory(a));
    };
    let groups = byBlock();
    // Typing pending in the active block reaches the session here, once, as it does before a single replacement, and a
    // block it took a note citation from is drawn again only after the last replacement (#1940): drawing it first can
    // redraw the whole page in page view, which takes a header's or footer's live story, and the matches in it, off the
    // page; drawn between two replacements, it would be left the active block, which the loop below follows. Typing the
    // session refuses restores the block from it (`syncBlock`), and then nothing is replaced, as Undo then does nothing.
    let redrawLater: (() => void) | undefined;
    if (!groups.length || !this.flushActiveBlock((redraw) => { redrawLater = redraw; })) return 0;
    let count = 0;
    try {
      for (let i = 0; i < groups.length; i++) {
        if (!groups[i][0].block.isConnected) {
          // A page redraw (`swapBlock` in page view) rebuilt every block: find the rest again in the blocks now shown.
          const left = new Set(groups.slice(i).map((list) => list[0].block.getAttribute("data-anchor")));
          groups = [...groups.slice(0, i), ...byBlock().filter((list) => left.has(list[0].block.getAttribute("data-anchor")))];
          if (i === groups.length) break;
        }
        let current: HTMLElement = groups[i][0].block;
        // From the END, so earlier offsets stay valid.
        for (const m of groups[i].slice().sort((a, b) => b.start - a.start)) {
          if (!current.isConnected) break;
          const before = current;
          if (this.replaceMatch(
            { block: current, start: m.start, length: m.length }, replacement, { focus: options.focus },
          )) {
            count++;
            // swapBlock replaced the node; keep following it, into a text box it draws for a text box's paragraph.
            const fresh = this.activeBlock && this.activeBlock !== before ? this.activeBlock : null;
            current = !fresh ? current : !isTextBoxStory(before) ? fresh
              : fresh.querySelector<HTMLElement>(`${TEXT_BOX_SELECTOR} [data-anchor="${before.getAttribute("data-anchor")}"]`) ?? current;
          }
        }
      }
    } finally {
      redrawLater?.();
    }
    return count;
  }

  // ─── View ────────────────────────────────────────────────────────────

  /** Set the author-pinned zoom (1 = 100%). Fit-to-width still caps it on narrow hosts. */
  setZoom(scale: number): void {
    this.assertOpen();
    this.viewport.setScale(scale);
    this.gutter?.schedule();
  }

  /** The zoom the user asked for (what a zoom control shows), before fit-to-width caps it. */
  get requestedZoom(): number {
    return this.viewport.requestedScale;
  }

  /** Word count over the body's editable text. */
  wordCount(): number {
    let count = 0;
    for (const block of this.editableList()) {
      // Notes are not body words in either view (the paginator's per-page note block carries
      // the "page-footnotes" class; the continuous view's sections are ".footnotes"/".endnotes").
      if (block.closest('.footnotes, .endnotes, [class$="-footnotes"], [class$="-endnotes"]')) continue;
      const text = blockContentText(block);
      const words = text.match(/[\p{L}\p{N}][\p{L}\p{N}'’.-]*/gu);
      count += words ? words.length : 0;
    }
    return count;
  }

  /** In page view, the active block's page and the page total; null in continuous view. */
  pageInfo(): { page: number; total: number } | null {
    if (!this.options.paginated) return null;
    const boxes = this.editRoot.querySelectorAll<HTMLElement>(".page-box:not([data-section-filler])");
    const total = boxes.length;
    const box = this.activeBlock?.closest<HTMLElement>(".page-box");
    const page = box ? parseInt(box.dataset.pageNumber || "1", 10) : 1;
    return { page, total };
  }

  // ─── Layout: section page setup ──────────────────────────────────────

  /** The section governing the active block (or the first body block). */
  sectionInfo(): SectionInfo | null {
    if (this.closed) return null;
    const block =
      this.activeBlock && !this.isBandBlock(this.activeBlock) ? this.activeBlock : this.editableList()[0];
    const unid = block?.getAttribute("data-anchor");
    const fullId = unid ? this.unidToFullId.get(unid) : undefined;
    if (!fullId) return null;
    try {
      const parsed = JSON.parse(this.exports.DocxSessionBridge.GetSectionInfo(this.handle, fullId)) as SectionInfo | null;
      return parsed && typeof parsed.sectionUnid === "string" ? parsed : null;
    } catch {
      return null;
    }
  }

  /** Word's Page Setup on the section holding the caret: size, orientation, margins. */
  setPageSetup(op: EditorPageSetup): boolean {
    this.assertOpen();
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetPageSetup !== "function") return false;
    const info = this.sectionInfo();
    if (!info) return false;
    const res = this.parseEdit(bridge.SetPageSetup(this.handle, info.anchorId, JSON.stringify(op)));
    if (!res.success) return false;
    // Geometry is whole-document context (sheet width, page boxes).
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return true;
  }

  // ─── Header & footer (extended) ──────────────────────────────────────

  /** Word's "Different first page" (`first`) / "Different odd & even pages" (`even`). Under
   *  tracked changes `even` is refused (reported through `onEditFailed`, returns false). */
  setHeaderFooterKindEnabled(kind: "first" | "even", enabled: boolean): boolean {
    this.assertOpen();
    return this.region?.setKindEnabled(kind, enabled) ?? false;
  }

  headerFooterKindEnabled(kind: "first" | "even"): boolean {
    return this.region?.kindEnabled(kind) ?? false;
  }

  /** "First Page Header", "Footer", … for the story a band (or the active page area) shows. */
  headerFooterStoryLabel(which: BandWhich): string {
    return this.region?.storyLabel(which) ?? (which === "header" ? "Header" : "Footer");
  }

  /** Put the caret in the header or footer (Word's "Go to Header / Go to Footer"). */
  goToHeaderFooter(which: BandWhich): boolean {
    this.assertOpen();
    return this.region?.focusStory(which, this.activeBlock) ?? false;
  }

  /** Leave the header/footer and put the caret back in the body. */
  closeHeaderFooter(): void {
    this.assertOpen();
    this.region?.close();
    const body = this.editableList();
    const target =
      this.activeBlock && !this.isBandBlock(this.activeBlock) && this.activeBlock.isConnected
        ? this.activeBlock
        : body[0];
    if (target) placeCaretAtOffset(target, 0);
  }

  /** Which story the caret is in, or null in the body. */
  get activeStoryKind(): BandWhich | null {
    return this.activeStory;
  }

  // ─── Introspection for chrome ────────────────────────────────────────

  /** The document's style definitions (for a styles gallery); empty on older bundles. */
  styles(): StyleInfo[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListStyles !== "function") return [];
    try {
      const parsed = JSON.parse(bridge.ListStyles(this.handle)) as StyleInfo[] | { error?: string };
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  /** The active block's paragraph style id (from the render), or null. */
  styleAtCaret(): string | null {
    const info = this.paragraphFormatting();
    return info?.effectiveParagraph.styleId ?? info?.directParagraph.styleId ?? null;
  }

  /** Which inline formats the current selection carries — for ribbon button highlighting. */
  queryFormatState(): Record<FormatKey, boolean> {
    const block = this.activeBlock ?? this.editRoot;
    return {
      bold: selectionHasFormat("bold", block),
      italic: selectionHasFormat("italic", block),
      underline: selectionHasFormat("underline", block),
      strike: selectionHasFormat("strike", block),
      code: selectionHasFormat("code", block),
      superscript: selectionHasFormat("superscript", block),
      subscript: selectionHasFormat("subscript", block),
    };
  }

  /** Show `el` again from the session where its page could not be given the addresses the session kept
   *  (`keepAddressesTheSessionKept`): `swapBlock`, or, where the session gives no render of the block alone, the whole
   *  story again (`refreshAfter`), so the page keeps no text the session does not hold. The block is then found again by
   *  its anchor in that story: a header's or footer's blocks are not the body's. */
  private showAgain(el: HTMLElement, ref: AnchorRef | undefined, focus: boolean, caret: number | null, announce = true): void {
    const anchorId = ref?.id ?? this.anchorIdOf(el) ?? "";
    const oldUnid = el.getAttribute("data-anchor") ?? "", unid = ref?.unid ?? oldUnid;
    if (this.swapBlock(el, oldUnid, ref, focus, caret, announce)) return;
    // (the block the remount takes away commits nothing as it loses the focus, as in `remountSplitParagraph`)
    const band = this.region?.bandOf(el), index = focus ? this.editableList().indexOf(el) : -1, replacing = this.replacing;
    this.replacing = true;
    try { this.refreshAfter(el, index, false, true); }
    finally { this.replacing = replacing; }
    const blocks = band ? Array.from(this.region!.blockRootOf(band)?.querySelectorAll<HTMLElement>("[data-anchor]") ?? [])
      : this.editableList();
    const shown = blocks.find((block) => this.anchorIdOf(block) === anchorId);
    if (focus && shown && caret !== null) selectRange(shown, caret, 0);
    if (announce) this.options.onEdit?.({ anchorId, unid });
  }

  /** Re-render one block from the live session by EditResult ref, swapping it in place; with `caret`, a caret offset in
   *  its text (past the first `islands` of the islands there, `placeCaretPast`), the caret goes there before the host
   *  hears of the edit, so a host that moves the focus keeps it. Without `announce`, the host does not hear of it here:
   *  the edit is a flush the command announces itself (`syncBlock`). */
  private swapBlock(oldEl: HTMLElement, oldUnid: string, ref?: AnchorRef, focus = true, caret: number | null = null,
    announce = true, islands?: number): HTMLElement | null {
    const inBand = this.isBandBlock(oldEl);
    const anchorId = ref?.id ?? this.anchorIdOf(oldEl);
    const newUnid = ref?.unid ?? oldUnid;
    if (!anchorId) return null;
    const fresh = this.renderInto(anchorId);
    if (fresh && this.remountSplitParagraph(oldEl, fresh, focus ? oldEl : null)) {
      // Unfocused, the block is still the one edited (`replaceAll` follows it), not the one the caret was in.
      if (!focus) this.activeBlock = this.editableList().find((block) => block.getAttribute("data-anchor") === newUnid) ?? null;
      if (caret !== null && this.activeBlock) placeCaretPast(this.activeBlock, caret, islands);
      if (announce) this.options.onEdit?.({ anchorId, unid: newUnid });
      return this.activeBlock;
    }
    if (!fresh || !this.replaceNode(oldEl, fresh)) return null;
    // A band block resolves through its stamped `data-hf-anchor`, never the unid map — and its
    // unid can collide with another part's, so writing it here would corrupt that entry.
    if (!inBand) {
      this.unidToFullId.delete(oldUnid);
      this.unidToFullId.set(newUnid, anchorId);
    }
    // Stamp BEFORE wiring so wireBlock's own resolution sees the authoritative id.
    if (inBand) this.region!.adoptBlock(fresh, anchorId);
    this.wireBlock(fresh);
    this.activeBlock = fresh;
    // The throwaway render numbers citation markers from 1 — repair in place.
    this.maybeRenumberNotes(fresh);
    if (inBand) this.region!.afterStoryEdit(fresh);
    if (caret !== null) placeCaretPast(fresh, caret, islands);
    if (announce) this.options.onEdit?.({ anchorId, unid: newUnid });
    return fresh;
  }

  /**
   * Full-document HTML from the live session. Prefers the session-attached
   * `RenderHtml` bridge — the saved bytes never cross the JS/WASM boundary
   * (two multi-MB copies per remount on a large doc) — and falls back to
   * Save + ConvertDocxToHtmlComplete for older WASM bundles. Both paths use
   * the same option profile, so the rendered HTML is identical.
   */
  /** The editor's render profile, as the comment-aware bridge endpoints take it. */
  private editorRenderProfile(): string {
    return JSON.stringify({
      cssPrefix: this.options.cssPrefix,
      fabricateClasses: this.options.fabricateClasses,
      paginated: this.options.paginated,
      scale: this.options.scale,
      renderTrackedChanges: this.renderTrackedChanges,
      comments: this.options.comments,
    });
  }

  /**
   * Full-document HTML from the live session. Prefers the session-attached
   * `RenderEditorHtml` (comment-aware) or `RenderHtml` bridge — the saved bytes never cross the
   * JS/WASM boundary — and falls back to `ConvertDocxToHtmlComplete` over `bytes` (the opened
   * document on first paint, else a fresh save) for older WASM bundles. Every path uses the
   * same option profile, so the rendered HTML is identical.
   */
  private renderFullHtml(bytes?: Uint8Array): string {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorHtml === "function") {
      const html = bridge.RenderEditorHtml(this.handle, this.editorRenderProfile());
      if (html.charCodeAt(0) !== 0x7b) return html;
    }
    if (this.options.comments) {
      // Only the bytes path can render comment markup on a bundle without RenderEditorHtml.
      const source =
        bytes ??
        (typeof bridge.SaveWithAnchorIds === "function"
          ? bridge.SaveWithAnchorIds(this.handle)
          : bridge.Save(this.handle));
      return this.exports.DocumentConverter.ConvertDocxToHtmlComplete(
        ...completeArgs(
          source, this.options.cssPrefix, this.options.fabricateClasses,
          this.options.paginated, this.options.scale, this.renderTrackedChanges, true,
        ),
      );
    }
    if (typeof bridge.RenderHtmlForReview === "function") {
      const html = bridge.RenderHtmlForReview(
        this.handle,
        this.options.cssPrefix,
        this.options.fabricateClasses,
        this.options.paginated,
        this.options.scale,
        this.renderTrackedChanges,
      );
      if (html.charCodeAt(0) !== 0x7b) return html;
    }
    if (typeof bridge.RenderHtml === "function") {
      const html = bridge.RenderHtml(
        this.handle,
        this.options.cssPrefix,
        this.options.fabricateClasses,
        this.options.paginated,
        this.options.scale,
      );
      if (html.charCodeAt(0) !== 0x7b /* not an error object */) return html;
    }
    // Fallback only (no RenderHtml on this bridge, or it errored). These bytes are re-rendered and
    // discarded, and the re-render has to resolve to the SAME anchors the live session holds — a
    // content change re-derives a block's content-hashed unid, which would leave it unwired. So ask
    // for the Unid-bearing save here, and here only; DocxEditor.save() stays clean.
    const source =
      bytes ??
      (typeof bridge.SaveWithAnchorIds === "function"
        ? bridge.SaveWithAnchorIds(this.handle)
        : bridge.Save(this.handle));
    return this.exports.DocumentConverter.ConvertDocxToHtmlComplete(
      ...completeArgs(
        source, this.options.cssPrefix, this.options.fabricateClasses,
        this.options.paginated, this.options.scale, this.renderTrackedChanges, false,
      ),
    );
  }

  /** Editable BODY blocks in document order (band blocks are enumerated by `ownerRoot`). In page
   *  view a live story sits INSIDE a page box, so it is excluded here explicitly — a remount
   *  rebuilds the pages without it, and a focus index that counted it would land one block off. */
  private editableList(): HTMLElement[] {
    return Array.from(
      this.editRoot.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    ).filter((el) => !el.closest("[data-hf-band]"));
  }

  /** `el`'s index among its story's blocks (`storyBlocks`): for a body block, without the blocks of a story page view
   *  shows live inside a page box. A remount restores the focus by that index among the body's blocks, so counting such a
   *  story's blocks in it put the caret as many blocks on. */
  private blockIndex(el: HTMLElement): number {
    return this.storyBlocks(el).indexOf(el);
  }

  /**
   * True when an edit produced or touched a list item (kind "li"). List markers and
   * numbering CONTINUATION need whole-document context, which a single-block render lacks
   * (every item would render as "1."), so such edits re-render the whole document.
   */
  private affectsList(res: EditResultLite): boolean {
    return [...(res.modified ?? []), ...(res.created ?? [])].some((r) => r.kind === "li");
  }

  // ─── Incremental structural reconcile ─────────────────────────────────
  //
  // After a structural op (insert table/row/col, footnote, delete block, undo/redo)
  // the DOM is patched from a unit-sequence diff against the session's render plan
  // instead of remounting the whole document (~3 s of full-document conversion on a
  // 350-block file). Full remount remains the universal FALLBACK: any ambiguity,
  // unsupported bridge, paginated mode, list-membership change, or thrown error
  // lands there — correctness never depends on the diff being right.

  /** True when the bridge carries the reconcile trio and the mode allows patching. */
  private canReconcile(): boolean {
    const b = this.exports.DocxSessionBridge;
    return (
      !this.options.paginated &&
      typeof b.ListBlocks === "function" &&
      typeof b.RenderBlocksHtml === "function" &&
      typeof b.ListNotes === "function"
    );
  }

  /** The body's top-level unit nodes in document order: `[data-anchor]` elements not
   *  nested in another unit (cell paragraphs collapse into their table) and not in the
   *  notes sections. */
  private bodyUnitNodes(): HTMLElement[] {
    const all = Array.from(this.editRoot.querySelectorAll<HTMLElement>("[data-anchor]"));
    return all.filter((el) => {
      if (el.closest("section.footnotes, section.endnotes")) return false;
      const ancestor = el.parentElement?.closest("[data-anchor]");
      return !(ancestor && this.editRoot.contains(ancestor));
    });
  }

  /** The DOM diff token for a body unit node (see editor-reconcile.tokenOf). */
  private static domTokenOf(el: HTMLElement): string {
    const unid = el.getAttribute("data-anchor") ?? "";
    const sig = el.getAttribute("data-render-sig");
    return sig ? `${unid}|${sig}` : unid;
  }

  /** The kind a body unit node would have in the plan (only 'li'/'tbl' matter to the
   *  remount guard). */
  private static domKindOf(el: HTMLElement): string {
    if (el.tagName === "TABLE") return "tbl";
    return listMarkerOf(el) ? "li" : "p";
  }

  private static listMarkerText(el: Element | null): string | null {
    const m = el ? listMarkerOf(el) : null;
    return m ? m.textContent : null;
  }

  /**
   * Incrementally patch the DOM from the session's render plan; falls back to
   * {@link remount} whenever it cannot prove the patch correct. Same focus contract
   * as remount.
   */
  private reconcile(focusIndex = -1, caretAtEnd = false,
    head: { unid: string; text: string; islands: number } | null = null): void {
    // The body block the ribbon and caret are on, and where the caret is in it: a repaint that rebuilds that block (a
    // table re-rendered around the active cell, any remount) puts both back, so the next key still reaches the editor.
    const active = this.activeBlock;
    const before = active && focusIndex < 0 ? this.editableList() : [];
    const index = active ? before.indexOf(active) : -1;
    const caret = index >= 0 && active!.ownerDocument.activeElement === active ? caretOffsetIn(active!) ?? 0 : null;
    const putBack = (): void => {
      if (index < 0 || active!.isConnected) return;
      const target = this.blockAfterRepaint(before, index, head);
      this.activeBlock = target?.block ?? null;
      // Focus elsewhere (a ribbon button) stays there.
      if (target && caret !== null)
        target.islands === undefined ? placeCaretAtOffset(target.block, target.offset ?? caret)
          : placeCaretPast(target.block, target.offset!, target.islands);
    };
    const remount = (): void => {
      this.remount(focusIndex, caretAtEnd);
      putBack();
      if (index >= 0) this.syncRegionToBody(this.activeBlock ?? undefined);
    };
    if (!this.canReconcile()) {
      remount();
      return;
    }
    try {
      if (!this.reconcileCore()) {
        remount();
        return;
      }
    } catch (err) {
      this.lastReconcileFallback = `threw: ${err instanceof Error ? err.message : String(err)}`;
      remount();
      return;
    }
    if (focusIndex >= 0) {
      const blocks = this.editableList();
      const target = blocks[Math.min(focusIndex, blocks.length - 1)];
      if (target) {
        this.activeBlock = target;
        placeCaretAtOffset(target, caretAtEnd ? (target.textContent ?? "").length : 0);
      }
    } else if (this.activeBlock === active) {
      putBack();
    }
    this.syncRegionToBody(this.activeBlock ?? undefined);
    this.gutter?.schedule();
  }

  /**
   * The live block that stands for `before[index]` once a repaint has rebuilt it: the block with its unid (kept across
   * edits, undo and remounts), else, when the repaint took it away, the end of the nearest earlier block still there.
   * After an undo or redo that joined the caret's paragraph to the one before (`head`, read before it: an undone Enter),
   * the caret goes where that paragraph's text ended instead, where the Enter split it, as Word puts it back (issue
   * #1940), past the note citations and shown deletions the caret was after there (`islands`), which take no room in the
   * text. Else the block now at its position. No `offset`: the caret keeps its own.
   */
  private blockAfterRepaint(before: HTMLElement[], index: number,
    head: { unid: string; text: string; islands: number } | null = null):
    { block: HTMLElement; offset?: number; islands?: number } | null {
    const blocks = this.editableList();
    const byUnid = new Map<string, HTMLElement>();
    for (const el of blocks) {
      const unid = el.getAttribute("data-anchor");
      if (unid && !byUnid.has(unid)) byUnid.set(unid, el); // (a split paragraph's head comes first)
    }
    for (let i = index; i >= 0; i--) {
      const live = byUnid.get(before[i].getAttribute("data-anchor") ?? "");
      if (live && i === index) return { block: live };
      if (!live) continue;
      const joined = i === index - 1 && head?.unid === before[i].getAttribute("data-anchor")
        && this.sessionTextOf(this.anchorIdOf(live) ?? "")?.startsWith(head.text);
      return joined ? { block: live, offset: head!.text.length, islands: head!.islands }
        : { block: live, offset: blockContentText(live).length };
    }
    const at = blocks[Math.min(index, blocks.length - 1)];
    return at ? { block: at } : null;
  }

  /** The patch itself. Returns false to request the remount fallback. */
  private reconcileCore(): boolean {
    const bridge = this.exports.DocxSessionBridge;
    // Refresh the unid → anchor map FIRST: wiring freshly rendered nodes (wireBlock)
    // resolves through it, and the map must reflect the post-op session.
    this.refreshAnchorMap();
    const plan = JSON.parse(this.renderPlanJson()) as RenderPlan & { error?: string };
    if (plan.error) return this.bail(`plan error: ${plan.error}`);

    const oldNodes = this.bodyUnitNodes();
    const oldTokens = oldNodes.map(DocxEditor.domTokenOf);
    const oldKinds = oldNodes.map(DocxEditor.domKindOf);
    const bodyDiff = diffUnits(oldTokens, plan.body);
    if (needsRemount(bodyDiff, plan.body, oldKinds)) {
      // Name the shape, not just the verdict: "churn" and "a list item moved in or out" are very
      // different findings when a repaint unexpectedly costs a whole-document render.
      return this.bail(
        `needsRemount (li change or churn): +${bodyDiff.added.length} -${bodyDiff.removed.length} ` +
          `~${bodyDiff.substituted.length} moved=${bodyDiff.moved.length} of ${plan.body.length}`,
      );
    }

    const fnState = this.notesDiff("footnotes", plan.footnotes);
    const enState = this.notesDiff("endnotes", plan.endnotes);
    if (fnState === null || enState === null) return this.bail("notes container unstampable/missing");

    // One batch render for everything that needs fresh HTML.
    const movedBodyNew = new Set(bodyDiff.moved.map((m) => m.newIndex));
    const addedBodyIds = bodyDiff.added
      .filter((j) => !movedBodyNew.has(j))
      .map((j) => plan.body[j].id);
    const addedNoteIds = fnState.diff.added
      .map((j) => plan.footnotes[j].id)
      .concat(enState.diff.added.map((j) => plan.endnotes[j].id));
    const allIds = addedBodyIds.concat(addedNoteIds);
    let rendered: Record<string, string | null> = {};
    if (allIds.length > 0) {
      const idsJson = JSON.stringify(allIds);
      const renderedJson = this.renderBlocksJson(idsJson);
      rendered = JSON.parse(renderedJson);
      if ((rendered as { error?: string }).error) return this.bail(`render error: ${(rendered as { error?: string }).error}`);
      for (const id of allIds) if (!rendered[id]) return this.bail(`unrenderable: ${id}`);
    }

    // A substituted list item may only swap in place if its rendered marker matches
    // the old node's — a marker change (level/membership/numbering) means sibling
    // numbers shifted too, which only a remount repaints.
    const parse = (html: string): HTMLElement | null => {
      const el = new DOMParser().parseFromString(html, "text/html").body
        .firstElementChild as HTMLElement | null;
      // Per-block converter output carries the XHTML xmlns; a full render only has it
      // on the document root, so drop it to keep reconciled DOM ≡ remounted DOM.
      el?.removeAttribute("xmlns");
      return el;
    };
    const freshBody = new Map<number, HTMLElement>();
    for (const j of bodyDiff.added.filter((j) => !movedBodyNew.has(j))) {
      const el = parse(rendered[plan.body[j].id]!);
      if (!el) return this.bail(`unparseable render: ${plan.body[j].id}`);
      freshBody.set(j, el);
    }
    for (const { oldIndex, newIndex } of bodyDiff.substituted) {
      const freshRoot = freshBody.get(newIndex);
      const oldMarker = DocxEditor.listMarkerText(oldNodes[oldIndex]);
      const newMarker = DocxEditor.listMarkerText(
        freshRoot ? DocxEditor.anchorElOf(freshRoot) : null,
      );
      if (oldMarker !== newMarker) return this.bail("substituted li marker drift");
    }

    const bodyApply = this.applyBodyDiff(oldNodes, plan.body, bodyDiff, freshBody);
    if (bodyApply !== true) return this.bail(`applyBodyDiff bail: ${bodyApply}`);
    this.applyNotesDiff("footnotes", plan.footnotes, fnState, rendered);
    this.applyNotesDiff("endnotes", plan.endnotes, enState, rendered);

    // Note chrome (marker sup text / hrefs / li values) is position-derived and NOT
    // covered by the unit diff — renumber whenever notes changed or any fresh body
    // node carries a citation marker.
    const freshHasMarker = [...freshBody.values()].some((el) =>
      el.querySelector("a.footnote-ref, a.endnote-ref"),
    );
    if (fnState.diff.added.length + fnState.diff.removed.length > 0 || freshHasMarker)
      this.renumberNoteChrome("footnote");
    if (enState.diff.added.length + enState.diff.removed.length > 0 || freshHasMarker)
      this.renumberNoteChrome("endnote");
    this.lastReconcileFallback = null;
    return true;
  }

  private bail(reason: string): false {
    this.lastReconcileFallback = reason;
    return false;
  }

  /** The generated single-child wrapper chain around a unit node (a table's alignment
   *  <div>). Climbs while the parent is an anchor-less DIV whose ONLY element child is
   *  the current node — never a section div (multi-child) or the edit root. */
  private unitWrapperOf(el: HTMLElement): HTMLElement {
    let n: HTMLElement = el;
    while (
      n.parentElement &&
      n.parentElement !== this.editRoot &&
      n.parentElement.tagName === "DIV" &&
      !n.parentElement.hasAttribute("data-section-index") &&
      !n.parentElement.hasAttribute("data-anchor") &&
      n.parentElement.childElementCount === 1
    ) {
      n = n.parentElement;
    }
    return n;
  }

  /** The `[data-anchor]` element of a fresh render root (the root itself for a leaf
   *  block, its descendant for a wrapper-shaped render like a table's align div). */
  private static anchorElOf(root: HTMLElement): HTMLElement | null {
    return root.hasAttribute("data-anchor")
      ? root
      : root.querySelector<HTMLElement>("[data-anchor]");
  }

  /** Insert/remove/swap body unit nodes per the diff. Returns `true` on success or a
   *  bail-reason string (parent ambiguity, order violation, wrapper semantics) — the
   *  session is already correct, so bailing just means a full repaint. */
  private applyBodyDiff(
    oldNodes: HTMLElement[],
    units: RenderUnit[],
    diff: UnitDiff,
    fresh: Map<number, HTMLElement>,
  ): true | string {
    // In-place substitutions first: replace at WRAPPER level so a table swaps with its
    // alignment div. A LEAF render replacing a wrapped node would break the wrapper's
    // semantics (border <div> grouping) — that is remount territory.
    const subOldByNew = new Map(diff.substituted.map((s) => [s.newIndex, s.oldIndex]));
    for (const [nj, oi] of subOldByNew) {
      const freshRoot = fresh.get(nj)!;
      const oldWrapper = this.unitWrapperOf(oldNodes[oi]);
      // A render that differs from the live node ONLY in <img> attributes (a host replacing
      // an image's media through the session — the arcade's Doom cartridge does it every
      // frame) patches those attributes on the elements already on screen instead of
      // swapping nodes. Firefox and WebKit paint a freshly inserted <img> as an empty box
      // until its data URI is decoded, so a per-frame swap strobes white between frames;
      // an in-place src change keeps the previous bitmap up until the new one is ready.
      // The live node stays wired, so only its signature stamp needs refreshing. Any
      // other difference (or a border-wrapper change) falls through to the swap below.
      const leaf = freshRoot.hasAttribute("data-anchor");
      // A live field keeps its counted text off the DOM, under a key equal texts share: take the render's the same way,
      // so an unchanged field is no difference.
      freshRoot.querySelectorAll<HTMLElement>("[data-field]").forEach(this.fieldTexts.keep);
      const imagePairs = imageOnlyDelta(leaf ? oldNodes[oi] : oldWrapper, freshRoot);
      if (imagePairs) {
        for (const [live, next] of imagePairs) patchImageAttributes(live, next);
        const sig = units[nj].sig;
        if (sig) oldNodes[oi].setAttribute("data-render-sig", sig);
        continue;
      }
      if (!freshRoot.hasAttribute("data-anchor")) {
        oldWrapper.replaceWith(freshRoot); // wrapper-shaped render (table) ⇄ wrapper
      } else if (oldWrapper === oldNodes[oi]) {
        oldNodes[oi].replaceWith(freshRoot);
      } else if (
        !oldNodes[oi].hasAttribute("data-render-sig") &&
        unidOf(units[nj].id) === oldNodes[oi].getAttribute("data-anchor")
      ) {
        // Same block, leaf render, wrapped slot, and the old node carries NO signature:
        // a sig-less node is one a SINGLE-BLOCK swap placed (mount and reconcile both
        // stamp signatures), and those swaps never change border grouping — every
        // border-changing op forces a full remount. The wrapper is therefore still
        // valid; swap the leaf inside it, exactly as the single-block path itself does
        // for a bordered paragraph. A STAMPED wrapped slot whose content changed stays
        // remount territory — the change could be the border itself.
        oldNodes[oi].replaceWith(freshRoot);
      } else {
        // border-div semantics, remount
        return `leaf render into wrapped slot (unit ${units[nj].id.slice(0, 24)})`;
      }
      this.wireUnit(freshRoot, units[nj]);
    }

    const movedOldByNew = new Map(diff.moved.map((m) => [m.newIndex, m.oldIndex]));
    const movedNew = new Set(diff.moved.map((m) => m.newIndex));
    const movedOld = new Set(diff.moved.map((m) => m.oldIndex));
    const pureAdded = diff.added.filter((j) => !subOldByNew.has(j) && !movedNew.has(j));
    const pureRemoved = diff.removed.filter(
      (i) => !diff.substituted.some((s) => s.oldIndex === i) && !movedOld.has(i),
    );
    // DOMParser roots report isConnected=true because they belong to their detached
    // HTMLDocument. Track only fresh additions actually inserted into the live editor;
    // otherwise a later not-yet-applied sibling looks like a neighbor in another parent.
    const appliedFresh = new Set<number>();
    const nodeAt = (j: number): HTMLElement | null => {
      const oi = diff.keep.get(j);
      if (oi !== undefined) return oldNodes[oi];
      const movedOi = movedOldByNew.get(j);
      if (movedOi !== undefined) return oldNodes[movedOi];
      if (subOldByNew.has(j)) return fresh.get(j)!;
      const f = fresh.get(j);
      return f && appliedFresh.has(j) ? f : null;
    };

    // A block move changes one exact-token unit's slot. Move only that existing
    // wrapper beside its final neighbor; this preserves identity without disturbing
    // unrelated nodes or assuming every rendered unit shares one DOM parent. Before the
    // insertions, which find their place by neighbors that may be moved ones.
    for (const { newIndex } of [...diff.moved].sort((a, b) => a.newIndex - b.newIndex)) {
      const moving = nodeAt(newIndex);
      if (!moving?.isConnected) return "move source is not connected";
      const movingW = this.unitWrapperOf(moving);
      let prevW: HTMLElement | null = null;
      for (let k = newIndex - 1; k >= 0 && !prevW; k--) {
        const n = nodeAt(k);
        if (n?.isConnected) prevW = this.unitWrapperOf(n);
      }
      let nextW: HTMLElement | null = null;
      for (let k = newIndex + 1; k < units.length && !nextW; k++) {
        const n = nodeAt(k);
        if (n?.isConnected) nextW = this.unitWrapperOf(n);
      }
      if (prevW && prevW !== movingW && prevW.parentElement === movingW.parentElement) {
        prevW.after(movingW);
      } else if (nextW && nextW !== movingW && nextW.parentElement === movingW.parentElement) {
        nextW.before(movingW);
      } else {
        return "move neighbors in different parents";
      }
    }

    // Preserve the established incremental insertion path: body render output may
    // legitimately use several wrapper parents (for example border groups), so it is
    // not valid to normalize the whole body against one common parent.
    for (const j of pureAdded) {
      const el = fresh.get(j)!;
      let prev: HTMLElement | null = null;
      for (let k = j - 1; k >= 0 && !prev; k--) prev = nodeAt(k);
      let next: HTMLElement | null = null;
      for (let k = j + 1; k < units.length && !next; k++) next = nodeAt(k);
      const prevW = prev ? this.unitWrapperOf(prev) : null;
      const nextW = next ? this.unitWrapperOf(next) : null;
      if (prevW && nextW && prevW.parentElement !== nextW.parentElement)
        return "insert neighbors in different parents";
      if (prevW) prevW.after(el);
      else if (nextW) nextW.before(el);
      else return "insert with no anchored neighbor";
      appliedFresh.add(j);
      this.wireUnit(el, units[j]);
    }

    // Pure removals take their now-empty generated wrappers with them. Exact-token
    // move sources remain live even though the LCS also reports them as removed.
    for (const i of pureRemoved) {
      this.unitWrapperOf(oldNodes[i]).remove();
    }
    return true;
  }

  /** Wire a freshly rendered unit root (and its nested blocks) and stamp the unit's
   *  content signature on its `[data-anchor]` element — the element the next
   *  reconcile's DOM walk reads tokens from. */
  private wireUnit(root: HTMLElement, unit: RenderUnit): void {
    const anchorEl = DocxEditor.anchorElOf(root);
    if (anchorEl && unit.sig) anchorEl.setAttribute("data-render-sig", unit.sig);
    if (anchorEl) this.wireBlock(anchorEl);
    root.querySelectorAll<HTMLElement>("[data-anchor]").forEach((b) => this.wireBlock(b));
  }

  /** Old-sequence diff state for one notes section. `null` requests remount when an
   *  existing list is not stampable; an absent list is the valid first-note case. */
  private notesDiff(
    sectionClass: "footnotes" | "endnotes",
    units: RenderUnit[],
  ): { lis: HTMLElement[]; diff: UnitDiff } | null {
    const ol = this.editRoot.querySelector<HTMLElement>(`section.${sectionClass} > ol`);
    const lis = ol ? (Array.from(ol.children).filter((c) => c.tagName === "LI") as HTMLElement[]) : [];
    if (units.length === 0 && lis.length === 0) return { lis, diff: diffUnits([], []) };
    // Full render omits empty note sections. Treat the first note as an insertion into
    // an empty list; applyNotesDiff creates the converter-equivalent section + list.
    if (!ol) return { lis, diff: diffUnits([], units) };
    const tokens: string[] = [];
    for (const li of lis) {
      const unid = li.getAttribute("data-note-anchor");
      if (!unid) return null; // unstamped DOM (older mount) — remount restamps
      const sig = li.getAttribute("data-render-sig");
      tokens.push(sig ? `${unid}|${sig}` : unid);
    }
    return { lis, diff: diffUnits(tokens, units) };
  }

  /** Apply a notes-section diff: rebuild the `<ol>`'s li list, preserving kept nodes. */
  private applyNotesDiff(
    sectionClass: "footnotes" | "endnotes",
    units: RenderUnit[],
    state: { lis: HTMLElement[]; diff: UnitDiff },
    rendered: Record<string, string | null>,
  ): void {
    if (state.diff.added.length === 0 && state.diff.removed.length === 0) return;
    // Removing the LAST note removes the whole section — a full render emits no
    // section for a document without notes, and equivalence with remount is the pin.
    if (units.length === 0) {
      this.editRoot.querySelector(`section.${sectionClass}`)?.remove();
      return;
    }
    let section = this.editRoot.querySelector<HTMLElement>(`:scope > section.${sectionClass}`);
    let ol = section?.querySelector<HTMLOListElement>(`:scope > ol`) ?? null;
    if (!ol) {
      if (!section) {
        section = document.createElement("section");
        section.className = sectionClass;
        const following = sectionClass === "footnotes"
          ? this.editRoot.querySelector<HTMLElement>(`:scope > section.endnotes`)
          : null;
        if (following) following.before(section);
        else this.editRoot.append(section);
      }
      if (!section.querySelector(":scope > hr")) section.prepend(document.createElement("hr"));
      ol = document.createElement("ol");
      section.append(ol);
    }
    const prefix = sectionClass === "footnotes" ? "fn" : "en";
    const nodes: HTMLElement[] = [];
    for (let j = 0; j < units.length; j++) {
      const oi = state.diff.keep.get(j);
      if (oi !== undefined) {
        nodes.push(state.lis[oi]);
        continue;
      }
      nodes.push(this.buildNoteLi(prefix, units[j], rendered[units[j].id]!));
    }
    ol.replaceChildren(...nodes);
  }

  /** Build a notes-section `<li>` for a freshly rendered note — replicating the
   *  converter's chrome (id/value are re-stamped by the renumber pass; the backref
   *  goes inside the last paragraph, matching RenderFootnoteItem). */
  private buildNoteLi(prefix: "fn" | "en", unit: RenderUnit, html: string): HTMLElement {
    const li = document.createElement("li");
    li.setAttribute("data-note-anchor", unidOf(unit.id));
    if (unit.sig) li.setAttribute("data-render-sig", unit.sig);
    li.innerHTML = html;
    const paras = li.querySelectorAll<HTMLElement>(":scope > p");
    const last = paras[paras.length - 1];
    if (last) {
      const backref = document.createElement("a");
      backref.setAttribute("class", `${prefix}-backref`);
      backref.setAttribute("contenteditable", "false");
      // The separator space must live INSIDE the chrome element. As a bare text
      // node in the paragraph it was counted by blockContentText, giving the
      // committed baseline a phantom trailing character the session's flat text
      // does not have — every later span commit then computed offsets one past
      // the session text and died with offset_out_of_range, silently reverting
      // the user's note edit (#583).
      backref.textContent = " ↩";
      last.append(backref);
    }
    li.querySelectorAll<HTMLElement>("[data-anchor]").forEach((b) => this.wireBlock(b));
    return li;
  }

  /**
   * Rewrite position-derived note chrome from the session's citation-ordered note
   * list: the k-th marker in document order IS note k (ids ascend in reference
   * order), so marker sup text, hrefs/ids, li ids/values and backref hrefs are all
   * re-derived positionally. Pure attribute/text patching of generated chrome.
   */
  private renumberNoteChrome(kind: "footnote" | "endnote"): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ListNotes !== "function") return;
    const prefix = kind === "footnote" ? "fn" : "en";
    let notes: Array<{ id: string; defAnchorId: string; ordinal: number }>;
    try {
      notes = JSON.parse(bridge.ListNotes(this.handle, kind === "endnote"));
    } catch {
      return;
    }
    if (!Array.isArray(notes)) return;
    const markers = Array.from(
      this.editRoot.querySelectorAll<HTMLElement>(`a.${kind}-ref`),
    ).filter((a) => !a.closest("section.footnotes, section.endnotes"));
    markers.forEach((a, k) => {
      const n = notes[k];
      if (!n) return;
      a.setAttribute("href", `#${prefix}-${n.id}`);
      a.id = `${prefix}-ref-${n.id}`;
      if (kind === "footnote") a.setAttribute("data-footnote-id", n.id);
      const sup = a.querySelector("sup");
      if (sup) sup.textContent = String(n.ordinal);
    });
    // Match list items by their stamped note anchor, NOT position: the section can
    // hold rendered-but-never-cited notes (Word's continuationNotice) that ListNotes
    // — a citation walk — does not list; positional pairing would relabel them.
    const byUnid = new Map(notes.map((n) => [unidOf(n.defAnchorId), n]));
    const lis = this.editRoot.querySelectorAll<HTMLElement>(`section.${kind}s > ol > li`);
    lis.forEach((li) => {
      const unid = li.getAttribute("data-note-anchor");
      const n = unid ? byUnid.get(unid) : undefined;
      if (!n) return;
      li.id = `${prefix}-${n.id}`;
      li.setAttribute("value", String(n.ordinal));
      li.querySelectorAll<HTMLElement>(`a.${prefix}-backref`).forEach((b) =>
        b.setAttribute("href", `#${prefix}-ref-${n.id}`),
      );
    });
  }

  /** After an incremental block swap, stale marker chrome in the swapped node (the
   *  throwaway render numbers citations from 1) is repaired in place. */
  private maybeRenumberNotes(fresh: HTMLElement): void {
    if (fresh.querySelector("a.footnote-ref")) this.renumberNoteChrome("footnote");
    if (fresh.querySelector("a.endnote-ref")) this.renumberNoteChrome("endnote");
  }

  /**
   * A block's text was committed: the render signatures of the block and of every container around it (a table, a
   * note) describe the content BEFORE the edit. Undo gives the session that content back, so the repaint's diff would
   * match them and leave the edit on screen: undoing a table cell's typing changed nothing on the page. Without a
   * signature a unit reads as changed and is rendered again. A container split across pages has a piece on each, each
   * with the signature: all of them lose it.
   */
  private dropStaleSignatures(el: HTMLElement): void {
    el.removeAttribute("data-render-sig");
    for (let box = el.parentElement; box && box !== this.editRoot; box = box.parentElement) {
      if (!box.hasAttribute("data-render-sig")) continue;
      box.removeAttribute("data-render-sig");
      // (a body table's id is data-anchor; a note's, data-note-anchor)
      const key = box.hasAttribute("data-anchor") ? "data-anchor" : box.hasAttribute("data-note-anchor") ? "data-note-anchor" : null;
      if (!key) continue;
      for (const piece of Array.from(this.editRoot.querySelectorAll(`[${key}="${CSS.escape(box.getAttribute(key)!)}"][data-render-sig]`)))
        piece.removeAttribute("data-render-sig");
    }
  }

  /** Stamp the DOM state the reconciler diffs against: container signatures on body
   *  tables and `data-note-anchor` + signature on notes-section items. Called after
   *  every full mount; reconcile stamps its own insertions. */
  private stampPlanState(): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ListBlocks !== "function") return;
    try {
      const plan = JSON.parse(this.renderPlanJson()) as RenderPlan & { error?: string };
      if (plan.error) return;
      // Positional pairing: a fresh full mount renders exactly the plan's units in
      // order (verified invariant). On any mismatch, leave unstamped — an unstamped
      // unit just diffs as changed and re-renders once.
      const nodes = this.bodyUnitNodes();
      if (nodes.length === plan.body.length) {
        nodes.forEach((el, k) => {
          if (plan.body[k].sig && el.getAttribute("data-anchor") === unidOf(plan.body[k].id))
            el.setAttribute("data-render-sig", plan.body[k].sig!);
        });
      }
      const stampNotes = (sectionClass: string, units: RenderUnit[]): void => {
        const lis = this.editRoot.querySelectorAll<HTMLElement>(`section.${sectionClass} > ol > li`);
        if (lis.length !== units.length) return; // inconsistent — leave unstamped (reconcile will remount)
        lis.forEach((li, k) => {
          li.setAttribute("data-note-anchor", unidOf(units[k].id));
          if (units[k].sig) li.setAttribute("data-render-sig", units[k].sig!);
        });
      };
      stampNotes("footnotes", plan.footnotes);
      stampNotes("endnotes", plan.endnotes);
    } catch {
      /* stamping is best-effort; unstamped DOM just falls back to remount */
    }
  }

  /**
   * Full re-render from current session state (after undo/redo, and after list edits where
   * single-block rendering can't compute numbering). Optionally focus the editable block at
   * `focusIndex` (caret at start, or end if `caretAtEnd`) — addressed by index because a
   * block's content-hashed unid changes across the save/reproject a remount performs.
   */
  private remount(focusIndex = -1, caretAtEnd = false): void {
    this.teardownBlockDrag();
    this.refreshAnchorMap();
    const fullHtml = this.renderFullHtml();
    this.activeBlock = null;
    if (this.options.paginated) this.mountPaginated(fullHtml);
    else this.mountHtml(fullHtml);
    if (focusIndex >= 0) {
      const blocks = this.editableList();
      const target = blocks[Math.min(focusIndex, blocks.length - 1)];
      if (target) {
        this.activeBlock = target;
        placeCaretAtOffset(target, caretAtEnd ? (target.textContent ?? "").length : 0);
      }
    }
    // A remount rebuilds the body from the live session; re-resolve the section so undo/redo of a
    // section-affecting edit (or a pagination toggle) leaves the bands describing the right one.
    this.syncRegionToBody(this.activeBlock ?? undefined);
    this.setupBlockDrag();
    this.gutter?.schedule();
  }

  /** Re-append the gutter after a mount emptied the container (mounts replace `innerHTML`). */
  private readoptGutter(): void {
    this.gutter?.reattach();
  }
}

const commentGutterStyledDocuments = new WeakSet<Document>();
function ensureCommentGutterStyles(doc: Document): void {
  if (commentGutterStyledDocuments.has(doc)) return;
  commentGutterStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusCommentGutter = "true";
  style.textContent = COMMENT_GUTTER_CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}
