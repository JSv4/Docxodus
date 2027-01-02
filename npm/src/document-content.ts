// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/**
 * Document content described as data, for `createDocx`, `DocxSession.insertContent` and
 * `DocxSession.appendContent`. The engine reads the same model on every surface; this module is its
 * TypeScript types and the one conversion JavaScript needs (bytes to base64).
 */

import { bytesToBase64 } from "./base64.js";
import type {
  CrossReferenceOptions,
  FloatingImageLayout,
  FormatOp,
  ImagePlacement,
  ListFormat,
  ListLevelSpec,
  NumberFormat,
  PageNumberField,
  PageNumberingOp,
  PageSetupOp,
  ParagraphBorderEdge,
  ParagraphFormatOp,
  TableOfContentsOptions,
} from "./types.js";

type Alignment = NonNullable<ParagraphFormatOp["alignment"]>;

/**
 * Document content: a markdown string, one block, or an array of either.
 *
 * Markdown takes `#` headings, paragraphs, `-` and `1.` lists (two spaces of indent nest), `>` quotes,
 * fenced code, pipe tables, `---` rules, bold, italic, strike, code and links.
 */
export type DocumentContent = string | ContentBlock | readonly (string | ContentBlock)[];

/** One block. Formatting fields sit beside a heading's or paragraph's own: `{ type: "paragraph", text:
 *  "Confidential", alignment: "center", bold: true }`. Measurements are twips (1440 = 1 inch) unless a
 *  name says otherwise. */
export type ContentBlock =
  | HeadingBlock
  | ParagraphBlock
  | ListBlock
  | TableBlock
  | ImageBlock
  | TableOfContentsBlock
  | SectionBlock
  /** What follows starts a new page. */
  | { type: "pageBreak" }
  /** A line across the page; by default a single 1.5pt one. */
  | ({ type: "horizontalRule" } & ParagraphBorderEdge)
  /** Markdown, as a plain string is. */
  | { type: "markdown"; text: string };

/** A paragraph's text: inline markdown, or an array mixing it with typed items. */
export type TextContent = string | TextItem | readonly (string | TextItem)[];

export type TextItem =
  | TextRun
  /** A page number, recomputed by Word on every page. */
  | ({ type: "pageNumber"; field?: PageNumberField; format?: NumberFormat } & FormatOp)
  /** A footnote or endnote cited here, with its markdown text. Body content only. */
  | { type: "footnote"; text: string; endnote?: boolean }
  /** A reference to a bookmark that Word keeps current: its text, or its paragraph's number or page. */
  | ({ type: "crossReference"; bookmark: string } & CrossReferenceOptions)
  | InlineImage;

/** Literal text (no markdown is read in it) with character formatting. */
export interface TextRun extends FormatOp {
  type?: "text";
  text: string;
  /** Makes the text a link: an address, or `#name` for a bookmark. */
  link?: string;
}

/** A picture. Without a size it has its natural one, but no wider than the text. */
export interface InlineImage {
  type: "image";
  /** The picture's bytes (PNG, JPEG, GIF, BMP, TIFF or WebP), or those bytes as base64. */
  image: Uint8Array | string;
  widthPoints?: number;
  heightPoints?: number;
  preserveAspect?: boolean;
  altText?: string;
  title?: string;
  placement?: ImagePlacement;
  floatingLayout?: FloatingImageLayout;
}

export interface ImageBlock extends InlineImage {
  alignment?: Alignment;
}

interface TextBlockBase extends ParagraphFormatOp, FormatOp {
  /** A bookmark to put around the text, for a `[link](#name)` or a `crossReference`. */
  bookmark?: string;
}

/** A heading in the document's `Heading1`-`Heading9` style. */
export interface HeadingBlock extends TextBlockBase {
  type: "heading";
  text: TextContent;
  /** 1 (the top, and the default) to 9. */
  level?: number;
}

export interface ParagraphBlock extends TextBlockBase {
  type: "paragraph";
  text?: TextContent;
  /** A style the document defines, or a Word built-in such as `Title`, `Subtitle` or `Quote`. */
  styleId?: string;
}

/** A bulleted or numbered list with native Word numbering. */
export interface ListBlock {
  type: "list";
  items: readonly (string | ListBlockItem)[];
  /** Default `"bullet"`. Nested items use it too unless `itemsFormat` or `levels` says otherwise. */
  format?: ListFormat;
  /** The first item's number. Default 1. */
  start?: number;
  /** Go on from the nearest list of the same kind before this one. */
  continuePrevious?: boolean;
  /** Multilevel numbering from the top level down: `[{ text: "%1." }, { text: "%1.%2" }]`. */
  levels?: readonly NumberingLevel[];
}

export interface ListBlockItem {
  text: TextContent;
  /** Items one level down. */
  items?: readonly (string | ListBlockItem)[];
  /** The number format of `items`, when it is not the parent's. */
  itemsFormat?: ListFormat;
  bookmark?: string;
}

/** A numbering level; without a `level` it is the one after the level before it in the array. */
export type NumberingLevel = Omit<ListLevelSpec, "level"> & { level?: number };

/** A table, row by row. Every row fills the same number of columns, counting spans. */
export interface TableBlock {
  type: "table";
  rows: readonly (readonly (string | number | null | TableBlockCell)[])[];
  /** How many leading rows are header rows: bold, shaded, and repeated on each page. Default 0. */
  headerRows?: number;
  /** One width in twips per column. Default equal columns over the text width. */
  columnWidths?: readonly number[];
  columnAlignments?: readonly (Alignment | null)[];
  /** A table style the document defines. Default Word's `TableGrid`. */
  styleId?: string;
  /** A layout table with no borders, such as a two-column signature block. */
  borderless?: boolean;
}

export interface TableBlockCell {
  content?: DocumentContent;
  colSpan?: number;
  rowSpan?: number;
  /** Background, hex RRGGBB. */
  fill?: string;
  alignment?: Alignment;
  verticalAlignment?: "top" | "center" | "bottom";
}

/** A table of contents over the document's headings. */
export interface TableOfContentsBlock extends TableOfContentsOptions {
  type: "tableOfContents";
}

/** The layout of a section. In a header or footer, `{page}` and `{pages}` in markdown text are the page
 *  number and the page count, and a tab moves to the centre and then the right edge. */
export interface SectionOptions {
  page?: PageSetupOp;
  pageNumbering?: PageNumberingOp;
  header?: DocumentContent;
  footer?: DocumentContent;
  /** The first page's header, when it differs; `[]` makes it blank. */
  firstPageHeader?: DocumentContent;
  firstPageFooter?: DocumentContent;
  evenPageHeader?: DocumentContent;
  evenPageFooter?: DocumentContent;
}

/** Ends the section before it and starts a new one. What it leaves out carries over. Only content at the
 *  end of the document can hold one. */
export interface SectionBlock extends SectionOptions {
  type: "section";
  /** Where the section starts. Default `"nextPage"`. */
  start?: "nextPage" | "continuous" | "evenPage" | "oddPage";
}

/** A style to define, or a Word built-in one to change. */
export interface StyleDefinition extends ParagraphFormatOp, FormatOp {
  name?: string;
  basedOn?: string;
  next?: string;
  /** A character style, for `runStyle`, rather than a paragraph one. */
  character?: boolean;
}

/** Options for `createDocx`, with the layout of the first section. */
export interface CreateDocxOptions extends SectionOptions {
  /** Document properties. They are not printed in the document. */
  title?: string;
  subject?: string;
  author?: string;
  keywords?: string;
  description?: string;
  /** The body font. Default Calibri. */
  fontFamily?: string;
  /** The body size in points. Default 11. */
  fontSizePts?: number;
  /** Styles by id. A Word built-in's id (`Normal`, `Heading1`, `Title`, ...) changes its look; any other
   *  defines a style for a paragraph's `styleId`. */
  styles?: Readonly<Record<string, StyleDefinition>>;
  /** Automatic heading numbers, from `Heading1` down: `[{ text: "%1." }, { text: "%1.%2" }]`. */
  headingNumbering?: readonly NumberingLevel[];
}

/** Content or options in the engine's JSON form; "" for none. */
export function contentJson(value: DocumentContent | CreateDocxOptions | undefined): string {
  if (value === undefined) return "";
  // (read from the holder, not the argument: a Node Buffer has already turned itself into an object there)
  return JSON.stringify(value, function (this: Record<string, unknown>, key: string, item: unknown) {
    const raw = this[key];
    return raw instanceof Uint8Array ? bytesToBase64(raw) : item;
  });
}
