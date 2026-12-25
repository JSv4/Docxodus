// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
#if !WASM_BUILD
using SkiaSharp;
#endif
using System.Globalization;
using System.Linq;
using System.Text;
using Docxodus.Internal;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

// 200e lrm - LTR
// 200f rlm - RTL

// todo need to set the HTTP "Content-Language" header, for instance:
// Content-Language: en-US
// Content-Language: fr-FR

namespace Docxodus
{
    /// <summary>
    /// Specifies how comments are rendered in the HTML output.
    /// </summary>
    public enum CommentRenderMode
    {
        /// <summary>
        /// Comments are rendered as a section at the end of the document
        /// with bidirectional links to/from commented text (default).
        /// </summary>
        EndnoteStyle,

        /// <summary>
        /// Comments are rendered inline as data attributes on the highlighted text.
        /// Uses title attribute for tooltip display.
        /// </summary>
        Inline,

        /// <summary>
        /// Comments are rendered in a margin area using CSS positioning.
        /// Best for print-style layouts.
        /// </summary>
        Margin
    }

    /// <summary>
    /// Specifies how pagination is rendered in the HTML output.
    /// </summary>
    public enum PaginationMode
    {
        /// <summary>
        /// No pagination - content flows continuously (default, current behavior).
        /// </summary>
        None,

        /// <summary>
        /// Paginated view - outputs page containers with document dimensions
        /// and content with data attributes for client-side pagination.
        /// Creates a PDF.js-style page preview experience.
        /// </summary>
        Paginated
    }

    /// <summary>
    /// How rendered tracked changes look (issue #851). Only consulted when tracked changes are rendered.
    /// </summary>
    public enum RevisionPresentation
    {
        /// <summary>
        /// Docxodus's own review style (default): insertions green and deletions red, each with a
        /// light fill, moves in purple, a pilcrow for a deleted paragraph mark, and a change bar
        /// beside each paragraph whose mark or properties changed.
        /// </summary>
        Docxodus,

        /// <summary>
        /// Close to what Word prints with All Markup: each author's revisions in that author's
        /// colour, underlined when inserted and struck through when deleted, with no fills and no
        /// pilcrows; moves in green with double underline and double strikethrough; and one change
        /// bar in the left margin beside every paragraph that holds a revision.
        /// </summary>
        Word,
    }

    /// <summary>
    /// Specifies types of content that cannot be fully converted to HTML.
    /// </summary>
    public enum UnsupportedContentType
    {
        /// <summary>Windows Metafile image format (legacy vector graphics)</summary>
        WmfImage,
        /// <summary>Enhanced Metafile image format (legacy vector graphics)</summary>
        EmfImage,
        /// <summary>SVG image format (not yet supported)</summary>
        SvgImage,
        /// <summary>Office Math Markup Language equations</summary>
        MathEquation,
        /// <summary>Form field elements (checkboxes, text inputs, dropdowns)</summary>
        FormField,
        /// <summary>Ruby annotations for East Asian text</summary>
        RubyAnnotation,
        /// <summary>Embedded OLE objects</summary>
        OleObject,
        /// <summary>Other unsupported content</summary>
        Other
    }

    public partial class WmlDocument
    {
        [SuppressMessage("ReSharper", "UnusedMember.Global")]
        public XElement ConvertToHtml(WmlToHtmlConverterSettings htmlConverterSettings)
        {
            return WmlToHtmlConverter.ConvertToHtml(this, htmlConverterSettings);
        }

        [SuppressMessage("ReSharper", "UnusedMember.Global")]
        public XElement ConvertToHtml(HtmlConverterSettings htmlConverterSettings)
        {
            WmlToHtmlConverterSettings settings = new WmlToHtmlConverterSettings(htmlConverterSettings);
            return WmlToHtmlConverter.ConvertToHtml(this, settings);
        }
    }

    [SuppressMessage("ReSharper", "FieldCanBeMadeReadOnly.Global")]
    public class WmlToHtmlConverterSettings
    {
        public string PageTitle;
        public string CssClassPrefix;
        public bool FabricateCssClasses;
        public string GeneralCss;
        public string AdditionalCss;
        public bool RestrictToSupportedLanguages;
        public bool RestrictToSupportedNumberingFormats;
        public Dictionary<string, Func<string, int, string?, string?>> ListItemImplementations;
        public Func<ImageInfo, XElement?>? ImageHandler;

        /// <summary>
        /// If true, render tracked changes visually in HTML output.
        /// If false (default), accept all revisions before conversion.
        /// </summary>
        public bool RenderTrackedChanges;

        /// <summary>Show formatting revision annotations, retaining current formatting either way.</summary>
        public bool ShowFormattingChanges = true;

        /// <summary>Show text and structural revision markup; false displays current text without accepting source revisions.</summary>
        public bool ShowInsertionsAndDeletions = true;

        internal bool ShowTextRevisionMarkup => RenderTrackedChanges && ShowInsertionsAndDeletions;
        internal bool ShowDeletedRevisionContent => ShowTextRevisionMarkup && ShowDeletedContent;

        /// <summary>
        /// CSS class prefix for revision elements (default: "rev-")
        /// </summary>
        public string RevisionCssClassPrefix;

        /// <summary>
        /// If true, include revision metadata (author, date) as data attributes
        /// </summary>
        public bool IncludeRevisionMetadata;

        /// <summary>
        /// If true, show deleted content with strikethrough (default: true)
        /// If false, hide deleted content entirely
        /// </summary>
        public bool ShowDeletedContent;

        /// <summary>
        /// Custom colors for different authors (author name -> CSS color)
        /// </summary>
        public Dictionary<string, string>? AuthorColors;

        /// <summary>
        /// How rendered tracked changes look (default <see cref="Docxodus.RevisionPresentation.Docxodus"/>).
        /// With <see cref="Docxodus.RevisionPresentation.Word"/>, <see cref="AuthorColors"/> overrides the
        /// colour an author would otherwise take from the built-in author palette.
        /// </summary>
        public RevisionPresentation RevisionPresentation;

        /// <summary>
        /// If true, render move operations as separate from/to (default: true)
        /// If false, render moves as regular delete + insert
        /// </summary>
        public bool RenderMoveOperations;

        /// <summary>
        /// If true, render footnotes and endnotes at the end of the HTML document.
        /// If false (default), footnotes and endnotes are stripped from the output.
        /// </summary>
        public bool RenderFootnotesAndEndnotes;

        /// <summary>
        /// If true, render headers and footers in the HTML document.
        /// If false (default), headers and footers are not rendered.
        /// </summary>
        public bool RenderHeadersAndFooters;

        /// <summary>
        /// In flow output, emit active section header/footer variants in a hidden registry
        /// instead of one visible default pair. Requires RenderHeadersAndFooters; default false.
        /// </summary>
        public bool RenderHeaderFooterRegistry;

        /// <summary>
        /// If true, render comments in HTML output.
        /// If false (default), comments are stripped from the output.
        /// </summary>
        public bool RenderComments;

        /// <summary>
        /// How to render comments in the HTML output (default: EndnoteStyle).
        /// </summary>
        public CommentRenderMode CommentRenderMode;

        /// <summary>
        /// CSS class prefix for comment elements (default: "comment-")
        /// </summary>
        public string CommentCssClassPrefix;

        /// <summary>
        /// If true, include comment metadata (author, date) as data attributes
        /// </summary>
        public bool IncludeCommentMetadata;

        /// <summary>
        /// If true, wrap every PAGE / NUMPAGES field result in a <c>&lt;span data-field="PAGE"&gt;</c>
        /// (plus <c>data-field-format</c> for a <c>\*</c> switch) exactly as paginated rendering does,
        /// regardless of <see cref="RenderPagination"/>. Lets a client that paginates a block render
        /// itself — the browser editor editing a running story inside the page boxes — substitute
        /// each page's real number. Default false: only paginated mode stamps the marker.
        /// </summary>
        public bool StampPageNumberFields;

        /// <summary>
        /// If true, wrap every REF / PAGEREF / NOTEREF field result in a
        /// <c>&lt;span data-field="REF" data-field-target="bookmark"&gt;</c> (plus
        /// <c>data-field-hyperlink="true"</c> for a <c>\h</c> switch), so an editor can treat the
        /// cross-reference as one unit and follow it. Default false: the output is unchanged.
        /// </summary>
        public bool StampReferenceFields;

        /// <summary>
        /// If not None, render document with page containers in PDF.js style.
        /// Default: None (continuous scrolling layout).
        /// </summary>
        public PaginationMode RenderPagination;

        /// <summary>
        /// Scale factor for page rendering in paginated mode (1.0 = 100%).
        /// Default: 1.0
        /// </summary>
        public double PaginationScale;

        /// <summary>
        /// CSS class prefix for pagination elements.
        /// Default: "page-"
        /// </summary>
        public string PaginationCssClassPrefix;

        /// <summary>
        /// If true, render custom annotations as highlights in HTML output.
        /// Default: false
        /// </summary>
        public bool RenderAnnotations;

        /// <summary>
        /// CSS class prefix for annotation elements.
        /// Default: "annot-"
        /// </summary>
        public string AnnotationCssClassPrefix;

        /// <summary>
        /// How to display annotation labels.
        /// Default: Above
        /// </summary>
        public AnnotationLabelMode AnnotationLabelMode;

        /// <summary>
        /// If true, include annotation metadata as data attributes.
        /// Default: true
        /// </summary>
        public bool IncludeAnnotationMetadata;

        /// <summary>
        /// If true, render placeholders for unsupported content (images, math, forms, etc.)
        /// instead of silently dropping them.
        /// Default: false (backward compatible - unsupported content is dropped)
        /// </summary>
        public bool RenderUnsupportedContentPlaceholders;

        /// <summary>
        /// CSS class prefix for unsupported content placeholders.
        /// Default: "unsupported-"
        /// </summary>
        public string UnsupportedContentCssClassPrefix;

        /// <summary>
        /// If true, include metadata about unsupported content as data attributes.
        /// Default: true
        /// </summary>
        public bool IncludeUnsupportedContentMetadata;

        /// <summary>
        /// Override the document's default language for the HTML lang attribute.
        /// If null (default), the language is extracted from document settings
        /// (w:themeFontLang or default paragraph style).
        /// Examples: "en-US", "fr-FR", "de-DE", "ja-JP"
        /// </summary>
        public string? DocumentLanguage;

        /// <summary>
        /// If true, resolve theme colors from document theme to actual color values.
        /// Theme colors like "accent1", "dk1" will be converted to their RGB equivalents.
        /// Tint and shade modifiers are also applied. Default: true
        /// </summary>
        public bool ResolveThemeColors;

        /// <summary>
        /// If true, generate @page CSS rule with document page dimensions and margins.
        /// Useful for print stylesheets and PDF generation. Default: false
        /// </summary>
        public bool GeneratePageCss;

        /// <summary>
        /// When true, stamp block-level HTML elements (p, h1-h6, li, table) with a
        /// <c>data-anchor</c> attribute carrying the source element's PtOpenXml:Unid.
        /// Enables client-side addressing of blocks (editor incremental re-render).
        /// Source elements must already carry Unids. Default: false.
        /// </summary>
        public bool StampAnchors;

        /// <summary>
        /// When true, emit Word lists as HTML lists (issue #895): adjacent list paragraphs of one
        /// list become an <c>&lt;ol&gt;</c> (numbered) or <c>&lt;ul&gt;</c> (bulleted) of
        /// <c>&lt;li&gt;</c>, and a deeper level nests inside the preceding item. CSS draws the
        /// marker (<c>list-style-type</c>, with <c>start</c>/<c>value</c> for restarts) only where it
        /// reproduces Word's marker text exactly and the marker hangs in the item's hanging indent;
        /// any other list keeps its generated marker spans under <c>list-style-type: none</c>.
        /// Ignored by paginated output, which measures paragraphs. Default: false.
        /// </summary>
        public bool SemanticLists;

        /// <summary>
        /// With SemanticLists, use CSS disc/circle/square markers for familiar bullet shapes,
        /// including Symbol bullets and Courier New "o", even when marker formatting differs.
        /// Marker font, size, colour and line-box metrics may change. Numbered lists, custom
        /// glyphs and checkboxes retain their markers. Ignored by pagination; default false.
        /// </summary>
        public bool NormalizeBulletMarkers;

        /// <summary>
        /// Optional canonical anchor identity provider used alongside <see cref="StampAnchors"/>.
        /// The legacy <c>data-anchor</c> value is intentionally the bare Unid for editor
        /// compatibility; this provider stamps the collision-safe full
        /// <c>kind:scope:unid</c> value as <c>data-source-anchor-id</c> for pagination/PageMap.
        /// </summary>
        internal Func<XElement, string?>? SourceAnchorIdentityProvider;

        // Selected image alternatives suppress their own textbox story. Keep this decision on
        // the source side so completeness never has to infer it from surviving HTML.
        internal HashSet<XElement> ImageRepresentations = new HashSet<XElement>();

        /// <summary>Build <see cref="SourceAnchorIdentityProvider"/> from the converter's
        /// post-simplification trees immediately before the HTML transform. This timing matters:
        /// MarkupSimplifier and FormattingAssembler replace part roots, invalidating any earlier
        /// XElement-reference map.</summary>
        internal bool StampCanonicalSourceAnchors;

        /// <summary>
        /// Skip MarkupSimplifier's pass over the style-definition parts (styles + stylesWithEffects).
        /// That pass only strips rendering-irrelevant metadata (rsids; styles carry no body runs /
        /// bookmarks / proof errors to remove or merge), so it cannot change the resolved formatting
        /// or the emitted HTML — but on a large style gallery (e.g. python-docx's ~160-style template)
        /// it is the dominant cost of a single-block render (~70ms of ~73ms). The incremental
        /// per-block render (<see cref="Internal.HtmlConversionOps.RenderBlockHtml"/>) sets this so a
        /// keystroke commit doesn't re-walk the whole 400KB+ styles part every time. Internal-only;
        /// the full-document render leaves it false, so its output is unchanged. Default: false.
        /// </summary>
        internal bool SkipFormattingPartsSimplification;

        /// <summary>
        /// This conversion covers a FRAGMENT of the package rather than the whole document —
        /// the incremental block render (<see cref="Internal.HtmlConversionOps"/>) builds a shell
        /// whose body holds only the cloned blocks the caller asked for.
        ///
        /// <para>A cross-reference that leaves the fragment is expected there, not broken: a citing
        /// paragraph rendered on its own legitimately links to a note definition that is simply not
        /// in this output. Completeness checks over the finished tree — <see
        /// cref="WmlToHtmlConverter.RemoveUnresolvableNoteLinks"/> — are therefore skipped, because on a fragment they
        /// would strip navigation the surrounding document does resolve. Internal-only; the
        /// full-document render leaves it false. Default: false.</para>
        /// </summary>
        internal bool RendersDocumentFragment;

        public WmlToHtmlConverterSettings()
        {
            PageTitle = "";
            CssClassPrefix = "pt-";
            FabricateCssClasses = true;
            GeneralCss = "";
            AdditionalCss = "";
            RestrictToSupportedLanguages = false;
            RestrictToSupportedNumberingFormats = false;
            ListItemImplementations = ListItemRetrieverSettings.DefaultListItemTextImplementations;
            RenderTrackedChanges = false;
            RevisionCssClassPrefix = "rev-";
            IncludeRevisionMetadata = true;
            ShowDeletedContent = true;
            RenderMoveOperations = true;
            RenderFootnotesAndEndnotes = false;
            RenderHeadersAndFooters = false;
            RenderComments = false;
            CommentRenderMode = CommentRenderMode.EndnoteStyle;
            CommentCssClassPrefix = "comment-";
            IncludeCommentMetadata = true;
            StampPageNumberFields = false;
            StampReferenceFields = false;
            RenderPagination = PaginationMode.None;
            PaginationScale = 1.0;
            PaginationCssClassPrefix = "page-";
            RenderAnnotations = false;
            AnnotationCssClassPrefix = "annot-";
            AnnotationLabelMode = AnnotationLabelMode.Above;
            IncludeAnnotationMetadata = true;
            RenderUnsupportedContentPlaceholders = false;
            UnsupportedContentCssClassPrefix = "unsupported-";
            IncludeUnsupportedContentMetadata = true;
            DocumentLanguage = null;
            ResolveThemeColors = true;
            GeneratePageCss = false;
            StampAnchors = false;
            SemanticLists = false;
        }

        public WmlToHtmlConverterSettings(HtmlConverterSettings htmlConverterSettings)
        {
            PageTitle = htmlConverterSettings.PageTitle;
            CssClassPrefix = htmlConverterSettings.CssClassPrefix;
            FabricateCssClasses = htmlConverterSettings.FabricateCssClasses;
            GeneralCss = htmlConverterSettings.GeneralCss;
            AdditionalCss = htmlConverterSettings.AdditionalCss;
            RestrictToSupportedLanguages = htmlConverterSettings.RestrictToSupportedLanguages;
            RestrictToSupportedNumberingFormats = htmlConverterSettings.RestrictToSupportedNumberingFormats;
            ListItemImplementations = htmlConverterSettings.ListItemImplementations;
            ImageHandler = htmlConverterSettings.ImageHandler;
            RenderTrackedChanges = htmlConverterSettings.RenderTrackedChanges;
            ShowFormattingChanges = htmlConverterSettings.ShowFormattingChanges;
            ShowInsertionsAndDeletions = htmlConverterSettings.ShowInsertionsAndDeletions;
            RevisionCssClassPrefix = htmlConverterSettings.RevisionCssClassPrefix;
            IncludeRevisionMetadata = htmlConverterSettings.IncludeRevisionMetadata;
            ShowDeletedContent = htmlConverterSettings.ShowDeletedContent;
            AuthorColors = htmlConverterSettings.AuthorColors;
            RevisionPresentation = htmlConverterSettings.RevisionPresentation;
            RenderMoveOperations = htmlConverterSettings.RenderMoveOperations;
            RenderFootnotesAndEndnotes = htmlConverterSettings.RenderFootnotesAndEndnotes;
            RenderHeadersAndFooters = htmlConverterSettings.RenderHeadersAndFooters;
            RenderHeaderFooterRegistry = htmlConverterSettings.RenderHeaderFooterRegistry;
            RenderComments = htmlConverterSettings.RenderComments;
            CommentRenderMode = htmlConverterSettings.CommentRenderMode;
            CommentCssClassPrefix = htmlConverterSettings.CommentCssClassPrefix;
            IncludeCommentMetadata = htmlConverterSettings.IncludeCommentMetadata;
            StampPageNumberFields = htmlConverterSettings.StampPageNumberFields;
            StampReferenceFields = htmlConverterSettings.StampReferenceFields;
            RenderPagination = htmlConverterSettings.RenderPagination;
            PaginationScale = htmlConverterSettings.PaginationScale;
            PaginationCssClassPrefix = htmlConverterSettings.PaginationCssClassPrefix;
            RenderAnnotations = htmlConverterSettings.RenderAnnotations;
            AnnotationCssClassPrefix = htmlConverterSettings.AnnotationCssClassPrefix;
            AnnotationLabelMode = htmlConverterSettings.AnnotationLabelMode;
            IncludeAnnotationMetadata = htmlConverterSettings.IncludeAnnotationMetadata;
            RenderUnsupportedContentPlaceholders = htmlConverterSettings.RenderUnsupportedContentPlaceholders;
            UnsupportedContentCssClassPrefix = htmlConverterSettings.UnsupportedContentCssClassPrefix;
            IncludeUnsupportedContentMetadata = htmlConverterSettings.IncludeUnsupportedContentMetadata;
            DocumentLanguage = htmlConverterSettings.DocumentLanguage;
            ResolveThemeColors = htmlConverterSettings.ResolveThemeColors;
            GeneratePageCss = htmlConverterSettings.GeneratePageCss;
        }
    }

    [SuppressMessage("ReSharper", "FieldCanBeMadeReadOnly.Global")]
    public class HtmlConverterSettings
    {
        public string PageTitle;
        public string CssClassPrefix;
        public bool FabricateCssClasses;
        public string GeneralCss;
        public string AdditionalCss;
        public bool RestrictToSupportedLanguages;
        public bool RestrictToSupportedNumberingFormats;
        public Dictionary<string, Func<string, int, string?, string?>> ListItemImplementations;
        public Func<ImageInfo, XElement?>? ImageHandler;

        /// <summary>
        /// If true, render tracked changes visually in HTML output.
        /// If false (default), accept all revisions before conversion.
        /// </summary>
        public bool RenderTrackedChanges;

        /// <summary>Show formatting revision annotations, retaining current formatting either way.</summary>
        public bool ShowFormattingChanges = true;

        /// <summary>Show text and structural revision markup; false displays current text without accepting source revisions.</summary>
        public bool ShowInsertionsAndDeletions = true;

        /// <summary>
        /// CSS class prefix for revision elements (default: "rev-")
        /// </summary>
        public string RevisionCssClassPrefix;

        /// <summary>
        /// If true, include revision metadata (author, date) as data attributes
        /// </summary>
        public bool IncludeRevisionMetadata;

        /// <summary>
        /// If true, show deleted content with strikethrough (default: true)
        /// If false, hide deleted content entirely
        /// </summary>
        public bool ShowDeletedContent;

        /// <summary>
        /// Custom colors for different authors (author name -> CSS color)
        /// </summary>
        public Dictionary<string, string>? AuthorColors;

        /// <summary>
        /// How rendered tracked changes look (default <see cref="Docxodus.RevisionPresentation.Docxodus"/>).
        /// With <see cref="Docxodus.RevisionPresentation.Word"/>, <see cref="AuthorColors"/> overrides the
        /// colour an author would otherwise take from the built-in author palette.
        /// </summary>
        public RevisionPresentation RevisionPresentation;

        /// <summary>
        /// If true, render move operations as separate from/to (default: true)
        /// If false, render moves as regular delete + insert
        /// </summary>
        public bool RenderMoveOperations;

        /// <summary>
        /// If true, render footnotes and endnotes at the end of the HTML document.
        /// If false (default), footnotes and endnotes are stripped from the output.
        /// </summary>
        public bool RenderFootnotesAndEndnotes;

        /// <summary>
        /// If true, render headers and footers in the HTML document.
        /// If false (default), headers and footers are not rendered.
        /// </summary>
        public bool RenderHeadersAndFooters;

        /// <summary>
        /// In flow output, emit active section header/footer variants in a hidden registry
        /// instead of one visible default pair. Requires RenderHeadersAndFooters; default false.
        /// </summary>
        public bool RenderHeaderFooterRegistry;

        /// <summary>
        /// If true, render comments in HTML output.
        /// If false (default), comments are stripped from the output.
        /// </summary>
        public bool RenderComments;

        /// <summary>
        /// How to render comments in the HTML output (default: EndnoteStyle).
        /// </summary>
        public CommentRenderMode CommentRenderMode;

        /// <summary>
        /// CSS class prefix for comment elements (default: "comment-")
        /// </summary>
        public string CommentCssClassPrefix;

        /// <summary>
        /// If true, include comment metadata (author, date) as data attributes
        /// </summary>
        public bool IncludeCommentMetadata;

        /// <summary>
        /// If true, wrap every PAGE / NUMPAGES field result in a <c>&lt;span data-field="PAGE"&gt;</c>
        /// (plus <c>data-field-format</c> for a <c>\*</c> switch) exactly as paginated rendering does,
        /// regardless of <see cref="RenderPagination"/>. Lets a client that paginates a block render
        /// itself — the browser editor editing a running story inside the page boxes — substitute
        /// each page's real number. Default false: only paginated mode stamps the marker.
        /// </summary>
        public bool StampPageNumberFields;

        /// <summary>
        /// If true, wrap every REF / PAGEREF / NOTEREF field result in a
        /// <c>&lt;span data-field="REF" data-field-target="bookmark"&gt;</c> (plus
        /// <c>data-field-hyperlink="true"</c> for a <c>\h</c> switch), so an editor can treat the
        /// cross-reference as one unit and follow it. Default false: the output is unchanged.
        /// </summary>
        public bool StampReferenceFields;

        /// <summary>
        /// If not None, render document with page containers in PDF.js style.
        /// Default: None (continuous scrolling layout).
        /// </summary>
        public PaginationMode RenderPagination;

        /// <summary>
        /// Scale factor for page rendering in paginated mode (1.0 = 100%).
        /// Default: 1.0
        /// </summary>
        public double PaginationScale;

        /// <summary>
        /// CSS class prefix for pagination elements.
        /// Default: "page-"
        /// </summary>
        public string PaginationCssClassPrefix;

        /// <summary>
        /// If true, render custom annotations as highlights in HTML output.
        /// Default: false
        /// </summary>
        public bool RenderAnnotations;

        /// <summary>
        /// CSS class prefix for annotation elements.
        /// Default: "annot-"
        /// </summary>
        public string AnnotationCssClassPrefix;

        /// <summary>
        /// How to display annotation labels.
        /// Default: Above
        /// </summary>
        public AnnotationLabelMode AnnotationLabelMode;

        /// <summary>
        /// If true, include annotation metadata as data attributes.
        /// Default: true
        /// </summary>
        public bool IncludeAnnotationMetadata;

        /// <summary>
        /// If true, render placeholders for unsupported content (images, math, forms, etc.)
        /// instead of silently dropping them.
        /// Default: false (backward compatible - unsupported content is dropped)
        /// </summary>
        public bool RenderUnsupportedContentPlaceholders;

        /// <summary>
        /// CSS class prefix for unsupported content placeholders.
        /// Default: "unsupported-"
        /// </summary>
        public string UnsupportedContentCssClassPrefix;

        /// <summary>
        /// If true, include metadata about unsupported content as data attributes.
        /// Default: true
        /// </summary>
        public bool IncludeUnsupportedContentMetadata;

        /// <summary>
        /// Override the document's default language for the HTML lang attribute.
        /// If null (default), the language is extracted from document settings
        /// (w:themeFontLang or default paragraph style).
        /// Examples: "en-US", "fr-FR", "de-DE", "ja-JP"
        /// </summary>
        public string? DocumentLanguage;

        /// <summary>
        /// If true, resolve theme colors from document theme to actual color values.
        /// Theme colors like "accent1", "dk1" will be converted to their RGB equivalents.
        /// Tint and shade modifiers are also applied. Default: true
        /// </summary>
        public bool ResolveThemeColors;

        /// <summary>
        /// If true, generate @page CSS rule with document page dimensions and margins.
        /// Useful for print stylesheets and PDF generation. Default: false
        /// </summary>
        public bool GeneratePageCss;

        public HtmlConverterSettings()
        {
            PageTitle = "";
            CssClassPrefix = "pt-";
            FabricateCssClasses = true;
            GeneralCss = "";
            AdditionalCss = "";
            RestrictToSupportedLanguages = false;
            RestrictToSupportedNumberingFormats = false;
            ListItemImplementations = ListItemRetrieverSettings.DefaultListItemTextImplementations;
            RenderTrackedChanges = false;
            RevisionCssClassPrefix = "rev-";
            IncludeRevisionMetadata = true;
            ShowDeletedContent = true;
            RenderMoveOperations = true;
            RenderFootnotesAndEndnotes = false;
            RenderHeadersAndFooters = false;
            RenderComments = false;
            CommentRenderMode = CommentRenderMode.EndnoteStyle;
            CommentCssClassPrefix = "comment-";
            IncludeCommentMetadata = true;
            StampPageNumberFields = false;
            StampReferenceFields = false;
            RenderPagination = PaginationMode.None;
            PaginationScale = 1.0;
            PaginationCssClassPrefix = "page-";
            RenderAnnotations = false;
            AnnotationCssClassPrefix = "annot-";
            AnnotationLabelMode = AnnotationLabelMode.Above;
            IncludeAnnotationMetadata = true;
            RenderUnsupportedContentPlaceholders = false;
            UnsupportedContentCssClassPrefix = "unsupported-";
            IncludeUnsupportedContentMetadata = true;
            DocumentLanguage = null;
            ResolveThemeColors = true;
            GeneratePageCss = false;
        }
    }

    public static class HtmlConverter
    {
        public static XElement ConvertToHtml(WmlDocument wmlDoc, HtmlConverterSettings htmlConverterSettings)
        {
            WmlToHtmlConverterSettings settings = new WmlToHtmlConverterSettings(htmlConverterSettings);
            return WmlToHtmlConverter.ConvertToHtml(wmlDoc, settings);
        }

        public static XElement ConvertToHtml(WordprocessingDocument wDoc, HtmlConverterSettings htmlConverterSettings)
        {
            WmlToHtmlConverterSettings settings = new WmlToHtmlConverterSettings(htmlConverterSettings);
            return WmlToHtmlConverter.ConvertToHtml(wDoc, settings);
        }
    }

    [SuppressMessage("ReSharper", "NotAccessedField.Global")]
    [SuppressMessage("ReSharper", "UnusedMember.Global")]
    public class ImageInfo
    {
#if !WASM_BUILD
        public SKBitmap? Bitmap;
#endif
        public byte[]? ImageBytes;
        public XAttribute? ImgStyleAttribute;
        public string? ContentType;
        public XElement? DrawingElement;
        public string? AltText;
        internal Docxodus.Internal.EmfImage? InlineVector;

        /// <summary>Creates the image element, retaining generated vector overflow when required.
        /// Use this from image handlers after choosing an embedded or external resource URL.
        /// Generated EMF drawings are inline SVG and do not use <paramref name="source"/>.</summary>
        public XElement CreateHtmlImage(string source)
        {
            var image = InlineVector == null ? new XElement(XhtmlNoNamespace.img, new XAttribute("src", source))
                : new XElement(InlineVector.Drawing);
            if (InlineVector != null) image.AddAnnotation(InlineVector);
            if (ImgStyleAttribute != null) image.Add(new XAttribute(ImgStyleAttribute));
            if (!string.IsNullOrEmpty(AltText))
            {
                if (InlineVector == null) image.SetAttributeValue("alt", AltText);
                else { image.SetAttributeValue("role", "img"); image.SetAttributeValue("aria-label", AltText); }
            }
            return image;
        }

        public const int EmusPerInch = 914400;
        public const int EmusPerCm = 360000;

#if !WASM_BUILD
        /// <summary>
        /// Saves the image to a file using the specified format.
        /// </summary>
        public void SaveImage(string filePath, SKEncodedImageFormat format, int quality = 100)
        {
            if (ImageBytes != null)
            {
                // If we have raw bytes, save them directly for formats that match
                System.IO.File.WriteAllBytes(filePath, ImageBytes);
                return;
            }
            if (Bitmap != null)
            {
                using var image = SKImage.FromBitmap(Bitmap);
                using var data = image.Encode(format, quality);
                using var stream = System.IO.File.OpenWrite(filePath);
                data.SaveTo(stream);
            }
        }
#endif
    }

    /// <summary>
    /// Information about a single comment in the document.
    /// </summary>
    public class CommentInfo
    {
        public int Id { get; set; }
        public string? Author { get; set; }
        public string? Date { get; set; }
        public string? Initials { get; set; }

        /// <summary>
        /// The comment author's number among comment authors, in the order the comments part first
        /// names them: Word colours comment balloons by it (issue #1300).
        /// </summary>
        internal int AuthorNumber { get; set; }

        /// <summary>In the Word presentation, the comment text's font family, which its balloon keeps.</summary>
        internal string? TextFont { get; set; }
        // Always set by the object initializer at the sole construction site (LoadComments);
        // `required` isn't usable here because it can't be less visible than the public class.
        internal XElement SourceElement { get; set; } = null!;
        public List<XElement> ContentParagraphs { get; set; } = new List<XElement>();

        /// <summary>
        /// True when commentsExtended marks this comment resolved (<c>w15:done</c>). False when
        /// the part or the entry is absent — an unannotated comment is an open one.
        /// </summary>
        public bool Resolved { get; set; }

        /// <summary>
        /// The id of the comment this one replies to, resolved from <c>w15:paraIdParent</c> in
        /// commentsExtended; null for a top-level comment (issue #540).
        /// </summary>
        public int? ParentId { get; set; }
    }

    /// <summary>
    /// Tracks comment state during HTML transformation.
    /// </summary>
    /// <remarks>
    /// Comments can be anchored in any story — the body, a header or footer, a footnote or an
    /// endnote — and story markup finds its nearest scoped tracker (issue #1310).
    /// <see cref="ForStory"/> gives each story root a tracker that shares the comment set and
    /// every rendered/referenced record with the body's, but keeps its own open ranges: a range
    /// never crosses a story, so one left unclosed in one story must not highlight another.
    /// </remarks>
    internal class CommentTracker
    {
        public CommentTracker()
        {
        }

        private CommentTracker(CommentTracker shared)
        {
            Comments = shared.Comments;
            ReferencedCommentIds = shared.ReferencedCommentIds;
            RenderedRangeIds = shared.RenderedRangeIds;
            _storyRank = shared._storyRank;
        }

        /// <summary>A tracker for another story's root: the same comments and records, its own open ranges.</summary>
        public CommentTracker ForStory() => new CommentTracker(this);

        /// <summary>
        /// All comments loaded from the document, keyed by ID.
        /// </summary>
        public Dictionary<int, CommentInfo> Comments { get; } = new Dictionary<int, CommentInfo>();

        /// <summary>
        /// IDs of comment ranges that are currently open (between start and end markers).
        /// </summary>
        public HashSet<int> OpenRanges { get; } = new HashSet<int>();

        /// <summary>
        /// IDs of comments that have been referenced in the document, in the order converted.
        /// </summary>
        public List<int> ReferencedCommentIds { get; } = new List<int>();

        /// <summary>
        /// Comment ranges for which at least one visible run was emitted. A valid zero-width
        /// comment has adjacent start/end markers and therefore never reaches ConvertRun while
        /// open; its reference marker becomes the visible presentation anchor instead.
        /// </summary>
        public HashSet<int> RenderedRangeIds { get; } = new HashSet<int>();

        private readonly Dictionary<int, int> _storyRank = new Dictionary<int, int>();

        /// <summary>Record the first reference to a comment, from the story whose root is <paramref name="storyRoot"/>.</summary>
        public void Reference(int id, XElement storyRoot, bool explicitReference = true)
        {
            if (explicitReference && !ReferencedCommentIds.Contains(id)) ReferencedCommentIds.Add(id);
            if (_storyRank.ContainsKey(id))
                return;
            // Stable presentation order: body, headers and footers, footnotes, endnotes.
            _storyRank[id] = storyRoot.Name == W.document ? 0
                : storyRoot.Name == W.hdr || storyRoot.Name == W.ftr ? 1
                : storyRoot.Name == W.footnotes ? 2
                : 3;
        }

        /// <summary>
        /// The comments a comments section or margin column lists: the referenced ones by story,
        /// then in the order converted — so a continuous render, which converts the headers
        /// before the body, lists them as a paginated one does — or, when nothing was referenced,
        /// every comment by id.
        /// </summary>
        public List<CommentInfo> InPresentationOrder() => (ReferencedCommentIds.Any()
            ? ReferencedCommentIds.Concat(_storyRank.Keys.Where(RenderedRangeIds.Contains)).Distinct()
                .Where(Comments.ContainsKey)
                .OrderBy(id => _storyRank[id])
                .Select(id => Comments[id])
            : Comments.Values.OrderBy(c => c.Id)).ToList();
    }

    /// <summary>
    /// Tracks annotation state during HTML transformation.
    /// </summary>
    internal class AnnotationTracker
    {
        /// <summary>
        /// All annotations loaded from the document, keyed by ID.
        /// </summary>
        public Dictionary<string, DocumentAnnotation> Annotations { get; } = new Dictionary<string, DocumentAnnotation>();

        /// <summary>
        /// Maps bookmark names to annotation IDs.
        /// </summary>
        public Dictionary<string, string> BookmarkToAnnotationId { get; } = new Dictionary<string, string>();

        /// <summary>
        /// IDs of annotation ranges that are currently open (between bookmarkStart and bookmarkEnd).
        /// </summary>
        public HashSet<string> OpenRanges { get; } = new HashSet<string>();

        /// <summary>
        /// Tracks whether this is the first segment (paragraph) of an annotation for label positioning.
        /// Key: annotation ID, Value: true if first segment has been rendered.
        /// </summary>
        public HashSet<string> FirstSegmentRendered { get; } = new HashSet<string>();
    }

    /// <summary>
    /// Tracks footnote and endnote numbering for correct sequential display.
    /// XML IDs are reference identifiers, not display numbers. This tracker
    /// maps XML IDs to sequential display numbers based on document order.
    /// </summary>
    internal class FootnoteNumberingTracker
    {
        /// <summary>
        /// Maps footnote XML ID to sequential display number (1, 2, 3...).
        /// </summary>
        public Dictionary<string, int> FootnoteIdToDisplayNumber { get; } = new Dictionary<string, int>();

        /// <summary>
        /// Maps endnote XML ID to sequential display number (1, 2, 3...).
        /// </summary>
        public Dictionary<string, int> EndnoteIdToDisplayNumber { get; } = new Dictionary<string, int>();

        /// <summary>
        /// Footnote XML IDs in document order (for rendering footnotes section).
        /// </summary>
        public List<string> FootnoteIdsInOrder { get; } = new List<string>();

        /// <summary>
        /// Endnote XML IDs in document order (for rendering endnotes section).
        /// </summary>
        public List<string> EndnoteIdsInOrder { get; } = new List<string>();

        /// <summary>
        /// Effective ST_NumberFormat token for footnote markers. Word's default is decimal.
        /// </summary>
        public string FootnoteNumberFormat { get; set; } = "decimal";

        /// <summary>
        /// Effective ST_NumberFormat token for endnote markers. Word's default is lowerRoman
        /// (i, ii, iii…) — endnotes do NOT share the footnotes' decimal default.
        /// </summary>
        public string EndnoteNumberFormat { get; set; } = "lowerRoman";
    }

    /// <summary>
    /// Metadata for a single section in the document (for lazy loading).
    /// All dimension values are in points (1/72 inch).
    /// </summary>
    public class SectionMetadata
    {
        /// <summary>Section index (0-based)</summary>
        public int SectionIndex { get; set; }

        /// <summary>Page width in points</summary>
        public double PageWidthPt { get; set; }

        /// <summary>Page height in points</summary>
        public double PageHeightPt { get; set; }

        /// <summary>Top margin in points</summary>
        public double MarginTopPt { get; set; }

        /// <summary>Right margin in points</summary>
        public double MarginRightPt { get; set; }

        /// <summary>Bottom margin in points</summary>
        public double MarginBottomPt { get; set; }

        /// <summary>Left margin in points</summary>
        public double MarginLeftPt { get; set; }

        /// <summary>Content width (page minus margins) in points</summary>
        public double ContentWidthPt { get; set; }

        /// <summary>Content height (page minus margins) in points</summary>
        public double ContentHeightPt { get; set; }

        /// <summary>Header distance from top in points</summary>
        public double HeaderPt { get; set; }

        /// <summary>Footer distance from bottom in points</summary>
        public double FooterPt { get; set; }

        /// <summary>Number of paragraphs in this section</summary>
        public int ParagraphCount { get; set; }

        /// <summary>Number of tables in this section</summary>
        public int TableCount { get; set; }

        /// <summary>Whether this section has a default header</summary>
        public bool HasHeader { get; set; }

        /// <summary>Whether this section has a default footer</summary>
        public bool HasFooter { get; set; }

        /// <summary>Whether this section has a first page header (titlePg enabled)</summary>
        public bool HasFirstPageHeader { get; set; }

        /// <summary>Whether this section has a first page footer (titlePg enabled)</summary>
        public bool HasFirstPageFooter { get; set; }

        /// <summary>Whether this section has an even page header</summary>
        public bool HasEvenPageHeader { get; set; }

        /// <summary>Whether this section has an even page footer</summary>
        public bool HasEvenPageFooter { get; set; }

        /// <summary>Start paragraph index (0-based, global across document)</summary>
        public int StartParagraphIndex { get; set; }

        /// <summary>End paragraph index (exclusive, global across document)</summary>
        public int EndParagraphIndex { get; set; }

        /// <summary>Start table index (0-based, global across document)</summary>
        public int StartTableIndex { get; set; }

        /// <summary>End table index (exclusive, global across document)</summary>
        public int EndTableIndex { get; set; }
    }

    /// <summary>
    /// Document metadata for lazy loading pagination.
    /// Provides fast access to document structure without full HTML rendering.
    /// </summary>
    public class DocumentMetadata
    {
        /// <summary>List of sections with their metadata</summary>
        public List<SectionMetadata> Sections { get; set; } = new List<SectionMetadata>();

        /// <summary>Total number of paragraphs in the document</summary>
        public int TotalParagraphs { get; set; }

        /// <summary>Total number of tables in the document</summary>
        public int TotalTables { get; set; }

        /// <summary>Whether the document has any footnotes</summary>
        public bool HasFootnotes { get; set; }

        /// <summary>Whether the document has any endnotes</summary>
        public bool HasEndnotes { get; set; }

        /// <summary>Whether the document has tracked changes</summary>
        public bool HasTrackedChanges { get; set; }

        /// <summary>Whether the document has comments</summary>
        public bool HasComments { get; set; }

        /// <summary>Estimated total page count (rough estimate based on content)</summary>
        public int EstimatedPageCount { get; set; }

        /// <summary>Always <c>"heuristic"</c>. Authoritative counts come only from a
        /// browser-materialized PageMap.</summary>
        public string EstimatedPageCountSource { get; set; } = "heuristic";
    }

    public static partial class WmlToHtmlConverter
    {
        /// <summary>
        /// Converts the HTML XElement to a string, removing whitespace between inline elements
        /// to match LibreOffice's output behavior. This prevents HTML formatting from creating
        /// visible spaces between adjacent spans/anchors in the rendered output.
        /// </summary>
        /// <param name="html">The HTML XElement returned by ConvertToHtml</param>
        /// <param name="indent">Whether to format the output with indentation (default: true)</param>
        /// <returns>HTML string with properly handled whitespace</returns>
        public static string ToHtmlString(XElement html, bool indent = true)
        {
            // First serialize with formatting
            var serialized = html.ToXmlString(indent ? SaveOptions.None : SaveOptions.DisableFormatting);

            if (!indent)
                return serialized;

            // Remove whitespace between inline elements within block elements
            // This regex matches: >(whitespace)</tag or >(whitespace)<tag
            // where the whitespace should not render
            serialized = System.Text.RegularExpressions.Regex.Replace(
                serialized,
                @"(</(span|a|b|i|u|s|sub|sup|ins|del)>)\s+(<(span|a|b|i|u|s|sub|sup|ins|del|/h[1-6]|/p|/li|/td|/div)[\s>])",
                "$1$3");

            // Also handle: </tag>(whitespace)<tag at start
            serialized = System.Text.RegularExpressions.Regex.Replace(
                serialized,
                @"(<(h[1-6]|p|li|td|div)[^>]*>)\s+(<(span|a|b|i|u|s|sub|sup|ins|del)[\s>])",
                "$1$3");

            return serialized;
        }

        public static XElement ConvertToHtml(WmlDocument doc, WmlToHtmlConverterSettings htmlConverterSettings)
        {
            using (OpenXmlMemoryStreamDocument streamDoc = new OpenXmlMemoryStreamDocument(doc))
            {
                using (WordprocessingDocument document = streamDoc.GetMeasuredWordprocessingDocument())
                {
                    return ConvertToHtml(document, htmlConverterSettings);
                }
            }
        }

        /// <summary>
        /// The canonical <c>kind:scope:unid</c> identity of every anchorable element of
        /// <paramref name="wordDoc"/> as it stands now, resolved for an element of any later
        /// rewrite of the same trees by the part it lives in and the Unid it carries.
        /// </summary>
        private static Func<XElement, string?> CanonicalSourceIdentity(WordprocessingDocument wordDoc)
        {
            var canonicalIndex = WmlToMarkdownConverter.BuildAnchorIndexOnly(wordDoc,
                new WmlToMarkdownConverterSettings { Scopes = ProjectionScopes.All });
            var byLocation = new Dictionary<(string PartUri, string Unid), string>();
            foreach (var target in canonicalIndex.Values)
                byLocation[(target.PartUri, target.Unid)] = target.Anchor.Id;
            return element =>
            {
                var unid = (string?)element.Attribute(PtOpenXml.Unid);
                var partUri = element.Document?.Root?.Annotation<OpenXmlPart>()?.Uri.ToString();
                return unid != null && partUri != null && byLocation.TryGetValue((partUri, unid), out var id)
                    ? id
                    : null;
            };
        }

        // XML-normalized literal line endings are spaces. Preserve encoded CR and w:br/w:cr.
        // Expand literal tabs before formatting so they use the same calculations as w:tab.
        private static void NormalizeLiteralTextControls(WordprocessingDocument wordDoc)
        {
            foreach (var part in wordDoc.ContentParts())
            {
                var texts = part.GetXDocument().Descendants()
                    .Where(e => (e.Name == W.t || e.Name == W.delText) && e.Value.IndexOfAny(['\t', '\n']) >= 0)
                    .ToList();
                if (texts.Count == 0) continue;
                foreach (var text in texts)
                {
                    var value = text.Value.Replace('\n', ' ');
                    text.ReplaceWith(value.Split('\t').SelectMany((segment, index) => new object?[]
                    {
                        index == 0 ? null : new XElement(W.tab),
                        segment.Length == 0 ? null : new XElement(text.Name, text.Attributes(), segment),
                    }));
                }
                part.PutXDocument();
            }
        }

        private static readonly XName IgnoreFitText = XNamespace.Get("urn:docxodus:rendering") + "ignoreFitText";

        internal static void StampFitTextExclusions(XElement source, XElement clone)
        {
            var insideControl = source.AncestorsAndSelf(W.sdt).Any();
            foreach (var run in clone.DescendantsAndSelf(W.r).Where(r => insideControl || r.Ancestors(W.sdt).Any()))
            {
                var props = run.Element(W.rPr);
                if (props == null) run.AddFirst(props = new XElement(W.rPr));
                // Properties survive run splitting and prevent merging with an
                // otherwise identically formatted fitted neighbor outside the control.
                if (props.Element(IgnoreFitText) == null) props.Add(new XElement(IgnoreFitText));
            }
        }

        private static void StampFitTextGroups(WordprocessingDocument wordDoc)
        {
            var nextId = 0;
            foreach (var part in wordDoc.ContentParts())
            {
                var exclusions = part.GetXDocument().Descendants(IgnoreFitText).ToList();
                var containers = exclusions.Select(e => e.Parent!.Parent!.Parent!).Distinct().ToList();
                foreach (var marker in exclusions)
                {
                    marker.Parent!.Element(W.fitText)?.Remove();
                    marker.Remove();
                }
                // Removing controls should not split ordinary prose. Restore only merges
                // whose assembled properties AND semantic run attributes still agree.
                foreach (var container in containers)
                    WordprocessingMLUtil.CoalesceContainerRuns(container, preserveRunAttributes: true);
            }
            foreach (var part in wordDoc.ContentParts())
            foreach (var paragraph in part.GetXDocument().Descendants(W.p))
            {
                var group = new List<XElement>();
                (int Width, int Id)? previous = null;
                void Finish()
                {
                    // Conflicting target widths do not define one fit region.
                    if (group.Select(r => (int?)r.Element(W.rPr)?.Element(W.fitText)?.Attribute(W.val)).Distinct().Count() > 1)
                    {
                        group.Clear();
                        return;
                    }
                    foreach (var run in group)
                    {
                        run.SetAttributeValue(PtOpenXml.pt + "FitTextGroup", nextId);
                        run.SetAttributeValue(PtOpenXml.pt + "FitTextCount", group.Count);
                    }
                    if (group.Count > 0) nextId++;
                    group.Clear();
                }
                foreach (var element in paragraph.Descendants(W.r).Where(r => r.Ancestors(W.p).First() == paragraph))
                {
                    var props = element.Element(W.rPr);
                    var fit = props?.Element(W.fitText);
                    (int Width, int Id)? current = element.Name == W.r && fit != null
                        && !element.Ancestors(M.oMath).Any()
                        && !GetBoolProp(props!, W.rtl)
                        && !(paragraph.Element(W.pPr) is { } pPr && GetBoolProp(pPr, W.bidi))
                        && int.TryParse((string?)fit.Attribute(W.val), out var width) && width >= 0 && width <= 31680
                        && int.TryParse((string?)fit.Attribute(W.id) ?? "0", out var id) ? (width, id) : null;
                    if (current?.Id != previous?.Id || current == null) Finish();
                    if (current != null) group.Add(element);
                    previous = current;
                }
                Finish();
            }
        }

        private static void AddImpliedFootnoteSeparators(WordprocessingDocument wordDoc)
        {
            var part = wordDoc.MainDocumentPart?.FootnotesPart;
            var root = part?.GetXDocument().Root;
            if (root == null) return;
            var ids = new HashSet<string>(root.Elements(W.footnote)
                .Select(note => (string?)note.Attribute(W.id)).OfType<string>());
            var added = new List<XElement>();
            foreach (var (kind, preferredId, marker) in new[]
            {
                ("separator", -1, W.separator),
                ("continuationSeparator", 0, W.continuationSeparator),
            })
            {
                if (root.Elements(W.footnote).Any(note => (string?)note.Attribute(W.type) == kind)) continue;
                var id = preferredId;
                while (ids.Contains(id.ToString(CultureInfo.InvariantCulture))) id--;
                ids.Add(id.ToString(CultureInfo.InvariantCulture));
                added.Add(new XElement(W.footnote, new XAttribute(W.type, kind), new XAttribute(W.id, id),
                    new XElement(W.p, new XElement(W.r, new XElement(marker)))));
            }
            if (added.Count == 0) return;
            root.AddFirst(added);
            part!.PutXDocument();
        }

        public static XElement ConvertToHtml(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings htmlConverterSettings)
        {
            using var depthScope = Internal.PartDepthGuard.Enter(wordDoc);
            // Some older Word producers store a DrawingML textbox's body in a related XML part
            // instead of the inline w:txbxContent normally expected by wps:txbx. Bring that
            // body into its owning content part before the normal simplification and formatting
            // pipeline, so it receives the same revision/style processing as inline textboxes.
            InlineExternalTextBoxBodies(wordDoc);
            htmlConverterSettings.ImageRepresentations.Clear();
            foreach (var part in wordDoc.ContentParts()) part.RemoveAnnotations<LinkedTextBoxStoryIds>();
            wordDoc.MainDocumentPart!.RemoveAnnotations<MathRenderingContext>();

            // Canonical source identity (data-source-anchor-id) is the SOURCE document's: index it
            // before revision acceptance, markup simplification and formatting assembly rewrite
            // the trees. Formatting assembly strips w:numPr, so an index built afterwards called
            // every list item a plain paragraph ("p:" where the session's own anchor, and the
            // block renders that stamp it verbatim, say "li:"). The rewrites keep each element's
            // Unid, so identity is looked up by part and Unid rather than re-derived.
            if (htmlConverterSettings.StampCanonicalSourceAnchors)
                htmlConverterSettings.SourceAnchorIdentityProvider = CanonicalSourceIdentity(wordDoc);

            NormalizeLiteralTextControls(wordDoc);

            var spacingRoot = wordDoc.MainDocumentPart!.GetXDocument().Root!;
            new Internal.AutomaticParagraphSpacing(wordDoc).Stamp();
            new Internal.ParagraphLineGrid(wordDoc).Stamp(spacingRoot, spacingRoot);

            // Only accept revisions if NOT rendering tracked changes AND document has tracked changes
            // This optimization saves ~9% of conversion time for documents without revisions
            if (!htmlConverterSettings.RenderTrackedChanges && RevisionAccepter.HasTrackedRevisions(wordDoc))
            {
                RevisionAccepter.AcceptRevisions(wordDoc);
            }

            // Word presentation colours revisions by author. Number the authors once, in document
            // order, before later passes rewrite the trees (issue #851).
            if (htmlConverterSettings.RenderTrackedChanges &&
                htmlConverterSettings.RevisionPresentation == RevisionPresentation.Word)
                wordDoc.MainDocumentPart!.AddAnnotation(RevisionAuthorIndex.Of(wordDoc));

            PrepareRevisionVisibility(wordDoc, htmlConverterSettings);

            // Word ignores fitText inside content controls. Preserve that boundary
            // before the simplifier removes the controls, including inherited fitText.
            foreach (var part in wordDoc.ContentParts())
                StampFitTextExclusions(part.GetXDocument().Root!, part.GetXDocument().Root!);

            SimplifyMarkupSettings simplifyMarkupSettings = new SimplifyMarkupSettings
            {
                RemoveComments = !htmlConverterSettings.RenderComments,
                RemoveContentControls = true,
                RemoveEndAndFootNotes = !htmlConverterSettings.RenderFootnotesAndEndnotes,
                RemoveFieldCodes = false,
                RemoveLastRenderedPageBreak = true,
                RemovePermissions = true,
                RemoveProof = true,
                RemoveRsidInfo = true,
                RemoveSmartTags = true,
                RemoveGoBackBookmark = true,
                ReplaceTabsWithSpaces = false,
                SkipFormattingPartsSimplification = htmlConverterSettings.SkipFormattingPartsSimplification,
            };
            MarkupSimplifier.SimplifyMarkup(wordDoc, simplifyMarkupSettings);

            AddImpliedBodyFinalParagraph(wordDoc);
            // An absent reserved story still paints Word's default rule. Assemble its font
            // with the other note paragraphs so its natural line box is measured as well.
            if (htmlConverterSettings.RenderPagination == PaginationMode.Paginated
                && htmlConverterSettings.RenderFootnotesAndEndnotes)
                AddImpliedFootnoteSeparators(wordDoc);
            MarkStructuralTableEndParagraphs(wordDoc);
            ResolveTableIndentInputs(wordDoc);
            ResolveRubySizes(wordDoc);
            // Balloon wording compares direct properties, which assembly replaces (issue #1300).
            if (htmlConverterSettings is { RenderTrackedChanges: true, RevisionPresentation: RevisionPresentation.Word })
            {
                var authors = wordDoc.MainDocumentPart!.Annotation<RevisionAuthorIndex>();
                Internal.WordFormatWording.Stamp(wordDoc, author =>
                    authors?.IndexOf(author) is { } number ? WordAuthorColor(htmlConverterSettings, author, number) : null);
            }
            // A contents entry reads them too: it keeps a color or underline its run sets (issue #1878).
            StampDirectColorAndUnderline(wordDoc);

            PrepareRevisionParagraphGroups(wordDoc, htmlConverterSettings);

            FormattingAssemblerSettings formattingAssemblerSettings = new FormattingAssemblerSettings
            {
                RemoveStyleNamesFromParagraphAndRunProperties = false,
                ClearStyles = false,
                RestrictToSupportedLanguages = htmlConverterSettings.RestrictToSupportedLanguages,
                RestrictToSupportedNumberingFormats = htmlConverterSettings.RestrictToSupportedNumberingFormats,
                CreateHtmlConverterAnnotationAttributes = true,
                OrderElementsPerStandard = false,
                AnnotateListMembership = EmitsSemanticLists(htmlConverterSettings),
                ResolveRevisionFormatting = htmlConverterSettings.RenderTrackedChanges,
                RenderListRevisionMarkup = htmlConverterSettings.ShowTextRevisionMarkup,
                ListItemRetrieverSettings =
                    htmlConverterSettings.ListItemImplementations == null ?
                    new ListItemRetrieverSettings()
                    {
                        ListItemTextImplementations = ListItemRetrieverSettings.DefaultListItemTextImplementations,
                    } :
                    new ListItemRetrieverSettings()
                    {
                        ListItemTextImplementations = htmlConverterSettings.ListItemImplementations,
                    },
            };

            FormattingAssembler.AssembleFormatting(wordDoc, formattingAssemblerSettings);

            StampFitTextGroups(wordDoc);

            Internal.AutomaticParagraphSpacing.Apply(wordDoc);

            MergeRevisionParagraphGroups(wordDoc, htmlConverterSettings);
            NormalizeFieldResults(wordDoc, htmlConverterSettings);
            InsertAppropriateNonbreakingSpaces(wordDoc, htmlConverterSettings);
            ReverseTableBordersForRtlTables(wordDoc);
            foreach (var part in wordDoc.ContentParts())
                foreach (var table in part.GetXDocument().Descendants(W.tbl).Where(t => t.Descendants(W.tab).Any()))
                    PrepareExactTableBorders(table);
            // The font table's declared fallbacks. Annotated onto EVERY story root, not just the
            // main one: a header's content resolves annotations through its own part root, so
            // annotating the body alone would silently skip the running stories.
            var fontFallbacks = LoadFontTableFallbacks(wordDoc);
            wordDoc.MainDocumentPart!.GetXDocument().Root!.AddAnnotation(fontFallbacks);
            foreach (var storyRoot in EnumerateStoryRoots(wordDoc))
                storyRoot.AddAnnotation(fontFallbacks);

            CalculateSpanWidthForTabs(wordDoc, htmlConverterSettings.ShowDeletedRevisionContent);
            AdjustTableBorders(wordDoc);
            AnnotateOwningContentParts(wordDoc);
            XElement rootElement = wordDoc.MainDocumentPart!.GetXDocument().Root!;
            FieldRetriever.AnnotateWithFieldInfo(wordDoc.MainDocumentPart!);
            // Every story the converter renders groups its complex fields as the body does, in every mode: a
            // HYPERLINK field in a note, a header or a footer is a link (issue #1876).
            if (htmlConverterSettings.RenderFootnotesAndEndnotes)
                foreach (var part in new OpenXmlPart?[] { wordDoc.MainDocumentPart!.FootnotesPart, wordDoc.MainDocumentPart.EndnotesPart })
                    if (part != null) FieldRetriever.AnnotateWithFieldInfo(part);
            if (htmlConverterSettings.RenderHeadersAndFooters)
                foreach (var part in wordDoc.MainDocumentPart!.HeaderParts.Cast<OpenXmlPart>()
                    .Concat(wordDoc.MainDocumentPart.FooterParts))
                    FieldRetriever.AnnotateWithFieldInfo(part);
            // Keep source sections before annotation moves the final sectPr onto a paragraph.
            // That paragraph can already end another section, including an empty final section.
            rootElement.RemoveAnnotations<HeaderFooterSections>();
            if (htmlConverterSettings.RenderHeadersAndFooters && rootElement.Element(W.body) is { } sourceBody)
                rootElement.AddAnnotation(new HeaderFooterSections(
                    CollectSectionData(sourceBody).Select(s => s.sectPr).ToList()));
            AnnotateForSections(wordDoc);

            // Load comments if rendering is enabled and store as annotation
            var commentTracker = new CommentTracker();
            if (htmlConverterSettings.RenderComments)
            {
                LoadComments(wordDoc, htmlConverterSettings, commentTracker);
            }
            // Store tracker as annotation on the root element for access during transform — and on
            // every other story's root, whose markup resolves it through its own part (issue #1310).
            // The comments part is not a story that holds comment ranges.
            rootElement.AddAnnotation(commentTracker);
            var commentsRoot = wordDoc.MainDocumentPart!.WordprocessingCommentsPart?.GetXDocument().Root;
            foreach (var storyRoot in EnumerateStoryRoots(wordDoc).Where(root => root != commentsRoot))
            {
                storyRoot.RemoveAnnotations<CommentTracker>();
                storyRoot.AddAnnotation(commentTracker.ForStory());
                // Each note is an independent story even though its part holds several notes.
                foreach (var note in storyRoot.Elements().Where(e => e.Name == W.footnote || e.Name == W.endnote))
                    note.AddAnnotation(commentTracker.ForStory());
            }

            // Load custom annotations if rendering is enabled
            var annotationTracker = new AnnotationTracker();
            if (htmlConverterSettings.RenderAnnotations)
            {
                LoadAnnotations(wordDoc, annotationTracker);
            }
            rootElement.AddAnnotation(annotationTracker);

            // Store document default language for GetLangAttribute to use
            var docLang = !string.IsNullOrEmpty(htmlConverterSettings.DocumentLanguage)
                ? htmlConverterSettings.DocumentLanguage
                : GetDocumentDefaultLanguage(wordDoc);
            rootElement.AddAnnotation(new DocumentLanguageAnnotation { DefaultLanguage = docLang });

            // Load theme color scheme if resolution is enabled
            if (htmlConverterSettings.ResolveThemeColors)
            {
                var themeColorScheme = LoadThemeColorScheme(wordDoc);
                rootElement.AddAnnotation(themeColorScheme);
            }

            // Build footnote/endnote numbering tracker for sequential display numbers
            var footnoteTracker = new FootnoteNumberingTracker();
            if (htmlConverterSettings.RenderFootnotesAndEndnotes)
            {
                BuildFootnoteNumberingTracker(rootElement, footnoteTracker);
                footnoteTracker.FootnoteNumberFormat = GetNoteNumberFormat(wordDoc, W.footnotePr, "decimal");
                footnoteTracker.EndnoteNumberFormat = GetNoteNumberFormat(wordDoc, W.endnotePr, "lowerRoman");
            }
            rootElement.AddAnnotation(footnoteTracker);

            // The root w:document element always transforms to a real h:html element.
            XElement xhtml;
            try
            {
                xhtml = (XElement)ConvertToHtmlTransform(wordDoc, htmlConverterSettings,
                    rootElement, false, 0m)!;
            }
            finally
            {
                htmlConverterSettings.ImageRepresentations.Clear();
            }

            // Only a whole-document render can answer "is the target in this output?" — see
            // RendersDocumentFragment.
            if (!htmlConverterSettings.RendersDocumentFragment)
                RemoveUnresolvableNoteLinks(xhtml);

            if (EmitsSemanticLists(htmlConverterSettings))
                GroupSemanticLists(xhtml, htmlConverterSettings.NormalizeBulletMarkers);

            FinalizeShapeAnchors(xhtml, htmlConverterSettings);
            ReifyStylesAndClasses(htmlConverterSettings, xhtml, wordDoc);

            // Remove insignificant whitespace between inline elements in paragraphs.
            // This matches LibreOffice's output behavior and ensures that HTML formatting
            // (newlines/indentation) doesn't create visible spaces between adjacent elements.
            NormalizeInlineWhitespace(xhtml);
            CoalesceTextSpans(xhtml);

            CloseEmptyNonVoidElements(xhtml);

            // Note: the xhtml returned by ConvertToHtmlTransform contains objects of type
            // XEntity.  PtOpenXmlUtil.cs define the XEntity class.  See
            // http://blogs.msdn.com/ericwhite/archive/2010/01/21/writing-entity-references-using-linq-to-xml.aspx
            // for detailed explanation.
            //
            // If you further transform the XML tree returned by ConvertToHtmlTransform, you
            // must do it correctly, or entities will not be serialized properly.

            return xhtml;
        }

        /// <summary>
        /// The HTML elements that are allowed to stand alone. Everything else needs a closing tag.
        /// </summary>
        private static readonly HashSet<string> HtmlVoidElements = new(StringComparer.Ordinal)
        {
            "area", "base", "br", "col", "embed", "hr", "img", "input",
            "link", "meta", "param", "source", "track", "wbr",
        };

        /// <summary>
        /// Give every empty non-void element a text node, so serialization writes
        /// <c>&lt;span&gt;&lt;/span&gt;</c> rather than <c>&lt;span /&gt;</c>.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The converter builds an XML tree and every consumer serializes it with
        /// <c>XElement.ToString</c>, which self-closes an element with no content. That is correct
        /// XML and a trap in HTML: outside foreign content an HTML parser ignores the trailing
        /// slash, so <c>&lt;span /&gt;</c> opens a span that never closes there, and every following
        /// sibling becomes its child until some later closing tag is spent on it. The tree the
        /// browser builds is then a different shape from the one we emitted.
        /// </para>
        /// <para>
        /// It surfaced as a layout bug with no obvious cause (issue #688): a footnote whose text
        /// begins with a reference mark and a tab emits an empty wrapper span for the mark, and in
        /// the browser the note's whole text was reparented inside the tab's fixed-width box and
        /// rendered a couple of characters per line. Fixing it at the tree's edge rather than at
        /// each site that happens to produce an empty element is what keeps the emitted shape and
        /// the parsed shape the same; <c>ConvertContentThatCanContainFields</c> had already had to
        /// special-case an empty <c>&lt;a&gt;</c> for exactly this.
        /// </para>
        /// <para>
        /// The same defect broke complex fields in the paginated editor: a field's begin, separate
        /// and end runs each emit an empty span, so a footer authored as "Page {PAGE} of {NUMPAGES}"
        /// parsed with " of " and the second field swallowed inside the first one's chrome, and the
        /// paginator's per-page substitution then overwrote them — the footer read "Page 1".
        /// </para>
        /// </remarks>
        private static void CloseEmptyNonVoidElements(XElement root)
        {
            foreach (var element in root.DescendantsAndSelf())
            {
                if (element.IsEmpty && !HtmlVoidElements.Contains(element.Name.LocalName))
                    element.Add(new XText(string.Empty));
            }
        }

        /// <summary>
        /// Extracts document metadata for lazy loading pagination.
        /// This is a fast operation that doesn't perform full HTML conversion.
        /// </summary>
        /// <param name="doc">The Word document to analyze</param>
        /// <returns>Document metadata including section dimensions and content counts</returns>
        public static DocumentMetadata GetDocumentMetadata(WmlDocument doc)
        {
            using (OpenXmlMemoryStreamDocument streamDoc = new OpenXmlMemoryStreamDocument(doc))
            {
                using (WordprocessingDocument document = streamDoc.GetMeasuredWordprocessingDocument())
                {
                    return GetDocumentMetadata(document);
                }
            }
        }

        /// <summary>
        /// Extracts document metadata for lazy loading pagination.
        /// This is a fast operation that doesn't perform full HTML conversion.
        /// </summary>
        /// <param name="wordDoc">The Word document to analyze</param>
        /// <returns>Document metadata including section dimensions and content counts</returns>
        public static DocumentMetadata GetDocumentMetadata(WordprocessingDocument wordDoc)
        {
            var metadata = new DocumentMetadata();

            var mainDocPart = wordDoc.MainDocumentPart!;
            if (mainDocPart == null)
                return metadata;
            // Only the main story is walked recursively (nested tables); the other parts are read flat.
            Internal.PartDepthGuard.EnsurePart(mainDocPart);

            var xDoc = mainDocPart.GetXDocument();
            var body = xDoc.Root?.Element(W.body);
            if (body == null)
                return metadata;

            // Check for footnotes
            var footnotesPart = mainDocPart.FootnotesPart;
            metadata.HasFootnotes = footnotesPart != null &&
                footnotesPart.GetXDocument().Root?.Elements(W.footnote)
                    .Any(fn => (string?)fn.Attribute(W.type) != "separator" &&
                              (string?)fn.Attribute(W.type) != "continuationSeparator") == true;

            // Check for endnotes
            var endnotesPart = mainDocPart.EndnotesPart;
            metadata.HasEndnotes = endnotesPart != null &&
                endnotesPart.GetXDocument().Root?.Elements(W.endnote)
                    .Any(en => (string?)en.Attribute(W.type) != "separator" &&
                              (string?)en.Attribute(W.type) != "continuationSeparator") == true;

            // Check for comments
            var commentsPart = mainDocPart.WordprocessingCommentsPart;
            metadata.HasComments = commentsPart != null &&
                commentsPart.GetXDocument().Root?.Elements(W.comment).Any() == true;

            // Check for tracked changes (insertions, deletions, moves)
            metadata.HasTrackedChanges = body.Descendants()
                .Any(e => e.Name == W.ins || e.Name == W.del ||
                         e.Name == W.moveFrom || e.Name == W.moveTo);

            // Collect all section properties and their associated content
            var sectionData = CollectSectionData(body);

            int globalParagraphIndex = 0;
            int globalTableIndex = 0;
            int sectionIndex = 0;
            var effectiveHeaderFooterReferences = new EffectiveHeaderFooterReferences();
            var evenAndOddHeaders = mainDocPart.DocumentSettingsPart
                ?.GetXDocument().Root?.Element(W.evenAndOddHeaders);
            bool hasEvenAndOddHeaders = IsOnOffPropertyEnabled(evenAndOddHeaders);

            foreach (var (sectPr, paragraphs, tables) in sectionData)
            {
                var sectionMeta = new SectionMetadata
                {
                    SectionIndex = sectionIndex,
                    ParagraphCount = paragraphs.Count,
                    TableCount = tables.Count,
                    StartParagraphIndex = globalParagraphIndex,
                    EndParagraphIndex = globalParagraphIndex + paragraphs.Count,
                    StartTableIndex = globalTableIndex,
                    EndTableIndex = globalTableIndex + tables.Count
                };

                // Extract page dimensions
                var dims = PageDimensions.FromSectionProperties(sectPr, SettingsRoot(wordDoc));
                sectionMeta.PageWidthPt = dims.PageWidthPt;
                sectionMeta.PageHeightPt = dims.PageHeightPt;
                sectionMeta.MarginTopPt = dims.MarginTopPt;
                sectionMeta.MarginRightPt = dims.MarginRightPt;
                sectionMeta.MarginBottomPt = dims.MarginBottomPt;
                sectionMeta.MarginLeftPt = dims.MarginLeftPt;
                sectionMeta.ContentWidthPt = dims.ContentWidthPt;
                sectionMeta.ContentHeightPt = dims.ContentHeightPt;
                sectionMeta.HeaderPt = dims.HeaderPt;
                sectionMeta.FooterPt = dims.FooterPt;

                // Detect headers and footers
                effectiveHeaderFooterReferences.Update(sectPr);
                DetectHeadersFooters(
                    wordDoc,
                    sectPr,
                    sectionMeta,
                    effectiveHeaderFooterReferences,
                    hasEvenAndOddHeaders);

                metadata.Sections.Add(sectionMeta);

                globalParagraphIndex += paragraphs.Count;
                globalTableIndex += tables.Count;
                sectionIndex++;
            }

            metadata.TotalParagraphs = globalParagraphIndex;
            metadata.TotalTables = globalTableIndex;

            // Estimate page count based on content
            metadata.EstimatedPageCount = EstimatePageCount(metadata);

            return metadata;
        }

        /// <summary>
        /// Collects section data including section properties and their associated paragraphs/tables.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The document body is walked in document order as a single "main story", descending into
        /// tables (which are part of that story), so this method detects <c>w:sectPr</c> in all of
        /// the following placements:
        /// <list type="bullet">
        ///   <item><description>sectPr inside a body-level paragraph's properties (w:body/w:p/w:pPr/w:sectPr) - mid-document section breaks</description></item>
        ///   <item><description>sectPr inside a paragraph nested in a table cell (w:tbl/w:tr/w:tc/w:p/w:pPr/w:sectPr) - section breaks inside tables (GitHub issue #51)</description></item>
        ///   <item><description>Document-level sectPr at end of body (w:body/w:sectPr) - final section</description></item>
        /// </list>
        /// </para>
        /// <para>
        /// Section properties that live inside a <em>separate story</em> - most notably a text box
        /// (<c>w:txbxContent</c>) - are intentionally NOT treated as main-document section breaks.
        /// Text-box content is floating content that does not paginate the main document, so counting
        /// it would create phantom sections and corrupt the pagination metadata. Because a text box is
        /// always nested inside a run inside a paragraph, and this walk treats each <c>w:p</c> as a leaf
        /// (only its direct <c>w:pPr/w:sectPr</c> is inspected, never its runs), text-box section
        /// properties - and text-box paragraphs - are excluded automatically. Headers, footers,
        /// footnotes, endnotes and comments live in their own parts, so they are out of scope by
        /// construction. See docs/ooxml_corner_cases.md.
        /// </para>
        /// </remarks>
        private static List<(XElement? sectPr, List<XElement> paragraphs, List<XElement> tables)> CollectSectionData(XElement body)
        {
            var result = new List<(XElement? sectPr, List<XElement> paragraphs, List<XElement> tables)>();
            var currentParagraphs = new List<XElement>();
            var currentTables = new List<XElement>();

            void CloseSection(XElement sectPr)
            {
                result.Add((sectPr, new List<XElement>(currentParagraphs), new List<XElement>(currentTables)));
                currentParagraphs.Clear();
                currentTables.Clear();
            }

            // Walk one container's block-level children in document order. Tables belong to the main
            // story, so we descend into their rows/cells; a paragraph is treated as a leaf (we never
            // descend into its runs), which keeps separate stories such as text boxes out of scope.
            void WalkMainStory(XElement container, bool atBodyLevel)
            {
                foreach (var element in container.Elements())
                {
                    if (element.Name == W.p)
                    {
                        currentParagraphs.Add(element);

                        // A section break may be carried by any main-story paragraph, whether at the
                        // body level or nested inside a table cell.
                        var sectPr = element.Element(W.pPr)?.Element(W.sectPr);
                        if (sectPr != null)
                            CloseSection(sectPr);
                    }
                    else if (element.Name == W.customXml || element.Name == W.tr || element.Name == W.tc)
                    {
                        // Custom XML wraps main-story blocks without changing their section.
                        WalkMainStory(element, atBodyLevel);
                    }
                    else if (element.Name == W.tbl)
                    {
                        // Only body-level tables count toward the table total; a nested table is part
                        // of its containing cell's content (matches the pre-issue-51 behavior).
                        if (atBodyLevel)
                            currentTables.Add(element);

                        // The same walk handles transparent custom XML around rows and cells.
                        WalkMainStory(element, atBodyLevel: false);
                    }
                    else if (element.Name == W.sectPr && atBodyLevel)
                    {
                        // Document-level sectPr (final section) at the end of the body.
                        CloseSection(element);
                    }
                }
            }

            WalkMainStory(body, atBodyLevel: true);

            // If there's remaining content without a trailing sectPr, use default dimensions.
            if (currentParagraphs.Count > 0 || currentTables.Count > 0)
            {
                // A body-level sectPr would already have closed the section above, so this is null
                // whenever it is reached; kept for symmetry with the (null => defaults) contract.
                var trailingSectPr = body.Element(W.sectPr);
                result.Add((trailingSectPr, new List<XElement>(currentParagraphs), new List<XElement>(currentTables)));
            }

            // Ensure at least one section exists.
            if (result.Count == 0)
            {
                var defaultSectPr = body.Element(W.sectPr);
                result.Add((defaultSectPr, new List<XElement>(), new List<XElement>()));
            }

            return result;
        }

        private static double MarginPoints(XElement margins, XName name, double fallback)
        {
            var twips = WordprocessingMLUtil.AttributeToDecimalTwips(margins.Attribute(name));
            return twips.HasValue ? (double)(twips.Value / 20m) : fallback;
        }

        // A page dimension in points, from twips or a universal measure; null when it cannot be read.
        private static double? PagePoints(XElement pgSz, XName name) =>
            WordprocessingMLUtil.TryStringToDecimalTwips((string?)pgSz.Attribute(name)) is { } twips ? (double)(twips / 20m) : null;

        /// <summary>
        /// Tracks the effective reference for each story type as sections are visited in document
        /// order. An omitted reference inherits the effective reference from the prior section.
        /// </summary>
        private sealed class EffectiveHeaderFooterReferences
        {
            private readonly Dictionary<string, XElement> headerReferences =
                new Dictionary<string, XElement>(StringComparer.Ordinal);
            private readonly Dictionary<string, XElement> footerReferences =
                new Dictionary<string, XElement>(StringComparer.Ordinal);

            public IEnumerable<XElement> HeaderReferences => headerReferences.Values;

            public IEnumerable<XElement> FooterReferences => footerReferences.Values;

            public void Update(XElement? sectPr)
            {
                // A section may carry no properties at all — CollectSectionData's documented
                // (null => defaults) contract. There is then nothing explicit to record, so the
                // effective references stay as the preceding section left them.
                if (sectPr == null)
                    return;

                UpdateReferences(headerReferences, sectPr.Elements(W.headerReference));
                UpdateReferences(footerReferences, sectPr.Elements(W.footerReference));
            }

            public XElement? GetHeader(string type) =>
                headerReferences.TryGetValue(type, out var reference) ? reference : null;

            public XElement? GetFooter(string type) =>
                footerReferences.TryGetValue(type, out var reference) ? reference : null;

            private static void UpdateReferences(
                IDictionary<string, XElement> effectiveReferences,
                IEnumerable<XElement> explicitReferences)
            {
                foreach (var reference in explicitReferences)
                {
                    var type = (string?)reference.Attribute(W.type);
                    if (!string.IsNullOrEmpty(type))
                        effectiveReferences[type] = reference;
                }
            }
        }

        private static bool IsOnOffPropertyEnabled(XElement? property) =>
            property != null
            && (property.Attribute(W.val) == null
                || property.Attribute(W.val).ToBoolean() == true);

        private static void DetectHeadersFooters(
            WordprocessingDocument wordDoc,
            XElement? sectPr,
            SectionMetadata sectionMeta,
            EffectiveHeaderFooterReferences effectiveReferences,
            bool hasEvenAndOddHeaders)
        {
            if (sectPr == null)
                return;

            var mainDocPart = wordDoc.MainDocumentPart!;
            bool hasTitlePage = IsOnOffPropertyEnabled(sectPr.Element(W.titlePg));

            // Check header references
            foreach (var headerRef in effectiveReferences.HeaderReferences)
            {
                var type = (string?)headerRef.Attribute(W.type);
                var headerId = (string?)headerRef.Attribute(R.id);

                if (string.IsNullOrEmpty(headerId))
                    continue;

                try
                {
                    var headerPart = mainDocPart.GetPartById(headerId) as HeaderPart;
                    if (headerPart != null && headerPart.GetXDocument().Root?.HasElements == true)
                    {
                        switch (type)
                        {
                            case "default":
                                sectionMeta.HasHeader = true;
                                break;
                            case "first":
                                sectionMeta.HasFirstPageHeader = hasTitlePage;
                                break;
                            case "even":
                                sectionMeta.HasEvenPageHeader = hasEvenAndOddHeaders;
                                break;
                        }
                    }
                }
                catch (ArgumentOutOfRangeException)
                {
                    // Invalid relationship ID - header reference points to non-existent part.
                    // This can happen with corrupted or manually edited documents.
                    // For metadata extraction, we silently skip invalid references.
                }
            }

            // Check footer references
            foreach (var footerRef in effectiveReferences.FooterReferences)
            {
                var type = (string?)footerRef.Attribute(W.type);
                var footerId = (string?)footerRef.Attribute(R.id);

                if (string.IsNullOrEmpty(footerId))
                    continue;

                try
                {
                    var footerPart = mainDocPart.GetPartById(footerId) as FooterPart;
                    if (footerPart != null && footerPart.GetXDocument().Root?.HasElements == true)
                    {
                        switch (type)
                        {
                            case "default":
                                sectionMeta.HasFooter = true;
                                break;
                            case "first":
                                sectionMeta.HasFirstPageFooter = hasTitlePage;
                                break;
                            case "even":
                                sectionMeta.HasEvenPageFooter = hasEvenAndOddHeaders;
                                break;
                        }
                    }
                }
                catch (ArgumentOutOfRangeException)
                {
                    // Invalid relationship ID - footer reference points to non-existent part.
                    // This can happen with corrupted or manually edited documents.
                    // For metadata extraction, we silently skip invalid references.
                }
            }
        }

        /// <summary>
        /// Estimates the total page count based on content volume.
        /// This is a rough estimate using average content density.
        /// </summary>
        private static int EstimatePageCount(DocumentMetadata metadata)
        {
            if (metadata.Sections.Count == 0)
                return 1;

            int totalPages = 0;

            foreach (var section in metadata.Sections)
            {
                // Rough estimate: ~25 paragraphs per page for average document
                // Tables count as ~3 paragraphs each due to their size
                double contentUnits = section.ParagraphCount + (section.TableCount * 3);

                // Adjust for page size (smaller pages = more pages needed)
                double pageAreaRatio = (section.ContentWidthPt * section.ContentHeightPt) / (468.0 * 648.0);
                if (pageAreaRatio > 0)
                {
                    contentUnits /= pageAreaRatio;
                }

                int sectionPages = Math.Max(1, (int)Math.Ceiling(contentUnits / 25.0));
                totalPages += sectionPages;
            }

            return Math.Max(1, totalPages);
        }


        private static void ReverseTableBordersForRtlTables(WordprocessingDocument wordDoc)
        {
            foreach (var part in wordDoc.ContentParts())
            foreach (var tbl in part.GetXDocument().Descendants(W.tbl))
            {
                if (!IsOnOffPropertyEnabled(tbl.Elements(W.tblPr).Elements(W.bidiVisual).FirstOrDefault()))
                    continue;
                // Visit only this table's cells, including transparent row/cell wrappers. Rename
                // the physical sides without dropping inside/diagonal borders or their attributes.
                var borders = tbl.Elements(W.tblPr).Elements(W.tblBorders).Concat(
                    WordprocessingMLUtil.TableRows(tbl).SelectMany(WordprocessingMLUtil.RowCells)
                        .Elements(W.tcPr).Elements(W.tcBorders));
                foreach (var border in borders)
                {
                    var left = border.Element(W.left);
                    var right = border.Element(W.right);
                    if (left != null) left.Name = W.right;
                    if (right != null) right.Name = W.left;
                }
            }
        }

        /// <summary>
        /// Normalizes whitespace in paragraph-like elements to prevent formatting whitespace
        /// from rendering as visible spaces between inline elements.
        /// This matches LibreOffice's HTML output behavior.
        /// </summary>
        /// <summary>
        /// Drops the note navigation links whose target this conversion never emitted.
        ///
        /// <para>The two halves of a note's navigation are authored by different code paths over
        /// different sources: the marker (<c>#fn-N</c>) comes from a <c>w:footnoteReference</c> in a
        /// rendered story, and the return arrow (<c>#fn-ref-N</c>) comes from a <c>w:footnote</c>
        /// definition in <c>footnotes.xml</c>. Neither part guarantees the other exists. Word keeps
        /// orphaned definitions — <c>TestFiles/NVCA-Model-COI.docx</c> carries an uncited
        /// <c>w:endnote</c> — and the converter renders them for package fidelity, which left a
        /// return arrow pointing at an id nothing had emitted (issue #667). Standalone export then
        /// reported <c>fragment_target_unavailable</c> for markup this converter authored itself,
        /// and under a strict unsupported-content policy that fails the export.</para>
        ///
        /// <para>Resolving this against the finished tree rather than against the numbering tracker
        /// is deliberate: it asks the only question that matters — is the target id in the output? —
        /// and so stays correct for references in stories the tracker does not scan, such as headers
        /// and footers.</para>
        ///
        /// <para>The two directions are not repaired the same way. A return arrow is pure navigation
        /// chrome, so an unresolvable one is removed outright. A marker carries the note's visible
        /// number, which is document content, so it only loses its <c>href</c> and stays as an inert
        /// label.</para>
        /// </summary>
        private static void RemoveUnresolvableNoteLinks(XElement xhtml)
        {
            var noteLinks = xhtml.Descendants(Xhtml.a)
                .Select(a => (Anchor: a, Href: (string?)a.Attribute("href")))
                .Where(l => l.Href != null && (
                    l.Href.StartsWith("#fn-", StringComparison.Ordinal) ||
                    l.Href.StartsWith("#en-", StringComparison.Ordinal)))
                .ToList();
            if (noteLinks.Count == 0)
                return;

            var emittedIds = new HashSet<string>(
                xhtml.Descendants().Select(e => (string?)e.Attribute("id")).OfType<string>(),
                StringComparer.Ordinal);

            foreach (var (anchor, href) in noteLinks)
            {
                if (emittedIds.Contains(href!.Substring(1)))
                    continue;

                var isReturnArrow = href.StartsWith("#fn-ref-", StringComparison.Ordinal) ||
                                    href.StartsWith("#en-ref-", StringComparison.Ordinal);
                if (isReturnArrow)
                {
                    // RenderFootnoteItem appends the arrow as a separator space followed by the
                    // anchor; take the space with it so an orphaned note keeps no trailing gap.
                    if (anchor.PreviousNode is XText separator && separator.Value == " ")
                        separator.Remove();
                    anchor.Remove();
                }
                else
                {
                    anchor.Attribute("href")!.Remove();
                }
            }
        }

        private static void NormalizeInlineWhitespace(XElement root)
        {
            // Elements that contain inline content where whitespace between children matters
            var paragraphElements = new HashSet<XName>
            {
                Xhtml.p, Xhtml.h1, Xhtml.h2, Xhtml.h3, Xhtml.h4, Xhtml.h5, Xhtml.h6,
                Xhtml.li, Xhtml.td, Xhtml.div
            };

            // Inline elements where whitespace between siblings should be removed
            var inlineElements = new HashSet<XName>
            {
                Xhtml.span, Xhtml.a, Xhtml.b, Xhtml.i, Xhtml.u, Xhtml.s,
                Xhtml.sub, Xhtml.sup, Xhtml.ins, Xhtml.del
            };

            foreach (var para in root.DescendantsAndSelf().Where(e => paragraphElements.Contains(e.Name)))
            {
                var nodes = para.Nodes().ToList();
                var nodesToRemove = new List<XText>();

                for (int i = 0; i < nodes.Count; i++)
                {
                    var textNode = nodes[i] as XText;
                    if (textNode == null) continue;

                    // Check if this text node is only whitespace
                    if (!string.IsNullOrWhiteSpace(textNode.Value)) continue;

                    // Check if it's between two inline elements
                    var prevNode = i > 0 ? nodes[i - 1] as XElement : null;
                    var nextNode = i < nodes.Count - 1 ? nodes[i + 1] as XElement : null;

                    bool prevIsInline = prevNode != null && inlineElements.Contains(prevNode.Name);
                    bool nextIsInline = nextNode != null && inlineElements.Contains(nextNode.Name);

                    // Remove whitespace-only text nodes between inline elements
                    // Also remove leading whitespace before first inline element
                    // And trailing whitespace after last inline element
                    if ((prevIsInline && nextIsInline) ||
                        (prevIsInline && nextNode == null) ||
                        (prevNode == null && nextIsInline))
                    {
                        nodesToRemove.Add(textNode);
                    }
                }

                foreach (var node in nodesToRemove)
                {
                    node.Remove();
                }
            }
        }

        private static void CoalesceTextSpans(XElement root)
        {
            // Compare the rendered result: source run properties can differ only in bookkeeping
            // (Unids) or properties unused by this script. Keep semantic markers and layout boxes.
            static bool IsTextSpan(XElement span) => !span.HasElements && span.Nodes().Any() &&
                span.Nodes().All(n => n is XText) &&
                span.Attributes().All(a => a.Name == "class" || a.Name == "style" ||
                    a.Name == "lang" || a.Name == XNamespace.Xml + "space") &&
                span.Annotation<Dictionary<string, string>>() is { } style &&
                style.All(s => s.Key.StartsWith("font-", StringComparison.Ordinal) ||
                    s.Key.StartsWith("text-", StringComparison.Ordinal) ||
                    s.Key is "color" or "background" or "vertical-align" or "line-height" or
                        "letter-spacing" or "white-space" or "PtStyleName" ||
                    s.Key is "margin" or "padding" && s.Value == "0");

            foreach (var parent in root.Descendants(Xhtml.span).Select(s => s.Parent!).Distinct().ToList())
            {
                // Detach once: removing individual spans repeatedly scans preceding siblings.
                var children = parent.Nodes().ToList();
                parent.RemoveNodes();
                XElement? previous = null;
                foreach (var child in children)
                {
                    if (child is not XElement span || span.Name != Xhtml.span || !IsTextSpan(span))
                    { parent.Add(child); previous = null; continue; }
                    var attributes = span.Attributes().Where(a => a.Name != XNamespace.Xml + "space").ToList();
                    if (previous != null &&
                        previous.Attributes().Count(a => a.Name != XNamespace.Xml + "space") == attributes.Count &&
                        attributes.All(a => (string?)previous.Attribute(a.Name) == a.Value))
                    {
                        if ((string?)span.Attribute(XNamespace.Xml + "space") == "preserve")
                            previous.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                        previous.Add(TakeNodes(span));
                    }
                    else { parent.Add(span); previous = span; }
                }
            }
        }

        private static void ReifyStylesAndClasses(WmlToHtmlConverterSettings htmlConverterSettings, XElement xhtml, WordprocessingDocument wordDoc)
        {
            if (htmlConverterSettings.FabricateCssClasses)
            {
                var usedCssClassNames = new HashSet<string>();
                var elementsThatNeedClasses = xhtml
                    .DescendantsAndSelf()
                    .Select(d => new
                    {
                        Element = d,
                        Styles = d.Annotation<Dictionary<string, string>>(),
                    })
                    .Where(z => z.Styles != null)
                    .Select(z => new { z.Element, Styles = z.Styles! });
                var augmented = elementsThatNeedClasses
                    .Select(p => new
                    {
                        p.Element,
                        p.Styles,
                        StylesString = p.Element.Name.LocalName + "|" + p.Styles.OrderBy(k => k.Key).Select(s => string.Format("{0}: {1};", s.Key, s.Value)).StringConcatenate(),
                    })
                    .GroupBy(p => p.StylesString)
                    .ToList();
                int classCounter = 1000000;
                var sb = new StringBuilder();
                sb.Append(LineEndings.Lf);
                foreach (var grp in augmented)
                {
                    string classNameToUse;
                    var firstOne = grp.First();
                    var styles = firstOne.Styles;
                    if (styles.TryGetValue("PtStyleName", out var styleName))
                    {
                        // A style id may be any string. As written, a space makes two classes of it and other
                        // punctuation a selector the browser rejects, with every declaration of the rule.
                        // Letters outside the basic plane are two surrogates, which CSS allows.
                        styleName = Regex.Replace(styleName, @"[^\w\-\ud800-\udfff]", "_");
                        classNameToUse = htmlConverterSettings.CssClassPrefix + styleName;
                        while (!usedCssClassNames.Add(classNameToUse))
                            classNameToUse = htmlConverterSettings.CssClassPrefix + styleName + "-" +
                                classCounter++.ToString().Substring(1);
                    }
                    else
                    {
                        do
                            classNameToUse = htmlConverterSettings.CssClassPrefix + classCounter++.ToString().Substring(1);
                        while (!usedCssClassNames.Add(classNameToUse));
                    }
                    sb.Append(firstOne.Element.Name.LocalName + "." + classNameToUse + " {" + LineEndings.Lf);
                    foreach (var st in firstOne.Styles.Where(s => s.Key != "PtStyleName"))
                    {
                        var s = "    " + st.Key + ": " + st.Value + ";" + LineEndings.Lf;
                        sb.Append(s);
                    }
                    sb.Append("}" + LineEndings.Lf);
                    foreach (var gc in grp)
                    {
                        var existingClass = gc.Element.Attribute("class");
                        if (existingClass != null)
                            existingClass.Value = existingClass.Value + " " + classNameToUse;
                        else
                            gc.Element.Add(new XAttribute("class", classNameToUse));
                    }
                }
                var revisionCss = GenerateRevisionCss(htmlConverterSettings, wordDoc);
                var footnoteCss = GenerateFootnoteCss(htmlConverterSettings);
                var headerFooterCss = GenerateHeaderFooterCss(htmlConverterSettings);
                var commentCss = GenerateCommentCss(htmlConverterSettings);
                var paginationCss = GeneratePaginationCss(htmlConverterSettings);
                var pageCss = GeneratePageCss(htmlConverterSettings, wordDoc);
                var annotationCss = GenerateAnnotationCss(htmlConverterSettings);
                var unsupportedCss = GenerateUnsupportedContentCss(htmlConverterSettings);
                var styleValue = GenerateDocumentLayoutCss() + htmlConverterSettings.GeneralCss + sb + revisionCss + footnoteCss + headerFooterCss + commentCss + paginationCss + pageCss + annotationCss + unsupportedCss + htmlConverterSettings.AdditionalCss;

                SetStyleElementValue(xhtml, styleValue);
            }
            else
            {
                // Previously, the h:style element was not added at this point. However,
                // at least the General CSS will contain important settings.
                var revisionCss = GenerateRevisionCss(htmlConverterSettings, wordDoc);
                var footnoteCss = GenerateFootnoteCss(htmlConverterSettings);
                var headerFooterCss = GenerateHeaderFooterCss(htmlConverterSettings);
                var commentCss = GenerateCommentCss(htmlConverterSettings);
                var paginationCss = GeneratePaginationCss(htmlConverterSettings);
                var pageCss = GeneratePageCss(htmlConverterSettings, wordDoc);
                var annotationCss = GenerateAnnotationCss(htmlConverterSettings);
                var unsupportedCss = GenerateUnsupportedContentCss(htmlConverterSettings);
                SetStyleElementValue(xhtml, GenerateDocumentLayoutCss() + htmlConverterSettings.GeneralCss + revisionCss + footnoteCss + headerFooterCss + commentCss + paginationCss + pageCss + annotationCss + unsupportedCss + htmlConverterSettings.AdditionalCss);

                foreach (var d in xhtml.DescendantsAndSelf())
                {
                    var style = d.Annotation<Dictionary<string, string>>();
                    if (style == null)
                        continue;
                    var styleValue =
                        style
                        .Where(p => p.Key != "PtStyleName")
                        .OrderBy(p => p.Key)
                        .Select(e => string.Format("{0}: {1};", e.Key, e.Value))
                        .StringConcatenate();
                    XAttribute st = new XAttribute("style", styleValue);
                    var existingStyle = d.Attribute("style");
                    if (existingStyle != null)
                        existingStyle.Value += styleValue;
                    else
                        d.Add(st);
                }
            }
        }

        private static void SetStyleElementValue(XElement xhtml, string styleValue)
        {
            var styleElement = xhtml
                .Descendants(Xhtml.style)
                .FirstOrDefault();
            if (styleElement == null)
            {
                styleElement = new XElement(Xhtml.style);
                xhtml.Element(Xhtml.head)?.Add(styleElement);
            }

            // HTML treats style as raw text, while XML escapes text nodes. A CSS-commented
            // CDATA section preserves selectors and string values in both serializations.
            // Escape both closing delimiters; escaping the slash leaves an existing CSS escape of < intact.
            var css = Regex.Replace(styleValue, "</style", match => @"<\/" + match.Value.Substring(2),
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            css = css.Replace("]]>", @"]]\3e ", StringComparison.Ordinal);
            styleElement.ReplaceNodes(new XText("/*"), new XCData("*/\n" + css + "\n/*"), new XText("*/"));
        }

        /// <summary>
        /// The authors of a document's revisions, numbered in the order each first appears across the
        /// content parts, so the Word presentation can give each author a stable colour (issue #851).
        /// </summary>
        private sealed class RevisionAuthorIndex
        {
            private static readonly HashSet<XName> RevisionNames = new()
            {
                W.ins, W.del, W.moveFrom, W.moveTo, W.rPrChange, W.pPrChange, W.sectPrChange,
                W.tblPrChange, W.tblPrExChange, W.trPrChange, W.tcPrChange, W.tblGridChange,
                W.numberingChange, W.cellIns, W.cellDel, W.cellMerge,
                W.customXmlInsRangeStart, W.customXmlDelRangeStart,
                W.customXmlMoveFromRangeStart, W.customXmlMoveToRangeStart,
            };

            public List<string> Authors { get; } = new();
            private readonly Dictionary<string, int> _index = new(StringComparer.Ordinal);

            public static RevisionAuthorIndex Of(WordprocessingDocument wordDoc)
            {
                var index = new RevisionAuthorIndex();
                foreach (var part in wordDoc.ContentParts())
                {
                    var root = part.GetXDocument().Root;
                    if (root == null) continue;
                    foreach (var element in root.Descendants())
                    {
                        if (!RevisionNames.Contains(element.Name)) continue;
                        var author = (string?)element.Attribute(W.author) ?? string.Empty;
                        if (index._index.TryAdd(author, index.Authors.Count))
                            index.Authors.Add(author);
                    }
                }
                return index;
            }

            public int? IndexOf(string? author) =>
                _index.TryGetValue(author ?? string.Empty, out var i) ? i : null;
        }

        /// <summary>
        /// The colours of the Word presentation's authors, by author number, wrapping after the last.
        /// Start each document with the colours reported for a fresh Word session (#1981).
        /// <see cref="WmlToHtmlConverterSettings.AuthorColors"/> overrides them per author.
        /// </summary>
        private static readonly string[] WordAuthorPalette =
        {
            "#D13438", "#0078D4", "#881798", "#498205", "#E3008C", "#8764B8", "#038387", "#986F0B",
        };

        /// <summary>
        /// How far left of the text column the Word presentation draws its change bar, as measured
        /// from Word-printed All Markup PDFs.
        /// </summary>
        private const string WordChangeBarOffset = "30pt";

        /// <summary>An author's colour in the Word presentation: the caller's choice, else the palette's.</summary>
        private static string WordAuthorColor(WmlToHtmlConverterSettings settings, string? author, int number) =>
            author != null && settings.AuthorColors != null && settings.AuthorColors.TryGetValue(author, out var chosen)
                ? chosen
                : WordAuthorPalette[number % WordAuthorPalette.Length];

        /// <summary>
        /// The markup-balloon data <see cref="Internal.WordFormatWording.Stamp"/> left on a change
        /// element (Word presentation only), published as <c>data-</c> attributes: the wording,
        /// the recorded-properties key and the author's colour.
        /// </summary>
        private static IEnumerable<XAttribute> BalloonData(XElement change) =>
            change.Attributes().Where(a => a.Name.Namespace == Internal.WordFormatWording.BalloonData)
                .Select(a => new XAttribute("data-" + a.Name.LocalName, a.Value));

        /// <summary>
        /// In the Word presentation, give <paramref name="html"/> the class that colours it as its
        /// author's (<c>rev-author-N</c>). Does nothing in the Docxodus presentation.
        /// </summary>
        private static void AddRevisionAuthorClass(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement html, XElement revision)
        {
            if (settings.RevisionPresentation != RevisionPresentation.Word)
                return;
            if (wordDoc.MainDocumentPart?.Annotation<RevisionAuthorIndex>()
                    ?.IndexOf((string?)revision.Attribute(W.author)) is { } i)
                AddClass(html, $"{settings.RevisionCssClassPrefix ?? "rev-"}author-{i}");
        }

        /// <summary>
        /// Whether <paramref name="run"/> prints in its revision's colour (Word presentation). Word replaces
        /// the text's own colour with the author's, or a move's green, so the run writes no colour and takes
        /// that of the innermost <c>ins</c> or <c>del</c> around it.
        /// </summary>
        private static bool TakesRevisionColor(WmlToHtmlConverterSettings settings, XElement run) =>
            settings.RevisionPresentation == RevisionPresentation.Word && settings.ShowTextRevisionMarkup &&
            run.Ancestors().TakeWhile(e => e.Name != W.p)
                .Any(e => e.Name == W.ins || e.Name == W.del || e.Name == W.moveFrom || e.Name == W.moveTo);

        /// <summary>Add <paramref name="className"/> to <paramref name="element"/>'s class list.</summary>
        private static void AddClass(XElement element, string className)
        {
            var existing = (string?)element.Attribute("class");
            element.SetAttributeValue("class", existing != null ? existing + " " + className : className);
        }

        /// <summary>
        /// Word presentation: CSS for revisions that look the way Word prints All Markup — author colour,
        /// underline or strikethrough and nothing else for text; Word's default green double lines for
        /// moves and its default cell shading; and one left-margin change bar per changed paragraph.
        /// </summary>
        private static string GenerateWordRevisionCss(WmlToHtmlConverterSettings settings,
            WordprocessingDocument wordDoc)
        {
            var prefix = settings.RevisionCssClassPrefix ?? "rev-";
            var sb = new StringBuilder();
            sb.AppendLf();
            sb.AppendLf("/* Tracked Changes CSS (Word presentation) */");
            sb.AppendLf($"ins.{prefix}ins {{ text-decoration: underline; }}");
            sb.AppendLf($"del.{prefix}del {{ text-decoration: line-through; }}");
            sb.AppendLf($"ins.{prefix}move-to {{ text-decoration: underline double; color: #2C6234; }}");
            sb.AppendLf($"del.{prefix}move-from {{ text-decoration: line-through double; color: #2C6234; }}");
            sb.AppendLf($"span.{prefix}del-marker, span.{prefix}move-from-marker {{");
            sb.AppendLf("    display: inline-block;");
            sb.AppendLf("    width: 2px;");
            sb.AppendLf("    height: 1em;");
            sb.AppendLf("    background-color: currentColor;");
            sb.AppendLf("    vertical-align: middle;");
            sb.AppendLf("}");
            // Word shows no inline mark for a paragraph-mark, formatting or section change: the
            // change bar is the only trace (it shows the detail in balloons, which HTML has not).
            // The range still marks the paragraph as changed. Word prints no brackets around it.
            sb.AppendLf($"span.{prefix}cxml-marker {{ display: none; }}");
            sb.AppendLf($"tr.{prefix}row-del {{ text-decoration: line-through; }}");
            // Word's default cell shading for cell insertions, deletions and merges.
            sb.AppendLf($"td.{prefix}cell-ins {{ background-color: #CCECFF; }}");
            sb.AppendLf($"td.{prefix}cell-del {{ background-color: #FFCCFF; text-decoration: line-through; }}");
            sb.AppendLf($"td.{prefix}cell-merge {{ background-color: #FFFFCC; }}");
            sb.AppendLf($".{prefix}changed-line {{ position: relative; }}");
            sb.AppendLf($".{prefix}changed-line::before {{");
            sb.AppendLf("    content: \"\";");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    top: 0;");
            sb.AppendLf("    bottom: 0;");
            sb.AppendLf($"    left: calc(-1 * (var(--{prefix}change-bar-indent, 0px) + {WordChangeBarOffset}));");
            sb.AppendLf("    border-left: 1px solid #000;");
            sb.AppendLf("}");

            var authors = wordDoc.MainDocumentPart?.Annotation<RevisionAuthorIndex>()?.Authors ?? new List<string>();
            for (var i = 0; i < authors.Count; i++)
                sb.AppendLf($".{prefix}author-{i} {{ color: {WordAuthorColor(settings, authors[i], i)}; }}");
            return sb.ToString();
        }

        private static string GenerateRevisionCss(WmlToHtmlConverterSettings settings, WordprocessingDocument wordDoc)
        {
            if (!settings.RenderTrackedChanges)
                return string.Empty;
            if (settings.RevisionPresentation == RevisionPresentation.Word)
                return GenerateWordRevisionCss(settings, wordDoc);

            var prefix = settings.RevisionCssClassPrefix ?? "rev-";
            var sb = new StringBuilder();
            sb.AppendLf();
            sb.AppendLf("/* Tracked Changes CSS */");

            // Insertions - underlined green text
            sb.AppendLf($"ins.{prefix}ins {{");
            sb.AppendLf("    text-decoration: underline;");
            sb.AppendLf("    color: #006400;");
            sb.AppendLf("    background-color: #e6ffe6;");
            sb.AppendLf("}");

            // Deletions - strikethrough red text
            sb.AppendLf($"del.{prefix}del {{");
            sb.AppendLf("    text-decoration: line-through;");
            sb.AppendLf("    color: #8b0000;");
            sb.AppendLf("    background-color: #ffe6e6;");
            sb.AppendLf("}");

            // Deletion marker (when content is hidden)
            sb.AppendLf($"span.{prefix}del-marker {{");
            sb.AppendLf("    display: inline-block;");
            sb.AppendLf("    width: 4px;");
            sb.AppendLf("    height: 1em;");
            sb.AppendLf("    background-color: #8b0000;");
            sb.AppendLf("    vertical-align: middle;");
            sb.AppendLf("}");

            // Move source - strikethrough purple text (content moved elsewhere)
            sb.AppendLf($"del.{prefix}move-from {{");
            sb.AppendLf("    text-decoration: line-through;");
            sb.AppendLf("    color: #4b0082;");
            sb.AppendLf("    background-color: #f0e6ff;");
            sb.AppendLf("}");

            // Move destination - underlined purple text (content moved here)
            sb.AppendLf($"ins.{prefix}move-to {{");
            sb.AppendLf("    text-decoration: underline;");
            sb.AppendLf("    color: #4b0082;");
            sb.AppendLf("    background-color: #e6f0ff;");
            sb.AppendLf("}");

            // Move from marker (when content is hidden)
            sb.AppendLf($"span.{prefix}move-from-marker {{");
            sb.AppendLf("    display: inline-block;");
            sb.AppendLf("    width: 4px;");
            sb.AppendLf("    height: 1em;");
            sb.AppendLf("    background-color: #4b0082;");
            sb.AppendLf("    vertical-align: middle;");
            sb.AppendLf("}");

            // Custom XML revision range boundaries (issue #538) — bracket glyphs in the owning
            // family's revision color. The glyph is CSS content so copied text stays clean.
            sb.AppendLf($"span.{prefix}cxml-marker {{");
            sb.AppendLf("    font-weight: bold;");
            sb.AppendLf("    cursor: help;");
            sb.AppendLf("}");
            sb.AppendLf($"span.{prefix}cxml-ins-start::before,");
            sb.AppendLf($"span.{prefix}cxml-del-start::before,");
            sb.AppendLf($"span.{prefix}cxml-move-from-start::before,");
            sb.AppendLf($"span.{prefix}cxml-move-to-start::before {{");
            sb.AppendLf("    content: \"\\27E6\";"); // ⟦
            sb.AppendLf("}");
            sb.AppendLf($"span.{prefix}cxml-ins-end::before,");
            sb.AppendLf($"span.{prefix}cxml-del-end::before,");
            sb.AppendLf($"span.{prefix}cxml-move-from-end::before,");
            sb.AppendLf($"span.{prefix}cxml-move-to-end::before {{");
            sb.AppendLf("    content: \"\\27E7\";"); // ⟧
            sb.AppendLf("}");
            sb.AppendLf($"span.{prefix}cxml-ins-start, span.{prefix}cxml-ins-end {{");
            sb.AppendLf("    color: #006400;");
            sb.AppendLf("}");
            sb.AppendLf($"span.{prefix}cxml-del-start, span.{prefix}cxml-del-end {{");
            sb.AppendLf("    color: #8b0000;");
            sb.AppendLf("}");
            sb.AppendLf($"span.{prefix}cxml-move-from-start, span.{prefix}cxml-move-from-end,");
            sb.AppendLf($"span.{prefix}cxml-move-to-start, span.{prefix}cxml-move-to-end {{");
            sb.AppendLf("    color: #4b0082;");
            sb.AppendLf("}");

            // Block-level property revisions (issue #539) — a goldenrod change bar / outline
            // in place of markup the block cannot strike or underline. Titles carry the detail.
            sb.AppendLf($".{prefix}para-format-change {{");
            sb.AppendLf("    border-left: 3px dotted #b8860b;");
            sb.AppendLf("    padding-left: 4px;");
            sb.AppendLf("}");
            sb.AppendLf($"table.{prefix}table-format-change {{");
            sb.AppendLf("    outline: 2px dotted #b8860b;");
            sb.AppendLf("    outline-offset: 1px;");
            sb.AppendLf("}");
            sb.AppendLf($"tr.{prefix}row-format-change {{");
            sb.AppendLf("    outline: 1px dotted #b8860b;");
            sb.AppendLf("}");
            sb.AppendLf($"td.{prefix}cell-format-change {{");
            sb.AppendLf("    outline: 1px dotted #b8860b;");
            sb.AppendLf("    outline-offset: -1px;");
            sb.AppendLf("}");
            sb.AppendLf($".{prefix}section-format-change {{");
            sb.AppendLf("    border-left: 3px dotted #b8860b;");
            sb.AppendLf("    padding-left: 4px;");
            sb.AppendLf("    color: #b8860b;");
            sb.AppendLf("    font-size: 0.85em;");
            sb.AppendLf("}");

            // Table row inserted
            sb.AppendLf($"tr.{prefix}row-ins {{");
            sb.AppendLf("    background-color: #e6ffe6;");
            sb.AppendLf("}");

            // Table row deleted
            sb.AppendLf($"tr.{prefix}row-del {{");
            sb.AppendLf("    background-color: #ffe6e6;");
            sb.AppendLf("    text-decoration: line-through;");
            sb.AppendLf("}");

            // Paragraph with inserted paragraph mark (paragraph was split)
            sb.AppendLf($".{prefix}para-ins {{");
            sb.AppendLf("    border-left: 3px solid #006400;");
            sb.AppendLf("    padding-left: 4px;");
            sb.AppendLf("}");

            // Paragraph with deleted paragraph mark (paragraphs were merged)
            sb.AppendLf($".{prefix}para-del {{");
            sb.AppendLf("    border-left: 3px solid #8b0000;");
            sb.AppendLf("    padding-left: 4px;");
            sb.AppendLf("}");

            // Deleted paragraph mark indicator (pilcrow)
            sb.AppendLf($"span.{prefix}para-mark-del {{");
            sb.AppendLf("    color: #8b0000;");
            sb.AppendLf("    font-size: 0.8em;");
            sb.AppendLf("    vertical-align: super;");
            sb.AppendLf("}");

            // Format changes (run property revisions)
            sb.AppendLf($"span.{prefix}format-change {{");
            sb.AppendLf("    border-bottom: 2px dotted #ffa500;");
            sb.AppendLf("    cursor: help;");
            sb.AppendLf("}");

            // Table cell inserted
            sb.AppendLf($"td.{prefix}cell-ins {{");
            sb.AppendLf("    background-color: #e6ffe6;");
            sb.AppendLf("}");

            // Table cell deleted
            sb.AppendLf($"td.{prefix}cell-del {{");
            sb.AppendLf("    background-color: #ffe6e6;");
            sb.AppendLf("    text-decoration: line-through;");
            sb.AppendLf("}");

            // Table cell merged
            sb.AppendLf($"td.{prefix}cell-merge {{");
            sb.AppendLf("    background-color: #fff0e6;");
            sb.AppendLf("    border: 2px dashed #ff8c00;");
            sb.AppendLf("}");

            // Author-specific colors if provided
            if (settings.AuthorColors != null)
            {
                foreach (var kvp in settings.AuthorColors)
                {
                    // Escape author name for use in CSS attribute selector
                    var safeAuthor = kvp.Key.Replace("\"", "\\\"");
                    sb.AppendLf($"[data-author=\"{safeAuthor}\"] {{");
                    sb.AppendLf($"    border-left: 3px solid {kvp.Value};");
                    sb.AppendLf($"    padding-left: 2px;");
                    sb.AppendLf("}");
                }
            }

            return sb.ToString();
        }

        private static string GenerateFootnoteCss(WmlToHtmlConverterSettings settings)
        {
            if (!settings.RenderFootnotesAndEndnotes)
                return string.Empty;

            var sb = new StringBuilder();
            sb.AppendLf();
            sb.AppendLf("/* Footnotes and Endnotes CSS */");

            // Footnote/Endnote reference links
            sb.AppendLf("a.footnote-ref, a.endnote-ref {");
            sb.AppendLf("    text-decoration: none;");
            sb.AppendLf("    color: inherit;");
            sb.AppendLf("}");

            // Footnotes section
            sb.AppendLf("section.footnotes, section.endnotes {");
            sb.AppendLf("    margin-top: 2em;");
            sb.AppendLf("    font-size: 0.9em;");
            sb.AppendLf("}");

            if (settings.RenderPagination == PaginationMode.Paginated)
            {
                sb.AppendLf("section.endnotes {");
                sb.AppendLf("    margin-top: 0;");
                sb.AppendLf("    font-size: inherit;");
                sb.AppendLf("}");
                sb.AppendLf("section.endnotes ol {");
                sb.AppendLf("    list-style-type: none;");
                sb.AppendLf("    margin: 0;");
                sb.AppendLf("}");
                sb.AppendLf("section.endnotes hr {");
                sb.AppendLf("    border: none;");
                sb.AppendLf("    height: 1px;");
                sb.AppendLf("    background-color: currentColor;");
                sb.AppendLf("    width: 2in;");
                sb.AppendLf("    max-width: 100%;");
                sb.AppendLf("    margin: 0 0 4pt 0;");
                sb.AppendLf("}");
            }

            // Footnote/Endnote list. Semantic lists nest the note bodies' own lists inside it, so
            // the rule then reaches only the notes list itself.
            sb.AppendLf(EmitsSemanticLists(settings)
                ? "section.footnotes > ol, section.endnotes > ol {"
                : "section.footnotes ol, section.endnotes ol {");
            sb.AppendLf("    padding-left: 1.5em;");
            sb.AppendLf("}");

            if (settings.RenderPagination == PaginationMode.Paginated)
                sb.AppendLf("section.endnotes ol { padding-left: 0; }");

            // Back reference links
            sb.AppendLf("a.footnote-backref, a.endnote-backref {");
            sb.AppendLf("    text-decoration: none;");
            sb.AppendLf("    color: #0066cc;");
            sb.AppendLf("    margin-left: 0.5em;");
            sb.AppendLf("}");

            // Per-page footnotes (for paginated mode)
            var prefix = settings.PaginationCssClassPrefix ?? "page-";
            sb.AppendLf();
            sb.AppendLf("/* Per-page Footnotes (Paginated Mode) */");

            // Page footnotes container. The note area is bottom-anchored at the body band's foot,
            // so every point of extra leading or trailing space inside it lifts the visible ink
            // off the bottom margin. Word's FootnoteText style is single-spaced (w:line 240 auto);
            // `normal` matches that, where a web-style 1.4 floated the notes ~5px high per line.
            sb.AppendLf($".{prefix}footnotes {{");
            sb.AppendLf("    font-size: 0.85em;");
            sb.AppendLf("    line-height: normal;");
            sb.AppendLf("}");

            // Separator line above footnotes - using background instead of border
            // to avoid subpixel rendering issues that can cause the line to disappear during scrolling
            sb.AppendLf($".{prefix}footnotes hr {{");
            sb.AppendLf("    border: none;");
            sb.AppendLf("    height: 1px;");
            sb.AppendLf("    background-color: #999;");
            // Word's built-in footnote separator is two inches long. A percentage makes the
            // rule drift with paper size/margins (6.5in Letter text yielded 2.145in) and does
            // not match either Word or LibreOffice's fixed default separator.
            sb.AppendLf("    width: 2in;");
            sb.AppendLf("    max-width: 100%;");
            // Word draws the separator on the baseline of one empty FootnoteText line, putting the
            // rule roughly a descent-plus-ascent (~6-8px) above the first note's ink; 6pt doubled it.
            sb.AppendLf("    margin: 0 0 3pt 0;");
            sb.AppendLf("    opacity: 0.6;");
            sb.AppendLf("}");
            // A stock separator is a mark on an otherwise empty line. Its shell reserves
            // that font's natural line; the rule retains the existing gap above note text.
            sb.AppendLf($".{prefix}footnotes .footnote-separator-line hr {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    bottom: 0;");
            sb.AppendLf("}");
            // A continuation separator spans the text column; Word's ordinary
            // separator remains the calibrated two-inch rule above. Both the
            // converter-produced story wrapper and the paginator fallback carry
            // the same kind attribute so measurement and paint select one rule.
            // Descendant selectors only: this CSS is serialized as XML, so a `>`
            // child combinator ships as `&gt;` and the browser drops the rule
            // (GeneratedCssEscapingTests).
            sb.AppendLf($".{prefix}footnotes [data-footnote-separator=\"continuation\"] hr,");
            sb.AppendLf($".{prefix}footnotes hr[data-footnote-separator=\"continuation\"] {{");
            sb.AppendLf("    width: 100%;");
            sb.AppendLf("}");

            // Individual footnote item (in registry and on page). Word stacks notes with no
            // spacing of its own — any inter-note gap belongs to the FootnoteText paragraph's
            // w:spacing, which the paragraph carries inline when nonzero.
            //
            // The note's lines are its paragraph's, as in Word, where the number is a run of the
            // FootnoteText paragraph. The item and its content wrapper are set in the page's default
            // font, and a strut in that font made the note's line box taller than the paragraph's own,
            // which lifted the bottom-anchored text about a pixel above Word's (issue #955). So the item
            // contributes no strut (line-height 0), and the wrapper generates no box and hands `normal`
            // back to the paragraph, whose own font then sizes its lines. The number, inside the
            // paragraph, declares its own zero line height below.
            sb.AppendLf(".footnote-item {");
            sb.AppendLf("    margin-bottom: 0;");
            sb.AppendLf("    line-height: 0;");
            sb.AppendLf("}");

            // Footnote number - inline with superscript styling. It is the first content of the
            // note's first paragraph, so it does not inherit the item's zero line height; it
            // declares its own, so a raised number cannot grow the paragraph's line (issue #955).
            sb.AppendLf(".footnote-number {");
            sb.AppendLf("    font-weight: normal;");
            sb.AppendLf("    display: inline;");
            sb.AppendLf("    line-height: 0;");
            sb.AppendLf($"    vertical-align: {ScriptRaiseCss(superscript: true)};");
            sb.AppendLf($"    font-size: {ScriptSizeCss};");
            sb.AppendLf("    margin-right: 2pt;");
            sb.AppendLf("}");

            // A number rendered from the note's own reference run carries that run's size and
            // raise (issue #1003); the generic styling above would shrink and raise it again.
            sb.AppendLf(".footnote-number[data-note-run] {");
            sb.AppendLf("    vertical-align: baseline;");
            sb.AppendLf("    font-size: inherit;");
            sb.AppendLf("    margin-right: 0;");
            sb.AppendLf("}");

            // Footnote content (inline with number)
            sb.AppendLf(".footnote-content {");
            sb.AppendLf("    display: contents;");
            sb.AppendLf("    line-height: normal;");
            sb.AppendLf("}");

            // No rule targets the note paragraphs themselves. The number is a run of the first
            // paragraph, as in Word (issue #1130), so every paragraph is an ordinary block whose
            // resolved classes alone set its display, indentation and spacing. A generic inset or
            // gap outranked those classes and moved later note lines (issue #1120); forcing the
            // first paragraph inline, to share a line with a number rendered beside it, made it
            // ignore its own margins and text-indent.
            //
            // Generated CSS must avoid characters XML escapes: the stylesheet is the VALUE of an
            // h:style element, so a `>` child combinator reaches the browser as `&gt;` and the
            // rule is silently dropped. NoGeneratedCssIsXmlEscaped pins that.

            // The one exception: the spacing after the note area's last paragraph. The area is
            // bottom-anchored, and the reference renderers set that paragraph's last line on the
            // bottom margin; counting its spacing after lifted every page's notes by it (6pt for
            // the common FootnoteText style) and reserved that much body space (issue #1130).
            // The engine measures and paints the same tree, so both see this.
            sb.AppendLf($".{prefix}footnotes .footnote-item:last-child .footnote-content p:last-of-type {{");
            sb.AppendLf("    margin-bottom: 0 !important;");
            sb.AppendLf("}");

            return sb.ToString();
        }

        private static string GenerateHeaderFooterCss(WmlToHtmlConverterSettings settings)
        {
            if (!settings.RenderHeadersAndFooters)
                return string.Empty;

            var sb = new StringBuilder();
            sb.AppendLf();
            sb.AppendLf("/* Document Headers and Footers CSS */");

            // Document header
            sb.AppendLf("header.document-header {");
            sb.AppendLf("    margin-bottom: 1.5em;");
            sb.AppendLf("    padding-bottom: 0.5em;");
            sb.AppendLf("    border-bottom: 1px solid #ccc;");
            sb.AppendLf("}");

            // Document footer
            sb.AppendLf("footer.document-footer {");
            sb.AppendLf("    margin-top: 1.5em;");
            sb.AppendLf("    padding-top: 0.5em;");
            sb.AppendLf("    border-top: 1px solid #ccc;");
            sb.AppendLf("    font-size: 0.9em;");
            sb.AppendLf("}");

            return sb.ToString();
        }

        private static string GenerateCommentCss(WmlToHtmlConverterSettings settings)
        {
            if (!settings.RenderComments)
                return string.Empty;

            var prefix = settings.CommentCssClassPrefix ?? "comment-";
            var sb = new StringBuilder();
            sb.AppendLf();
            sb.AppendLf("/* Comments CSS */");

            // Comment highlights (the highlighted text in the document)
            sb.AppendLf($"span.{prefix}highlight {{");
            sb.AppendLf("    background-color: #fff9c4;");
            sb.AppendLf("    border-bottom: 2px solid #fbc02d;");
            sb.AppendLf("}");

            // Comment marker (the [1] reference link)
            sb.AppendLf($"a.{prefix}marker {{");
            sb.AppendLf("    color: #1976d2;");
            sb.AppendLf("    text-decoration: none;");
            sb.AppendLf("    margin-left: 2px;");
            sb.AppendLf("}");

            sb.AppendLf($"a.{prefix}marker:hover {{");
            sb.AppendLf("    text-decoration: underline;");
            sb.AppendLf("}");

            // Comments section (EndnoteStyle mode)
            sb.AppendLf($"aside.{prefix.TrimEnd('-')}s-section {{");
            sb.AppendLf("    margin-top: 2em;");
            sb.AppendLf("    padding-top: 1em;");
            sb.AppendLf("    border-top: 2px solid #ccc;");
            sb.AppendLf("}");

            sb.AppendLf($"aside.{prefix.TrimEnd('-')}s-section h2 {{");
            sb.AppendLf("    font-size: 1.2em;");
            sb.AppendLf("    margin-bottom: 0.5em;");
            sb.AppendLf("}");

            sb.AppendLf($"ol.{prefix.TrimEnd('-')}s-list {{");
            sb.AppendLf("    list-style: none;");
            sb.AppendLf("    padding: 0;");
            sb.AppendLf("}");

            // Individual comment item
            sb.AppendLf($"li.{prefix.TrimEnd('-')} {{");
            sb.AppendLf("    margin-bottom: 1em;");
            sb.AppendLf("    padding: 0.75em;");
            sb.AppendLf("    background-color: #f5f5f5;");
            sb.AppendLf("    border-left: 3px solid #1976d2;");
            sb.AppendLf("    border-radius: 0 4px 4px 0;");
            sb.AppendLf("}");

            // Comment topology (issue #540): replies nest beneath their parent, resolved
            // comments read as settled rather than live.
            sb.AppendLf($"ol.{prefix}replies {{");
            sb.AppendLf("    list-style: none;");
            sb.AppendLf("    margin: 0.75em 0 0 0;");
            sb.AppendLf("    padding-left: 1.5em;");
            sb.AppendLf("    border-left: 2px solid #bbdefb;");
            sb.AppendLf("}");

            sb.AppendLf($".{prefix}resolved {{");
            sb.AppendLf("    opacity: 0.65;");
            sb.AppendLf("}");

            sb.AppendLf($"span.{prefix}resolved-badge {{");
            sb.AppendLf("    background-color: #2e7d32;");
            sb.AppendLf("    color: #fff;");
            sb.AppendLf("    border-radius: 8px;");
            sb.AppendLf("    padding: 0 0.5em;");
            sb.AppendLf("    font-size: 0.85em;");
            sb.AppendLf("}");

            sb.AppendLf($"div.{prefix}margin-replies {{");
            sb.AppendLf("    margin-top: 0.5em;");
            sb.AppendLf("}");

            // Comment header
            sb.AppendLf($"div.{prefix}header {{");
            sb.AppendLf("    display: flex;");
            sb.AppendLf("    align-items: center;");
            sb.AppendLf("    gap: 0.5em;");
            sb.AppendLf("    margin-bottom: 0.5em;");
            sb.AppendLf("    font-size: 0.85em;");
            sb.AppendLf("}");

            sb.AppendLf($"span.{prefix}author {{");
            sb.AppendLf("    font-weight: bold;");
            sb.AppendLf("    color: #1976d2;");
            sb.AppendLf("}");

            sb.AppendLf($"span.{prefix}date {{");
            sb.AppendLf("    color: #666;");
            sb.AppendLf("}");

            sb.AppendLf($"a.{prefix}backref {{");
            sb.AppendLf("    margin-left: auto;");
            sb.AppendLf("    text-decoration: none;");
            sb.AppendLf("    color: #1976d2;");
            sb.AppendLf("}");

            // Comment body
            sb.AppendLf($"div.{prefix}body p {{");
            sb.AppendLf("    margin: 0;");
            sb.AppendLf("}");

            // Inline mode - tooltip on hover
            sb.AppendLf($"span.{prefix}highlight[title] {{");
            sb.AppendLf("    cursor: help;");
            sb.AppendLf("}");

            // Margin mode styles
            if (settings.CommentRenderMode == CommentRenderMode.Margin)
            {
                sb.AppendLf();
                sb.AppendLf("/* Margin Mode Comments */");

                // Container that holds both content and margin
                sb.AppendLf($"div.{prefix}margin-container {{");
                sb.AppendLf("    display: flex;");
                sb.AppendLf("    flex-direction: row;");
                sb.AppendLf("    gap: 1em;");
                sb.AppendLf("}");

                // Main content area
                sb.AppendLf($"div.{prefix}margin-content {{");
                sb.AppendLf("    flex: 1;");
                sb.AppendLf("    min-width: 0;");
                sb.AppendLf("}");

                // Margin column for comments
                sb.AppendLf($"aside.{prefix}margin-column {{");
                sb.AppendLf("    width: 250px;");
                sb.AppendLf("    flex-shrink: 0;");
                sb.AppendLf("    position: relative;");
                sb.AppendLf("}");

                // Individual margin comment
                sb.AppendLf($"div.{prefix}margin-note {{");
                sb.AppendLf("    position: relative;");
                sb.AppendLf("    margin-bottom: 0.5em;");
                sb.AppendLf("    padding: 0.5em;");
                sb.AppendLf("    background-color: #fff9c4;");
                sb.AppendLf("    border-left: 3px solid #fbc02d;");
                sb.AppendLf("    border-radius: 0 4px 4px 0;");
                sb.AppendLf("    font-size: 0.85rem;");
                sb.AppendLf("    box-shadow: 0 1px 3px rgba(0,0,0,0.1);");
                sb.AppendLf("}");

                // A nested reply is part of its parent's note: a separator, not another box, so
                // its text keeps the root note's width at every nesting level. A reply that a
                // malformed parent graph renders at top level keeps the full note box.
                sb.AppendLf($"div.{prefix}margin-replies > div.{prefix}margin-reply {{");
                sb.AppendLf("    margin: 0;");
                sb.AppendLf("    padding: 0.5em 0 0;");
                sb.AppendLf("    background: none;");
                sb.AppendLf("    border: 0;");
                sb.AppendLf("    border-top: 1px solid rgba(0,0,0,0.1);");
                sb.AppendLf("    border-radius: 0;");
                sb.AppendLf("    box-shadow: none;");
                sb.AppendLf("}");

                // Margin comment header
                sb.AppendLf($"div.{prefix}margin-note-header {{");
                sb.AppendLf("    display: flex;");
                sb.AppendLf("    justify-content: space-between;");
                sb.AppendLf("    flex-wrap: wrap;");
                sb.AppendLf("    gap: 0.25em 0.5em;");
                sb.AppendLf("    min-width: 0;");
                sb.AppendLf("    align-items: center;");
                sb.AppendLf("    margin-bottom: 0.25em;");
                sb.AppendLf("    font-size: 0.9em;");
                sb.AppendLf("}");

                // Every header item must fit even when the review column is narrow.
                sb.AppendLf($"div.{prefix}margin-note-header * {{");
                sb.AppendLf("    min-width: 0;");
                sb.AppendLf("    max-width: 100%;");
                sb.AppendLf("    box-sizing: border-box;");
                sb.AppendLf("    overflow-wrap: anywhere;");
                sb.AppendLf("}");

                sb.AppendLf($"span.{prefix}margin-author {{");
                sb.AppendLf("    font-weight: bold;");
                sb.AppendLf("    color: #f57f17;");
                sb.AppendLf("}");

                sb.AppendLf($"span.{prefix}margin-date {{");
                sb.AppendLf("    color: #666;");
                sb.AppendLf("    font-size: 0.85em;");
                sb.AppendLf("}");

                // Margin comment body
                sb.AppendLf($"div.{prefix}margin-note-body {{");
                sb.AppendLf("    color: #333;");
                sb.AppendLf("}");

                sb.AppendLf($"div.{prefix}margin-note-body p {{");
                sb.AppendLf("    margin: 0;");
                sb.AppendLf("}");

                // Back reference link
                sb.AppendLf($"a.{prefix}margin-backref {{");
                sb.AppendLf("    color: #1976d2;");
                sb.AppendLf("    text-decoration: none;");
                sb.AppendLf("    font-size: 0.85em;");
                sb.AppendLf("}");

                sb.AppendLf($"a.{prefix}margin-backref:hover {{");
                sb.AppendLf("    text-decoration: underline;");
                sb.AppendLf("}");

                // Highlighted text in margin mode - add anchor styling
                sb.AppendLf($"span.{prefix}highlight[data-comment-id] {{");
                sb.AppendLf("    cursor: pointer;");
                sb.AppendLf("}");

                // Print styles for margin mode
                sb.AppendLf("@media print {");
                sb.AppendLf($"    div.{prefix}margin-container {{");
                sb.AppendLf("        display: block;");
                sb.AppendLf("    }");
                sb.AppendLf($"    aside.{prefix}margin-column {{");
                sb.AppendLf("        width: auto;");
                sb.AppendLf("        page-break-inside: avoid;");
                sb.AppendLf("    }");
                sb.AppendLf("}");
            }

            return sb.ToString();
        }

        private static string GeneratePaginationCss(WmlToHtmlConverterSettings settings)
        {
            if (settings.RenderPagination != PaginationMode.Paginated)
                return string.Empty;

            var prefix = settings.PaginationCssClassPrefix ?? "page-";
            var scale = settings.PaginationScale > 0 ? settings.PaginationScale : 1.0;
            var sb = new StringBuilder();

            sb.AppendLf();
            sb.AppendLf("/* Pagination CSS */");

            // CSS variable for scale
            sb.AppendLf(":root {");
            sb.AppendLf(string.Format(NumberFormatInfo.InvariantInfo, "    --{0}scale: {1:F2};", prefix, scale));
            sb.AppendLf("}");

            // Staging area - hidden for measurement by client-side JavaScript
            sb.AppendLf($".{prefix}staging {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    left: -9999px;");
            sb.AppendLf("    visibility: hidden;");
            sb.AppendLf("}");

            // Main container with dark background (PDF.js style)
            sb.AppendLf($".{prefix}container {{");
            sb.AppendLf("    display: flex;");
            sb.AppendLf("    flex-direction: column;");
            sb.AppendLf("    align-items: center;");
            sb.AppendLf("    gap: 20px;");
            sb.AppendLf("    padding: 20px;");
            sb.AppendLf("    background: #525659;");
            sb.AppendLf("    min-height: 100vh;");
            sb.AppendLf("}");

            // Page box with shadow
            sb.AppendLf($".{prefix}box {{");
            sb.AppendLf("    background: white;");
            sb.AppendLf("    box-shadow: 0 2px 8px rgba(0,0,0,0.3);");
            sb.AppendLf("    position: relative;");
            sb.AppendLf("    overflow: hidden;");
            sb.AppendLf("    box-sizing: border-box;");
            sb.AppendLf("}");

            // Content area within page
            sb.AppendLf($".{prefix}content {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    overflow-x: visible;");
            sb.AppendLf("    overflow-y: clip;");
            sb.AppendLf("    transform-origin: top left;");
            sb.AppendLf("}");

            // Header band. Word measures w:header from the paper's top edge to the TOP of the
            // header story, which then grows downward — so the band is top-anchored and
            // top-aligned. The paginator supplies the page-specific top/height; anchoring it to
            // the top margin instead would pull the header down onto the body text.
            sb.AppendLf($".{prefix}header {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    overflow: hidden;");
            sb.AppendLf("    box-sizing: border-box;");
            sb.AppendLf("    display: flex;");
            sb.AppendLf("    flex-direction: column;");
            sb.AppendLf("    justify-content: flex-start;");
            sb.AppendLf("}");

            // Footer band — the mirror: w:footer is the distance to the BOTTOM of the footer
            // story, which grows upward, so the band is bottom-anchored and bottom-aligned.
            sb.AppendLf($".{prefix}footer {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    overflow: hidden;");
            sb.AppendLf("    box-sizing: border-box;");
            sb.AppendLf("    display: flex;");
            sb.AppendLf("    flex-direction: column;");
            sb.AppendLf("    justify-content: flex-end;");
            sb.AppendLf("}");

            // Page number indicator
            sb.AppendLf($".{prefix}number {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    bottom: 8px;");
            sb.AppendLf("    width: 100%;");
            sb.AppendLf("    text-align: center;");
            sb.AppendLf("    font-size: 11px;");
            sb.AppendLf("    color: #666;");
            sb.AppendLf("    pointer-events: none;");
            sb.AppendLf("}");

            // Hide system page number when page has a document footer
            sb.AppendLf($".{prefix}box:has(.{prefix}footer) .{prefix}number {{");
            sb.AppendLf("    display: none;");
            sb.AppendLf("}");

            // Page break marker (rendered by client-side as separator)
            sb.AppendLf($".{prefix}break {{");
            sb.AppendLf("    display: none;"); // Hidden in staging; processed by pagination engine
            sb.AppendLf("}");

            // Column break marker
            sb.AppendLf($".{prefix}column-break {{");
            sb.AppendLf("    display: none;");
            sb.AppendLf("}");

            // The viewer uses a flex column and scaled boxes on screen. Those layout
            // affordances can introduce blank physical pages when the paginated view is
            // captured with a browser's print/PDF path, so restore document-page layout
            // only for print. The conversion bridge enables GeneratePageCss for paginated
            // documents so Chromium also receives each document section's physical page size.
            sb.AppendLf("@media print {");
            sb.AppendLf($"    .{prefix}container {{");
            sb.AppendLf("        display: block;");
            sb.AppendLf("        gap: 0;");
            sb.AppendLf("        padding: 0;");
            sb.AppendLf("        background: transparent;");
            sb.AppendLf("        min-height: 0;");
            sb.AppendLf("    }");
            sb.AppendLf($"    .{prefix}box {{");
            sb.AppendLf("        zoom: 1 !important;");
            sb.AppendLf("        transform: none !important;");
            sb.AppendLf("        margin: 0 !important;");
            sb.AppendLf("        box-shadow: none;");
            sb.AppendLf("    }");
            sb.AppendLf($"    .{prefix}box + .{prefix}box {{");
            sb.AppendLf("        break-before: page;");
            sb.AppendLf("        page-break-before: always;");
            sb.AppendLf("    }");
            sb.AppendLf("}");

            return sb.ToString();
        }

        /// <summary>
        /// Generates @page CSS rule with document page dimensions and margins. Paginated output
        /// uses zero outer margin because its fixed page boxes already apply section margins.
        /// </summary>
        private static string GeneratePageCss(WmlToHtmlConverterSettings settings, WordprocessingDocument wordDoc)
        {
            if (!settings.GeneratePageCss)
                return string.Empty;

            // Get the document body
            var body = wordDoc.MainDocumentPart?.GetXDocument()?.Root?.Element(W.body);
            if (body == null)
                return string.Empty;

            // A paginated document already has one fixed-size page box per logical page. The
            // browser can switch physical paper only through named @page rules, selected by the
            // page box's section index. Keep the existing single global rule for the common
            // uniform-size case, but do not force a portrait page onto a landscape section.
            if (settings.RenderPagination == PaginationMode.Paginated &&
                !HasUniformMainStoryPageSize(wordDoc))
            {
                return GenerateNamedPaginatedPageCss(body, settings);
            }

            // Find section properties (body-level sectPr or last paragraph's sectPr)
            var sectPr = body.Element(W.sectPr) ??
                         body.Elements(W.p).LastOrDefault()?.Element(W.pPr)?.Element(W.sectPr);

            // Extract page dimensions
            var dims = PageDimensions.FromSectionProperties(sectPr, SettingsRoot(wordDoc));

            var sb = new StringBuilder();
            sb.AppendLf();
            sb.AppendLf("/* Page CSS for print */");
            sb.AppendLf("@page {");

            sb.AppendLf($"    size: {PageLengthCss(dims.PageWidthPt)} {PageLengthCss(dims.PageHeightPt)};");

            if (settings.RenderPagination == PaginationMode.Paginated)
            {
                // The paginator has already positioned content within each page box using the
                // Word section margins. Reapplying them to the physical print page shrinks the
                // box and can spill an A4 page onto an extra Letter-sized PDF page.
                sb.AppendLf("    margin: 0;");
            }
            else
            {
                // Generate margin (top right bottom left) for continuous HTML, where the
                // browser's physical page margin is the only representation of section margins.
                sb.AppendLf($"    margin: {PageLengthCss(dims.MarginTopPt)} {PageLengthCss(dims.MarginRightPt)} " +
                    $"{PageLengthCss(dims.MarginBottomPt)} {PageLengthCss(dims.MarginLeftPt)};");
            }

            sb.AppendLf("}");

            return sb.ToString();
        }

        /// <summary>
        /// Emits one named physical page per main-story section and attaches it to the matching
        /// page-box class. The TypeScript paginator copies the section index from its staging
        /// container to every final page box, so a sequence such as portrait → landscape →
        /// portrait becomes three correctly sized PDF page groups in Chromium.
        /// </summary>
        private static string GenerateNamedPaginatedPageCss(XElement body,
            WmlToHtmlConverterSettings settings)
        {
            var sectionDimensions = CollectSectionData(body)
                .Select(section => PageDimensions.FromSectionProperties(section.sectPr))
                .ToList();
            var prefix = settings.PaginationCssClassPrefix ?? "page-";
            var sb = new StringBuilder();

            sb.AppendLf();
            sb.AppendLf("/* Named page CSS for mixed-size paginated sections */");
            for (int sectionIndex = 0; sectionIndex < sectionDimensions.Count; sectionIndex++)
            {
                var dims = sectionDimensions[sectionIndex];
                sb.AppendLf($"@page docxodus-section-{sectionIndex} {{");
                sb.AppendLf($"    size: {PageLengthCss(dims.PageWidthPt)} {PageLengthCss(dims.PageHeightPt)};");
                // Section margins are already represented inside each fixed page box.
                sb.AppendLf("    margin: 0;");
                sb.AppendLf("}");
            }

            sb.AppendLf("@media print {");
            for (int sectionIndex = 0; sectionIndex < sectionDimensions.Count; sectionIndex++)
            {
                sb.AppendLf($"    .{prefix}box[data-section-index=\"{sectionIndex}\"] {{");
                sb.AppendLf($"        page: docxodus-section-{sectionIndex};");
                sb.AppendLf("    }");
            }
            sb.AppendLf("}");

            return sb.ToString();
        }

        internal static bool HasUniformMainStoryPageSize(WordprocessingDocument wordDoc)
        {
            var body = wordDoc.MainDocumentPart?.GetXDocument().Root?.Element(W.body);
            if (body == null)
                return false;

            // Match pagination's main-story traversal: it recognizes section breaks inside
            // tables but intentionally excludes floating text-box stories.
            var sectionDimensions = CollectSectionData(body)
                .Select(section => PageDimensions.FromSectionProperties(section.sectPr))
                .ToList();
            var first = sectionDimensions[0];
            return sectionDimensions.Skip(1).All(section =>
                section.PageWidthPt == first.PageWidthPt &&
                section.PageHeightPt == first.PageHeightPt);
        }

        private static string GenerateAnnotationCss(WmlToHtmlConverterSettings settings)
        {
            if (!settings.RenderAnnotations)
                return string.Empty;

            var prefix = settings.AnnotationCssClassPrefix ?? "annot-";
            var sb = new StringBuilder();

            sb.AppendLf();
            sb.AppendLf("/* Custom Annotations CSS */");

            // Annotation highlight base
            sb.AppendLf($".{prefix}highlight {{");
            sb.AppendLf("    position: relative;");
            sb.AppendLf("    display: inline;");
            sb.AppendLf("    background-color: color-mix(in srgb, var(--annot-color, #FFFF00) 35%, transparent);");
            sb.AppendLf("    border-bottom: 2px solid var(--annot-color, #FFFF00);");
            sb.AppendLf("    padding: 1px 2px;");
            sb.AppendLf("    border-radius: 2px;");
            sb.AppendLf("    transition: background-color 0.15s ease;");
            sb.AppendLf("}");

            // Hover state
            sb.AppendLf($".{prefix}highlight:hover {{");
            sb.AppendLf("    background-color: color-mix(in srgb, var(--annot-color, #FFFF00) 50%, transparent);");
            sb.AppendLf("}");

            // Floating label above highlight
            sb.AppendLf($".{prefix}label {{");
            sb.AppendLf("    position: absolute;");
            sb.AppendLf("    top: -1.7em;");
            sb.AppendLf("    left: 0;");
            sb.AppendLf("    font-size: 0.7em;");
            sb.AppendLf("    font-weight: 600;");
            sb.AppendLf("    background: var(--annot-color, #FFFF00);");
            sb.AppendLf("    color: #000;");
            sb.AppendLf("    padding: 2px 6px;");
            sb.AppendLf("    border-radius: 3px;");
            sb.AppendLf("    white-space: nowrap;");
            sb.AppendLf("    box-shadow: 0 1px 3px rgba(0,0,0,0.2);");
            sb.AppendLf("    z-index: 100;");
            sb.AppendLf("    pointer-events: none;");
            sb.AppendLf("    line-height: 1.2;");
            sb.AppendLf("}");

            // Only show label on first segment of multi-paragraph annotations
            sb.AppendLf($".{prefix}continuation .{prefix}label,");
            sb.AppendLf($".{prefix}end .{prefix}label {{");
            sb.AppendLf("    display: none;");
            sb.AppendLf("}");

            // Inline label mode
            sb.AppendLf($".{prefix}highlight[data-label-mode=\"inline\"] .{prefix}label {{");
            sb.AppendLf("    position: static;");
            sb.AppendLf("    display: inline;");
            sb.AppendLf("    margin-right: 4px;");
            sb.AppendLf("    font-size: 0.8em;");
            sb.AppendLf("    vertical-align: middle;");
            sb.AppendLf("}");

            // Tooltip mode - show on hover
            sb.AppendLf($".{prefix}highlight[data-label-mode=\"tooltip\"] .{prefix}label {{");
            sb.AppendLf("    display: none;");
            sb.AppendLf("    top: auto;");
            sb.AppendLf("    bottom: 100%;");
            sb.AppendLf("    margin-bottom: 4px;");
            sb.AppendLf("}");

            sb.AppendLf($".{prefix}highlight[data-label-mode=\"tooltip\"]:hover .{prefix}label {{");
            sb.AppendLf("    display: block;");
            sb.AppendLf("}");

            // No label mode
            sb.AppendLf($".{prefix}highlight[data-label-mode=\"none\"] .{prefix}label {{");
            sb.AppendLf("    display: none;");
            sb.AppendLf("}");

            // Handle nested/overlapping annotations
            sb.AppendLf($".{prefix}highlight .{prefix}highlight {{");
            sb.AppendLf("    background: none;");
            sb.AppendLf("    border-bottom-style: dashed;");
            sb.AppendLf("    padding: 0;");
            sb.AppendLf("}");

            // Ensure labels don't overlap badly for nested annotations
            sb.AppendLf($".{prefix}highlight .{prefix}highlight .{prefix}label {{");
            sb.AppendLf("    top: -3.2em;");
            sb.AppendLf("}");

            return sb.ToString();
        }

        /// <summary>
        /// The always-emitted stylesheet that makes the converter's own HTML lay out the way a
        /// word processor lays out the source document. It carries only rules that encode Word's
        /// layout model, never presentation choices — a consumer's <c>GeneralCss</c>/<c>AdditionalCss</c>
        /// both follow it in the style element and therefore win a specificity tie.
        /// </summary>
        /// <remarks>
        /// Word's layout invariants have no matching CSS defaults:
        ///
        /// 1. <b>A word wider than its column is broken, not overflowed.</b> Word and LibreOffice
        ///    break an over-long word at the column edge. CSS's initial <c>overflow-wrap: normal</c>
        ///    instead lets it run past the margin, which is what a reader sees as text escaping the
        ///    page — most visibly after enlarging a run's font size.
        /// 2. <b>Automatic tables fit their text column.</b> CSS auto layout lets a cell's widest
        ///    unbreakable word grow the table. <c>max-width: 100%</c> plus
        ///    <c>overflow-wrap: anywhere</c> on cells lowers that min-content floor. Authored fixed
        ///    DXA widths instead retain their overhang into the margins, even beyond the paper;
        ///    <c>ProcessTable</c> supplies fixed layout and removes the automatic width cap.
        /// 3. <b>A superscript or subscript does not make its line taller.</b> Word rides them
        ///    inside the existing line box; a paragraph does not open up because it happens to
        ///    carry a footnote reference. CSS instead counts the RAISED inline box when it sizes
        ///    the line box, so the line grows and every glyph on it shifts down. Zeroing the
        ///    line-height of the raised box removes it from that calculation while leaving its
        ///    own glyph untouched — the same device the converter already uses to keep the two
        ///    compacted pieces of a <c>w:br</c> from contributing a line box.
        /// 4. <b>The device does not resize the document's text.</b> Chrome on Android runs a
        ///    "text autosizer" (driven by the OS/browser Text-scaling accessibility setting and
        ///    the minimum-font-size preference) that multiplies the font size of text-heavy
        ///    blocks — while the section's authored column width stays fixed, so every line
        ///    re-breaks and the render no longer matches what the document says (garbling
        ///    fixed-grid content outright). A word processor never inflates document text; the
        ///    viewer's zoom is the legibility affordance. <c>text-size-adjust: 100%</c> is the
        ///    standard opt-out. It is a non-inherited property that Blink consults on the
        ///    autosizing cluster ROOTS it picks itself (observed on Android: a rule on an
        ///    intermediate ancestor such as the editor chrome's root does NOT protect the
        ///    document inside it), so it is emitted on every element of the document rather
        ///    than only on <c>body</c>.
        /// 5. <b>Ordinary spaces retain their width and their breakability.</b> Nonbreaking-space
        ///    substitution changes justification and soft wrapping. Preserve source characters and
        ///    use <c>white-space: pre-wrap</c> on runs, including for direct converter callers.
        /// 6. <b>Text is neither kerned nor ligated unless its run asks.</b> Word kerns a run only
        ///    through <c>w:kern</c> and forms ligatures only through <c>w14:ligatures</c>, while
        ///    browsers apply both by default. Narrower kerned or ligated words change where lines
        ///    wrap. <c>DefineRunStyle</c> turns each feature back on for the runs that ask.
        /// </remarks>
        private static string GenerateDocumentLayoutCss()
        {
            var sb = new StringBuilder();
            sb.AppendLf("/* Document layout CSS — Word's layout invariants, which CSS defaults do not match. */");
            sb.AppendLf("body {");
            sb.AppendLf("    overflow-wrap: break-word;");
            sb.AppendLf("    font-kerning: none;");
            sb.AppendLf("    font-variant-ligatures: none;");
            sb.AppendLf("}");
            sb.AppendLf("span {");
            sb.AppendLf("    white-space: pre-wrap;");
            sb.AppendLf("}");
            sb.AppendLf("body, body * {");
            sb.AppendLf("    -webkit-text-size-adjust: 100%;");
            sb.AppendLf("    text-size-adjust: 100%;");
            sb.AppendLf("}");
            sb.AppendLf("table {");
            sb.AppendLf("    max-width: 100%;");
            sb.AppendLf("}");
            sb.AppendLf("td, th {");
            sb.AppendLf("    overflow-wrap: anywhere;");
            sb.AppendLf("}");
            sb.AppendLf("sup, sub {");
            sb.AppendLf("    line-height: 0;");
            sb.AppendLf("}");
            return sb.ToString();
        }

        private static string GenerateUnsupportedContentCss(WmlToHtmlConverterSettings settings)
        {
            if (!settings.RenderUnsupportedContentPlaceholders)
                return string.Empty;

            var prefix = settings.UnsupportedContentCssClassPrefix ?? "unsupported-";
            var sb = new StringBuilder();

            sb.AppendLf();
            sb.AppendLf("/* Unsupported Content Placeholders CSS */");

            // Base placeholder style
            sb.AppendLf($".{prefix}placeholder {{");
            sb.AppendLf("    display: inline-block;");
            sb.AppendLf("    background-color: #fff3cd;");
            sb.AppendLf("    border: 1px dashed #856404;");
            sb.AppendLf("    border-radius: 3px;");
            sb.AppendLf("    padding: 2px 6px;");
            sb.AppendLf("    font-family: monospace;");
            sb.AppendLf("    font-size: 0.85em;");
            sb.AppendLf("    color: #856404;");
            sb.AppendLf("    cursor: help;");
            sb.AppendLf("    vertical-align: middle;");
            sb.AppendLf("}");

            // Image placeholders (green)
            sb.AppendLf($".{prefix}image {{");
            sb.AppendLf("    background-color: #d4edda;");
            sb.AppendLf("    border-color: #28a745;");
            sb.AppendLf("    color: #155724;");
            sb.AppendLf("}");

            // Math placeholders (blue)
            sb.AppendLf($".{prefix}math {{");
            sb.AppendLf("    background-color: #d1ecf1;");
            sb.AppendLf("    border-color: #17a2b8;");
            sb.AppendLf("    color: #0c5460;");
            sb.AppendLf("}");

            // Form field placeholders (gray)
            sb.AppendLf($".{prefix}form {{");
            sb.AppendLf("    background-color: #e2e3e5;");
            sb.AppendLf("    border-color: #6c757d;");
            sb.AppendLf("    color: #383d41;");
            sb.AppendLf("}");

            // Ruby annotation placeholders (light blue)
            sb.AppendLf($".{prefix}ruby {{");
            sb.AppendLf("    background-color: #cce5ff;");
            sb.AppendLf("    border-color: #0d6efd;");
            sb.AppendLf("    color: #084298;");
            sb.AppendLf("}");

            // OLE/embedded object placeholders (purple)
            sb.AppendLf($".{prefix}object {{");
            sb.AppendLf("    background-color: #e2d9f3;");
            sb.AppendLf("    border-color: #6f42c1;");
            sb.AppendLf("    color: #432874;");
            sb.AppendLf("}");

            return sb.ToString();
        }

        private static XElement? CreateUnsupportedContentPlaceholder(
            WmlToHtmlConverterSettings settings,
            XElement element,
            UnsupportedContentType contentType,
            string placeholderText)
        {
            if (!settings.RenderUnsupportedContentPlaceholders)
                return null;

            var prefix = settings.UnsupportedContentCssClassPrefix ?? "unsupported-";
            var typeClass = contentType switch
            {
                UnsupportedContentType.WmfImage => "image",
                UnsupportedContentType.EmfImage => "image",
                UnsupportedContentType.SvgImage => "image",
                UnsupportedContentType.MathEquation => "math",
                UnsupportedContentType.FormField => "form",
                UnsupportedContentType.RubyAnnotation => "ruby",
                UnsupportedContentType.OleObject => "object",
                _ => "other"
            };

            var span = new XElement(Xhtml.span,
                new XAttribute("class", $"{prefix}placeholder {prefix}{typeClass}"),
                new XText(placeholderText));

            if (settings.IncludeUnsupportedContentMetadata)
            {
                span.Add(new XAttribute("data-content-type", contentType.ToString()));
                span.Add(new XAttribute("data-element-name", element.Name.LocalName));
                span.Add(new XAttribute("title", GetUnsupportedContentTooltip(contentType)));
            }

            return span;
        }

        private static string GetUnsupportedContentTooltip(UnsupportedContentType contentType)
        {
            return contentType switch
            {
                UnsupportedContentType.WmfImage => "Windows Metafile image - not supported in HTML output",
                UnsupportedContentType.EmfImage => "Enhanced Metafile image - not supported in HTML output",
                UnsupportedContentType.SvgImage => "SVG image - not yet supported",
                UnsupportedContentType.MathEquation => "Math equation (Office Math Markup) - not supported in HTML output",
                UnsupportedContentType.FormField => "Form field - not supported in HTML output",
                UnsupportedContentType.RubyAnnotation => "Ruby annotation (East Asian text) - not fully supported",
                UnsupportedContentType.OleObject => "Embedded OLE object - not supported in HTML output",
                _ => "Unsupported content - not rendered in HTML output"
            };
        }

        private static object? ConvertToHtmlTransform(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XNode node,
            bool suppressTrailingWhiteSpace,
            decimal currentMarginLeft,
            int absorbedSpaceBefore = 0)
        {
            var content = ConvertToHtmlContent(wordDoc, settings, node, suppressTrailingWhiteSpace,
                currentMarginLeft, absorbedSpaceBefore);
            return node is XElement element
                ? WithJoinedParagraphSource(wordDoc, settings, element, content)
                : content;
        }

        private static object? ConvertToHtmlContent(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XNode node,
            bool suppressTrailingWhiteSpace,
            decimal currentMarginLeft,
            int absorbedSpaceBefore)
        {
            // Tables and content containers nest, and every level passes through here. Dispatch them
            // before ConvertOtherContent, whose frame is several KB in unoptimized code (Debug builds,
            // and tier-0 JIT on a first conversion): kept on the stack once per level, it overflowed a
            // 1 MB stack inside the depth door's limit (issue #1659). None of the field markers
            // ConvertOtherContent checks first is ever set on these elements.
            if (node is XElement container)
            {
                if (container.Name == W.tbl) return ProcessTable(wordDoc, settings, container, currentMarginLeft);
                if (container.Name == W.tr) return ProcessTableRow(wordDoc, settings, container, currentMarginLeft);
                if (container.Name == W.tc) return ProcessTableCell(wordDoc, settings, container);
                // Render the content of controls and custom XML through the same container path.
                if (container.Name == W.sdt || container.Name == W.customXml)
                    return ProcessContentContainer(wordDoc, settings, container, currentMarginLeft);
            }

            return ConvertOtherContent(wordDoc, settings, node, suppressTrailingWhiteSpace, currentMarginLeft,
                absorbedSpaceBefore);
        }

        private static object? ConvertOtherContent(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XNode node,
            bool suppressTrailingWhiteSpace,
            decimal currentMarginLeft,
            int absorbedSpaceBefore)
        {
            var element = node as XElement;
            if (element == null) return null;
            if (element.Attribute(HiddenFieldInstructionAttribute) != null) return settings.StampAnchors ? HiddenFieldCode(element) : null;
            if (element.Attribute(StyleReferenceAttribute) is { } referencedStyle)
                return new XElement(Xhtml.span, new XAttribute("data-field", "STYLEREF"),
                    new XAttribute("data-field-style", referencedStyle.Value),
                    element.Attribute(StyleReferenceLastAttribute) == null ? null : new XAttribute("data-field-last", "true"),
                    element.Value);
            if (element.Attribute(UnsupportedDocumentFieldAttribute) != null)
                return new object?[] {
                    CreateUnsupportedContentPlaceholder(settings, element, UnsupportedContentType.Other, "[DOCUMENT FIELD]"),
                    element.Name == W.fldSimple ? SimpleFieldContent(wordDoc, settings, element) : null };
            if (element.Attribute(FormCheckboxAttribute) is { } checkboxState)
                return RenderFormCheckbox(element, checkboxState.Value == "true");
            if (element.Attribute(UnsupportedFormFieldAttribute) != null)
                return CreateUnsupportedContentPlaceholder(settings, element.Element(W.ffData) ?? element,
                    UnsupportedContentType.FormField, "[FORM FIELD]");

            // Transform the w:document element to the XHTML h:html element.
            // The h:head element is laid out based on the W3C's recommended layout, i.e.,
            // the charset (using the HTML5-compliant form), the title (which is always
            // there but possibly empty), and other meta tags.
            if (element.Name == W.document)
            {
                // Determine document language: setting override or auto-detect from document
                var documentLang = !string.IsNullOrEmpty(settings.DocumentLanguage)
                    ? settings.DocumentLanguage
                    : GetDocumentDefaultLanguage(wordDoc);

                return new XElement(Xhtml.html,
                    new XAttribute("lang", documentLang),
                    new XElement(Xhtml.head,
                        new XElement(Xhtml.meta, new XAttribute("charset", "UTF-8")),
                        settings.PageTitle != null
                            ? new XElement(Xhtml.title, new XText(settings.PageTitle))
                            : new XElement(Xhtml.title, new XText(string.Empty)),
                        new XElement(Xhtml.meta,
                            new XAttribute("name", "Generator"),
                            new XAttribute("content", "PowerTools for Open XML"))),
                    element.Elements()
                        .Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft)));
            }

            // Transform the w:body element to the XHTML h:body element.
            if (element.Name == W.body)
            {
                var bodyContent = new List<object>();

                // Pagination always uses the registry; flow consumers can opt into the same
                // section/variant structure instead of the final section's visible default pair.
                bool useHeaderFooterRegistry =
                    settings.RenderHeadersAndFooters &&
                    (settings.RenderPagination == PaginationMode.Paginated || settings.RenderHeaderFooterRegistry);

                // Add headers at the top if enabled (non-paginated mode only)
                if (settings.RenderHeadersAndFooters && !useHeaderFooterRegistry)
                {
                    var headersSection = RenderHeadersSection(wordDoc, settings);
                    if (headersSection != null)
                        bodyContent.Add(headersSection);
                }

                if (useHeaderFooterRegistry && settings.RenderPagination != PaginationMode.Paginated)
                {
                    var registry = RenderHeaderFooterRegistry(wordDoc, settings, "document-hf-registry");
                    if (registry != null) bodyContent.Add(registry);
                }

                // Get main document content
                var mainContent = CreateSectionDivs(wordDoc, settings, element);

                // For margin mode, wrap content in a flex container with margin column. The column
                // itself is added once every story has converted, so that comments anchored in
                // footnotes, endnotes and footers are in it too (issue #1310).
                XElement? marginContainer = null;
                if (settings.RenderComments
                    && settings.CommentRenderMode == CommentRenderMode.Margin
                    && settings.RenderPagination != PaginationMode.Paginated)
                {
                    var prefix = settings.CommentCssClassPrefix ?? "comment-";
                    marginContainer = new XElement(Xhtml.div,
                        new XAttribute("class", prefix + "margin-container"),
                        new XElement(Xhtml.div,
                            new XAttribute("class", prefix + "margin-content"),
                            mainContent));

                    bodyContent.Add(marginContainer);
                }
                else
                {
                    bodyContent.Add(mainContent);
                }

                // Add footnotes and endnotes sections if enabled
                if (settings.RenderFootnotesAndEndnotes)
                {
                    // In paginated mode, use footnote registry for client-side per-page distribution
                    bool usePaginatedFootnotes = settings.RenderPagination == PaginationMode.Paginated;

                    if (usePaginatedFootnotes)
                    {
                        // Footnote registry goes into the staging area for the pagination engine
                        // The registry is already added to the staging area in CreateSectionDivs
                        // (we'll handle this there to keep it with the staging container)
                    }
                    else
                    {
                        // Non-paginated mode: render footnotes section at the end
                        var footnotesSection = RenderFootnotesSection(wordDoc, settings);
                        if (footnotesSection != null)
                            bodyContent.Add(footnotesSection);
                    }

                    // Endnotes render at document end. In paginated mode CreateSectionDivs has
                    // already placed them inside the staging area (last section div) so they
                    // flow onto the final page(s); adding them here too would duplicate them
                    // outside any page.
                    if (!usePaginatedFootnotes)
                    {
                        var endnotesSection = RenderEndnotesSection(wordDoc, settings);
                        if (endnotesSection != null)
                            bodyContent.Add(endnotesSection);
                    }
                }

                // Add footers at the bottom if enabled (non-paginated mode only)
                if (settings.RenderHeadersAndFooters && !useHeaderFooterRegistry)
                {
                    var footersSection = RenderFootersSection(wordDoc, settings);
                    if (footersSection != null)
                        bodyContent.Add(footersSection);
                }

                marginContainer?.Add(RenderMarginCommentsColumn(wordDoc, settings, GetCommentTracker(element),
                    settings.CommentCssClassPrefix ?? "comment-"));

                // Add comments section if enabled (EndnoteStyle mode)
                if (settings.RenderComments
                    && settings.CommentRenderMode == CommentRenderMode.EndnoteStyle
                    && settings.RenderPagination != PaginationMode.Paginated)
                {
                    var tracker = GetCommentTracker(element);
                    if (tracker != null)
                    {
                        var commentsSection = RenderCommentsSection(wordDoc, settings, tracker);
                        if (commentsSection != null)
                            bodyContent.Add(commentsSection);
                    }
                }

                return new XElement(Xhtml.body,
                    TextLayoutCompatibilityAttributes(wordDoc), bodyContent);
            }

            // Transform the w:p element to the XHTML h:h1-h6 or h:p element (if the previous paragraph does not
            // have a style separator).
            if (element.Name == W.p)
            {
                return ProcessParagraph(wordDoc, settings, element, suppressTrailingWhiteSpace, currentMarginLeft, absorbedSpaceBefore);
            }

            // Transform hyperlinks to the XHTML h:a element.
            if (element.Name == W.hyperlink && element.Attribute(R.id) != null)
            {
                try
                {
                    var ownerPart = GetOwningPart(wordDoc, element);
                    var relationshipId = (string?)element.Attribute(R.id);
                    var relationship = ownerPart.HyperlinkRelationships
                        .FirstOrDefault(candidate => candidate.Id == relationshipId);
                    if (relationship == null)
                        return element.Elements().Select(e =>
                            ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft));
                    var a = DocumentLink(new XElement(Xhtml.a,
                        new XAttribute("href", PackageOpenRepair.TargetText(relationship.Uri)),
                        ConvertHyperlinkRuns(wordDoc, settings, element)));
                    return a;
                }
                catch (UriFormatException)
                {
                    return element.Elements().Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft));
                }
            }

            // Transform hyperlinks to bookmarks to the XHTML h:a element.
            if (element.Name == W.hyperlink && element.Attribute(W.anchor) != null)
            {
                return ProcessHyperlinkToBookmark(wordDoc, settings, element);
            }

            // Transform contents of runs.
            if (element.Name == W.r)
            {
                return ConvertRun(wordDoc, settings, element);
            }

            // Transform w:bookmarkStart into anchor (and track annotation ranges)
            if (element.Name == W.bookmarkStart)
            {
                return ProcessBookmarkStart(settings, element);
            }

            // Handle bookmarkEnd for closing annotation ranges
            if (element.Name == W.bookmarkEnd)
            {
                return ProcessBookmarkEnd(settings, element);
            }

            // Transform every w:t element to a text node.
            if (element.Name == W.t)
            {
                // Keep ordinary spaces breakable and explicit NBSPs nonbreaking. The document's
                // intrinsic pre-wrap rule preserves their widths without changing justification
                // opportunities or soft-wrap boundaries (#1124).
                return new XText(element.Value);
            }

            // The legacy page-number block is visible, non-editable decimal
            // content, rather than an empty run. Give the
            // paginator a measurable initial value and an explicit decimal
            // override so a Roman/letter section format cannot change it.
            if (element.Name == W.pgNum)
            {
                return new XElement(Xhtml.span,
                    new XAttribute("contenteditable", "false"),
                    settings.RenderPagination == PaginationMode.Paginated || settings.StampPageNumberFields
                        ? new object[] {
                            new XAttribute("data-field", "PAGE"),
                            new XAttribute("data-field-format", "decimal"),
                            new XAttribute("data-legacy-page-number", "true") }
                        : null,
                    "1");
            }

            // Transform symbols to spans
            if (element.Name == W.sym)
            {
                return new XElement(Xhtml.span, Internal.XmlText.SymbolText(element));
            }

            // Transform tabs that have the pt:TabWidth attribute set
            if (element.Name == W.tab)
            {
                return ProcessTab(element);
            }

            // Retain positional tabs in the editor's text coordinates. Pages give them their place; elsewhere it stays in the
            // package, and this fallback displays a tab rather than discarding it.
            if (element.Name == W.ptab)
                return element.Ancestors(W.p).FirstOrDefault() is { } paragraph && StatesTabStops(settings, paragraph)
                    ? ProcessTab(element)
                    : new XElement(Xhtml.span, new XAttribute("data-docx-tab", "positional"), "\t");

            // Transform w:br to h:br (or page break div in pagination mode).
            if (element.Name == W.br || element.Name == W.cr)
            {
                return ProcessBreak(element, settings);
            }

            if (element.Name == W.noBreakHyphen || element.Name == W.softHyphen)
                return new XText(DocxSession.TextOf(element));

            // Transform images
            if (element.Name == W.drawing || element.Name == W.pict || element.Name == W._object)
            {
                return ProcessImage(wordDoc, element, settings.ImageHandler, settings);
            }

            // An AlternateContent run carries two representations of the same object (normally a
            // modern DrawingML choice and a VML fallback). Rendering both duplicates text boxes
            // and images. Select the first choice whose required namespaces this converter
            // understands; do not promote an unsupported branch's VML fallback because the
            // browser/LibreOffice-compatible projection deliberately leaves that legacy markup
            // unrendered.
            if (element.Name == MC.AlternateContent)
            {
                return ProcessAlternateContent(wordDoc, settings, element, currentMarginLeft);
            }

            // A simple PAGE / NUMPAGES field carries the same page-number marker as its complex
            // form (see ConvertContentThatCanContainFields); without it the paginator cannot
            // substitute each page's number and every cloned header keeps the cached result.
            if (element.Name == W.fldSimple
                && (settings.RenderPagination == PaginationMode.Paginated || settings.StampPageNumberFields)
                && Internal.PageNumberFieldInstr.TryParse((string?)element.Attribute(W.instr)) is { } simplePageField)
            {
                return new XElement(Xhtml.span,
                    new XAttribute("data-field", simplePageField.Kind),
                    simplePageField.FormatSwitch is null
                        ? null
                        : new XAttribute("data-field-format", simplePageField.FormatSwitch),
                    SimpleFieldContent(wordDoc, settings, element));
            }

            // A simple cross-reference field, for an editor that keeps it whole.
            if (element.Name == W.fldSimple && settings.StampReferenceFields
                && Internal.ReferenceFieldInstr.TryParse((string?)element.Attribute(W.instr)) is { } simpleReference)
            {
                return ReferenceFieldSpan(simpleReference, element.Elements(), SimpleFieldContent(wordDoc, settings, element));
            }

            // A simple HYPERLINK field is a link, as the complex form is (issue #1870), unless it only feeds
            // another field's instruction.
            if (element.Name == W.fldSimple && !IsInsideLink(element) && !InFieldInstruction(element)
                && (string?)element.Attribute(W.instr) is { } simpleInstr && IsHyperlinkField(simpleInstr))
            {
                return HyperlinkFieldLink(HyperlinkInstruction.Target(simpleInstr), (object?)ConvertLinkTabs(wordDoc, settings, element.Elements().ToList(),
                        InnermostFieldAround(element))
                    ?? SimpleFieldContent(wordDoc, settings, element));
            }

            // Transform smart tags and simple fields.
            if (element.Name == W.smartTag || element.Name == W.fldSimple)
            {
                return element.Name == W.fldSimple
                    ? SimpleFieldContent(wordDoc, settings, element)
                    : CreateBorderDivs(wordDoc, settings, element.Elements());
            }

            // Transform tracked changes - insertions
            if (element.Name == W.ins)
            {
                return ProcessInsertion(wordDoc, settings, element, currentMarginLeft);
            }

            // Transform tracked changes - deletions
            if (element.Name == W.del)
            {
                return ProcessDeletion(wordDoc, settings, element, currentMarginLeft);
            }

            // Transform deleted text (w:delText) to text node when rendering tracked changes
            if (element.Name == W.delText)
            {
                if (settings.ShowDeletedRevisionContent)
                {
                    return new XText(element.Value);
                }
                return null;
            }

            // Transform tracked changes - move from (source of moved content)
            if (element.Name == W.moveFrom)
            {
                return ProcessMoveFrom(wordDoc, settings, element, currentMarginLeft);
            }

            // Transform tracked changes - move to (destination of moved content)
            if (element.Name == W.moveTo)
            {
                return ProcessMoveTo(wordDoc, settings, element, currentMarginLeft);
            }

            // Handle footnote references
            if (element.Name == W.footnoteReference)
            {
                return ProcessFootnoteReference(wordDoc, settings, element);
            }

            // Handle endnote references
            if (element.Name == W.endnoteReference)
            {
                return ProcessEndnoteReference(wordDoc, settings, element);
            }

            // A trailing body-level w:sectPr renders no content of its own, but a tracked
            // section-property change recorded on it (w:sectPrChange) must still leave a mark
            // (issue #539): emit a titled marker div where the section metadata sits.
            if (element.Name == W.sectPr)
            {
                var sectPrChange = element.Element(W.sectPrChange);
                // The Word presentation shows no inline trace of a section change (issue #851).
                if (!settings.RenderTrackedChanges || sectPrChange == null ||
                    settings.RevisionPresentation == RevisionPresentation.Word)
                    return null;
                var sectPrefix = settings.RevisionCssClassPrefix ?? "rev-";
                var sectionMarker = new XElement(Xhtml.div,
                    new XAttribute("class", sectPrefix + "section-format-change"),
                    new XAttribute("title", "Section properties changed"),
                    new XText("Section properties changed"));
                if (settings.IncludeRevisionMetadata)
                {
                    var changeAuthor = (string?)sectPrChange.Attribute(W.author);
                    var changeDate = (string?)sectPrChange.Attribute(W.date);
                    if (changeAuthor != null)
                        sectionMarker.Add(new XAttribute("data-author", changeAuthor));
                    if (changeDate != null)
                        sectionMarker.Add(new XAttribute("data-date", changeDate));
                }

                return sectionMarker;
            }

            // Custom XML revision range boundaries (issue #538): a reviewer added, removed, or
            // moved a custom XML structural wrapper around this range with tracking on. The
            // wrapper draws no text of its own, so under markup each boundary renders as a
            // visible bracket marker; outside markup rendering they stay invisible (the
            // enclosed content renders either way).
            if (element.Name == W.customXmlInsRangeStart || element.Name == W.customXmlInsRangeEnd
                || element.Name == W.customXmlDelRangeStart || element.Name == W.customXmlDelRangeEnd
                || element.Name == W.customXmlMoveFromRangeStart || element.Name == W.customXmlMoveFromRangeEnd
                || element.Name == W.customXmlMoveToRangeStart || element.Name == W.customXmlMoveToRangeEnd)
            {
                return ProcessCustomXmlRevisionRange(settings, element);
            }

            // Handle comment range start
            if (element.Name == W.commentRangeStart)
            {
                return ProcessCommentRangeStart(settings, element);
            }

            // Handle comment range end
            if (element.Name == W.commentRangeEnd)
            {
                return ProcessCommentRangeEnd(settings, element);
            }

            // Handle comment reference (the marker in the text)
            if (element.Name == W.commentReference)
            {
                return ProcessCommentReference(settings, element);
            }

            // Handle math equations (OMML)
            if (element.Name == M.oMath || element.Name == M.oMathPara)
            {
                return ProcessMath(element, MathContext(wordDoc))
                    ?? CreateUnsupportedContentPlaceholder(settings, element, UnsupportedContentType.MathEquation, "[MATH]");
            }

            // Handle form fields
            if (element.Name == W.ffData)
            {
                // Determine form field type from child elements
                var fieldType = "FORM FIELD";
                if (element.Element(W.checkBox) != null)
                    fieldType = "CHECKBOX";
                else if (element.Element(W.textInput) != null)
                    fieldType = "TEXT INPUT";
                else if (element.Element(W.ddList) != null)
                    fieldType = "DROPDOWN";
                return CreateUnsupportedContentPlaceholder(settings, element, UnsupportedContentType.FormField, $"[{fieldType}]");
            }

            // Handle ruby annotations (East Asian text)
            if (element.Name == W.ruby)
                return ProcessRuby(wordDoc, settings, element);

            // Ignore element.
            return null;
        }

        private static object ProcessHyperlinkToBookmark(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement element)
        {
            var a = DocumentLink(new XElement(Xhtml.a,
                new XAttribute("href", "#" + (string?) element.Attribute(W.anchor)),
                ConvertHyperlinkRuns(wordDoc, settings, element)));
            return a;
        }

        /// <summary>Finishes the <c>&lt;a&gt;</c> of a link the document makes: a <c>w:hyperlink</c>, or the
        /// result of a HYPERLINK field. Word draws a link's text in its runs' own formatting (a run in the
        /// Hyperlink character style is blue and underlined by that style), so the link turns off the
        /// browser's own link colour and underline (issue #1869). A target a browser would run as script
        /// leaves the link without an <c>href</c> (issue #1880). An empty link keeps a text node, so it
        /// does not serialize self-closed. An anchor cannot hold another: an HTML parser ends the link at
        /// the anchor a note reference or a comment marker in its text renders as, and the link's text
        /// after it is no link. So the link is split around such an anchor into pieces, each with the
        /// link's target and style, and the anchor stays as it is (issue #1878). A piece that would draw
        /// nothing, such as the empty spans a field's code leaves before a note, would be a link a
        /// keyboard user could tab onto and see nothing; its content goes into the piece beside it, past
        /// nothing but such anchors, so no text the editor counts moves (see <see cref="MergeEmptyPieces"/>).
        /// The pieces of a link split so carry <c>data-link-piece</c>, <c>first</c> on the first and <c>next</c>
        /// on the rest, so an editor can tell them from separate links to the same target (issue #1899).</summary>
        private static object DocumentLink(XElement a)
        {
            if (a.Attribute("href") is { } href && Internal.LinkTarget.IsScript(href.Value))
                href.Remove();
            List<XElement>? pieces = null;
            if (!a.Descendants().Any(IsAnchor))
                return Piece(a);
            var attributes = a.Attributes().ToList();
            pieces = new List<XElement>();
            var split = new XElement(Xhtml.span, Around(TakeNodes(a)));
            MergeEmptyPieces(split, pieces);
            // The pieces of one link are marked as such, the first `first` and the rest `next`, so an editor can tell
            // them from separate links to the same target (issue #1899).
            var kept = pieces.Where(piece => piece.Parent != null).ToList();
            if (kept.Count > 1)
                for (var i = 0; i < kept.Count; i++)
                    kept[i].SetAttributeValue("data-link-piece", i == 0 ? "first" : "next");
            return TakeNodes(split);

            // Each stretch of content with no anchor in it becomes a piece of the link; an element that holds one
            // is split in its turn, and the anchor itself is left alone.
            List<XNode> Around(List<XNode> nodes) => nodes
                .GroupAdjacent(HoldsAnchor)
                .SelectMany(group => group.Key ? group.Select(Split) : new XNode[] { Piece(new XElement(Xhtml.a, attributes, group)) })
                .ToList();

            XNode Split(XNode node)
            {
                if (node is not XElement e || IsAnchor(e))
                    return node;
                var children = TakeNodes(e);
                // A flex box's items, such as the box a tab's leader fills, keep their place: the piece goes inside each.
                e.Add(IsFlexBox(e) ? children.Select(child => HoldsAnchor(child) ? Split(child) : Inside(child)) : Around(children));
                return e;
            }

            XNode Inside(XNode item)
            {
                if (item is not XElement e)
                    return Piece(new XElement(Xhtml.a, attributes, item));
                if (e.Nodes().Any())
                    e.Add(Piece(new XElement(Xhtml.a, attributes, TakeNodes(e))));
                return e;
            }

            static bool HoldsAnchor(XNode node) => node is XElement e && e.DescendantsAndSelf().Any(IsAnchor);

            static bool IsFlexBox(XElement e) =>
                e.Annotation<Dictionary<string, string>>()?.TryGetValue("display", out var display) == true && display.Contains("flex");

            XElement Piece(XElement link)
            {
                if (!link.Nodes().Any())
                    link.Add(new XText(""));
                link.AddAnnotation(WordHyperlinkAnchor.Instance);
                link.AddAnnotation(new Dictionary<string, string>
                {
                    { "color", "inherit" },
                    { "text-decoration", "none" },
                });
                pieces?.Add(link);
                return link;
            }
        }

        /// <summary>Puts the content of each piece of a split link that draws nothing (no text, only empty spans)
        /// into the next piece, or else the one before, when only the anchors the link was split around (a note
        /// reference, a comment marker, a bookmark) lie between them; failing both, the content stays where it is,
        /// without a link. Text the editor counts never crosses another: not text, a field's cached text or a tab,
        /// and not a link nested in this one. A piece whose content draws something with no text, as a leader
        /// tab's box or a line break does, stays a link. <paramref name="pieces"/> are in document order.</summary>
        private static void MergeEmptyPieces(XElement split, List<XElement> pieces)
        {
            // Forward first, the last piece first, so pieces merged into one keep their order; then back.
            foreach (var piece in Enumerable.Reverse(pieces).Where(DrawsNothing).ToList())
                if (pieces.FirstOrDefault(p => p.Parent != null && p.IsAfter(piece) && !DrawsNothing(p)) is { } next
                    && NothingCountedBetween(piece, next))
                {
                    next.AddFirst(TakeNodes(piece));
                    piece.Remove();
                }
            foreach (var piece in pieces.Where(p => p.Parent != null && DrawsNothing(p)).ToList())
            {
                if (pieces.LastOrDefault(p => p.Parent != null && p.IsBefore(piece) && !DrawsNothing(p)) is { } previous
                    && NothingCountedBetween(previous, piece))
                    previous.Add(TakeNodes(piece));
                else
                    piece.AddAfterSelf(TakeNodes(piece));
                piece.Remove();
            }

            static bool DrawsNothing(XElement piece) => piece.Value.Length == 0 && piece.Descendants().All(e =>
                (e.Name == Xhtml.span || e.Name == Xhtml.ins || e.Name == Xhtml.del) && e.Attribute("data-docx-tab") == null);

            bool NothingCountedBetween(XElement first, XElement last) => !split.DescendantNodes().Any(node =>
                node.IsAfter(first) && node.IsBefore(last) && !node.Ancestors().Contains(first) && Counted(node));

            // An anchor the link was split around is not counted; a link nested in this one is.
            static bool Counted(XNode node) =>
                !(node as XElement ?? node.Parent)!.AncestorsAndSelf().Any(a => IsAnchor(a) && a.Annotation<WordHyperlinkAnchor>() == null)
                && (node is XText { Value.Length: > 0 }
                    || node is XElement e && (e.Attribute("data-field-cached") != null || e.Attribute("data-docx-tab") != null));
        }

        /// <summary>Whether <paramref name="element"/> is an anchor the converter writes: in the XHTML namespace, or in
        /// none, as a picture's own click link is (<see cref="ProcessDrawing"/>). A link splits around either.</summary>
        private static bool IsAnchor(XElement element) => element.Name == Xhtml.a || element.Name == XhtmlNoNamespace.a;

        /// <summary>Marks the <c>&lt;a&gt;</c> a <c>w:hyperlink</c> renders as, as opposed to the
        /// anchors the converter generates for note references, comment markers and bookmarks.</summary>
        private sealed class WordHyperlinkAnchor
        {
            public static readonly WordHyperlinkAnchor Instance = new();
        }

        /// <summary>The content of a link element, a <c>w:hyperlink</c> or a simple HYPERLINK field: laid out at its tabs
        /// (<see cref="ConvertLinkTabs"/>), or else converted as inline content.</summary>
        private static IEnumerable<object?> ConvertHyperlinkRuns(
            WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings,
            XElement hyperlink)
        {
            var runs = hyperlink.Elements().ToList();
            return ConvertLinkTabs(wordDoc, settings, runs, InnermostFieldAround(hyperlink))
                ?? ConvertInline(wordDoc, settings, runs);
        }

        /// <summary>A link's content laid out at its tabs, or null when none of its runs holds a tab. A cached TOC keeps
        /// each entry's label, leader tab and page-number field inside one link, which Word writes as a w:hyperlink or as
        /// a HYPERLINK field, complex or simple; whichever it is, run the same tab grouping used for direct paragraph
        /// children, so the aligned segment retains the link instead of treating the tab as an unrelated inline glyph
        /// inside it, and the page number ends on the stop in every form (issue #1877).</summary>
        /// <param name="outerField">The innermost field <paramref name="runs"/> are in: a HYPERLINK field's own, or
        /// the one open around a <c>w:hyperlink</c> or a simple HYPERLINK (<see cref="InnermostFieldAround"/>). The
        /// fields nested in the runs convert; that field and those around it do not again.</param>
        private static List<object?>? ConvertLinkTabs(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            List<XElement> runs, int? outerField)
        {
            var alignedTabContent = ConvertAlignedTabRuns(wordDoc, settings, runs, outerField);
            if (alignedTabContent != null) return alignedTabContent;
            var firstTabRun = runs.FirstOrDefault(HasShownTab);
            if (firstTabRun == null)
                return null;
            var runsPrecedingTab = runs.TakeWhile(run => run != firstTabRun).ToList();
            // Cut at the first tab only where that is harmless: not across a field the converter keeps whole, whose
            // marker or link would be made twice, nor after a line break, whose two lines the tab's box would hold
            // with the tab beside the first. The runs then convert as they do without a tab.
            if (CutsAWrappedField(settings, firstTabRun, outerField) ||
                runsPrecedingTab.Any(run => run.DescendantsAndSelf().Any(e => e.Name == W.br || e.Name == W.cr)))
                return null;
            var content = TransformElementsPrecedingTab(wordDoc, settings, runsPrecedingTab, firstTabRun, outerField);
            content.AddRange(ConvertInline(wordDoc, settings, runs.SkipWhile(run => run != firstTabRun).Skip(1), outerField));
            return content;
        }

        /// <summary>Convert siblings one by one; with <see cref="WmlToHtmlConverterSettings.StampReferenceFields"/>,
        /// with the references among them marked, and in HTML an editor addresses, with a field whose code holds hidden
        /// text made one atom (<see cref="FieldAtom"/>). A link's content starts below the fields that hold the link. The
        /// result of the field <paramref name="outerField"/> converts the fields nested in it, as it does outside a
        /// tab's segment.</summary>
        private static IEnumerable<object?> ConvertInline(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, IEnumerable<XElement> siblings, int? outerField = null)
        {
            if (!settings.StampReferenceFields && !settings.StampAnchors && outerField == null)
                return siblings.Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, 0m));
            var elements = siblings.ToList();
            if (!settings.StampReferenceFields && outerField == null && !HidesCodeText(elements, _ => true))
                return elements.Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, 0m));
            var link = elements.FirstOrDefault()?.Parent is { } parent && parent.Name == W.hyperlink ? parent : null;
            return Flat(ConvertContentThatCanContainFields(wordDoc, settings, elements,
                outerField ?? (link is null ? null : InnermostFieldAround(link))));

            static IEnumerable<object?> Flat(object? content) =>
                content is IEnumerable<object?> parts ? parts.SelectMany(Flat) : new[] { content };
        }

        private static object? ProcessBookmarkStart(WmlToHtmlConverterSettings settings, XElement element)
        {
            var name = (string?) element.Attribute(W.name);
            if (name == null) return null;

            // Check if this is an annotation bookmark and track it
            if (settings.RenderAnnotations && name.StartsWith(AnnotationManager.BookmarkPrefix))
            {
                var tracker = GetAnnotationTracker(element);
                if (tracker != null && tracker.BookmarkToAnnotationId.TryGetValue(name, out var annotationId))
                {
                    tracker.OpenRanges.Add(annotationId);
                }
            }

            // HTML forbids an <a> inside another: a parser closes the open link at the inner one,
            // and the rest of the link's content falls outside it (issue #1285). Inside a link the
            // target is a span; an id on any element is a fragment target. The empty text keeps
            // either element from serializing self-closed.
            var target = new XElement(IsInsideLink(element) ? Xhtml.span : Xhtml.a,
                new XAttribute("id", name),
                new XText(""));
            target.AddAnnotation(new Dictionary<string, string> { { "text-decoration", "none" } });
            return target;
        }

        /// <summary>A simple field's content. A complex field inside it converts as it does in a paragraph, so a
        /// HYPERLINK there is a link and, with <see cref="WmlToHtmlConverterSettings.StampReferenceFields"/>, a reference
        /// there is marked (issue #1878): the fields nested in it convert, the fields open around it do not again, as in
        /// a revision wrapper (<see cref="ConvertRevisionContent"/>). In another field's instruction the content only
        /// feeds that field, and converts element by element as before.</summary>
        private static object SimpleFieldContent(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement fldSimple)
        {
            if (!fldSimple.Descendants(W.fldChar).Any() || InFieldInstruction(fldSimple))
                return CreateBorderDivs(wordDoc, settings, fldSimple.Elements());
            return ConvertContentThatCanContainFields(wordDoc, settings, fldSimple.Elements(), InnermostFieldAround(fldSimple));
        }

        /// <summary>The innermost complex field open around <paramref name="element"/>, a <c>w:hyperlink</c> or a
        /// <c>w:fldSimple</c>, whose content converts the fields nested in it and not those around it again. The rollup
        /// reaches such an element before its content, so its stack holds only the fields open around it.</summary>
        private static int? InnermostFieldAround(XElement element) =>
            element.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.Max(info => (int?)info.Id);

        /// <summary>Whether an element renders inside an HTML link: a <c>w:hyperlink</c>, or the
        /// result of a HYPERLINK field, simple or complex. Content there must not open an <c>&lt;a&gt;</c>
        /// of its own.</summary>
        private static bool IsInsideLink(XElement element) =>
            element.Ancestors(W.hyperlink).Any() || FieldRetriever.IsFieldResult(element, "HYPERLINK");

        private static object? ProcessBookmarkEnd(WmlToHtmlConverterSettings settings, XElement element)
        {
            // bookmarkEnd uses w:id to reference the bookmark, not w:name
            // We need to find the corresponding bookmarkStart to get the name
            var id = (string?)element.Attribute(W.id);
            if (id == null)
                return null;

            if (!settings.RenderAnnotations)
                return null;

            var tracker = GetAnnotationTracker(element);
            if (tracker == null)
                return null;

            // Find the corresponding bookmarkStart in the document to get the name
            var root = element.AncestorsAndSelf().LastOrDefault();
            if (root != null)
            {
                var bookmarkStart = root.Descendants(W.bookmarkStart)
                    .FirstOrDefault(bs => (string?)bs.Attribute(W.id) == id);

                if (bookmarkStart != null)
                {
                    var name = (string?)bookmarkStart.Attribute(W.name);
                    if (name != null && name.StartsWith(AnnotationManager.BookmarkPrefix) &&
                        tracker.BookmarkToAnnotationId.TryGetValue(name, out var annotationId))
                    {
                        tracker.OpenRanges.Remove(annotationId);
                    }
                }
            }

            return null;
        }

        private static object ProcessInsertion(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element, decimal currentMarginLeft)
        {
            if (!settings.ShowTextRevisionMarkup)
                return ConvertRevisionContent(wordDoc, settings, element, currentMarginLeft);

            var ins = new XElement(Xhtml.ins);

            // Add CSS class
            var className = (settings.RevisionCssClassPrefix ?? "rev-") + "ins";
            ins.Add(new XAttribute("class", className));
            AddRevisionAuthorClass(wordDoc, settings, ins, element);

            // Add metadata if requested
            if (settings.IncludeRevisionMetadata)
            {
                var author = (string?)element.Attribute(W.author);
                var date = (string?)element.Attribute(W.date);

                if (author != null)
                    ins.Add(new XAttribute("data-author", author));
                if (date != null)
                    ins.Add(new XAttribute("data-date", date));
            }

            // Process children
            var content = ConvertRevisionContent(wordDoc, settings, element, currentMarginLeft);

            ins.Add(content);

            // Ensure the element isn't empty (browsers may ignore empty ins/del)
            if (!ins.Nodes().Any())
                ins.Add(new XText(""));

            return ins;
        }

        /// <summary>
        /// Converts the children of a run-level revision wrapper (<c>w:ins</c>, <c>w:del</c>,
        /// <c>w:moveFrom</c>, <c>w:moveTo</c>). A field that begins and ends inside the wrapper — a
        /// PAGE field deleted or inserted whole — goes through the same field grouping as
        /// paragraph content, so it keeps its field identity (issue #1272). A wrapper that sits
        /// inside an open field, or that a field crosses, converts child by child as before: the
        /// enclosing content already grouped that field, and grouping again would mark it twice.
        /// </summary>
        private static object ConvertRevisionContent(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element, decimal currentMarginLeft)
        {
            // The fields open at the wrapper's start or at its end. A field that begins and ends inside it has a
            // greater id than every one of them, so grouping above the greatest converts only whole fields (a
            // marker built around part of a field would be wrong, issue #1272). So the fields in a wrapper inside
            // another's result, as a contents entry is under tracked changes, convert as they do outside revision
            // marks (issue #1870). Content in the instruction of an open field only feeds it: it converts element by
            // element, with what a field nested there would show hidden, and no page-number or reference marker
            // (issue #1875).
            var open = new[] { element, element.DescendantsAndSelf().Last() }
                .SelectMany(e => e.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()
                    ?? Enumerable.Empty<FieldRetriever.FieldElementTypeInfo>())
                .Select(info => info.Id)
                .ToHashSet();
            if (open.Count == 0)
            {
                var alignedTabs = ConvertAlignedTabRuns(wordDoc, settings, element.Elements().ToList());
                if (alignedTabs != null) return alignedTabs;
                if (element.Descendants(W.fldChar).Any())
                    return ConvertContentThatCanContainFields(wordDoc, settings, element.Elements());
            }
            else if (element.Descendants(W.fldChar).Any())
            {
                // A field that starts in the wrapper and ends after it: its part here is one atom when its code hides
                // text (FieldAtom). One the wrapper sits in is made one by the content around the wrapper.
                var enclosing = element.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.Select(info => info.Id).ToHashSet();
                bool Starts(int id) => open.Contains(id) && enclosing?.Contains(id) != true;
                return element.Elements()
                    .GroupAdjacent(e => e.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.Any(info => Starts(info.Id)) == true)
                    .Select(piece => FieldAtom(settings, piece,
                        () => FieldRetriever.InstrText(element.AncestorsAndSelf().Last(), open.Where(Starts).Min()).Trim('{', '}'),
                        id => piece.Key && Starts(id),
                        piece.GroupAdjacent(e => e.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.Any(info => open.Contains(info.Id)
                                && info.FieldElementType is FieldRetriever.FieldElementTypeEnum.Begin or FieldRetriever.FieldElementTypeEnum.InstrText) == true)
                            .Select(part => part.Key
                                ? part.Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft))
                                : ConvertContentThatCanContainFields(wordDoc, settings, part, open.Max()))
                            .ToList()))
                    .ToList();
            }

            return element.Elements()
                .Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft))
                .ToList();
        }

        private static object? ProcessDeletion(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element, decimal currentMarginLeft)
        {
            if (!settings.ShowTextRevisionMarkup)
            {
                // When not rendering tracked changes, deletions are removed entirely
                return null;
            }

            if (!settings.ShowDeletedContent)
            {
                // Show marker but not content
                var marker = new XElement(Xhtml.span,
                    new XAttribute("class", (settings.RevisionCssClassPrefix ?? "rev-") + "del-marker"),
                    new XAttribute("title", "Deleted content"));
                AddRevisionAuthorClass(wordDoc, settings, marker, element);
                return marker;
            }

            var del = new XElement(Xhtml.del);

            // Add CSS class
            var className = (settings.RevisionCssClassPrefix ?? "rev-") + "del";
            del.Add(new XAttribute("class", className));
            AddRevisionAuthorClass(wordDoc, settings, del, element);

            // Add metadata if requested
            if (settings.IncludeRevisionMetadata)
            {
                var author = (string?)element.Attribute(W.author);
                var date = (string?)element.Attribute(W.date);

                if (author != null)
                    del.Add(new XAttribute("data-author", author));
                if (date != null)
                    del.Add(new XAttribute("data-date", date));
            }

            // Process children - note: w:del contains w:delText instead of w:t
            var content = ConvertRevisionContent(wordDoc, settings, element, currentMarginLeft);

            del.Add(content);

            // Ensure the element isn't empty
            if (!del.Nodes().Any())
                del.Add(new XText(""));

            return del;
        }

        private static object? ProcessMoveFrom(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element, decimal currentMarginLeft)
        {
            if (!settings.ShowTextRevisionMarkup)
            {
                // When not rendering tracked changes, move sources are removed (content moved elsewhere)
                return null;
            }

            // If not rendering move operations separately, treat as deletion
            if (!settings.RenderMoveOperations)
            {
                return ProcessDeletion(wordDoc, settings, element, currentMarginLeft);
            }

            if (!settings.ShowDeletedContent)
            {
                // Show marker but not content
                var marker = new XElement(Xhtml.span,
                    new XAttribute("class", (settings.RevisionCssClassPrefix ?? "rev-") + "move-from-marker"),
                    new XAttribute("title", "Moved content (source)"));
                AddRevisionAuthorClass(wordDoc, settings, marker, element);
                return marker;
            }

            var del = new XElement(Xhtml.del);

            // Add CSS class for move source
            var className = (settings.RevisionCssClassPrefix ?? "rev-") + "move-from";
            del.Add(new XAttribute("class", className));
            AddRevisionAuthorClass(wordDoc, settings, del, element);

            // Add metadata if requested
            if (settings.IncludeRevisionMetadata)
            {
                var author = (string?)element.Attribute(W.author);
                var date = (string?)element.Attribute(W.date);
                var moveId = (string?)element.Attribute(W.id);

                if (author != null)
                    del.Add(new XAttribute("data-author", author));
                if (date != null)
                    del.Add(new XAttribute("data-date", date));
                if (moveId != null)
                    del.Add(new XAttribute("data-move-id", moveId));
            }

            // Process either ordinary text or legacy deleted text inside the move source.
            var content = ConvertRevisionContent(wordDoc, settings, element, currentMarginLeft);

            del.Add(content);

            // Ensure the element isn't empty
            if (!del.Nodes().Any())
                del.Add(new XText(""));

            return del;
        }

        private static object ProcessMoveTo(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element, decimal currentMarginLeft)
        {
            if (!settings.ShowTextRevisionMarkup)
                return ConvertRevisionContent(wordDoc, settings, element, currentMarginLeft);

            // If not rendering move operations separately, treat as insertion
            if (!settings.RenderMoveOperations)
            {
                return ProcessInsertion(wordDoc, settings, element, currentMarginLeft);
            }

            var ins = new XElement(Xhtml.ins);

            // Add CSS class for move destination
            var className = (settings.RevisionCssClassPrefix ?? "rev-") + "move-to";
            ins.Add(new XAttribute("class", className));
            AddRevisionAuthorClass(wordDoc, settings, ins, element);

            // Add metadata if requested
            if (settings.IncludeRevisionMetadata)
            {
                var author = (string?)element.Attribute(W.author);
                var date = (string?)element.Attribute(W.date);
                var moveId = (string?)element.Attribute(W.id);

                if (author != null)
                    ins.Add(new XAttribute("data-author", author));
                if (date != null)
                    ins.Add(new XAttribute("data-date", date));
                if (moveId != null)
                    ins.Add(new XAttribute("data-move-id", moveId));
            }

            // Process children
            var content = ConvertRevisionContent(wordDoc, settings, element, currentMarginLeft);

            ins.Add(content);

            // Ensure the element isn't empty
            if (!ins.Nodes().Any())
                ins.Add(new XText(""));

            return ins;
        }

        private static object? ProcessFootnoteReference(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element)
        {
            if (!settings.RenderFootnotesAndEndnotes)
            {
                return null;
            }

            var footnoteId = (string?)element.Attribute(W.id);
            if (footnoteId == null)
                return null;

            // Get display number from tracker (sequential, rendered in the effective w:numFmt)
            var root = element.AncestorsAndSelf().Last();
            var tracker = root.Annotation<FootnoteNumberingTracker>();
            var displayNumber = tracker?.FootnoteIdToDisplayNumber.TryGetValue(footnoteId, out var num) == true
                ? FormatNoteNumber(num, tracker.FootnoteNumberFormat)
                : footnoteId; // Fallback to XML ID if not found

            // Put <sup> inside anchor like LibreOffice does for clean inline rendering. Page view
            // never emits a #fn-N target (its registry is keyed by data-footnote-id and the
            // paginator lays the notes out per page), so the marker carries no href there: a
            // whole-document render would strip it as unresolvable, and a block render, which
            // cannot ask that question (RendersDocumentFragment), has to agree with it.
            var anchor = new XElement(Xhtml.a,
                settings.RenderPagination == PaginationMode.Paginated
                    ? null
                    : new XAttribute("href", $"#fn-{footnoteId}"),
                new XAttribute("id", $"fn-ref-{footnoteId}"),
                new XAttribute("class", "footnote-ref"),
                new XAttribute("data-footnote-id", footnoteId), // For pagination engine to track footnotes per page
                ScriptElement(Xhtml.sup, displayNumber));

            return anchor;
        }

        private static object? ProcessEndnoteReference(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement element)
        {
            if (!settings.RenderFootnotesAndEndnotes)
            {
                return null;
            }

            var endnoteId = (string?)element.Attribute(W.id);
            if (endnoteId == null)
                return null;

            // Get display number from tracker (sequential, rendered in the effective w:numFmt —
            // Word's default for endnotes is lowerRoman, so an unconfigured document shows i, ii…)
            var root = element.AncestorsAndSelf().Last();
            var tracker = root.Annotation<FootnoteNumberingTracker>();
            var displayNumber = tracker?.EndnoteIdToDisplayNumber.TryGetValue(endnoteId, out var num) == true
                ? FormatNoteNumber(num, tracker.EndnoteNumberFormat)
                : endnoteId; // Fallback to XML ID if not found

            // Put <sup> inside anchor like LibreOffice does for clean inline rendering
            var anchor = new XElement(Xhtml.a,
                new XAttribute("href", $"#en-{endnoteId}"),
                new XAttribute("id", $"en-ref-{endnoteId}"),
                new XAttribute("class", "endnote-ref"),
                ScriptElement(Xhtml.sup, displayNumber));

            return anchor;
        }

        private static XElement? RenderFootnotesSection(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings)
        {
            var footnotesPart = wordDoc.MainDocumentPart!.FootnotesPart;
            if (footnotesPart == null)
                return null;

            var footnotesXDoc = footnotesPart.GetXDocument();
            var allFootnotes = footnotesXDoc.Root?.Elements(W.footnote)
                .Where(fn => !WmlToMarkdownConverter.IsBoilerplateNote(fn))
                .ToDictionary(fn => (string)fn.Attribute(W.id)!, fn => fn);

            if (allFootnotes == null || !allFootnotes.Any())
                return null;

            // Get tracker for ordering and display numbers
            var mainXDoc = wordDoc.MainDocumentPart!.GetXDocument();
            var tracker = mainXDoc.Root?.Annotation<FootnoteNumberingTracker>();

            // Order footnotes by document order using tracker, with fallback to XML order
            IEnumerable<XElement> orderedFootnotes;
            if (tracker != null && tracker.FootnoteIdsInOrder.Any())
            {
                orderedFootnotes = tracker.FootnoteIdsInOrder
                    .Where(id => allFootnotes.ContainsKey(id))
                    .Select(id => allFootnotes[id]);
            }
            else
            {
                orderedFootnotes = allFootnotes.Values;
            }

            var footnotesSection = new XElement(Xhtml.section,
                new XAttribute("class", "footnotes"),
                new XElement(Xhtml.hr),
                new XElement(Xhtml.ol,
                    new XAttribute("style", $"list-style-type: {NoteListStyleType(tracker?.FootnoteNumberFormat ?? "decimal")};"),
                    orderedFootnotes.Select(fn => RenderFootnoteItem(wordDoc, settings, fn, "fn", tracker))));

            return footnotesSection;
        }

        private static XElement? RenderEndnotesSection(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings)
        {
            var endnotesPart = wordDoc.MainDocumentPart!.EndnotesPart;
            if (endnotesPart == null)
                return null;

            var endnotesXDoc = endnotesPart.GetXDocument();
            var allEndnotes = endnotesXDoc.Root?.Elements(W.endnote)
                .Where(en => !WmlToMarkdownConverter.IsBoilerplateNote(en))
                .ToDictionary(en => (string)en.Attribute(W.id)!, en => en);

            if (allEndnotes == null || !allEndnotes.Any())
                return null;

            // Get tracker for ordering and display numbers
            var mainXDoc = wordDoc.MainDocumentPart!.GetXDocument();
            var tracker = mainXDoc.Root?.Annotation<FootnoteNumberingTracker>();

            // Order endnotes by document order using tracker, with fallback to XML order
            IEnumerable<XElement> orderedEndnotes;
            if (tracker != null && tracker.EndnoteIdsInOrder.Any())
            {
                orderedEndnotes = tracker.EndnoteIdsInOrder
                    .Where(id => allEndnotes.ContainsKey(id))
                    .Select(id => allEndnotes[id]);
            }
            else
            {
                orderedEndnotes = allEndnotes.Values;
            }

            var endnotesSection = new XElement(Xhtml.section,
                new XAttribute("class", "endnotes"),
                new XElement(Xhtml.hr),
                new XElement(Xhtml.ol,
                    new XAttribute("style", $"list-style-type: {NoteListStyleType(tracker?.EndnoteNumberFormat ?? "lowerRoman")};"),
                    orderedEndnotes.Select(en => RenderFootnoteItem(wordDoc, settings, en, "en", tracker))));

            return endnotesSection;
        }

        private static XElement? RenderFootnoteItem(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement noteElement, string noteType,
            FootnoteNumberingTracker? tracker)
        {
            var noteId = (string?)noteElement.Attribute(W.id);
            if (noteId == null)
                return null;

            // Get display number from tracker (sequential 1, 2, 3... based on document order)
            int displayNumber;
            if (noteType == "fn")
            {
                displayNumber = tracker?.FootnoteIdToDisplayNumber.TryGetValue(noteId, out var num) == true
                    ? num
                    : int.TryParse(noteId, out var fallback) ? fallback : 1;
            }
            else // "en" for endnotes
            {
                displayNumber = tracker?.EndnoteIdToDisplayNumber.TryGetValue(noteId, out var num) == true
                    ? num
                    : int.TryParse(noteId, out var fallback) ? fallback : 1;
            }

            // Convert the content of the footnote/endnote
            var content = CreateBorderDivs(wordDoc, settings, noteElement.Elements());

            // Create the backref anchor
            var backref = new XElement(Xhtml.a,
                new XAttribute("href", $"#{noteType}-ref-{noteId}"),
                new XAttribute("class", $"{noteType}-backref"),
                new XText("↩"));

            // Find the last paragraph element and append backref inside it
            // This prevents the backref from appearing on a new line
            var lastParagraph = content
                .SelectMany(e => e.DescendantsAndSelf())
                .LastOrDefault(e => e.Name == Xhtml.p);

            var printNote = settings.RenderPagination == PaginationMode.Paginated;
            if (lastParagraph != null && !printNote)
            {
                // Add space and backref inside the last paragraph
                lastParagraph.Add(new XText(" "), backref);
            }

            // The browser flattens safe paginated endnote paragraphs into ordinary page-flow
            // blocks. Carry the owning endnote identity inside every paragraph so its range
            // clones retain both the p:en and en:en identities when a long paragraph splits.
            if (noteType == "en" && settings.RenderPagination == PaginationMode.Paginated)
            {
                var format = tracker?.EndnoteNumberFormat ?? "lowerRoman";
                AddNoteNumberToFirstParagraph(content, RenderPaginatedNoteNumber(wordDoc, settings,
                    noteElement, FormatNoteNumber(displayNumber, format), endnote: true));
                foreach (var paragraph in content.SelectMany(e => e.DescendantsAndSelf())
                    .Where(e => ParagraphElementNames.Contains(e.Name)))
                {
                    var sourceIdentity = SourceAnchorIdentityAttribute(settings, noteElement);
                    if (sourceIdentity == null) continue;
                    var nodes = paragraph.Nodes().ToList();
                    paragraph.RemoveNodes();
                    paragraph.Add(new XElement(Xhtml.span, sourceIdentity, nodes));
                }
            }

            var li = new XElement(Xhtml.li,
                new XAttribute("id", $"{noteType}-{noteId}"),
                new XAttribute("value", displayNumber),
                SourceAnchorIdentityAttribute(settings, noteElement),
                content);

            // Browser-generated list markers and the generic note number inherit from their
            // wrapper, outside the note paragraph's own font scope.
            var noteStyle = new Dictionary<string, string>();
            var noteParagraph = noteElement.Elements(W.p).FirstOrDefault();
            if (noteParagraph != null) DefineStrutFont(noteStyle, noteParagraph);
            if (printNote) noteStyle["list-style-type"] = "none";
            li.AddAnnotation(noteStyle);

            // If no paragraph found, append backref directly to li (fallback)
            if (lastParagraph == null && !printNote)
            {
                li.Add(new XText(" "), backref);
            }

            return li;
        }

        private static XElement? RenderPaginatedFootnoteSeparator(
            WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings,
            XElement? source,
            string kind)
        {
            if (source == null)
                return null;

            var markerName = kind == "continuation"
                ? W.continuationSeparator
                : W.separator;
            // Whitespace is not authored content. This runs after the pipeline's
            // empty-paragraph pass, which annotates a marker-only story's
            // paragraph and gives it a synthetic ` ` run so the empty line keeps
            // its height. Counting that run as authored drew a blank line under
            // the rule on every continued-note page and ate the band height the
            // paginator had just budgeted.
            var hasAuthoredContent = source.Descendants().Any(e =>
                !e.AncestorsAndSelf().Any(ancestor =>
                    ancestor.Name == W.pPr || ancestor.Name == W.rPr) &&
                e.Name != W.p && e.Name != W.r &&
                e.Name != W.separator && e.Name != W.continuationSeparator &&
                e.Name != W.footnoteRef && e.Name != W.endnoteRef &&
                !(e.Name == W.t && string.IsNullOrWhiteSpace(e.Value)));

            var story = new XElement(Xhtml.div,
                new XAttribute("class", $"footnote-separator-story footnote-separator-{kind}"),
                new XAttribute("data-footnote-separator", kind));

            // The ordinary run transform intentionally ignores this Word-only
            // control. Keep an authored mark explicit, but do not invent one for
            // an intentionally empty/custom text-only reserved story. Only an
            // absent definition causes the paginator's typed fallback rule.
            if (source.Descendants(markerName).Any())
            {
                story.Add(new XElement(Xhtml.hr,
                    new XAttribute("data-footnote-separator-rule", markerName.LocalName)));
                if (!hasAuthoredContent)
                {
                    story.SetAttributeValue("class", (string?)story.Attribute("class") + " footnote-separator-line");
                    var lineStyle = new Dictionary<string, string>
                    {
                        { "position", "relative" },
                        { "height", "1lh" },
                        // A tiny separator font must still contain the existing rule and gap.
                        { "min-height", "calc(1px + 3pt)" },
                        { "line-height", "normal" },
                    };
                    var paragraph = source.Descendants(markerName).First().Ancestors(W.p).FirstOrDefault();
                    if (paragraph != null) DefineStrutFont(lineStyle, paragraph);
                    story.AddAnnotation(lineStyle);
                }
            }

            if (hasAuthoredContent)
            {
                story.Add(CreateBorderDivs(wordDoc, settings, source.Elements()));
            }
            SanitizeRepeatedFootnoteSeparator(story);
            return story;
        }

        /// <summary>
        /// A separator story is repeated on multiple physical pages. Source and
        /// editor identities therefore cannot survive on its presentation clones:
        /// duplicate ids/local targets would be ambiguous and canonical anchor
        /// metadata would incorrectly admit the decoration into PageMap.
        /// </summary>
        private static void SanitizeRepeatedFootnoteSeparator(XElement story)
        {
            var repeatedElements = story.DescendantsAndSelf().ToList();
            foreach (var element in repeatedElements)
            {
                foreach (var attributeName in new[]
                {
                    "id", "name", "data-anchor", "data-committed-text",
                    "data-source-anchor-id", "data-page-fragment-id", "data-fragment-index",
                    "data-footnote-id", "data-comment-id",
                })
                {
                    element.Attributes()
                        .Where(attribute => attribute.Name.LocalName == attributeName)
                        .Remove();
                }
                var href = element.Attributes()
                    .FirstOrDefault(attribute => attribute.Name.LocalName == "href");
                if (href != null && href.Value.StartsWith("#", StringComparison.Ordinal))
                    href.Remove();
                element.SetAttributeValue("contenteditable", "false");
            }
        }

        /// <summary>
        /// Renders a footnote registry for paginated mode.
        /// In paginated mode, footnotes are stored in a hidden registry and distributed
        /// to each page by the client-side pagination engine based on which footnote
        /// references appear on each page.
        /// </summary>
        private static XElement? RenderPaginatedFootnoteRegistry(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings)
        {
            var footnotesPart = wordDoc.MainDocumentPart!.FootnotesPart;
            if (footnotesPart == null)
                return null;

            var footnotesXDoc = footnotesPart.GetXDocument();
            var allFootnotes = footnotesXDoc.Root?.Elements(W.footnote)
                // Every typed non-normal definition is page-rendering boilerplate;
                // continuationNotice can carry a positive id in real documents and
                // must not leak into the user-note registry.
                .Where(fn => !WmlToMarkdownConverter.IsBoilerplateNote(fn))
                .ToDictionary(fn => (string)fn.Attribute(W.id)!, fn => fn);

            if (allFootnotes == null || !allFootnotes.Any())
                return null;

            // Get tracker for ordering and display numbers
            var mainXDoc = wordDoc.MainDocumentPart!.GetXDocument();
            var tracker = mainXDoc.Root?.Annotation<FootnoteNumberingTracker>();

            // Order footnotes by document order using tracker, with fallback to XML order
            IEnumerable<XElement> orderedFootnotes;
            if (tracker != null && tracker.FootnoteIdsInOrder.Any())
            {
                orderedFootnotes = tracker.FootnoteIdsInOrder
                    .Where(id => allFootnotes.ContainsKey(id))
                    .Select(id => allFootnotes[id]);
            }
            else
            {
                orderedFootnotes = allFootnotes.Values;
            }

            var registry = new XElement(Xhtml.div,
                new XAttribute("id", "pagination-footnote-registry"),
                new XAttribute("style", "display:none"));

            var normalSeparator = footnotesXDoc.Root?.Elements(W.footnote)
                .FirstOrDefault(fn => (string?)fn.Attribute(W.type) == "separator");
            var continuationSeparator = footnotesXDoc.Root?.Elements(W.footnote)
                .FirstOrDefault(fn => (string?)fn.Attribute(W.type) == "continuationSeparator");
            var renderedNormalSeparator = RenderPaginatedFootnoteSeparator(
                wordDoc, settings, normalSeparator, "normal");
            var renderedContinuationSeparator = RenderPaginatedFootnoteSeparator(
                wordDoc, settings, continuationSeparator, "continuation");
            if (renderedNormalSeparator != null)
                registry.Add(renderedNormalSeparator);
            if (renderedContinuationSeparator != null)
                registry.Add(renderedContinuationSeparator);

            foreach (var fn in orderedFootnotes)
            {
                var footnoteId = (string?)fn.Attribute(W.id);
                if (footnoteId == null)
                    continue;

                // Get display number from tracker, rendered in the effective w:numFmt
                var displayNumber = tracker?.FootnoteIdToDisplayNumber.TryGetValue(footnoteId, out var num) == true
                    ? FormatNoteNumber(num, tracker.FootnoteNumberFormat)
                    : footnoteId;

                // Convert the content of the footnote
                var content = CreateBorderDivs(wordDoc, settings, fn.Elements());

                // Create a footnote item div with data attribute for lookup. The paginated note
                // area is a print surface: Word and LibreOffice render the bare superscript
                // number (no "N." label) and no back-reference link, so neither belongs here —
                // the web-view <ol> section keeps both.
                // In Word the number is a run of the note's first paragraph, so that paragraph's own
                // indentation governs the number's line and every line after it (issue #1130).
                var number = RenderPaginatedNoteNumber(wordDoc, settings, fn, displayNumber);
                var numberedParagraph = AddNoteNumberToFirstParagraph(content, number);
                var footnoteItem = new XElement(Xhtml.div,
                    new XAttribute("data-footnote-id", footnoteId),
                    new XAttribute("data-display-number", displayNumber),
                    new XAttribute("class", "footnote-item"),
                    SourceAnchorIdentityAttribute(settings, fn),
                    numberedParagraph ? null : number,
                    new XElement(Xhtml.span,
                        new XAttribute("class", "footnote-content"),
                        content));

                registry.Add(footnoteItem);
            }

            return registry.HasElements ? registry : null;
        }

        /// <summary>
        /// The elements a Word paragraph is written as: a heading element when its style carries
        /// an outline level, otherwise a paragraph.
        /// </summary>
        private static readonly HashSet<XName> ParagraphElementNames = new()
        {
            Xhtml.p, Xhtml.h1, Xhtml.h2, Xhtml.h3, Xhtml.h4, Xhtml.h5, Xhtml.h6,
        };

        /// <summary>
        /// Make a paginated note's number the first content of the note's first paragraph, where
        /// Word's reference-mark run sits. Returns false, leaving the number unplaced, when the
        /// note has no paragraph.
        /// </summary>
        private static bool AddNoteNumberToFirstParagraph(IEnumerable<object?> content, XElement number)
        {
            var firstParagraph = content.OfType<XElement>().SelectMany(e => e.DescendantsAndSelf())
                .FirstOrDefault(e => ParagraphElementNames.Contains(e.Name));
            firstParagraph?.AddFirst(number);
            return firstParagraph != null;
        }

        /// <summary>
        /// The number at the start of a paginated note. In Word it is the note's own
        /// <c>w:footnoteRef</c> run, formatted like any run of the note paragraph (normally the
        /// FootnoteReference character style: superscript at the note text's size). Rendering it
        /// from that run puts it where Word does; the generic number this replaced was set in the
        /// page's default font and raised by CSS, and sat 4.66 pt above the note text where Word
        /// puts it 3 pt above (issue #1003). The run is converted from a copy of the note with the
        /// marker replaced by the display number, so the note's own content conversion, which skips
        /// marker-only runs, is unchanged. A note with no <c>w:footnoteRef</c> run keeps the
        /// generic number.
        /// </summary>
        private static XElement RenderPaginatedNoteNumber(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement footnote, string displayNumber, bool endnote = false)
        {
            var copy = new XElement(footnote);
            var marker = copy.Descendants(endnote ? W.endnoteRef : W.footnoteRef).FirstOrDefault();
            var run = marker?.Parent;
            var number = new XElement(Xhtml.span,
                new XAttribute("class", endnote ? "endnote-number" : "footnote-number"),
                endnote ? new XAttribute("data-endnote-number", "true") : null);
            // Set the note paragraph's family on the number itself, so a number that cannot be
            // placed in a paragraph (a note without one) still matches the note text.
            var numberStyle = new Dictionary<string, string>();
            var paragraph = footnote.Descendants(W.p).FirstOrDefault();
            if (paragraph != null) DefineStrutFont(numberStyle, paragraph);
            numberStyle.Remove("font-size");
            // In Word the number is a run of the first note paragraph, so it sits on that
            // paragraph's line. An exact-spaced line top-aligns its runs in a box of the declared
            // height; with the generic rule's zero line height instead, the number painted half a
            // line above its text (issue #1120).
            // Only a number rendered from the note's own run on its baseline: a generic number or
            // a run raised by w:position is shifted by CSS, and a line height would let that raised
            // box grow the line (the #955 strut the item's zero line height prevents).
            var spacing = paragraph?.Element(W.pPr)?.Element(W.spacing);
            if (run?.Name == W.r && run.Element(W.rPr)?.Element(W.position) == null
                && (string?)spacing?.Attribute(W.lineRule) == "exact"
                && WordprocessingMLUtil.AttributeToTwips(spacing!.Attribute(W.line)) is { } exactLine)
                numberStyle["line-height"] = string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0#}pt", exactLine / 20m);
            number.SetAttributeValue("style", string.Join("; ", numberStyle.Select(p => p.Key + ": " + p.Value)));
            if (marker == null || run == null || run.Name != W.r)
            {
                number.Add(new XText(displayNumber));
                return number;
            }

            marker.ReplaceWith(new XElement(W.t, displayNumber));
            number.Add(
                new XAttribute("data-note-run", "true"),
                ConvertToHtmlTransform(wordDoc, settings, run, false, 0m));
            return number;
        }

        private sealed record HeaderFooterSections(List<XElement?> Properties);

        private static EffectiveHeaderFooterReferences FinalSectionHeaderFooterReferences(WordprocessingDocument wordDoc)
        {
            var references = new EffectiveHeaderFooterReferences();
            var sections = wordDoc.MainDocumentPart!.GetXDocument().Root?.Annotation<HeaderFooterSections>();
            if (sections != null)
                foreach (var section in sections.Properties)
                    references.Update(section);
            return references;
        }

        private static XElement? RenderHeadersSection(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings)
        {
            var reference = FinalSectionHeaderFooterReferences(wordDoc).GetHeader("default");
            var content = (IEnumerable<object?>?)RenderHeaderReference(wordDoc, settings, reference);
            return content?.Any() == true
                ? new XElement(Xhtml.header, new XAttribute("class", "document-header"), content)
                : null;
        }

        private static XElement? RenderFootersSection(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings)
        {
            var reference = FinalSectionHeaderFooterReferences(wordDoc).GetFooter("default");
            var content = (IEnumerable<object?>?)RenderFooterReference(wordDoc, settings, reference);
            return content?.Any() == true
                ? new XElement(Xhtml.footer, new XAttribute("class", "document-footer"), content)
                : null;
        }

        /// <summary>
        /// Renders active headers and footers into a hidden registry for pagination or flow consumers.
        /// Each header/footer is stored with section index and type metadata for client-side cloning.
        /// </summary>
        private static XElement? RenderHeaderFooterRegistry(
            WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings,
            string registryId = "pagination-hf-registry")
        {
            var registry = new XElement(Xhtml.div,
                new XAttribute("id", registryId),
                new XAttribute("style", "display:none"));

            var sectionProperties = wordDoc.MainDocumentPart!.GetXDocument().Root
                ?.Annotation<HeaderFooterSections>()?.Properties ?? new List<XElement?>();

            // A missing reference does not mean an empty story: each story type is linked to the
            // preceding section until that type is explicitly replaced. The first section starts
            // with blank stories when it omits them.
            var effectiveReferences = new EffectiveHeaderFooterReferences();

            // The even/odd switch is document-global. References can remain in the package while
            // the switch is off, but the Default story renders on those pages in that state.
            var evenAndOddHeaders = wordDoc.MainDocumentPart?.DocumentSettingsPart
                ?.GetXDocument().Root?.Element(W.evenAndOddHeaders);
            bool hasEvenAndOddHeaders = IsOnOffPropertyEnabled(evenAndOddHeaders);

            // Render headers/footers for each section
            for (int sectionIndex = 0; sectionIndex < sectionProperties.Count; sectionIndex++)
            {
                var sectPr = sectionProperties[sectionIndex];
                effectiveReferences.Update(sectPr);

                // Check if section has different first page headers/footers
                var titlePage = sectPr?.Element(W.titlePg);
                bool hasTitlePage = IsOnOffPropertyEnabled(titlePage);

                // Render default header
                var defaultHeaderContent = RenderHeaderReference(
                    wordDoc, settings, effectiveReferences.GetHeader("default"));
                if (defaultHeaderContent != null)
                {
                    registry.Add(new XElement(Xhtml.div,
                        new XAttribute("data-section", sectionIndex),
                        new XAttribute("data-hf-type", "header-default"),
                        defaultHeaderContent));
                }

                // Render first page header if different first page is enabled
                if (hasTitlePage)
                {
                    var firstHeaderContent = RenderHeaderReference(
                        wordDoc, settings, effectiveReferences.GetHeader("first"));
                    // Presence of titlePg selects the First story even when that story is blank.
                    // Keep an empty registry entry so the paginator does not fall through to the
                    // Default story on page one.
                    registry.Add(new XElement(Xhtml.div,
                        new XAttribute("data-section", sectionIndex),
                        new XAttribute("data-hf-type", "header-first"),
                        // Load-bearing empty text node: a blank story leaves this element
                        // childless, and a childless XElement serializes as a self-closing
                        // <div/>, which HTML parsers treat as UNCLOSED. Every later sibling --
                        // #pagination-container included -- would then nest inside display:none
                        // staging, and the export would detach the whole page tree with it.
                        // Same hazard as the page-break marker above (HC008d).
                        firstHeaderContent ?? (object)new XText(string.Empty)));
                }

                // Render even header if the document actually uses even/odd stories
                var evenHeaderContent = hasEvenAndOddHeaders
                    ? RenderHeaderReference(wordDoc, settings, effectiveReferences.GetHeader("even"))
                    : null;
                if (hasEvenAndOddHeaders)
                {
                    // With the document-global switch enabled, an omitted effective Even story is
                    // blank; it never falls back to Default. Preserve that distinction explicitly.
                    registry.Add(new XElement(Xhtml.div,
                        new XAttribute("data-section", sectionIndex),
                        new XAttribute("data-hf-type", "header-even"),
                        // Load-bearing empty text node: a blank story leaves this element
                        // childless, and a childless XElement serializes as a self-closing
                        // <div/>, which HTML parsers treat as UNCLOSED. Every later sibling --
                        // #pagination-container included -- would then nest inside display:none
                        // staging, and the export would detach the whole page tree with it.
                        // Same hazard as the page-break marker above (HC008d).
                        evenHeaderContent ?? (object)new XText(string.Empty)));
                }

                // Render default footer
                var defaultFooterContent = RenderFooterReference(
                    wordDoc, settings, effectiveReferences.GetFooter("default"));
                if (defaultFooterContent != null)
                {
                    registry.Add(new XElement(Xhtml.div,
                        new XAttribute("data-section", sectionIndex),
                        new XAttribute("data-hf-type", "footer-default"),
                        defaultFooterContent));
                }

                // Render first page footer if different first page is enabled
                if (hasTitlePage)
                {
                    var firstFooterContent = RenderFooterReference(
                        wordDoc, settings, effectiveReferences.GetFooter("first"));
                    registry.Add(new XElement(Xhtml.div,
                        new XAttribute("data-section", sectionIndex),
                        new XAttribute("data-hf-type", "footer-first"),
                        // Load-bearing empty text node: a blank story leaves this element
                        // childless, and a childless XElement serializes as a self-closing
                        // <div/>, which HTML parsers treat as UNCLOSED. Every later sibling --
                        // #pagination-container included -- would then nest inside display:none
                        // staging, and the export would detach the whole page tree with it.
                        // Same hazard as the page-break marker above (HC008d).
                        firstFooterContent ?? (object)new XText(string.Empty)));
                }

                // Render even footer if the document actually uses even/odd stories
                var evenFooterContent = hasEvenAndOddHeaders
                    ? RenderFooterReference(wordDoc, settings, effectiveReferences.GetFooter("even"))
                    : null;
                if (hasEvenAndOddHeaders)
                {
                    registry.Add(new XElement(Xhtml.div,
                        new XAttribute("data-section", sectionIndex),
                        new XAttribute("data-hf-type", "footer-even"),
                        // Load-bearing empty text node: a blank story leaves this element
                        // childless, and a childless XElement serializes as a self-closing
                        // <div/>, which HTML parsers treat as UNCLOSED. Every later sibling --
                        // #pagination-container included -- would then nest inside display:none
                        // staging, and the export would detach the whole page tree with it.
                        // Same hazard as the page-break marker above (HC008d).
                        evenFooterContent ?? (object)new XText(string.Empty)));
                }
            }

            // Only return registry if it has content
            return registry.HasElements ? registry : null;
        }

        /// <summary>
        /// Renders the header selected for a section after reference inheritance is resolved.
        /// </summary>
        private static object? RenderHeaderReference(
            WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings,
            XElement? headerRef)
        {
            if (headerRef == null)
                return null;

            var headerId = (string?)headerRef.Attribute(R.id);
            if (headerId == null)
                return null;

            var headerPart = wordDoc.MainDocumentPart!.GetPartById(headerId) as HeaderPart;
            if (headerPart == null)
                return null;

            var headerXDoc = headerPart.GetXDocument();
            var headerRoot = headerXDoc.Root;

            if (headerRoot == null || !headerRoot.Elements().Any())
                return null;

            // Convert the content of the header
            return CreateBorderDivs(wordDoc, settings, headerRoot.Elements());
        }

        /// <summary>
        /// Renders the footer selected for a section after reference inheritance is resolved.
        /// </summary>
        private static object? RenderFooterReference(
            WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings,
            XElement? footerRef)
        {
            if (footerRef == null)
                return null;

            var footerId = (string?)footerRef.Attribute(R.id);
            if (footerId == null)
                return null;

            var footerPart = wordDoc.MainDocumentPart!.GetPartById(footerId) as FooterPart;
            if (footerPart == null)
                return null;

            var footerXDoc = footerPart.GetXDocument();
            var footerRoot = footerXDoc.Root;

            if (footerRoot == null || !footerRoot.Elements().Any())
                return null;

            // Convert the content of the footer
            return CreateBorderDivs(wordDoc, settings, footerRoot.Elements());
        }

        private static void LoadComments(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, CommentTracker tracker)
        {
            var commentsPart = wordDoc.MainDocumentPart!.WordprocessingCommentsPart;
            if (commentsPart == null)
                return;

            var commentsXDoc = commentsPart.GetXDocument();
            if (commentsXDoc.Root == null)
                return;

            var dates = new Internal.CommentDateResolver(wordDoc.MainDocumentPart!);
            var authors = new List<string>();
            foreach (var comment in commentsXDoc.Root.Elements(W.comment))
            {
                var id = (int?)comment.Attribute(W.id);
                if (id == null)
                    continue;

                var author = (string?)comment.Attribute(W.author);
                if (!authors.Contains(author ?? string.Empty))
                    authors.Add(author ?? string.Empty);
                if (wordDoc.MainDocumentPart!.Annotation<HiddenRevisionComments>()?.Contains(id.Value) == true)
                    continue;
                tracker.Comments[id.Value] = new CommentInfo
                {
                    Id = id.Value,
                    Author = author,
                    AuthorNumber = authors.IndexOf(author ?? string.Empty),
                    TextFont = settings.RevisionPresentation == RevisionPresentation.Word
                        ? Internal.WordFormatWording.CommentTextFont(wordDoc, comment)
                        : null,
                    Date = dates.Resolve(comment),
                    Initials = (string?)comment.Attribute(W.initials),
                    SourceElement = comment,
                    ContentParagraphs = comment.Elements(W.p).ToList()
                };
            }

            LoadCommentTopology(wordDoc, tracker);
        }

        /// <summary>
        /// Read the comment set's shape from commentsExtended.xml (issue #540): which comment
        /// replies to which (<c>w15:paraIdParent</c>) and which is resolved (<c>w15:done</c>).
        /// Word keys each <c>w15:commentEx</c> on the comment's <em>last</em> body paragraph's
        /// <c>w14:paraId</c>. Absent part, unmatched entry, or a parent outside the loaded set
        /// all degrade to the flat, open rendering.
        /// </summary>
        private static void LoadCommentTopology(WordprocessingDocument wordDoc, CommentTracker tracker)
        {
            var extendedPart = wordDoc.MainDocumentPart!.WordprocessingCommentsExPart;
            if (extendedPart == null || !tracker.Comments.Any())
                return;

            var extendedRoot = extendedPart.GetXDocument().Root;
            if (extendedRoot == null)
                return;

            var w15 = W15.w15;
            var commentsByParaId = new Dictionary<string, CommentInfo>(StringComparer.Ordinal);
            foreach (var comment in tracker.Comments.Values)
            {
                var paraId = (string?)comment.ContentParagraphs.LastOrDefault()?.Attribute(W14.paraId);
                if (paraId != null && !commentsByParaId.ContainsKey(paraId))
                    commentsByParaId[paraId] = comment;
            }

            foreach (var commentEx in extendedRoot.Elements(w15 + "commentEx"))
            {
                var paraId = (string?)commentEx.Attribute(w15 + "paraId");
                if (paraId == null || !commentsByParaId.TryGetValue(paraId, out var comment))
                    continue;

                comment.Resolved = Docxodus.Internal.CommentOps.ParseDone(
                    (string?)commentEx.Attribute(w15 + "done"));

                var parentParaId = (string?)commentEx.Attribute(w15 + "paraIdParent");
                if (parentParaId != null
                    && commentsByParaId.TryGetValue(parentParaId, out var parent)
                    && parent.Id != comment.Id)
                {
                    comment.ParentId = parent.Id;
                }
            }
        }

        private static CommentTracker? GetCommentTracker(XElement element)
        {
            // A note has its own range state inside the shared notes part.
            return element.AncestorsAndSelf().Select(e => e.Annotation<CommentTracker>())
                .FirstOrDefault(tracker => tracker != null);
        }

        private static FootnoteNumberingTracker? GetFootnoteNumberingTracker(XElement element)
        {
            // Walk up to the document root to find the annotation
            var root = element.AncestorsAndSelf().LastOrDefault();
            return root?.Annotation<FootnoteNumberingTracker>();
        }

        private static void LoadAnnotations(WordprocessingDocument wordDoc, AnnotationTracker tracker)
        {
            // Look for the custom XML part with our namespace
            var customXmlParts = wordDoc.MainDocumentPart!.CustomXmlParts;
            if (customXmlParts == null)
                return;

            foreach (var customXmlPart in customXmlParts)
            {
                try
                {
                    var xDoc = XDocument.Load(customXmlPart.GetStream());
                    if (xDoc.Root?.Name.LocalName == "annotations" &&
                        xDoc.Root.Name.NamespaceName == AnnotationManager.AnnotationsNamespace)
                    {
                        // Found our annotations - parse them
                        var ns = XNamespace.Get(AnnotationManager.AnnotationsNamespace);
                        foreach (var annotElement in xDoc.Root.Elements(ns + "annotation"))
                        {
                            // Annotation data is stored as attributes, not elements
                            var annotation = new DocumentAnnotation
                            {
                                Id = (string?)annotElement.Attribute("id"),
                                LabelId = (string?)annotElement.Attribute("labelId"),
                                Label = (string?)annotElement.Attribute("label"),
                                Color = (string?)annotElement.Attribute("color"),
                                Author = (string?)annotElement.Attribute("author")
                            };

                            // BookmarkName is in a child range element
                            var rangeElement = annotElement.Element(ns + "range");
                            if (rangeElement != null)
                            {
                                annotation.BookmarkName = (string?)rangeElement.Attribute("bookmarkName");
                            }

                            var createdStr = (string?)annotElement.Attribute("created");
                            if (!string.IsNullOrEmpty(createdStr) && DateTime.TryParse(createdStr, out var created))
                                annotation.Created = created;

                            // Page span is in a child element
                            var pageSpanElement = annotElement.Element(ns + "pageSpan");
                            if (pageSpanElement != null)
                            {
                                var startPageStr = (string?)pageSpanElement.Attribute("startPage");
                                if (!string.IsNullOrEmpty(startPageStr) && int.TryParse(startPageStr, out var startPage))
                                    annotation.StartPage = startPage;

                                var endPageStr = (string?)pageSpanElement.Attribute("endPage");
                                if (!string.IsNullOrEmpty(endPageStr) && int.TryParse(endPageStr, out var endPage))
                                    annotation.EndPage = endPage;
                            }

                            // Load metadata
                            var metadataElement = annotElement.Element(ns + "metadata");
                            if (metadataElement != null)
                            {
                                foreach (var item in metadataElement.Elements(ns + "item"))
                                {
                                    var key = (string?)item.Attribute("key");
                                    var value = item.Value;
                                    if (!string.IsNullOrEmpty(key))
                                        annotation.Metadata[key] = value;
                                }
                            }

                            if (!string.IsNullOrEmpty(annotation.Id))
                            {
                                tracker.Annotations[annotation.Id] = annotation;

                                // Map bookmark name to annotation ID
                                if (!string.IsNullOrEmpty(annotation.BookmarkName))
                                {
                                    tracker.BookmarkToAnnotationId[annotation.BookmarkName] = annotation.Id;
                                }
                            }
                        }
                        break; // Found our part, no need to continue
                    }
                }
                catch
                {
                    // Skip invalid XML parts
                }
            }
        }

        private static AnnotationTracker? GetAnnotationTracker(XElement element)
        {
            // Walk up to the document root to find the tracker
            var root = element.AncestorsAndSelf().LastOrDefault();
            return root?.Annotation<AnnotationTracker>();
        }

        /// <summary>
        /// Render one custom XML revision range boundary as a visible marker span (issue #538).
        /// The range brackets content whose custom XML structural wrapper a reviewer added,
        /// removed, or moved with tracking on — there is no text of the revision's own to strike
        /// or underline, so the boundary itself becomes the perceivable mark: a kind-classed
        /// span the stylesheet draws as an opening/closing bracket in the family's revision
        /// color, titled with what happened and (under <see
        /// cref="WmlToHtmlConverterSettings.IncludeRevisionMetadata"/>) who did it and when.
        /// A range may legally span block boundaries, which is why the boundaries render as
        /// independent markers rather than one wrapping element.
        /// </summary>
        private static object? ProcessCustomXmlRevisionRange(
            WmlToHtmlConverterSettings settings, XElement element)
        {
            if (!settings.ShowTextRevisionMarkup)
                return null;

            var localName = element.Name.LocalName;
            var isStart = localName.EndsWith("Start", StringComparison.Ordinal);
            string kind, described;
            if (localName.StartsWith("customXmlIns", StringComparison.Ordinal))
            {
                kind = "ins";
                described = "inserted";
            }
            else if (localName.StartsWith("customXmlDel", StringComparison.Ordinal))
            {
                kind = "del";
                described = "deleted";
            }
            else if (localName.StartsWith("customXmlMoveFrom", StringComparison.Ordinal))
            {
                kind = "move-from";
                described = "moved from here";
            }
            else
            {
                kind = "move-to";
                described = "moved here";
            }

            var prefix = settings.RevisionCssClassPrefix ?? "rev-";
            var span = new XElement(Xhtml.span,
                new XAttribute("class",
                    $"{prefix}cxml-marker {prefix}cxml-{kind}-{(isStart ? "start" : "end")}"));

            var title = $"Custom XML {described} ({(isStart ? "start" : "end")} of range)";
            if (settings.IncludeRevisionMetadata)
            {
                // Only the range START carries CT_TrackChange identity; the end is a bare id.
                var author = (string?)element.Attribute(W.author);
                var date = (string?)element.Attribute(W.date);
                if (author != null)
                {
                    span.Add(new XAttribute("data-author", author));
                    title += $" — {author}";
                }
                if (date != null)
                {
                    span.Add(new XAttribute("data-date", date));
                    title += $", {date}";
                }
            }

            span.Add(new XAttribute("title", title));
            // Keep the element non-self-closing; the bracket glyph itself is CSS content, so
            // copied text stays clean.
            span.Add(new XText(""));
            return span;
        }

        private static object? ProcessCommentRangeStart(WmlToHtmlConverterSettings settings, XElement element)
        {
            if (!settings.RenderComments)
                return null;

            var tracker = GetCommentTracker(element);
            if (tracker == null)
                return null;

            var id = (int?)element.Attribute(W.id);
            if (id != null)
            {
                tracker.OpenRanges.Add(id.Value);
                tracker.Reference(id.Value, element.AncestorsAndSelf().Last(), explicitReference: false);
            }

            // Don't emit anything - we'll wrap content in ConvertRun
            return null;
        }

        private static object? ProcessCommentRangeEnd(WmlToHtmlConverterSettings settings, XElement element)
        {
            if (!settings.RenderComments)
                return null;

            var tracker = GetCommentTracker(element);
            if (tracker == null)
                return null;

            var id = (int?)element.Attribute(W.id);
            if (id != null)
            {
                tracker.OpenRanges.Remove(id.Value);
            }

            return null;
        }

        private static object? ProcessCommentReference(WmlToHtmlConverterSettings settings, XElement element)
        {
            if (!settings.RenderComments)
                return null;

            var tracker = GetCommentTracker(element);
            if (tracker == null)
                return null;

            var id = (int?)element.Attribute(W.id);
            if (id == null)
                return null;

            // Track that this comment was referenced (for rendering order)
            tracker.Reference(id.Value, element.AncestorsAndSelf().Last());

            var prefix = settings.CommentCssClassPrefix ?? "comment-";
            tracker.Comments.TryGetValue(id.Value, out var comment);

            // Only EndnoteStyle renders the `#comment-{id}` targets (RenderCommentsSection);
            // in Inline and Margin modes the marker stays an anchor-free <a> so it is not a
            // link to nowhere, while `a[data-comment-id]` selectors keep matching (issue #563).
            var marker = new XElement(Xhtml.a,
                settings.CommentRenderMode == CommentRenderMode.EndnoteStyle
                    ? new XAttribute("href", $"#comment-{id}")
                    : null,
                new XAttribute("id", $"comment-ref-{id}"),
                new XAttribute("class", prefix + "marker"));

            var isCollapsedRange = !tracker.RenderedRangeIds.Contains(id.Value);
            if (isCollapsedRange)
            {
                // A point comment has no highlighted run from which pagination can discover its
                // owning page. Make the already-visible reference marker that presentation point.
                // Margin mode uses data-comment-id to select the page-owned note clone; inline mode
                // additionally carries the comment-story identities used by PageMap/search.
                marker.Add(new XAttribute("data-comment-id", id.Value.ToString()));
                if (settings.CommentRenderMode == CommentRenderMode.Inline && comment != null)
                    marker.Add(SourceAnchorIdentityAttribute(settings, comment.SourceElement));
            }

            if (comment != null && settings.IncludeCommentMetadata)
            {
                // A reply's marker names its parent so the relationship survives into modes with
                // no comments section (issue #540).
                if (comment.ParentId.HasValue)
                    marker.Add(new XAttribute("data-parent-id", comment.ParentId.Value.ToString()));
                if (comment.Resolved)
                    marker.Add(new XAttribute("data-resolved", "true"));

                if (settings.CommentRenderMode == CommentRenderMode.Inline && comment.ParentId.HasValue)
                {
                    // Inline mode presents a ranged comment through its highlight tooltip, but a
                    // Word-authored reply has no range of its own — this marker is its entire
                    // presentation, so it carries the body text the highlight would have carried.
                    var replyText = comment.ContentParagraphs
                        .SelectMany(p => p.Descendants(W.t)
                            .Where(t => !t.Ancestors(W.r).Any(r => r.Elements(W.annotationRef).Any())))
                        .Select(t => t.Value)
                        .StringConcatenate();
                    marker.Add(new XAttribute("data-comment", replyText ?? ""));
                    marker.Add(new XAttribute("title", comment.Author != null
                        ? $"Reply by {comment.Author}: {replyText}"
                        : $"Reply: {replyText}"));
                }
                else if (comment.Author != null)
                {
                    marker.Add(new XAttribute("title", $"Comment by {comment.Author}"));
                }
            }

            marker.Add(new XText($"[{id}]"));

            var style = new Dictionary<string, string>
            {
                { "vertical-align", "super" },
                { "font-size", "smaller" }
            };
            marker.AddAnnotation(style);

            XElement presentation = marker;
            if (isCollapsedRange && settings.CommentRenderMode == CommentRenderMode.Inline
                && comment != null)
            {
                foreach (var paragraph in comment.ContentParagraphs)
                {
                    var identity = SourceAnchorIdentityAttribute(settings, paragraph);
                    if (identity != null)
                        presentation = new XElement(Xhtml.span, identity, presentation);
                }
            }

            return presentation;
        }

        private static XElement? RenderCommentsSection(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, CommentTracker tracker)
        {
            if (!settings.RenderComments || !tracker.Comments.Any())
                return null;

            var prefix = settings.CommentCssClassPrefix ?? "comment-";

            var orderedComments = tracker.InPresentationOrder();

            // Replies nest inside their parent's item (issue #540). A reply whose parent is not
            // in the set renders top-level rather than disappearing, and the rendered set guards
            // malformed parent cycles the same way — whatever the first pass could not reach
            // through a parent renders flat in the second.
            var repliesByParent = orderedComments
                .Where(c => c.ParentId.HasValue && tracker.Comments.ContainsKey(c.ParentId.Value))
                .GroupBy(c => c.ParentId!.Value)
                .ToDictionary(g => g.Key, g => g.ToList());
            var renderedIds = new HashSet<int>();

            var commentItems = orderedComments
                .Where(c => !(c.ParentId.HasValue && tracker.Comments.ContainsKey(c.ParentId.Value)))
                .Select(c => RenderCommentThread(wordDoc, settings, c, prefix, repliesByParent, renderedIds))
                .Where(item => item != null)
                .ToList();
            commentItems.AddRange(orderedComments
                .Where(c => !renderedIds.Contains(c.Id))
                .Select(c => RenderCommentThread(wordDoc, settings, c, prefix, repliesByParent, renderedIds))
                .Where(item => item != null));

            if (!commentItems.Any())
                return null;

            return new XElement(Xhtml.aside,
                new XAttribute("class", prefix.TrimEnd('-') + "s-section"),
                new XElement(Xhtml.h2, "Comments"),
                new XElement(Xhtml.ol,
                    new XAttribute("class", prefix.TrimEnd('-') + "s-list"),
                    commentItems));
        }

        /// <summary>
        /// Render one comment item and, beneath it, the items of every reply that names it as
        /// parent (issue #540). <paramref name="renderedIds"/> spans the whole section so a
        /// malformed parent graph can never render a comment twice or loop.
        /// </summary>
        private static XElement? RenderCommentThread(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, CommentInfo comment, string prefix,
            Dictionary<int, List<CommentInfo>> repliesByParent, HashSet<int> renderedIds)
        {
            if (!renderedIds.Add(comment.Id))
                return null;

            var li = RenderCommentItem(wordDoc, settings, comment, prefix);
            if (li == null)
                return null;

            if (repliesByParent.TryGetValue(comment.Id, out var replies))
            {
                var replyItems = replies
                    .Select(reply => RenderCommentThread(
                        wordDoc, settings, reply, prefix, repliesByParent, renderedIds))
                    .Where(item => item != null)
                    .ToList();
                if (replyItems.Any())
                {
                    li.Add(new XElement(Xhtml.ol,
                        new XAttribute("class", prefix + "replies"),
                        replyItems));
                }
            }

            return li;
        }

        private static XElement RenderCommentItem(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, CommentInfo comment, string prefix)
        {
            var itemClass = prefix.TrimEnd('-');
            if (comment.ParentId.HasValue)
                itemClass += " " + prefix + "reply";
            if (comment.Resolved)
                itemClass += " " + prefix + "resolved";

            var li = new XElement(Xhtml.li,
                new XAttribute("id", $"comment-{comment.Id}"),
                new XAttribute("class", itemClass),
                SourceAnchorIdentityAttribute(settings, comment.SourceElement));

            if (settings.IncludeCommentMetadata)
            {
                if (comment.Author != null)
                    li.Add(new XAttribute("data-author", comment.Author));
                if (comment.Date != null)
                    li.Add(new XAttribute("data-date", comment.Date));
            }

            // Header with author, date, and back link
            var header = new XElement(Xhtml.div,
                new XAttribute("class", prefix + "header"));

            if (comment.Author != null)
            {
                header.Add(new XElement(Xhtml.span,
                    new XAttribute("class", prefix + "author"),
                    comment.Author));
            }

            if (comment.Date != null)
            {
                // Format date nicely
                if (Internal.CommentDateResolver.TryParseUtc(comment.Date, out var dt))
                {
                    header.Add(new XElement(Xhtml.span,
                        new XAttribute("class", prefix + "date"),
                        dt.ToString("MMM d, yyyy")));
                }
            }

            if (comment.Resolved)
            {
                header.Add(new XElement(Xhtml.span,
                    new XAttribute("class", prefix + "resolved-badge"),
                    "Resolved"));
            }

            header.Add(new XElement(Xhtml.a,
                new XAttribute("href", $"#comment-ref-{comment.Id}"),
                new XAttribute("class", prefix + "backref"),
                "↩"));

            li.Add(header);

            // Comment body - extract text content from paragraphs
            var body = new XElement(Xhtml.div,
                new XAttribute("class", prefix + "body"));

            foreach (var para in comment.ContentParagraphs)
            {
                // Skip the annotation reference run and get text content
                var textContent = para.Descendants(W.t)
                    .Where(t => !t.Ancestors(W.r).Any(r => r.Elements(W.annotationRef).Any()))
                    .Select(t => t.Value)
                    .StringConcatenate();

                if (!string.IsNullOrWhiteSpace(textContent))
                {
                    body.Add(new XElement(Xhtml.p,
                        SourceAnchorIdentityAttribute(settings, para), textContent));
                }
            }

            // Only add if body has content
            if (body.HasElements)
            {
                li.Add(body);
            }
            else
            {
                // Add empty paragraph to avoid empty li
                li.Add(new XElement(Xhtml.div,
                    new XAttribute("class", prefix + "body"),
                    new XElement(Xhtml.p, "(empty comment)")));
            }

            return li;
        }

        private static XElement RenderMarginCommentsColumn(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, CommentTracker? tracker, string prefix)
        {
            var marginColumn = new XElement(Xhtml.aside,
                new XAttribute("class", prefix + "margin-column"));

            if (tracker == null || !tracker.Comments.Any())
                return marginColumn;

            var orderedComments = tracker.InPresentationOrder();

            // Replies nest inside their parent's note so the thread positions as one unit
            // (issue #540); the guards mirror RenderCommentsSection.
            var repliesByParent = orderedComments
                .Where(c => c.ParentId.HasValue && tracker.Comments.ContainsKey(c.ParentId.Value))
                .GroupBy(c => c.ParentId!.Value)
                .ToDictionary(g => g.Key, g => g.ToList());
            var renderedIds = new HashSet<int>();

            foreach (var comment in orderedComments
                .Where(c => !(c.ParentId.HasValue && tracker.Comments.ContainsKey(c.ParentId.Value))))
            {
                var marginNote = RenderMarginCommentThread(
                    settings, comment, prefix, repliesByParent, renderedIds);
                if (marginNote != null)
                    marginColumn.Add(marginNote);
            }
            foreach (var comment in orderedComments.Where(c => !renderedIds.Contains(c.Id)))
            {
                var marginNote = RenderMarginCommentThread(
                    settings, comment, prefix, repliesByParent, renderedIds);
                if (marginNote != null)
                    marginColumn.Add(marginNote);
            }

            return marginColumn;
        }

        private static XElement? RenderMarginCommentThread(WmlToHtmlConverterSettings settings,
            CommentInfo comment, string prefix,
            Dictionary<int, List<CommentInfo>> repliesByParent, HashSet<int> renderedIds)
        {
            if (!renderedIds.Add(comment.Id))
                return null;

            var note = RenderMarginCommentNote(settings, comment, prefix);
            if (note == null)
                return null;

            if (repliesByParent.TryGetValue(comment.Id, out var replies))
            {
                var replyNotes = replies
                    .Select(reply => RenderMarginCommentThread(
                        settings, reply, prefix, repliesByParent, renderedIds))
                    .Where(item => item != null)
                    .ToList();
                if (replyNotes.Any())
                {
                    note.Add(new XElement(Xhtml.div,
                        new XAttribute("class", prefix + "margin-replies"),
                        replyNotes));
                }
            }

            return note;
        }

        private static XElement RenderMarginCommentNote(WmlToHtmlConverterSettings settings,
            CommentInfo comment, string prefix)
        {
            var noteClass = prefix + "margin-note";
            if (comment.ParentId.HasValue)
                noteClass += " " + prefix + "margin-reply";
            if (comment.Resolved)
                noteClass += " " + prefix + "resolved";

            var note = new XElement(Xhtml.div,
                new XAttribute("id", $"comment-{comment.Id}"),
                new XAttribute("class", noteClass),
                new XAttribute("data-comment-id", comment.Id.ToString()),
                SourceAnchorIdentityAttribute(settings, comment.SourceElement));

            if (settings.IncludeCommentMetadata)
            {
                if (comment.Author != null)
                    note.Add(new XAttribute("data-author", comment.Author));
                if (comment.Date != null)
                    note.Add(new XAttribute("data-date", comment.Date));
            }
            // The Word presentation's markup balloon labels the comment by its initials, colours it
            // by its author and sets its text in the comment's own font (issue #1300).
            var wordPresentation = settings.RevisionPresentation == RevisionPresentation.Word;
            if (wordPresentation)
            {
                note.Add(
                    comment.Initials is { Length: > 0 } initials ? new XAttribute("data-initials", initials) : null,
                    new XAttribute("data-author-color", WordAuthorColor(settings, comment.Author, comment.AuthorNumber)),
                    comment.TextFont is { } font ? new[]
                    {
                        new XAttribute("data-font-family", font),
                        new XAttribute("data-font-stack", FontFamilyCss(font, null, null, comment.SourceElement)),
                    } : null);
                // A cut-short comment's printed heading shows its date as the author's clock read it.
                // data-date is the true UTC instant whenever the package records one, so keep w:date.
                var written = (string?)comment.SourceElement.Attribute(W.date);
                if (settings.IncludeCommentMetadata && !string.IsNullOrEmpty(written))
                    note.Add(new XAttribute("data-date-as-written", written));
            }

            // Header with author, date, and back link
            var header = new XElement(Xhtml.div,
                new XAttribute("class", prefix + "margin-note-header"));

            if (comment.Author != null)
            {
                header.Add(new XElement(Xhtml.span,
                    new XAttribute("class", prefix + "margin-author"),
                    comment.Author));
            }

            if (comment.Date != null)
            {
                // Format date nicely
                if (Internal.CommentDateResolver.TryParseUtc(comment.Date, out var dt))
                {
                    header.Add(new XElement(Xhtml.span,
                        new XAttribute("class", prefix + "margin-date"),
                        dt.ToString("MMM d, yyyy")));
                }
            }

            if (comment.Resolved)
            {
                header.Add(new XElement(Xhtml.span,
                    new XAttribute("class", prefix + "resolved-badge"),
                    "Resolved"));
            }

            header.Add(new XElement(Xhtml.a,
                new XAttribute("href", $"#comment-ref-{comment.Id}"),
                new XAttribute("class", prefix + "margin-backref"),
                "↩"));

            note.Add(header);

            // Comment body - extract text content from paragraphs
            var body = new XElement(Xhtml.div,
                new XAttribute("class", prefix + "margin-note-body"));

            // Word prints a comment's blank paragraphs as blank lines, so the Word presentation keeps
            // them (with nothing to cite, they carry no source identity); the Docxodus presentation
            // drops them. A comment with no text at all still gets the placeholder below.
            var hasText = false;
            foreach (var para in comment.ContentParagraphs)
            {
                // Skip the annotation reference run and get text content
                var textContent = para.Descendants(W.t)
                    .Where(t => !t.Ancestors(W.r).Any(r => r.Elements(W.annotationRef).Any()))
                    .Select(t => t.Value)
                    .StringConcatenate();

                var blank = string.IsNullOrWhiteSpace(textContent);
                hasText |= !blank;
                if (!blank || wordPresentation)
                {
                    body.Add(new XElement(Xhtml.p,
                        blank ? null : SourceAnchorIdentityAttribute(settings, para), blank ? string.Empty : textContent));
                }
            }

            if (hasText)
            {
                note.Add(body);
            }
            else
            {
                // Add empty paragraph to avoid empty note
                note.Add(new XElement(Xhtml.div,
                    new XAttribute("class", prefix + "margin-note-body"),
                    new XElement(Xhtml.p, "(empty comment)")));
            }

            return note;
        }

        /// <summary>
        /// Whether a span carries nothing at all, and so is safe to drop as invalid HTML5.
        ///
        /// `XElement.IsEmpty` is a SERIALIZATION property — true only for an element with no child
        /// nodes whatever — so a span the converter built around an empty `w:t` carries an empty
        /// XText child, serializes as `&lt;span&gt;&lt;/span&gt;`, and used to slip through.
        ///
        /// Absence of text is NOT sufficient on its own, though: the converter deliberately
        /// synthesizes text-empty spans that ARE the layout. A tab advance is an inline-block of a
        /// computed width (see <see cref="ProcessTab"/>), whose empty text node is there on
        /// purpose; deleting it collapses every tab stop on the line. So keep any span that a
        /// style annotation has given a box, and any span carrying a `data-` marker for a later
        /// pass or for the browser.
        /// </summary>
        private static bool IsDiscardableEmptySpan(XElement span)
        {
            if (span.HasElements || span.Value.Length != 0) return false;
            // An id is a link target (a bookmark inside a link renders as an empty span).
            if (span.Attributes().Any(a => a.Name.LocalName == "id" ||
                a.Name.LocalName.StartsWith("data-", StringComparison.Ordinal)))
            {
                return false;
            }
            var style = span.Annotation<Dictionary<string, string>>();
            return style == null || (!style.ContainsKey("width") && !style.ContainsKey("display"));
        }

        private static object? ProcessTab(XElement element)
        {
            var positional = element.Name == W.ptab;
            var tabWidthAtt = element.Attribute(PtOpenXml.TabWidth);
            if (tabWidthAtt == null && !positional) return null;

            var leader = positional ? (string?)element.Attribute(W.leader) : (string?) element.Attribute(PtOpenXml.Leader);
            if (leader == "none") leader = null;
            var alignment = positional ? "positional" : (string?) element.Attribute(PtOpenXml.TabAlignment) ?? "left";
            var tabWidth = (decimal?)tabWidthAtt ?? 0m;
            var style = new Dictionary<string, string>();
            XElement span;
            if (leader != null)
            {
                // A leader is a rule across the tab advance, not ordinary text. Repeating a
                // measured glyph made the fill depend on server/WASM font availability and left
                // most of wide TOC leaders blank. CSS rules fill the exact computed box and retain
                // the OOXML distinction between dotted, hyphenated, and underscore leaders.
                span = new XElement(Xhtml.span, new XText(string.Empty));
                style.Add("display", "inline-block");
                style.Add("margin", "0 0 0 0");
                style.Add("padding", "0 0 0 0");
                style.Add("width", InchesCss(tabWidth));
                style.Add("border-bottom", leader switch
                {
                    "hyphen" => "1px dashed currentColor",
                    "underscore" => "1px solid currentColor",
                    _ => "1px dotted currentColor",
                });
            }
            else
            {
#if false
                            var bidi = element
                                .Ancestors(W.p)
                                .Take(1)
                                .Elements(W.pPr)
                                .Elements(W.bidi)
                                .Where(b => b.Attribute(W.val) == null || b.Attribute(W.val).ToBoolean() == true)
                                .FirstOrDefault();
                            var isBidi = bidi != null;
                            if (isBidi)
                                span = new XElement(Xhtml.span, new XEntity("#x200f")); // RLM
                            else
                                span = new XElement(Xhtml.span, new XEntity("#x200e")); // LRM
#else
                // The tab advance is the box itself. A nonbreaking-space child adds an
                // unmeasured glyph after that advance and shifts every aligned following run.
                span = new XElement(Xhtml.span, new XText(string.Empty));
#endif
                style.Add("display", "inline-block");
                style.Add("padding", "0 0 0 0");
                style.Add("width", InchesCss(tabWidth));
            }
            // Empty inline boxes have browser-dependent synthesized baselines. Keep the tab's
            // content box heightless so it advances horizontally without changing the line box;
            // leader borders still paint across the computed width.
            style.Add("height", "0");
            span.Add(new XAttribute("data-docx-tab", alignment));
            span.Add(new XAttribute("data-docx-tab-width",
                string.Format(NumberFormatInfo.InvariantInfo, "{0:0.000}", tabWidth)));
            if (positional)
                span.Add(new XAttribute("data-docx-tab-place", ((string?)element.Attribute(W.relativeTo) == "indent" ? "indent " : "margin ") +
                    TabKind((string?)element.Attribute(W.alignment))));
            if (leader != null)
                span.Add(new XAttribute("data-docx-tab-leader", leader));
            span.AddAnnotation(style);
            AddTabLines(element, span);
            return span;
        }

        /// <summary>
        /// CSS paints a run's underline and strikethrough across its text only, never across an
        /// atomic inline box such as a tab advance. So a tab in an underlined or struck run, such
        /// as the signature line in <c>By: ____</c>, showed no line (issue #1285). Draw the run's
        /// lines as the top borders of empty blocks inside the tab box instead, moved to where
        /// the browser draws a text underline and line-through. Relative offsets take no room, so
        /// the tab's advance and its line's height do not change, and a leader keeps the tab's
        /// own bottom border. A words-only underline skips the tab, as it skips spaces; a cached
        /// TOC result drops its link underline here as <see cref="ApplyFieldResultPresentation"/>
        /// does for the run's text, and keeps one the run sets itself.
        /// </summary>
        private static void AddTabLines(XElement tab, XElement tabSpan)
        {
            if (tab.Parent is not { } run || run.Name != W.r || run.Element(W.rPr) is not { } rPr)
                return;
            var lines = GetRunLines(run, rPr);
            if (lines.Underline != null && !lines.UnderlinesWordsOnly && (!IsTocLinkResult(run) || SetsItself(run, DirectUnderline)))
                tabSpan.Add(TabLine("0.05em", lines.Underline, lines.HeavyUnderline, lines.UnderlineColor));
            if (lines.Strike != null)
                tabSpan.Add(TabLine("-0.3em", lines.Strike, false, null));
        }

        private static XElement TabLine(string top, string lineStyle, bool heavy, string? color)
        {
            var line = new XElement(Xhtml.span, new XText(string.Empty));
            var width = lineStyle == "double" ? "3px" : heavy ? "2px" : "1px";
            // CSS borders have no wavy style; a wavy underline draws solid.
            var style = lineStyle is "double" or "dotted" or "dashed" ? lineStyle : "solid";
            var css = new Dictionary<string, string>
            {
                { "display", "block" },
                { "position", "relative" },
                { "top", top },
                { "border-top", $"{width} {style} currentColor" },
            };
            if (color != null)
                CreateColorProperty("border-top-color", color, css);
            line.AddAnnotation(css);
            return line;
        }

        private static object ProcessBreak(
            XElement element,
            WmlToHtmlConverterSettings settings,
            bool compactDirectionMark = false)
        {
            // Check for page break (w:br with w:type="page")
            var breakType = (string?)element.Attribute(W.type);

            // The paragraph splitter lifts this inline marker into a sibling div. A div inside
            // a paragraph makes HTML parsing close the paragraph early and synthesize blank lines.
            // The empty text forces an explicit close tag for both non-void spellings (HC008d).
            if (settings.RenderPagination == PaginationMode.Paginated && breakType == "page")
            {
                var prefix = settings.PaginationCssClassPrefix ?? "page-";
                return new XElement(Xhtml.span,
                    new XAttribute("class", prefix + "break"),
                    new XAttribute("data-page-break", "true"),
                    new XText(string.Empty));
            }

            // Column breaks - also mark for pagination but render as line break normally.
            // Same self-closing-div hazard as page breaks above — force an explicit close tag.
            if (settings.RenderPagination == PaginationMode.Paginated && breakType == "column")
            {
                var prefix = settings.PaginationCssClassPrefix ?? "page-";
                return new XElement(Xhtml.span,
                    new XAttribute("class", prefix + "column-break"),
                    new XAttribute("data-column-break", "true"),
                    new XText(string.Empty));
            }

            var paragraph = element.Ancestors(W.p).FirstOrDefault();
            var isBidi = paragraph != null &&
                         paragraph.Elements(W.pPr).Elements(W.bidi).Any(b => b.Attribute(W.val) == null ||
                                                                             b.Attribute(W.val).ToBoolean() == true);
            var zeroWidthChar = isBidi ? new XEntity("#x200f") : new XEntity("#x200e");
            var breakElement = new XElement(Xhtml.br, new XAttribute("data-docx-break", "true"));
            // In an ordinary LTR exact-line-height paragraph the break already
            // resumes in the paragraph's declared direction. A synthetic LRM
            // contributes no bidi information there, but wrapping it in the
            // zero-metric span below creates one extra DOM span per line. Keep
            // the mark for bidi paragraphs; omit only the provably redundant
            // compact LTR case used for split-out break-only runs.
            object? directionMark = compactDirectionMark && !isBidi ? null : zeroWidthChar;
            if (compactDirectionMark)
            {
                // A bare <br> still inherits the paragraph's default font size. Chromium uses
                // that font's metrics when constructing the line box, even when the paragraph
                // itself has an exact line-height. Compact both pieces emitted for the break;
                // visible run boxes are aligned separately below.
                breakElement.AddAnnotation(new Dictionary<string, string>
                {
                    { "font-size", "0" },
                    { "line-height", "0" },
                });
                if (directionMark != null)
                {
                    var markSpan = new XElement(Xhtml.span, zeroWidthChar);
                    markSpan.AddAnnotation(new Dictionary<string, string>
                    {
                        { "font-size", "0" },
                        { "line-height", "0" },
                    });
                    directionMark = markSpan;
                }
            }

            return new object?[]
            {
                breakElement,
                directionMark,
            };
        }

        private static object ProcessContentContainer(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            XElement element, decimal currentMarginLeft)
        {
            var content = element.Name == W.customXml
                ? element.Elements().Where(e => e.Name != W.customXmlPr)
                : element.Elements(W.sdtContent).Elements();
            var relevantAncestors = element.Ancestors().TakeWhile(a => a.Name != W.txbxContent);
            var isRunLevelContentControl = relevantAncestors.Any(a => a.Name == W.p);
            if (isRunLevelContentControl)
            {
                return content
                    .Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft))
                    .ToList();
            }
            return CreateBorderDivs(wordDoc, settings, content);
        }

        // Transform the w:p element, including the following sibling w:p element(s)
        // when the w:p element has a hidden paragraph mark. The sibling(s) will be
        // transformed to h:span elements rather than h:p elements and added to
        // the element (e.g., h:h2) created from the w:p element having the (first)
        // hidden paragraph mark (w:specVanish or w:vanish).
        private static object? ProcessParagraph(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            XElement element, bool suppressTrailingWhiteSpace, decimal currentMarginLeft, int absorbedSpaceBefore = 0)
        {
            // Ignore this paragraph if the preceding paragraph ends in a hidden mark.
            // We have already transformed this one together with the previous one.
            if (BlockSiblingIndex.Of(element).FollowsHiddenParagraphMark(element)) return null;

            var elementName = GetParagraphElementName(element, wordDoc);
            var isBidi = IsBidi(element);
            var paragraph = (XElement) ConvertParagraph(wordDoc, settings, element, elementName,
                suppressTrailingWhiteSpace, currentMarginLeft, isBidi, absorbedSpaceBefore);
            if (element.Attribute(EmptyRevisionDisplayAttribute) != null)
                paragraph.SetAttributeValue("data-docx-empty-review-display", "true");

            // The paragraph conversion might have created empty spans.
            // These can and should be removed because empty spans are
            // invalid in HTML5.
            paragraph.Elements(Xhtml.span).Where(IsDiscardableEmptySpan).Remove();

            foreach (var span in paragraph.Elements(Xhtml.span).ToList())
            {
                var v = span.Value;
                if (v.Length > 0 && (char.IsWhiteSpace(v[0]) || char.IsWhiteSpace(v[v.Length - 1])) && span.Attribute(XNamespace.Xml + "space") == null)
                    span.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
            }

            ApplyParagraphRevisionMarkup(settings, element, paragraph);
            ApplyUnplacedJoinedFormatting(wordDoc, settings, element, paragraph);
            var joinedElement = element;
            var hasOnlyHiddenParagraphs = IsUnpaintedHiddenParagraph(element);
            while (HasHiddenParagraphMark(joinedElement))
            {
                var nextElement = joinedElement.ElementsAfterSelf().FirstOrDefault(e => !IsBlockBoundaryMarker(e));
                if (nextElement?.Name != W.p) break;
                joinedElement = nextElement;

                elementName = Xhtml.span;
                isBidi = IsBidi(joinedElement);
                var span = (XElement)ConvertParagraph(wordDoc, settings, joinedElement, elementName,
                    suppressTrailingWhiteSpace, currentMarginLeft, isBidi);
                // A hidden paragraph mark joins this source to its neighbour without a line of
                // its own. If its runs are hidden too, it has no painted fragment to address.
                var joinedIsHidden = IsUnpaintedHiddenParagraph(joinedElement);
                hasOnlyHiddenParagraphs &= joinedIsHidden;
                if (joinedIsHidden)
                    span.SetAttributeValue("data-page-map-exclude", "true");
                var v = span.Value;
                if (v.Length > 0 && (char.IsWhiteSpace(v[0]) || char.IsWhiteSpace(v[v.Length - 1])) && span.Attribute(XNamespace.Xml + "space") == null)
                    span.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
                ApplyParagraphRevisionMarkup(settings, joinedElement, span);
                paragraph.Add(span);
            }

            // A standalone hidden mark can leave only a hidden placeholder, including after a
            // table. Do not exclude a hidden first paragraph that also hosts joined visible text.
            if (hasOnlyHiddenParagraphs)
                paragraph.SetAttributeValue("data-page-map-exclude", "true");

            if (settings.RenderTrackedChanges && settings.RevisionPresentation == RevisionPresentation.Word)
                MarkChangedLine(settings, paragraph);

            // Add pagination-related data attributes when pagination is enabled
            if (settings.RenderPagination == PaginationMode.Paginated)
            {
                AddPaginationDataAttributes(element, joinedElement, paragraph);
                if ((string?)paragraph.Attribute("data-keep-lines") == "true")
                    paragraph.Annotation<Dictionary<string, string>>()!["break-inside"] = "avoid";
                var splitMark = IsOnOffPropertyEnabled(wordDoc.MainDocumentPart?.DocumentSettingsPart?
                    .GetXDocument().Root?.Element(W.compat)?.Element(W.splitPgBreakAndParaMark));
                var fragments = SplitBreakParagraph(paragraph, "page", splitMark)
                    .SelectMany(fragment => SplitBreakParagraph(fragment, "column")).ToList();
                // Editor block/range extraction needs one root for the complete source unit.
                // Pagination unwraps it before measuring the individual paragraphs and breaks.
                if (fragments.Count > 1 && paragraph.Attribute("data-anchor") is { } owner)
                {
                    foreach (var fragment in fragments.Where(f => f.Attribute("data-anchor") != null))
                        fragment.SetAttributeValue("data-docx-split-paragraph", "true");
                    return new XElement(Xhtml.div, new XAttribute("data-docx-break-paragraph", owner.Value), fragments);
                }
                return fragments;
            }

            return paragraph;
        }

        private static void ApplyParagraphRevisionMarkup(WmlToHtmlConverterSettings settings,
            XElement element, XElement paragraph)
        {
            // Handle paragraph mark revisions (when paragraph was inserted/deleted)
            if (settings.RenderTrackedChanges)
            {
                var pPr = element.Element(W.pPr);
                var rPr = pPr?.Element(W.rPr);
                var paraIns = rPr?.Element(W.ins);
                var paraDel = rPr?.Element(W.del);

                // Block-level property revisions (issue #539): the paragraph renders in its
                // CURRENT state, so the recorded previous-properties marker is the only trace
                // a reviewer's re-format, renumber, or section change leaves. Draw it as a
                // kind-classed change bar the stylesheet styles, titled with what changed.
                var pPrChange = pPr?.Element(W.pPrChange);
                var numberingChange = element.Attribute(NumberingRevisionAttribute) is { } savedNumbering
                    ? XElement.Parse(savedNumbering.Value)
                    : pPr?.Element(W.numberingChange);
                var inlineSectPrChange = pPr?.Element(W.sectPr)?.Element(W.sectPrChange);
                if (pPrChange != null || numberingChange != null || inlineSectPrChange != null)
                {
                    var prefix = settings.RevisionCssClassPrefix ?? "rev-";
                    var classes = new List<string>();
                    var described = new List<string>();
                    if (pPrChange != null || numberingChange != null)
                    {
                        classes.Add(prefix + "para-format-change");
                        if (pPrChange != null)
                            described.Add(Internal.WordFormatWording.BalloonText(pPrChange) ?? "Paragraph formatting changed");
                        if (numberingChange != null) described.Add("Numbering changed");
                    }
                    if (inlineSectPrChange != null)
                    {
                        classes.Add(prefix + "section-format-change");
                        described.Add("Section properties changed");
                    }

                    var existingClass = (string?)paragraph.Attribute("class");
                    var combined = string.Join(" ", classes);
                    paragraph.SetAttributeValue("class",
                        existingClass != null ? existingClass + " " + combined : combined);
                    if (paragraph.Attribute("title") == null)
                        paragraph.Add(new XAttribute("title", string.Join("; ", described)));
                    foreach (var balloon in (pPrChange ?? numberingChange) is { } balloonChange
                        ? BalloonData(balloonChange) : Enumerable.Empty<XAttribute>())
                        paragraph.SetAttributeValue(balloon.Name, balloon.Value);

                    // Non-null: this block only runs when at least one of the three is set.
                    var marker = (pPrChange ?? numberingChange ?? inlineSectPrChange)!;
                    if (settings.IncludeRevisionMetadata)
                    {
                        var changeAuthor = (string?)marker.Attribute(W.author);
                        var changeDate = (string?)marker.Attribute(W.date);
                        if (changeAuthor != null && paragraph.Attribute("data-author") == null)
                            paragraph.Add(new XAttribute("data-author", changeAuthor));
                        if (changeDate != null && paragraph.Attribute("data-date") == null)
                            paragraph.Add(new XAttribute("data-date", changeDate));
                    }
                }

                if (settings.ShowInsertionsAndDeletions && paraIns != null)
                {
                    // Paragraph mark was inserted (paragraph was split from another)
                    var existingClass = (string?)paragraph.Attribute("class");
                    var newClass = (settings.RevisionCssClassPrefix ?? "rev-") + "para-ins";
                    paragraph.SetAttributeValue("class", existingClass != null ? existingClass + " " + newClass : newClass);

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)paraIns.Attribute(W.author);
                        var date = (string?)paraIns.Attribute(W.date);
                        if (author != null && paragraph.Attribute("data-author") == null)
                            paragraph.Add(new XAttribute("data-author", author));
                        if (date != null && paragraph.Attribute("data-date") == null)
                            paragraph.Add(new XAttribute("data-date", date));
                    }
                }
                else if (settings.ShowInsertionsAndDeletions && paraDel != null)
                {
                    // Paragraph mark was deleted (paragraph was merged with next)
                    var existingClass = (string?)paragraph.Attribute("class");
                    var newClass = (settings.RevisionCssClassPrefix ?? "rev-") + "para-del";
                    paragraph.SetAttributeValue("class", existingClass != null ? existingClass + " " + newClass : newClass);

                    // Add a pilcrow marker at the end to show the deleted paragraph mark. Word
                    // prints none; its change bar is the only trace (issue #851).
                    var prefix = settings.RevisionCssClassPrefix ?? "rev-";
                    if (settings.RevisionPresentation != RevisionPresentation.Word)
                        paragraph.Add(new XElement(Xhtml.span,
                            new XAttribute("class", prefix + "para-mark-del"),
                            new XAttribute("title", "Paragraph mark deleted"),
                            new XText("¶")));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)paraDel.Attribute(W.author);
                        var date = (string?)paraDel.Attribute(W.date);
                        if (author != null && paragraph.Attribute("data-author") == null)
                            paragraph.Add(new XAttribute("data-author", author));
                        if (date != null && paragraph.Attribute("data-date") == null)
                            paragraph.Add(new XAttribute("data-date", date));
                    }
                }
            }

        }

        /// <summary>Removes and returns <paramref name="container"/>'s nodes, to be added elsewhere. Adding a
        /// node that still has a parent adds a copy, and a copy of an <see cref="XEntity"/> direction mark is
        /// plain text that shows "#x200e" (issue #1862).</summary>
        private static List<XNode> TakeNodes(XElement container)
        {
            var nodes = container.Nodes().ToList();
            container.RemoveNodes();
            return nodes;
        }

        private static IEnumerable<XElement> SplitBreakParagraph(XElement paragraph, string kind, bool splitMark = false)
        {
            var markerName = "data-" + kind + "-break";
            static bool InlineContainer(XElement element) => !PinsOrPlacesMedia(element)
                && (element.Name == Xhtml.span || element.Name == Xhtml.a || element.Name == Xhtml.ins || element.Name == Xhtml.del);
            static bool HasLineContent(XElement element) => element.Value.Length != 0 || element.Descendants().Any(e =>
                !InlineContainer(e) || (e.Annotation<Dictionary<string, string>>() is { } css
                    && (css.ContainsKey("width") || css.ContainsKey("display"))));
            bool IsMarker(XElement element) => (string?)element.Attribute(markerName) == "true";
            if (!paragraph.Descendants().Any(e => IsMarker(e)
                && e.Ancestors().TakeWhile(a => a != paragraph).All(InlineContainer)))
                return new[] { paragraph };

            // Split inside run wrappers as well as at direct paragraph children. A block div
            // inside a p makes HTML parsing close the canonical source paragraph before its text.
            static XElement CopyShell(XElement source)
            {
                var copy = new XElement(source.Name, source.Attributes());
                foreach (var annotation in source.Annotations<object>())
                    copy.AddAnnotation(annotation is Dictionary<string, string> style
                        ? new Dictionary<string, string>(style) : annotation);
                return copy;
            }
            var markers = new List<XElement>();
            List<XElement> Split(XElement source)
            {
                var pieces = new List<XElement> { CopyShell(source) };
                foreach (var node in TakeNodes(source))
                {
                    if (node is XElement marker && IsMarker(marker))
                    {
                        markers.Add(marker);
                        pieces.Add(CopyShell(source));
                    }
                    else if (node is XElement child && InlineContainer(child))
                    {
                        var children = Split(child);
                        pieces[^1].Add(children[0]);
                        foreach (var tail in children.Skip(1))
                        {
                            var next = CopyShell(source);
                            next.Add(tail);
                            pieces.Add(next);
                        }
                    }
                    else pieces[^1].Add(node);
                }
                return pieces;
            }
            var fragments = Split(paragraph);
            var result = new List<XElement>();
            var identities = new HashSet<(XName, string)>();
            for (var i = 0; i < fragments.Count; i++)
            {
                var fragment = fragments[i];
                foreach (var span in fragment.Descendants(Xhtml.span).Reverse().ToList())
                    if (IsDiscardableEmptySpan(span)) span.Remove();
                // A discarded leading column carrier must not claim the surviving fragment's identity.
                if (kind == "column" && i == 0 && !HasLineContent(fragment)) continue;
                foreach (var descendant in fragment.DescendantsAndSelf())
                    foreach (var name in new[] { "id", "name", "data-anchor", "data-committed-text" })
                        if (descendant.Attribute(name) is { } identity && !identities.Add((identity.Name, identity.Value)))
                            identity.Remove();
                var style = fragment.Annotation<Dictionary<string, string>>()!;
                if (i > 0)
                {
                    if (kind == "column")
                    {
                        style["break-before"] = "column";
                        fragment.SetAttributeValue("data-column-break-before", "true");
                    }
                    fragment.Attribute("data-page-break-before")?.Remove();
                    if (result.Count > 0)
                    {
                        style["margin-top"] = "0";
                        style["text-indent"] = "0";
                    }
                }
                if (i < fragments.Count - 1) style["margin-bottom"] = "0";
                var empty = !HasLineContent(fragment);
                if (empty && kind == "page" && splitMark && i == fragments.Count - 1)
                {
                    fragment.Add(new XElement(Xhtml.br));
                    empty = false;
                }
                if (empty && kind == "page" && i > 0)
                {
                    // Bookmarks and empty hyperlink/revision shells have identity, but no line.
                    // The paragraph mark stays before the break, whose marker flow consumes.
                    // Keep these targets on the preceding paragraph so they survive pagination.
                    result.Last(e => !IsMarker(e)).Add(TakeNodes(fragment));
                }
                // A leading empty carrier keeps an intentional first blank page. Its zero-height
                // canonical anchor is already excluded by the paginator's explicit-break contract.
                if (!empty || (kind == "page" ? i == 0 : i > 0))
                {
                    if (empty) fragment.Add(new XText(string.Empty));
                    result.Add(fragment);
                }
                if (kind == "page" && i < markers.Count)
                {
                    markers[i].Name = Xhtml.div;
                    result.Add(markers[i]);
                }
            }
            return result;
        }

        /// <summary>
        /// Word presentation (issue #851): a paragraph holding any revision — inserted, deleted or
        /// moved text, a formatting change, or a change to its own mark or properties — gets one
        /// change bar in the left margin. The bar is drawn by the stylesheet a fixed distance left of
        /// the text column; the paragraph's own left indent is passed along so an indented
        /// paragraph's bar lines up with its neighbours'.
        /// </summary>
        private static void MarkChangedLine(WmlToHtmlConverterSettings settings, XElement paragraph)
        {
            var prefix = settings.RevisionCssClassPrefix ?? "rev-";
            var revisionClasses = new[]
            {
                "ins", "del", "move-from", "move-to", "del-marker", "move-from-marker", "format-change",
                "cxml-marker", "para-ins", "para-del", "para-format-change", "section-format-change",
            }.Select(c => prefix + c).ToHashSet(StringComparer.Ordinal);
            static IEnumerable<string> Classes(XElement e) =>
                ((string?)e.Attribute("class") ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (!paragraph.DescendantsAndSelf().Any(e => Classes(e).Any(revisionClasses.Contains)))
                return;

            AddClass(paragraph, prefix + "changed-line");
            var style = paragraph.Annotation<Dictionary<string, string>>();
            if (style != null && style.TryGetValue("margin-left", out var indent))
                // A unitless CSS zero is valid for margin-left, but not as an addend in calc().
                style[$"--{prefix}change-bar-indent"] = indent == "0" ? "0pt" : indent;
        }

        /// <summary>
        /// Adds pagination-related data attributes to the HTML paragraph element.
        /// These attributes help the client-side pagination engine make better decisions.
        /// A block merged through hidden paragraph marks starts at <paramref name="firstParagraph"/> and ends
        /// at <paramref name="lastParagraph"/> (the same element when nothing was merged): the keep
        /// properties come from the last, whose paragraph mark is the one that sits before the next block,
        /// and the page break before, which belongs to the block's start, from the first. The remaining
        /// properties are read from the first paragraph.
        /// </summary>
        private static void AddPaginationDataAttributes(XElement firstParagraph, XElement lastParagraph, XElement htmlParagraph)
        {
            var closingPPr = lastParagraph.Element(W.pPr);

            // w:keepNext - keep this paragraph with the next one on the same page
            if (IsOnOffPropertyEnabled(closingPPr?.Element(W.keepNext)))
                htmlParagraph.Add(new XAttribute("data-keep-with-next", "true"));

            // w:keepLines - keep all lines of this paragraph together on one page
            if (IsOnOffPropertyEnabled(closingPPr?.Element(W.keepLines)))
                htmlParagraph.Add(new XAttribute("data-keep-lines", "true"));

            // Its line is the preceding paragraph's, so it stays on that page after a page break.
            if ((string?)firstParagraph.Attribute(StructuralParagraphAttribute) == SectionMarkParagraph)
                htmlParagraph.Add(new XAttribute("data-section-mark", "true"));

            var pPr = firstParagraph.Element(W.pPr);
            if (pPr == null) return;

            // w:pageBreakBefore - force a page break before this paragraph
            var pageBreakBefore = pPr.Element(W.pageBreakBefore);
            if (pageBreakBefore != null && ((string?)pageBreakBefore.Attribute(W.val) == null || pageBreakBefore.Attribute(W.val).ToBoolean() == true))
            {
                htmlParagraph.Add(new XAttribute("data-page-break-before", "true"));
            }

            // w:widowControl - control widow/orphan lines
            var widowControl = pPr.Element(W.widowControl);
            if (widowControl != null)
            {
                var val = widowControl.Attribute(W.val);
                // If val is null or true, widow control is enabled
                bool isEnabled = val == null || val.ToBoolean() == true;
                htmlParagraph.Add(new XAttribute("data-widow-control", isEnabled ? "true" : "false"));
            }
        }

        // Parses an OOXML table/cell width value (w:w on w:tblW / w:tcW, schema type
        // ST_TblWidth / ST_MeasurementOrPercent). The value is normally a plain integer,
        // but the spec also permits a universal measure such as "240pt" (a Strict save writes
        // dxa widths that way) and, as authoring tools such as the `docx` JS library write, a
        // percent-suffixed form, e.g. "100%" or "50.5%". Returns null when the attribute is
        // missing or cannot be parsed. `isExplicitPercent` is true when the raw value carried
        // a trailing '%', meaning it is already a literal percentage (NOT fiftieths-of-a-percent).
        private static decimal? ParseTblWidthValue(XAttribute? widthAttr, out bool isExplicitPercent)
        {
            isExplicitPercent = false;
            var raw = ((string?)widthAttr)?.Trim();
            if (string.IsNullOrEmpty(raw))
                return null;
            if (raw.EndsWith("%", StringComparison.Ordinal))
            {
                isExplicitPercent = true;
                raw = raw.Substring(0, raw.Length - 1).Trim();
            }
            return WordprocessingMLUtil.TryStringToDecimalTwips(raw);
        }

        /// <summary>
        /// The grid columns some row of the table reaches, <c>[LeadingColumns, ReachedColumns)</c>:
        /// every row omits the ones before (<c>w:gridBefore</c>), and no row's cells reach the ones
        /// after (<c>w:gridAfter</c>, or cells that simply stop).
        /// </summary>
        private sealed record TableRenderingGrid(Dictionary<XElement, int> RowSpans, int LeadingColumns, int ReachedColumns);

        private static object ProcessTable(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement element, decimal currentMarginLeft)
        {
            element.RemoveAnnotations<TableRenderingGrid>();
            var rows = WordprocessingMLUtil.TableRows(element).ToList();
            element.AddAnnotation(new TableRenderingGrid(Internal.TableGridModel.VerticalMergeSpans(element),
                rows.Select(Internal.TableGridModel.GridBefore).DefaultIfEmpty(0).Min(),
                rows.Select(row => Internal.TableGridModel.RowGrid(row).LastOrDefault().End).DefaultIfEmpty(0).Max()));
            var style = new Dictionary<string, string>();
            style.AddIfMissing("border", "none");
            var cellSpacing = Internal.TableCellSpacing.Of(element);
            if (cellSpacing > 0)
            {
                // CSS spacing is the whole space between two cells, and as in Word the table's edge gets it too.
                style["border-collapse"] = "separate";
                style["border-spacing"] = Internal.TableCellSpacing.Between(cellSpacing).Pixels + "px";
                foreach (var side in new[] { W.top, W.right, W.bottom, W.left })
                    GenerateBorderStyle(element.Element(W.tblPr)?.Element(W.tblBorders), side, style, BorderType.Cell);
            }
            else
                style["border-collapse"] = "collapse";

            // Check if the table is explicitly borderless (all borders nil/none or missing)
            var isBorderless = IsTableBorderless(element);

            var bidiVisual = IsOnOffPropertyEnabled(element.Elements(W.tblPr).Elements(W.bidiVisual).FirstOrDefault());
            var tblW = element.Elements(W.tblPr).Elements(W.tblW).FirstOrDefault();
            if (tblW != null)
            {
                var type = (string?)tblW.Attribute(W.type);
                if (type == "pct")
                {
                    var w = ParseTblWidthValue(tblW.Attribute(W._w), out var isExplicitPercent);
                    if (w != null)
                    {
                        // "pct" integers are fiftieths of a percent; an explicit "100%" is already a percent.
                        var percent = isExplicitPercent ? w.Value : w.Value / 50m;
                        style.AddIfMissing("width", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}%", percent));
                    }
                }
                else if (type == "dxa")
                {
                    var w = ParseTblWidthValue(tblW.Attribute(W._w), out var isExplicitPercent);
                    if (w != null && !isExplicitPercent && w > 0m)
                    {
                        style.AddIfMissing("width", string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", w.Value / 20m));
                    }
                }
                // type == "auto" or type == "nil" means no fixed width (browser default)
            }

            // Word's table layout algorithm, mapped to the CSS one that behaves the same way.
            // With w:tblLayout fixed ("AutoFit" off in Word's UI) the authored column widths are
            // binding: content WRAPS inside a column instead of widening it. CSS's default
            // table-layout:auto does the opposite — it grows a column to fit its widest
            // unbreakable word — so a fixed-layout table rendered as auto silently becomes wider
            // than the document's text column as soon as a run's font size is enlarged.
            // Only meaningful alongside a table width: fixed layout with width:auto degrades to
            // auto layout, so pairing them is what makes the declaration load-bearing.
            var fixedLayout = IsFixedLayoutTable(element);
            var authoredWidth = fixedLayout && (string?)tblW?.Attribute(W.type) == "dxa" && style.ContainsKey("width");
            if (fixedLayout && style.ContainsKey("width"))
                style.AddIfMissing("table-layout", "fixed");
            if (authoredWidth) style.AddIfMissing("max-width", "none");
            var tblpPr = FloatingTablePosition(element);
            // The paginated view puts a floating table outside other tables where Word does.
            var placed = tblpPr != null && settings.RenderPagination == PaginationMode.Paginated && !element.Ancestors(W.tbl).Any();
            var tblInd = element.Elements(W.tblPr).Elements(W.tblInd).FirstOrDefault();
            var indent = (string?)tblInd?.Attribute(W.type) == "dxa"
                ? WordprocessingMLUtil.AttributeToTwips(tblInd!.Attribute(W._w)) / 20m
                : null;
            var leadingEdge = placed ? null : indent;
            // Formatting assembly has now resolved alignment inherited from a table style.
            var jc = (string?)element.Elements(W.tblPr).Elements(W.jc).Attributes(W.val).FirstOrDefault() ?? "left";
            if (tblpPr == null && jc is "left" or "start"
                && (string?)element.Attribute(LegacyTableIndentAttribute) is { } legacyIndent)
            {
                // Before compatibility mode 15 Word centres the leading border on the indent, and when
                // the table states an indent or has a style it also pulls the table out by the first
                // cell's margin so that cell's text sits at the indent (issue #1219). The browser draws
                // a collapsed border from the table's margin edge inward, so moving that edge out by
                // half the border (and the margin) puts the border where Word draws it. The text then
                // sits half a border right of Word's, as it does in mode 15, because CSS pads from the
                // border's inner edge where Word measures the margin from its centre. A floating table
                // is placed by w:tblpPr instead.
                var firstCell = element.Descendants(W.tc)
                    .FirstOrDefault(cell => cell.Ancestors(W.tbl).First() == element);
                var leadingSide = bidiVisual ? W.right : W.left;
                var border = firstCell?.Elements(W.tcPr).Elements(W.tcBorders).Elements(leadingSide).FirstOrDefault();
                var borderType = (string?)border?.Attribute(W.val);
                var halfBorder = border == null || borderType is "nil" or "none"
                    ? 0m
                    : BorderWidthInPoints(borderType, WordprocessingMLUtil.BorderSize(border)) / 2m;
                var cellMargin = legacyIndent == "text" && firstCell != null ? CellMarginTwips(firstCell, leadingSide) / 20m : 0m;
                if (halfBorder + cellMargin != 0m)
                    leadingEdge = (indent ?? 0m) - halfBorder - cellMargin;
            }
            if (leadingEdge != null)
            {
                // The indent is relative to the table's leading edge. Negative
                // values pull it into that page margin, including RTL tables (#827).
                style.AddIfMissing(bidiVisual ? "margin-right" : "margin-left",
                    leadingEdge != 0m
                        ? string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}pt", leadingEdge)
                        : "0");
            }
            // Handle table spacing from w:tblpPr (floating table positioning properties)
            if (tblpPr != null)
            {
                // The distance above keeps text away from the table; it does not move the table.
                var topFromText = WordprocessingMLUtil.AttributeToTwips(tblpPr.Attribute(W.topFromText));
                if (topFromText != null && topFromText > 0 && !placed)
                    style.AddIfMissing("margin-top",
                        string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", topFromText / 20m));

                var bottomFromText = WordprocessingMLUtil.AttributeToTwips(tblpPr.Attribute(W.bottomFromText));
                if (bottomFromText != null && bottomFromText > 0)
                    style.AddIfMissing("margin-bottom",
                        string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", bottomFromText / 20m));
            }

            // Word puts nothing between a table and the block before it beyond that block's own
            // spacing: after a paragraph with no space after, or after another table, the first row
            // starts where the previous block ends (issue #1244; measured in docs/ooxml_corner_cases.md).
            style.AddIfMissing("margin-top", ".001pt");

            var tableDirection = bidiVisual ? new XAttribute("dir", "rtl") : new XAttribute("dir", "ltr");
            style.AddIfMissing("margin-bottom", ".001pt");
            var table = new XElement(Xhtml.table,
                // TODO: Revisit and make sure the omission is covered by appropriate CSS.
                // new XAttribute("border", "1"),
                // new XAttribute("cellspacing", 0),
                // new XAttribute("cellpadding", 0),
                tableDirection,
                authoredWidth ? new XAttribute("data-docx-fixed-width", "true") : null,
                isBorderless ? new XAttribute("data-borderless", "true") : null,
                settings.StampAnchors && (string?)element.Attribute(PtOpenXml.Unid) != null
                    ? new XAttribute("data-anchor", (string)element.Attribute(PtOpenXml.Unid)!)
                    : null,
                SourceAnchorIdentityAttribute(settings, element),
                CreateColGroup(element),
                KeepContentInCells(element.Elements()
                    .Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft)), Xhtml.tr));
            // Some producers retain a table after removing its last row. Keep its source identity,
            // but an empty table has no painted row and cannot supply a PageMap rectangle.
            if (!table.Descendants(Xhtml.tr).Any())
                table.SetAttributeValue("data-page-map-exclude", "true");
            RecordExactTableBorderMetadata(element, table, style, indent, jc, bidiVisual, tblpPr != null, leadingEdge);
            table.AddAnnotation(style);

            // Tracked table-property / grid revisions (issue #539).
            if (settings.RenderTrackedChanges)
            {
                var tblPrChange = element.Elements(W.tblPr).Elements(W.tblPrChange).FirstOrDefault();
                var tblGridChange = element.Elements(W.tblGrid).Elements(W.tblGridChange).FirstOrDefault();
                if (tblPrChange != null || tblGridChange != null)
                {
                    var revisionPrefix = settings.RevisionCssClassPrefix ?? "rev-";
                    var existingClass = (string?)table.Attribute("class");
                    var className = revisionPrefix + "table-format-change";
                    table.SetAttributeValue("class",
                        existingClass != null ? existingClass + " " + className : className);
                    if (table.Attribute("title") == null)
                        table.Add(new XAttribute("title", tblGridChange != null && tblPrChange == null
                            ? "Table column widths changed"
                            : "Table properties changed"));
                    // Non-null: this block only runs when at least one of the two is set.
                    var marker = (tblPrChange ?? tblGridChange)!;
                    if (settings.IncludeRevisionMetadata)
                    {
                        // w:tblGridChange carries only w:id. A bare one that travels with
                        // inserted cells (a tracked column insertion) is theirs, so their mark
                        // supplies the author and date.
                        var attributed = marker.Attribute(W.author) is not null ? marker
                            : element.Elements(W.tr).Elements(W.tc).Elements(W.tcPr)
                                .Elements(W.cellIns).FirstOrDefault() ?? marker;
                        var changeAuthor = (string?)attributed.Attribute(W.author);
                        var changeDate = (string?)attributed.Attribute(W.date);
                        if (changeAuthor != null && table.Attribute("data-author") == null)
                            table.Add(new XAttribute("data-author", changeAuthor));
                        if (changeDate != null && table.Attribute("data-date") == null)
                            table.Add(new XAttribute("data-date", changeDate));
                    }
                }
            }
            XAttribute? dir = null;
            XAttribute? jcToUse = null;
            if (bidiVisual)
            {
                dir = new XAttribute("dir", "rtl");
                if (jc == "left")
                    jcToUse = new XAttribute("align", "right");
                else if (jc == "right")
                    jcToUse = new XAttribute("align", "left");
                else if (jc == "center")
                    jcToUse = new XAttribute("align", "center");
            }
            else
            {
                jcToUse = new XAttribute("align", jc);
            }
            var tableDiv = new XElement(Xhtml.div,
                dir,
                placed ? new XAttribute("align", "left") : jcToUse,
                table);
            if (placed) StampFloatingTablePosition(tableDiv, element, tblpPr!);
            // Auto margins clamp at zero when a table exceeds its text column. Flex centering
            // places the resolved grid equally into both margins without reducing its width.
            if (authoredWidth && jc == "center" && tblpPr == null)
            {
                style.AddIfMissing("flex-shrink", "0");
                tableDiv.AddAnnotation(new Dictionary<string, string>
                    { { "display", "flex" }, { "justify-content", "center" } });
            }
            return tableDiv;
        }

        /// <summary>
        /// The table's <c>w:tblpPr</c>, or null where Word lays the table out in the text all the same
        /// (MS-OI29500 2.1.162): an empty one, one in a text box, note or comment, and one that says
        /// "at the text's edge" without a vertical position of its own.
        /// </summary>
        private static XElement? FloatingTablePosition(XElement table)
        {
            var position = table.Elements(W.tblPr).Elements(W.tblpPr).FirstOrDefault();
            bool IsZero(XName offset, XName alignment) => position!.Attribute(alignment) == null
                && (WordprocessingMLUtil.AttributeToDecimalTwips(position.Attribute(offset)) ?? 0m) == 0m;
            return position == null || !position.Attributes().Any(a => a.Name.Namespace == W.w)
                || table.Ancestors().Any(a => a.Name == W.txbxContent || a.Name == W.footnote || a.Name == W.endnote || a.Name == W.comment)
                || IsZero(W.tblpX, W.tblpXSpec) && IsZero(W.tblpY, W.tblpYSpec)
                    && (string?)position.Attribute(W.horzAnchor) is null or "text" && (string?)position.Attribute(W.vertAnchor) != "text"
                ? null : position;
        }

        /// <summary>
        /// What the paginated view needs to place a floating table: per axis its anchor, and an alignment or an
        /// offset in points. Omitted anchors are Word's: the text column and the page's top margin.
        /// </summary>
        private static void StampFloatingTablePosition(XElement box, XElement table, XElement position)
        {
            // Word stores a twip more than the offset it means, so that zero does not read as "not floating". A
            // vertical alignment has no meaning against the text (ECMA-376 17.4.57).
            decimal Points(XName name) => WordprocessingMLUtil.AttributeToDecimalTwips(position.Attribute(name)) is { } twips and not 0m
                ? (twips - 1m) / 20m : 0m;
            void Stamp(string axis, XName anchor, string anchorDefault, XName alignment, decimal offset)
            {
                // "In line with the surrounding text" is where the file has the table.
                var inline = (string?)position.Attribute(alignment) == "inline";
                box.SetAttributeValue("data-docx-table-" + axis + "-anchor", inline ? "text" : (string?)position.Attribute(anchor) ?? anchorDefault);
                if (inline) return;
                if ((string?)position.Attribute(alignment) is { } align
                    && (axis == "h" || (string?)position.Attribute(anchor) != "text"))
                    box.SetAttributeValue("data-docx-table-" + axis + "-align", align);
                else if (offset != 0m)
                    box.SetAttributeValue("data-docx-table-" + axis + "-offset", offset);
            }
            // Before compatibility mode 15 the offset is that of the first cell's text, not of the table's edge.
            var firstCell = table.Attribute(LegacyTableIndentAttribute) == null ? null
                : table.Elements(W.tr).Elements(W.tc).FirstOrDefault();
            Stamp("h", W.horzAnchor, "text", W.tblpXSpec,
                Points(W.tblpX) - (firstCell == null ? 0m : CellMarginTwips(firstCell, W.left) / 20m));
            Stamp("v", W.vertAnchor, "margin", W.tblpYSpec, Points(W.tblpY));
            if (WordprocessingMLUtil.AttributeToDecimalTwips(position.Attribute(W.topFromText)) is > 0m and var above)
                box.SetAttributeValue("data-docx-table-above", above / 20m);
        }

        /// <summary>
        /// The rendered rows of a table (<paramref name="item"/> <c>tr</c>) or cells of a row
        /// (<c>td</c>), with everything else rendered among them moved into a cell (issue #1737).
        /// </summary>
        /// <remarks>
        /// HTML admits only rows in a table and only cells in a row. A parser moves anything else out
        /// in front of the table, away from the row it marks, and a table with content beside it no
        /// longer splits between rows. WordprocessingML lets range boundaries such as bookmarks and
        /// tracked custom XML ranges sit between cells and between rows, so each one renders as the
        /// adjacent cell's own content would: at the start of the cell that follows it (between rows,
        /// the next row's first cell), or else at the end of the last cell before it. Nothing is
        /// dropped: a row or table with no cell of its own keeps the content beside its rows or cells.
        /// </remarks>
        private static List<XNode> KeepContentInCells(IEnumerable<object?> content, XName item)
        {
            // Flatten nested projections (a custom XML wrapper renders a list) without cloning:
            // a clone drops the style annotations every converted element carries.
            var container = new XElement(Xhtml.div, content);
            var loose = new List<XNode>();
            XElement? lastCell = null;
            foreach (var node in container.Nodes().ToList())
            {
                if (node is not XElement element || element.Name != item)
                {
                    node.Remove();
                    loose.Add(node);
                }
                else if (CellsOf(element) is { Count: > 0 } cells)
                {
                    cells[0].AddFirst(loose);
                    loose.Clear();
                    lastCell = cells[^1];
                }
            }
            (lastCell ?? container).Add(loose);
            var nodes = container.Nodes().ToList();
            container.RemoveNodes();
            return nodes;

            // A row's own cells, without the filler for an omitted w:gridBefore, each as the box that
            // holds its content: an exact-height row's cell holds it in a clip box.
            static List<XElement> CellsOf(XElement element) =>
                (element.Name == Xhtml.td ? new[] { element } : element.Elements(Xhtml.td))
                    .Where(cell => cell.Attribute("aria-hidden") == null)
                    .Select(cell => cell.Elements().FirstOrDefault(e => e.Attribute("data-docx-exact-row-cell") != null) ?? cell)
                    .ToList();
        }

        /// <summary>
        /// Whether Word lays this table out with binding column widths ("AutoFit" off).
        /// </summary>
        /// <remarks>
        /// <c>w:tblLayout</c> is authoritative when present. When it is absent the spec's default
        /// is AutoFit — but an absent <c>w:tblLayout</c> alongside an explicit <c>dxa</c> table
        /// width is Word's own shape for a table sized by its grid, and treating it as AutoFit is
        /// what lets the browser widen it past the text column. The <c>w:tblGrid</c> requirement
        /// keeps that inference to tables that actually declare the widths it would honor.
        /// </remarks>
        private static bool IsFixedLayoutTable(XElement tableElement)
        {
            var layout = (string?)tableElement
                .Elements(W.tblPr)
                .Elements(W.tblLayout)
                .Attributes(W.type)
                .FirstOrDefault();
            if (layout == "fixed")
                return true;
            if (layout == "autofit")
                return false;

            var tblW = tableElement.Elements(W.tblPr).Elements(W.tblW).FirstOrDefault();
            var widthType = (string?)tblW?.Attribute(W.type);
            if (widthType != "dxa")
                return false;
            return tableElement.Elements(W.tblGrid).Elements(W.gridCol).Any();
        }

        /// <summary>
        /// Projects <c>w:tblGrid</c> to an HTML <c>colgroup</c>.
        /// </summary>
        /// <remarks>
        /// The grid — not the first row's cells — is where Word records a table's column widths,
        /// and the two disagree whenever row 1 carries a <c>w:gridSpan</c> or a vertical merge.
        /// CSS's fixed table layout reads its column widths from a <c>colgroup</c> in preference
        /// to the first row, so emitting the grid is what makes <c>table-layout: fixed</c> mean
        /// the same thing here as in Word.
        /// </remarks>
        private static XElement? CreateColGroup(XElement tableElement)
        {
            var cols = tableElement
                .Elements(W.tblGrid)
                .Elements(W.gridCol)
                .Select(gc => WordprocessingMLUtil.AttributeToTwips(gc.Attribute(W._w)))
                .ToList();
            if (cols.Count == 0 || cols.Any(w => w == null || w <= 0m))
                return null;

            // HTML rows contain only the actual cells, so only the columns some row reaches stay.
            // A prefix omitted by every row would otherwise give its width to the first cell. A
            // suffix no row's cells reach is not part of the table: Word drops it and widens the
            // remaining columns in proportion until the table spans its width (issue #1750), as
            // CSS spreads a table's width over its columns. Nested rows belong to their own grid;
            // rows inside content controls still count.
            var grid = tableElement.Annotation<TableRenderingGrid>()!;
            var used = Math.Min(grid.ReachedColumns, cols.Count) - grid.LeadingColumns;
            if (used <= 0)
                return null;

            // Between spaced cells a grid column's width holds half of each space next to it, and at the table's edge all
            // of that space and the frame. A CSS column holds only its cells.
            var spacing = Internal.TableCellSpacing.Between(Internal.TableCellSpacing.Of(tableElement)).Pixels * 7.5m;
            decimal Edge(XName side) => spacing <= 0 ? 0m : spacing + 20m * (
                tableElement.Elements(W.tblPr).Elements(W.tblBorders).Elements(side).FirstOrDefault() is { } frame
                && (string?)frame.Attribute(W.val) is { } type and not ("nil" or "none")
                    ? ParagraphBorderLayoutWidthInPoints(type, WordprocessingMLUtil.BorderSize(frame)) : 0m);
            var leading = Edge(W.left);
            var trailing = Edge(W.right);
            return new XElement(Xhtml.colgroup,
                cols.Skip(grid.LeadingColumns).Take(used).Select((w, i) => new XElement(Xhtml.col,
                    new XAttribute("style", string.Format(NumberFormatInfo.InvariantInfo, "width: {0:0.####}pt;",
                        Math.Max(1m, w!.Value - 2 * spacing - (i == 0 ? leading : 0m) - (i == used - 1 ? trailing : 0m)) / 20m)))));
        }

        /// <summary>
        /// Determines if a table is borderless by checking w:tblBorders.
        /// A table is considered borderless if tblBorders is missing entirely,
        /// or if all present border sides have val="nil" or val="none".
        /// </summary>
        private static bool IsTableBorderless(XElement tableElement)
        {
            var tblBorders = tableElement.Elements(W.tblPr).Elements(W.tblBorders).FirstOrDefault();

            // No tblBorders element means no explicit borders defined
            if (tblBorders == null)
                return true;

            // Check each border side - if any has a visible border, the table is not borderless
            var borderSides = new[] { W.top, W.left, W.bottom, W.right, W.insideH, W.insideV };
            foreach (var side in borderSides)
            {
                var border = tblBorders.Element(side);
                if (border != null)
                {
                    var val = (string?)border.Attribute(W.val);
                    // If border value is something other than nil/none, table has borders
                    if (!string.IsNullOrEmpty(val) && val != "nil" && val != "none")
                        return false;
                }
            }

            // All borders are nil/none or missing
            return true;
        }

        [SuppressMessage("ReSharper", "PossibleNullReferenceException")]
        private static object? ProcessTableCell(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement element)
        {
            var style = new Dictionary<string, string>();
            XAttribute? colSpan = null;
            XAttribute? rowSpan = null;

            var tcPr = element.Element(W.tcPr);
            if (tcPr != null)
            {
                // Only matched continuations are suppressed. Orphans retain their ordinary cell content.
                // RenderBlockHtml also converts isolated cells without a table context.
                var grid = element.Ancestors(W.tbl).FirstOrDefault()?.Annotation<TableRenderingGrid>();
                if (grid != null && grid.RowSpans.TryGetValue(element, out var span))
                {
                    if (span == 0) return null;
                    rowSpan = new XAttribute("rowspan", span);
                }

                if (tcPr.Element(W.vAlign) != null)
                {
                    var vAlignVal = (string?) tcPr.Elements(W.vAlign).Attributes(W.val).FirstOrDefault();
                    if (vAlignVal == "top")
                        style.AddIfMissing("vertical-align", "top");
                    else if (vAlignVal == "center")
                        style.AddIfMissing("vertical-align", "middle");
                    else if (vAlignVal == "bottom")
                        style.AddIfMissing("vertical-align", "bottom");
                    else
                        style.AddIfMissing("vertical-align", "middle");
                }
                style.AddIfMissing("vertical-align", "top");

                if ((string?) tcPr.Elements(W.tcW).Attributes(W.type).FirstOrDefault() == "dxa")
                {
                    var width = ParseTblWidthValue(tcPr.Elements(W.tcW).Attributes(W._w).FirstOrDefault(), out var isExplicitPercent);
                    if (width != null && !isExplicitPercent)
                    {
                        // Word gives an explicitly zero-width fixed cell one point of content
                        // width, including when it spans several zero-width grid columns (#1201).
                        // Keep that measurable sliver; omitting its PageMap anchors loses content.
                        var zeroWidthCell = width.Value == 0 && IsZeroWidthFixedCell(element);
                        style.AddIfMissing("width", string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", zeroWidthCell ? 1m : width.Value/20m));
                        if (zeroWidthCell)
                            style.AddIfMissing("overflow-x", "clip");
                    }
                }
                if ((string?) tcPr.Elements(W.tcW).Attributes(W.type).FirstOrDefault() == "pct")
                {
                    var width = ParseTblWidthValue(tcPr.Elements(W.tcW).Attributes(W._w).FirstOrDefault(), out var isExplicitPercent);
                    if (width != null)
                    {
                        var percent = isExplicitPercent ? width.Value : width.Value/50m;
                        style.AddIfMissing("width", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0}%", percent));
                    }
                }

                var tcBorders = tcPr.Element(W.tcBorders);
                GenerateBorderStyle(tcBorders, W.top, style, BorderType.Cell);
                GenerateBorderStyle(tcBorders, W.right, style, BorderType.Cell);
                GenerateBorderStyle(tcBorders, W.bottom, style, BorderType.Cell);
                GenerateBorderStyle(tcBorders, W.left, style, BorderType.Cell);

                CreateStyleFromShd(style, tcPr.Element(W.shd), element);

                var gridSpan = tcPr.Elements(W.gridSpan).Attributes(W.val).Select(a => (int?) a).FirstOrDefault();
                if (gridSpan != null)
                    colSpan = new XAttribute("colspan", (int) gridSpan);
            }
            // What whole pixels leave out of the space between the rows goes inside the cell, so the rows keep their distance.
            var spacingRest = element.Ancestors(W.tbl).FirstOrDefault() is { } spacedTable
                ? Internal.TableCellSpacing.Between(Internal.TableCellSpacing.Of(spacedTable)).RestInPoints : 0m;
            foreach (var side in new[] { W.top, W.right, W.bottom, W.left })
                style["padding-" + side.LocalName] = string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}pt",
                    CellMarginTwips(element, side) / 20m + (side == W.bottom ? spacingRest : 0m));

            var cell = new XElement(Xhtml.td,
                rowSpan,
                colSpan,
                settings.StampAnchors && (string?)element.Attribute(PtOpenXml.Unid) != null
                    ? new XAttribute("data-anchor", (string)element.Attribute(PtOpenXml.Unid)!)
                    : null,
                SourceAnchorIdentityAttribute(settings, element),
                CreateBorderDivs(wordDoc, settings, element.Elements()));
            RecordExactCellBorderMetadata(element, cell, style);
            cell.AddAnnotation(style);

            // Handle table cell revisions
            if (settings.RenderTrackedChanges && tcPr != null)
            {
                var cellIns = tcPr.Element(W.cellIns);
                var cellDel = tcPr.Element(W.cellDel);
                var cellMerge = tcPr.Element(W.cellMerge);

                if (settings.ShowInsertionsAndDeletions && cellIns != null)
                {
                    var className = (settings.RevisionCssClassPrefix ?? "rev-") + "cell-ins";
                    cell.Add(new XAttribute("class", className));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)cellIns.Attribute(W.author);
                        var date = (string?)cellIns.Attribute(W.date);
                        if (author != null)
                            cell.Add(new XAttribute("data-author", author));
                        if (date != null)
                            cell.Add(new XAttribute("data-date", date));
                    }
                }
                else if (settings.ShowInsertionsAndDeletions && cellDel != null)
                {
                    var className = (settings.RevisionCssClassPrefix ?? "rev-") + "cell-del";
                    cell.Add(new XAttribute("class", className));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)cellDel.Attribute(W.author);
                        var date = (string?)cellDel.Attribute(W.date);
                        if (author != null)
                            cell.Add(new XAttribute("data-author", author));
                        if (date != null)
                            cell.Add(new XAttribute("data-date", date));
                    }
                }
                else if (settings.ShowInsertionsAndDeletions && cellMerge != null)
                {
                    var className = (settings.RevisionCssClassPrefix ?? "rev-") + "cell-merge";
                    cell.Add(new XAttribute("class", className));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)cellMerge.Attribute(W.author);
                        var date = (string?)cellMerge.Attribute(W.date);
                        if (author != null)
                            cell.Add(new XAttribute("data-author", author));
                        if (date != null)
                            cell.Add(new XAttribute("data-date", date));
                    }
                }

                // Tracked cell-property revision (issue #539): w:tcPrChange. Composes with the
                // structural cell revisions above by appending to whatever class they set.
                var tcPrChange = tcPr.Element(W.tcPrChange);
                if (tcPrChange != null)
                {
                    var revisionPrefix = settings.RevisionCssClassPrefix ?? "rev-";
                    var existingClass = (string?)cell.Attribute("class");
                    var className = revisionPrefix + "cell-format-change";
                    cell.SetAttributeValue("class",
                        existingClass != null ? existingClass + " " + className : className);
                    if (cell.Attribute("title") == null)
                        cell.Add(new XAttribute("title", "Cell properties changed"));
                    if (settings.IncludeRevisionMetadata)
                    {
                        var changeAuthor = (string?)tcPrChange.Attribute(W.author);
                        var changeDate = (string?)tcPrChange.Attribute(W.date);
                        if (changeAuthor != null && cell.Attribute("data-author") == null)
                            cell.Add(new XAttribute("data-author", changeAuthor));
                        if (changeDate != null && cell.Attribute("data-date") == null)
                            cell.Add(new XAttribute("data-date", changeDate));
                    }
                }
            }

            return cell;
        }

        /// <summary>A cell's declared horizontal border width on <paramref name="side"/>, which a
        /// minimum row height does not include.</summary>
        private static decimal DeclaredBorderInPoints(XElement cell, XName side)
        {
            var border = cell.Element(W.tcPr)?.Element(W.tcBorders)?.Element(side);
            var type = (string?)border?.Attribute(W.val);
            return border == null || type is null or "nil" or "none" ? 0m : WordprocessingMLUtil.BorderSize(border) / 8m;
        }

        /// <summary>The width a browser lays out for a converted cell's CSS border on
        /// <paramref name="side"/>: its declared points floored to whole CSS pixels, never below one.</summary>
        private static decimal LaidOutCellBorderInPoints(Dictionary<string, string>? cellStyle, string side)
        {
            if (cellStyle == null || !cellStyle.TryGetValue("border-" + side, out var border)) return 0m;
            var width = border.Split(' ', StringSplitOptions.RemoveEmptyEntries).LastOrDefault();
            if (border.StartsWith("none") || width == null || !width.EndsWith("pt")
                || !decimal.TryParse(width[..^2], NumberStyles.Number, CultureInfo.InvariantCulture, out var points)
                || points <= 0m) return 0m;
            return Math.Max(1m, Math.Floor(points / 0.75m)) * 0.75m;
        }

        /// <summary>
        /// Hold each cell of an exact-height row to the row's content height and clip what does
        /// not fit, as Word does: a table cell grows with its content, so the row height alone
        /// cannot express an exact rule. Each clip is the row height less the borders the browser lays
        /// out (in whole CSS pixels: half of the row's widest where rows share them, else the cell's own)
        /// and the cell's own vertical padding.
        /// </summary>
        private static void ClipExactRowCells(IEnumerable<object?> cells, decimal rowHeightInPoints, bool sharedBorders)
        {
            var styles = cells.OfType<XElement>().Where(c => c.Name == Xhtml.td)
                .Select(c => c.Annotation<Dictionary<string, string>>()).ToList();
            var sharedInPoints = (styles.Select(st => LaidOutCellBorderInPoints(st, "top")).DefaultIfEmpty(0m).Max()
                + styles.Select(st => LaidOutCellBorderInPoints(st, "bottom")).DefaultIfEmpty(0m).Max()) / 2m;
            // A vertically merged cell spans later rows, so one row's height cannot bound it.
            foreach (var cell in cells.OfType<XElement>().Where(c => c.Name == Xhtml.td && c.Attribute("rowspan") == null))
            {
                var cellStyle = cell.Annotation<Dictionary<string, string>>();
                decimal Padding(string side) =>
                    cellStyle != null && cellStyle.TryGetValue("padding-" + side, out var value) && value.EndsWith("pt")
                        && decimal.TryParse(value[..^2], NumberStyles.Number, CultureInfo.InvariantCulture, out var points)
                        ? points : 0m;
                var borders = sharedBorders ? sharedInPoints
                    : LaidOutCellBorderInPoints(cellStyle, "top") + LaidOutCellBorderInPoints(cellStyle, "bottom");
                var height = Math.Max(0m, rowHeightInPoints - borders - Padding("top") - Padding("bottom"));
                var clipStyle = new Dictionary<string, string>
                {
                    ["height"] = string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}pt", height),
                    ["overflow"] = "hidden",
                };
                // The clip box fills the cell, so the cell's vertical alignment moves inside it.
                var alignment = cellStyle != null && cellStyle.TryGetValue("vertical-align", out var va) ? va : "top";
                if (alignment is "middle" or "bottom")
                {
                    clipStyle["display"] = "flex";
                    clipStyle["flex-direction"] = "column";
                    // `safe` keeps the first lines when the content overflows the clip.
                    clipStyle["justify-content"] = alignment == "middle" ? "safe center" : "safe flex-end";
                }
                // Detach the content before adding it: XContainer.Add clones a node that still has a
                // parent, and a clone drops the style annotations every converted run carries.
                var content = cell.Nodes().ToList();
                cell.RemoveNodes();
                var clip = new XElement(Xhtml.div, new XAttribute("data-docx-exact-row-cell", "true"), content);
                clip.AddAnnotation(clipStyle);
                cell.Add(clip);
            }
        }

        private static decimal? TableRowHeightInTwips(XAttribute? attribute)
        {
            if (attribute == null) return null;
            const string diagnostic = "Invalid or unsupported table row height (w:trHeight/@w:val); " +
                "expected non-negative twips or a number with a supported unit (cm, mm, in, pt, pc, pi).";
            var value = attribute.Value;
            // Accept fractional bare twips like other imported dimensions, retaining the existing
            // non-negative Int32 range and the stricter ST_PositiveUniversalMeasure unit syntax.
            if (decimal.TryParse(value, NumberStyles.Integer | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out var twips) && twips >= 0m && twips <= int.MaxValue)
                return twips;
            if (Regex.IsMatch(value, @"\A[0-9]+(\.[0-9]+)?(cm|mm|in|pt|pc|pi)\z", RegexOptions.CultureInvariant))
            {
                try { return WordprocessingMLUtil.AttributeToDecimalTwips(attribute); }
                catch (Exception error) when (error is FormatException || error is OverflowException)
                { throw new FormatException(diagnostic, error); }
            }
            throw new FormatException(diagnostic);
        }

        private static decimal TableRowVerticalMarginsInPoints(XElement row) =>
            new[] { W.top, W.bottom }.Sum(side =>
                row.Elements(W.tc).Select(cell => CellMarginTwips(cell, side)).DefaultIfEmpty(0m).Max()) / 20m;

        private static object ProcessTableRow(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement element,
            decimal currentMarginLeft)
        {
            var style = new Dictionary<string, string>();
            var heightElement = element.Elements(W.trPr).Elements(W.trHeight).FirstOrDefault();
            var trHeight = TableRowHeightInTwips(heightElement?.Attribute(W.val));
            var heightRule = (string?)heightElement?.Attribute(W.hRule) ?? "atLeast";
            var cells = KeepContentInCells(element.Elements()
                .Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft)), Xhtml.td);
            var grid = element.Ancestors(W.tbl).FirstOrDefault()?.Annotation<TableRenderingGrid>();
            var omitted = grid == null ? 0 : Internal.TableGridModel.GridBefore(element) - grid.LeadingColumns;
            if (omitted > 0)
            {
                cells.Insert(0, new XElement(Xhtml.td, new XAttribute("colspan", omitted),
                    new XAttribute("aria-hidden", "true"), new XAttribute("data-page-map-exclude", "true"),
                    new XAttribute("style", "border: none; padding: 0;"), OmittedRowHeightStrut(element, grid!)));
            }

            // A collapsed-border table row's CSS height includes half of each horizontal border.
            // w:hRule decides whether w:trHeight does too (issue #1122): an exact height is the
            // row's whole pitch and clips content that needs more, while a minimum height bounds
            // the content and the borders and cell margins are added to it. Twip precision: issue #1121.
            // Word treats an exact zero as unconstrained, as the native Word captures for
            // issue #1339 show. Only positive heights create a fixed/minimum row constraint.
            if (trHeight is > 0m && heightRule != "auto")
            {
                var heightInPoints = trHeight.Value / 20m;
                // A collapsed row takes the widest top half and the widest bottom half of its cells.
                var cellsInRow = element.Elements(W.tc).ToList();
                var borderHalves = cellsInRow.Select(c => DeclaredBorderInPoints(c, W.top)).DefaultIfEmpty(0m).Max() / 2m
                    + cellsInRow.Select(c => DeclaredBorderInPoints(c, W.bottom)).DefaultIfEmpty(0m).Max() / 2m;
                if (heightRule == "exact")
                    ClipExactRowCells(cells, heightInPoints,
                        element.Ancestors(W.tbl).FirstOrDefault() is not { } table || Internal.TableCellSpacing.Of(table) <= 0);
                else
                    heightInPoints += borderHalves + TableRowVerticalMarginsInPoints(element);
                style.AddIfMissing("height",
                    string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}pt", heightInPoints));
            }
            // A header row (w:tblHeader) repeats at the top of every page its table continues on, whatever
            // its height rule. The paginator does the repeating (issue #1171), so the row says it is one.
            var htmlRow = new XElement(Xhtml.tr,
                settings.StampAnchors && (string?)element.Attribute(PtOpenXml.Unid) != null
                    ? new XAttribute("data-anchor", (string)element.Attribute(PtOpenXml.Unid)!)
                    : null,
                SourceAnchorIdentityAttribute(settings, element),
                IsOnOffPropertyEnabled(element.Elements(W.trPr).Elements(W.tblHeader).FirstOrDefault())
                    ? new XAttribute("data-docx-header-row", "true") : null,
                IsOnOffPropertyEnabled(element.Elements(W.trPr).Elements(W.cantSplit).FirstOrDefault())
                    ? new XAttribute("data-docx-cant-split", "true") : null,
                trHeight != null && heightRule != "auto"
                    ? new XAttribute("data-docx-row-height-rule", heightRule) : null,
                cells);
            RecordExactRowBorderMetadata(element, htmlRow, GetThemeColorScheme(wordDoc.MainDocumentPart!.GetXDocument().Root!));
            if (style.Any())
                htmlRow.AddAnnotation(style);

            // Handle table row revision tracking
            if (settings.RenderTrackedChanges)
            {
                var trPr = element.Element(W.trPr);
                var rowIns = trPr?.Element(W.ins);
                var rowDel = trPr?.Element(W.del);

                if (settings.ShowInsertionsAndDeletions && rowIns != null)
                {
                    var className = (settings.RevisionCssClassPrefix ?? "rev-") + "row-ins";
                    htmlRow.Add(new XAttribute("class", className));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)rowIns.Attribute(W.author);
                        var date = (string?)rowIns.Attribute(W.date);
                        if (author != null)
                            htmlRow.Add(new XAttribute("data-author", author));
                        if (date != null)
                            htmlRow.Add(new XAttribute("data-date", date));
                    }
                }
                else if (settings.ShowInsertionsAndDeletions && rowDel != null)
                {
                    var className = (settings.RevisionCssClassPrefix ?? "rev-") + "row-del";
                    htmlRow.Add(new XAttribute("class", className));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)rowDel.Attribute(W.author);
                        var date = (string?)rowDel.Attribute(W.date);
                        if (author != null)
                            htmlRow.Add(new XAttribute("data-author", author));
                        if (date != null)
                            htmlRow.Add(new XAttribute("data-date", date));
                    }
                }

                // Tracked row-property revisions (issue #539): w:trPrChange, and the row's
                // table-property exceptions via w:tblPrExChange. Composes with the structural
                // row revisions above by appending to whatever class they set, and keeps their
                // metadata (issue #927), the way cells compose w:tcPrChange.
                var trPrChange = trPr?.Element(W.trPrChange);
                var tblPrExChange = element.Elements(W.tblPrEx)
                    .Elements(W.tblPrExChange).FirstOrDefault();
                if (trPrChange != null || tblPrExChange != null)
                {
                    var revisionPrefix = settings.RevisionCssClassPrefix ?? "rev-";
                    var existingClass = (string?)htmlRow.Attribute("class");
                    var className = revisionPrefix + "row-format-change";
                    htmlRow.SetAttributeValue("class",
                        existingClass != null ? existingClass + " " + className : className);
                    if (htmlRow.Attribute("title") == null)
                        htmlRow.Add(new XAttribute("title", "Row properties changed"));
                    // Non-null: this block only runs when at least one of the two is set.
                    var marker = (trPrChange ?? tblPrExChange)!;
                    if (settings.IncludeRevisionMetadata)
                    {
                        var changeAuthor = (string?)marker.Attribute(W.author);
                        var changeDate = (string?)marker.Attribute(W.date);
                        if (changeAuthor != null && htmlRow.Attribute("data-author") == null)
                            htmlRow.Add(new XAttribute("data-author", changeAuthor));
                        if (changeDate != null && htmlRow.Attribute("data-date") == null)
                            htmlRow.Add(new XAttribute("data-date", changeDate));
                    }
                }
            }

            return htmlRow;
        }

        private static XElement? OmittedRowHeightStrut(XElement row, TableRenderingGrid grid)
        {
            var cells = WordprocessingMLUtil.RowCells(row).ToList();
            if (cells.Any(cell => grid.RowSpans.GetValueOrDefault(cell, 1) == 1))
                return null; // An ordinary cell already establishes this row's height.

            // The omitted prefix uses the first starter's line pitch. Taking the largest
            // starter instead makes a later, tall merged cell enlarge this row unnecessarily.
            var cell = cells.FirstOrDefault(cell => grid.RowSpans.GetValueOrDefault(cell) > 1) ?? cells.FirstOrDefault();
            var paragraph = cell?.DescendantsTrimmed(W.tbl).FirstOrDefault(e => e.Name == W.p);
            if (paragraph == null) return null;
            var style = DefineParagraphStyle(paragraph, Xhtml.p, false, 0m, false);
            style["margin-left"] = style["margin-right"] = style["text-indent"] = "0";
            foreach (var side in new[] { W.top, W.bottom })
                style["padding-" + side.LocalName] = string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}pt",
                    CellMarginTwips(cell!, side) / 20m);
            var strut = new XElement(Xhtml.p, new XElement(Xhtml.span, "\u00a0"));
            ApplyAutomaticLineSpacingToInlineContent(strut, style);
            strut.AddAnnotation(style);
            return new XElement(Xhtml.div,
                new XAttribute("style", "width: 0; overflow: hidden; visibility: hidden;"), strut);
        }

        private static bool HasHiddenParagraphMark(XElement? element)
        {
            return element != null && !element.Elements(W.pPr).Elements(W.sectPr).Any() &&
                (element.Attribute(HiddenRevisionParagraphMarkAttribute) != null ||
                    element.Elements(W.pPr).Elements(W.rPr).Any(e =>
                        GetBoolProp(e, W.specVanish) || GetBoolProp(e, W.vanish)));
        }

        private static bool IsUnpaintedHiddenParagraph(XElement element) =>
            (bool?)element.Attribute(PtOpenXml.EmptyParagraph) == true &&
            element.Elements(W.pPr).Elements(W.rPr).Any(properties =>
                GetBoolProp(properties, W.vanish) && !GetBoolProp(properties, W.specVanish)) &&
            element.Descendants(W.r).All(run =>
                (run.Element(W.rPr) is XElement properties &&
                    GetBoolProp(properties, W.vanish) && !GetBoolProp(properties, W.specVanish)) ||
                run.Elements().All(child => child.Name == W.rPr ||
                    (child.Name == W.t && child.Value.Length == 0)));

        // Range markers carry no block content and may surround a paragraph boundary.
        private static bool IsBlockBoundaryMarker(XElement element) =>
            element.Name == W.bookmarkStart || element.Name == W.bookmarkEnd ||
            element.Name == W.permStart || element.Name == W.permEnd || element.Name == W.proofErr;

        /// <summary>
        /// Backward-sibling facts for one parent's children, computed in a single pass the first time
        /// any child asks. LINQ to XML siblings are singly linked, so <c>ElementsBeforeSelf()</c> walks
        /// from the first child every call; asking it once per paragraph made conversion quadratic in
        /// the number of body blocks. Built lazily during the transform, which no longer adds or removes
        /// source blocks, and every caller converts a fresh copy, so the index cannot go stale.
        /// </summary>
        private sealed class BlockSiblingIndex
        {
            private readonly HashSet<XElement> _indexed = new();
            private readonly HashSet<XElement> _followsHiddenParagraphMark = new();

            private BlockSiblingIndex(XElement parent)
            {
                XElement? previousParagraph = null;
                foreach (var child in parent.Elements())
                {
                    _indexed.Add(child);
                    if (child.Name != W.p)
                    {
                        if (!IsBlockBoundaryMarker(child)) previousParagraph = null;
                        continue;
                    }
                    if (HasHiddenParagraphMark(previousParagraph))
                        _followsHiddenParagraphMark.Add(child);
                    previousParagraph = child;
                }
            }

            public static BlockSiblingIndex Of(XElement child)
            {
                var parent = child.Parent!;
                var index = parent.Annotation<BlockSiblingIndex>();
                if (index is null)
                {
                    index = new BlockSiblingIndex(parent);
                    parent.AddAnnotation(index);
                }
                return index;
            }

            // A child the index has never seen would mean the tree changed after it was built; answer
            // from the tree directly rather than from a stale index.

            /// <summary>True when the preceding block paragraph ends in a hidden paragraph mark.</summary>
            public bool FollowsHiddenParagraphMark(XElement paragraph) =>
                _indexed.Contains(paragraph)
                    ? _followsHiddenParagraphMark.Contains(paragraph)
                    : HasHiddenParagraphMark(paragraph.ElementsBeforeSelf().LastOrDefault(e => !IsBlockBoundaryMarker(e)));
        }

        private static bool IsBidi(XElement element)
        {
            return element
                .Elements(W.pPr)
                .Elements(W.bidi)
                .Any(b => b.Attribute(W.val) == null || b.Attribute(W.val).ToBoolean() == true);
        }

        private static XName GetParagraphElementName(XElement element, WordprocessingDocument wordDoc)
        {
            var elementName = Xhtml.p;

            var styleId = (string?) element.Elements(W.pPr).Elements(W.pStyle).Attributes(W.val).FirstOrDefault();
            if (styleId == null) return elementName;

            var style = GetStyle(styleId, wordDoc);
            if (style == null) return elementName;

            var outlineLevel =
                (int?) style.Elements(W.pPr).Elements(W.outlineLvl).Attributes(W.val).FirstOrDefault();
            if (outlineLevel != null && outlineLevel <= 5)
            {
                elementName = Xhtml.xhtml + string.Format("h{0}", outlineLevel + 1);
            }

            return elementName;
        }

        private static XElement? GetStyle(string styleId, WordprocessingDocument wordDoc)
        {
            var stylesPart = wordDoc.MainDocumentPart!.StyleDefinitionsPart;
            if (stylesPart == null) return null;

            var styles = stylesPart.GetXDocument().Root;
            return styles != null
                ? styles.Elements(W.style).FirstOrDefault(s => (string?) s.Attribute(W.styleId) == styleId)
                : null;
        }

        private static object CreateSectionDivs(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement element)
        {
            // A registry needs the source section identity even when adjacent properties match, and so do page
            // borders that are not the same on a section's first page.
            // Plain flow output can still combine sections with identical formatting.
            var groupedIntoDivs = element
                .Elements()
                .GroupAdjacent(e => {
                    var section = e.Annotation<SectionAnnotation>()?.SectionElement;
                    return (settings.RenderPagination == PaginationMode.Paginated
                            ? (string?)section?.Element(W.pgBorders)?.Attribute(W.display) is "firstPage" or "notFirstPage"
                            : settings.RenderHeadersAndFooters && settings.RenderHeaderFooterRegistry)
                        ? (object?)section ?? ""
                        : section?.ToXmlString() ?? "";
                });

            int sectionIndex = 0;
            var divList = groupedIntoDivs
                .Select(g =>
                {
                    var sectAnnotation = g.First().Annotation<SectionAnnotation>();
                    XElement? bidi = null;
                    PageDimensions? dims = null;

                    if (sectAnnotation != null)
                    {
                        bidi = sectAnnotation
                            .SectionElement!
                            .Elements(W.bidi)
                            .FirstOrDefault(b => b.Attribute(W.val) == null || b.Attribute(W.val).ToBoolean() == true);

                        dims = PageDimensions.FromSectionProperties(sectAnnotation.SectionElement, SettingsRoot(wordDoc));
                    }

                    var div = new XElement(Xhtml.div,
                        bidi != null ? new XAttribute("dir", "rtl") : null,
                        CreateBorderDivs(wordDoc, settings, g));

                    // The section's page setup, emitted in EVERY render mode. It is a property of
                    // the document, not of the view: a continuous renderer needs the same page
                    // width and margins a paginated one does, because the text column they define
                    // is what the document's line breaking was authored against. Withholding it
                    // outside Paginated mode is what left the continuous view sizing its column
                    // from the device instead of from w:sectPr.
                    div.Add(new XAttribute("data-section-index", sectionIndex));

                    if (dims != null)
                    {
                        // Exact points (issue #1164): one decimal turned a 1417-twip margin (70.85pt) into 70.8 or
                        // 70.9pt, and the paginator lays every page out from these values.
                        div.Add(new XAttribute("data-page-width", PageGeometryValue(dims.PageWidthPt)));
                        div.Add(new XAttribute("data-page-height", PageGeometryValue(dims.PageHeightPt)));
                        div.Add(new XAttribute("data-content-width", PageGeometryValue(dims.ContentWidthPt)));
                        div.Add(new XAttribute("data-content-height", PageGeometryValue(dims.ContentHeightPt)));
                        div.Add(new XAttribute("data-margin-top", PageGeometryValue(dims.MarginTopPt)));
                        div.Add(new XAttribute("data-margin-right", PageGeometryValue(dims.MarginRightPt)));
                        div.Add(new XAttribute("data-margin-bottom", PageGeometryValue(dims.MarginBottomPt)));
                        div.Add(new XAttribute("data-margin-left", PageGeometryValue(dims.MarginLeftPt)));
                        div.Add(new XAttribute("data-header-height", PageGeometryValue(dims.HeaderPt)));
                        div.Add(new XAttribute("data-footer-height", PageGeometryValue(dims.FooterPt)));
                    }

                    // The section's start type (w:type). The paginated view needs it to know a
                    // "continuous" section keeps filling the page its predecessor started
                    // instead of opening a fresh one; absent means Word's default, nextPage.
                    // SectionElement itself is non-null whenever a SectionAnnotation exists: both
                    // constructors (see InitializeSectionAnnotation below) resolve it to either
                    // the found w:sectPr or a synthesized default before the annotation is ever
                    // attached, so only the `sectAnnotation?.` short-circuit is meaningful here.
                    var sectionType = (string?)sectAnnotation?.SectionElement!.Element(W.type)?.Attribute(W.val);
                    if (sectionType != null)
                        div.Add(new XAttribute("data-section-type", sectionType));

                    // The section's column geometry (w:cols). Word lays a multi-column section
                    // out as N equal columns separated by w:space; CSS multicol reproduces that,
                    // so the count/gap are stamped for the paginator and the same geometry is
                    // applied inline for the continuous view. (Unequal explicit w:col widths
                    // collapse to the equal-column approximation.)
                    var cols = sectAnnotation?.SectionElement!.Element(W.cols);
                    var colsNum = (int?)cols?.Attribute(W.num) ?? 1;
                    if (colsNum > 1)
                    {
                        // colsNum > 1 above is only possible when cols is non-null.
                        var colGapPt = (WordprocessingMLUtil.AttributeToTwips(cols!.Attribute(W.space)) ?? 720) / 20m;
                        var colGap = PageGeometryValue(colGapPt);
                        div.Add(new XAttribute("data-cols", colsNum));
                        div.Add(new XAttribute("data-col-gap", colGap));
                        div.Add(new XAttribute("style",
                            $"column-count: {colsNum}; column-gap: {colGap}pt;"));
                    }

                    // The section's page numbering (w:pgNumType), which is what an unswitched
                    // PAGE field renders through. Emitted per attribute: absent means "continue
                    // the previous section" / "Word's default format", not a value.
                    var pgNumType = sectAnnotation?.SectionElement!.Element(W.pgNumType);
                    if ((string?)pgNumType?.Attribute(W.start) is { } pgStart)
                        div.Add(new XAttribute("data-page-num-start", pgStart));
                    if ((string?)pgNumType?.Attribute(W.fmt) is { } pgFmt)
                        div.Add(new XAttribute("data-page-num-fmt", pgFmt));

                    if (settings.RenderPagination == PaginationMode.Paginated)
                        div.Add(PageBorderAttributes(wordDoc, sectAnnotation?.SectionElement!.Element(W.pgBorders)));

                    sectionIndex++;
                    return div;
                })
                .ToList();

            // In pagination mode, wrap content in staging structure for client-side processing
            if (settings.RenderPagination == PaginationMode.Paginated)
            {
                var prefix = settings.PaginationCssClassPrefix ?? "page-";
                var stagingContent = new List<object>();

                // Add header/footer registry if headers/footers are enabled
                if (settings.RenderHeadersAndFooters)
                {
                    var hfRegistry = RenderHeaderFooterRegistry(wordDoc, settings);
                    if (hfRegistry != null)
                        stagingContent.Add(hfRegistry);
                }

                // Add footnote registry if footnotes are enabled
                if (settings.RenderFootnotesAndEndnotes)
                {
                    var footnoteRegistry = RenderPaginatedFootnoteRegistry(wordDoc, settings);
                    if (footnoteRegistry != null)
                        stagingContent.Add(footnoteRegistry);

                    // Endnotes are document content and must FLOW after the last body block —
                    // Word and LibreOffice both lay them out at the end of the document, on a
                    // page. The paginator only pages content found inside [data-section-index]
                    // wrappers within the staging area, so the non-paginated placement (a
                    // body-level sibling of the staging/container divs) never reaches any page
                    // and the endnotes silently vanish from the print layout. Appending the
                    // section to the LAST section div makes it an ordinary measured block that
                    // lands on the final page(s).
                    if (divList.Count > 0)
                    {
                        var endnotesSection = RenderEndnotesSection(wordDoc, settings);
                        if (endnotesSection != null)
                            divList[divList.Count - 1].Add(endnotesSection);
                    }
                }

                // Margin comments are selectable presentation stories, like footnotes and
                // headers/footers: keep one hidden source registry in staging and let the
                // paginator clone only the comments referenced by each page into that page's
                // side margin. Putting the column in the last flow section would turn margin
                // notes into ordinary document-end body content.
                if (settings.RenderComments
                    && settings.CommentRenderMode == CommentRenderMode.Margin)
                {
                    var tracker = GetCommentTracker(element);
                    if (tracker != null)
                    {
                        var commentPrefix = settings.CommentCssClassPrefix ?? "comment-";
                        var marginRegistry = RenderMarginCommentsColumn(
                            wordDoc, settings, tracker, commentPrefix);
                        if (marginRegistry.HasElements)
                        {
                            marginRegistry.Add(new XAttribute(
                                "id", "pagination-comment-margin-registry"));
                            marginRegistry.Add(new XAttribute("style", "display: none;"));
                            stagingContent.Add(marginRegistry);
                        }
                    }
                }

                // Endnote-style comments are document-end content just like endnotes. In a
                // paginated render they must live inside the final section wrapper; a body-level
                // sibling of #pagination-staging is invisible to PaginationEngine and cannot
                // produce PageMap fragments.
                if (settings.RenderComments
                    && settings.CommentRenderMode == CommentRenderMode.EndnoteStyle
                    && divList.Count > 0)
                {
                    var tracker = GetCommentTracker(element);
                    if (tracker != null)
                    {
                        var commentsSection = RenderCommentsSection(wordDoc, settings, tracker);
                        if (commentsSection != null)
                            divList[divList.Count - 1].Add(commentsSection);
                    }
                }

                // Add section content
                stagingContent.AddRange(divList);

                var footnoteLayoutCompatibility = wordDoc.MainDocumentPart?
                    .DocumentSettingsPart?.GetXDocument().Root?
                    .Element(W.compat)?.Element(W.footnoteLayoutLikeWW8);
                var useWord8FootnoteLayout = IsOnOffPropertyEnabled(footnoteLayoutCompatibility);
                // The font of the Word presentation's markup balloons (issue #1300).
                (string Family, double SizePt)? balloonFont = settings.RevisionPresentation == RevisionPresentation.Word
                    ? Internal.WordFormatWording.BalloonTextFont(wordDoc)
                    : null;

                return new object[]
                {
                    // Staging area containing the content (hidden by CSS for client-side measurement)
                    new XElement(Xhtml.div,
                        new XAttribute("id", "pagination-staging"),
                        new XAttribute("class", prefix + "staging"),
                        TextLayoutCompatibilityAttributes(wordDoc),
                        useWord8FootnoteLayout
                            ? new XAttribute("data-footnote-layout-like-word8", "true")
                            : null,
                        balloonFont is { } font
                            ? new[]
                            {
                                new XAttribute("data-balloon-font-family", font.Family),
                                new XAttribute("data-balloon-font-stack", FontFamilyCss(font.Family, null, null, element)),
                                new XAttribute("data-balloon-font-size", font.SizePt.ToString(CultureInfo.InvariantCulture)),
                            }
                            : null,
                        stagingContent),
                    // Container where paginated content will be rendered by client-side JavaScript
                    new XElement(Xhtml.div,
                        new XAttribute("id", "pagination-container"),
                        new XAttribute("class", prefix + "container"))
                };
            }

            return divList;
        }

        private enum BorderType
        {
            Paragraph,
            Cell,
        };

        /*
         * Notes on line spacing
         *
         * the w:line and w:lineRule attributes control spacing between lines - including between lines within a paragraph
         *
         * If w:spacing w:lineRule="auto" then
         *   w:spacing w:line is a percentage where 240 == 100%
         *
         *   (line value / 240) * 100 = percentage of line
         *
         * If w:spacing w:lineRule="exact" or w:lineRule="atLeast" then
         *   w:spacing w:line is in twips
         *   1440 = exactly one inch from line to line
         *
         * Handle
         * - ind
         * - jc
         * - numPr
         * - pBdr
         * - shd
         * - spacing
         * - textAlignment
         *
         * Don't Handle (yet)
         * - adjustRightInd?
         * - autoSpaceDE
         * - autoSpaceDN
         * - bidi
         * - contextualSpacing (handled via ApplyContextualSpacing)
         * - divId
         * - framePr
         * - keepLines
         * - keepNext
         * - kinsoku
         * - mirrorIndents
         * - overflowPunct
         * - pageBreakBefore
         * - snapToGrid
         * - suppressAutoHyphens
         * - suppressLineNumbers
         * - suppressOverlap
         * - tabs
         * - textBoxTightWrap
         * - textDirection
         * - topLinePunct
         * - widowControl
         * - wordWrap
         *
         */

        private static XAttribute? SourceAnchorIdentityAttribute(
            WmlToHtmlConverterSettings settings, XElement source)
        {
            if (settings.SourceAnchorIdentityProvider == null)
                return null;
            var id = settings.SourceAnchorIdentityProvider(source);
            return string.IsNullOrEmpty(id) ? null : new XAttribute("data-source-anchor-id", id);
        }

        private static object ConvertParagraph(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            XElement paragraph, XName elementName, bool suppressTrailingWhiteSpace, decimal currentMarginLeft, bool isBidi,
            int absorbedSpaceBefore = 0)
        {
            var style = DefineParagraphStyle(paragraph, elementName, suppressTrailingWhiteSpace, currentMarginLeft, isBidi, absorbedSpaceBefore);
            var implied = (string?)paragraph.Attribute(ImpliedTableEndParagraphAttribute) == "true";
            if (paragraph.Attribute(StructuralParagraphAttribute) != null)
            {
                // A nested table's required, unformatted cell-end paragraph, or an empty paragraph
                // that only carries a section break, is a structural boundary, not an additional
                // blank text line. Keep a one-twip box so the source paragraph retains positive
                // PageMap geometry without adding its inherited line height and spacing.
                style.Remove(AutomaticLineSpacingMultiplierCssProperty);
                style["line-height"] = "0.05pt";
                style["min-height"] = "0.05pt";
                style["margin-top"] = "0";
                style["margin-bottom"] = "0";
            }
            var rtl = isBidi ? new XAttribute("dir", "rtl") : new XAttribute("dir", "ltr");
            var firstMark = isBidi && !implied ? new XEntity("#x200f") : null;
            var anchorAttr = !implied && settings.StampAnchors && (string?)paragraph.Attribute(PtOpenXml.Unid) != null
                ? new XAttribute("data-anchor", (string)paragraph.Attribute(PtOpenXml.Unid)!)
                : null;
            var sourceAnchorAttr = implied ? null : SourceAnchorIdentityAttribute(settings, paragraph);
            // A paragraph wholly in the code of a field begun in an earlier paragraph shows nothing and holds nothing an
            // editor can edit: typed there, text went into the code (issue #1886). Marked, the editor keeps it read-only.
            var fieldCodeAttr = anchorAttr != null && IsWhollyFieldCode(paragraph)
                ? new XAttribute("data-docx-field-code", "true")
                : null;
            var styleSourceAttrs = paragraph.Attribute(StyleReferenceSourceAttribute) is { } sourceStyle
                ? new[] { new XAttribute("data-paragraph-style", sourceStyle.Value),
                    new XAttribute("data-styleref-text", (string?)paragraph.Attribute(StyleReferenceTextAttribute) ?? "") }
                : null;

            var tabStops = StatesTabStops(settings, paragraph)
                ? new XAttribute("data-docx-tab-stops", paragraph.Attribute(TabStopsAttribute)!.Value) : null;

            // Analyze initial runs to see whether we have a tab, in which case we will render
            // a span with a defined width and ignore the tab rather than rendering the text
            // preceding the tab and the tab as a span with a computed width.
            var paragraphContent = paragraph.Elements().Where(element => element.Name != W.pPr).ToList();
            var firstTabRun = paragraphContent
                .Where(element => element.Name == W.r)
                .FirstOrDefault(HasShownTab);
            // EVERY paragraph child before the tab, not just width-annotated runs. Filtering on
            // PtOpenXml:TabWidth dropped content outright — such a run is absent from this list AND
            // from elementsSucceedingTab (which starts after the tab), so it rendered nowhere. Back
            // when CalculateSpanWidthForTabs walked the main part alone, that lost a whole running
            // footer: `Last Updated October 2025 [tab] PAGE` came out as just the page number. The
            // annotation now reaches every story, but the two questions stay separate —
            // TransformElementsPrecedingTab still sums widths over the annotated children only, and
            // an unannotated run contributes zero width while keeping its text.
            var elementsPrecedingTab = firstTabRun != null
                ? paragraphContent.TakeWhile(e => e != firstTabRun).ToList()
                : Enumerable.Empty<XElement>().ToList();

            // Keep a HYPERLINK before or across the tab whole: converting its preceding runs
            // individually would leave its text and bookmark targets outside the link. Reuse the field annotations
            // rather than looking for instructions under the already-flattened run list.
            // A marked cross-reference that holds the tab stays whole too: in two parts, an edit could take one. So does
            // any other field the converter wraps whole, such as an editor's atom (CutsAWrappedField).
            var hyperlinkPrecedesTab = elementsPrecedingTab.Any(e => FieldRetriever.IsFieldResult(e, "HYPERLINK")) ||
                firstTabRun != null && (FieldRetriever.IsFieldResult(firstTabRun, "HYPERLINK") ||
                    settings.StampReferenceFields && FieldRetriever.IsFieldResult(firstTabRun, "REF") ||
                    CutsAWrappedField(settings, firstTabRun, null));
            if (hyperlinkPrecedesTab)
            {
                var paraElement1 = new XElement(elementName,
                    rtl,
                    firstMark,
                    anchorAttr,
                    fieldCodeAttr,
                    sourceAnchorAttr,
                    styleSourceAttrs,
                    ConvertContentThatCanContainFields(wordDoc, settings, paragraph.Elements()));
                paraElement1.Add(TextBoxSourceInventory(settings, paragraph));
                paraElement1.Add(tabStops);
                ApplyAutomaticLineSpacingToInlineContent(paraElement1, style);
                paraElement1.AddAnnotation(style);
                AnnotateSemanticListItem(paraElement1, paragraph, elementName, isBidi);
                return paraElement1;
            }

            var alignedTabContent = ConvertAlignedTabRuns(wordDoc, settings, paragraphContent);
            var txElementsPrecedingTab = alignedTabContent == null
                ? TransformElementsPrecedingTab(wordDoc, settings, elementsPrecedingTab, firstTabRun)
                : new List<object?>();
            var elementsSucceedingTab = firstTabRun != null
                ? paragraph.Elements().SkipWhile(e => e != firstTabRun).Skip(1)
                : paragraph.Elements();
            var paraElement = new XElement(elementName,
                rtl,
                firstMark,
                implied ? new[] { new XAttribute("data-docx-implied-table-end", "true"),
                    new XAttribute("contenteditable", "false"), new XAttribute("aria-hidden", "true") } : null,
                anchorAttr,
                fieldCodeAttr,
                sourceAnchorAttr,
                styleSourceAttrs,
                tabStops,
                alignedTabContent ?? new List<object?> { txElementsPrecedingTab,
                    ConvertContentThatCanContainFields(wordDoc, settings, elementsSucceedingTab) });
            if (!implied) paraElement.Add(TextBoxSourceInventory(settings, paragraph));
            ApplyAutomaticLineSpacingToInlineContent(paraElement, style);
            paraElement.AddAnnotation(style);
            AnnotateSemanticListItem(paraElement, paragraph, elementName, isBidi);

            return paraElement;
        }

        private const string AutomaticLineSpacingMultiplierCssProperty = "--docx-auto-line-spacing";
        private const string ExactLineSpacingCssProperty = "--docx-exact-line-height";
        /// <summary>Marks a paragraph that lays out as a one-twip box: <c>table-end</c> or
        /// <see cref="SectionMarkParagraph"/>.</summary>
        private static readonly XName StructuralParagraphAttribute =
            XName.Get("structural-paragraph", "urn:docxodus:rendering");
        private const string SectionMarkParagraph = "section-mark";
        private static readonly XName ImpliedTableEndParagraphAttribute =
            XName.Get("implied-table-end-paragraph", "urn:docxodus:rendering");

        private static void AddImpliedBodyFinalParagraph(WordprocessingDocument wordDoc)
        {
            var body = wordDoc.MainDocumentPart?.GetXDocument().Root?.Element(W.body);
            if (body?.Elements().LastOrDefault(e => e.Name != W.sectPr)?.Name != W.tbl)
                return;

            // Word lays out its required end paragraph even when a table is the body's last
            // serialized block. Let normal formatting resolve its line height before pagination.
            // This view-only paragraph must never claim an editable source identity (#1202).
            var paragraph = new XElement(W.p, new XAttribute(ImpliedTableEndParagraphAttribute, "true"));
            if (body.Element(W.sectPr) is { } section)
                section.AddBeforeSelf(paragraph);
            else
                body.Add(paragraph);
        }

        /// <summary>
        /// Where Word puts a table's first cell text before compatibility mode 15, when the table is
        /// pulled out of its indent: <c>text</c> (at the indent) or <c>border</c> (the leading border
        /// centred on it). Absent in mode 15 and later, where the table edge sits at the indent.
        /// </summary>
        private static readonly XName LegacyTableIndentAttribute =
            XName.Get("legacy-table-indent", "urn:docxodus:rendering");

        private static IEnumerable<XAttribute> TextLayoutCompatibilityAttributes(WordprocessingDocument wordDoc)
        {
            yield return new XAttribute("data-docx-compatibility-mode", ReadCompatibilityMode(wordDoc));
            if (IsOnOffPropertyEnabled(wordDoc.MainDocumentPart?.DocumentSettingsPart?.GetXDocument().Root?
                .Element(W.compat)?.Element(W.wpJustification)))
                yield return new XAttribute("data-docx-wordperfect-justification", "true");
            if (IsOnOffPropertyEnabled(SettingsRoot(wordDoc)?.Element(W.mirrorMargins)))
                yield return new XAttribute("data-docx-mirror-margins", "true");
        }

        private static XElement? SettingsRoot(WordprocessingDocument wordDoc) =>
            wordDoc.MainDocumentPart?.DocumentSettingsPart?.GetXDocument().Root;

        /// <summary>
        /// A section's page borders (<c>w:pgBorders</c>) for the paginated view, which draws them on each page:
        /// <c>data-page-borders</c> says what they are measured from, on which pages and in which layer they
        /// stand and whether they go around the header and footer, and <c>data-page-border-{side}</c> gives a
        /// side's distance and line width in points, its CSS line style and its colour. Word's art borders have
        /// no line to draw.
        /// </summary>
        private static IEnumerable<XAttribute> PageBorderAttributes(WordprocessingDocument wordDoc, XElement? borders)
        {
            static string? Style(XElement side) => (string?)side.Attribute(W.val) is not { } type ? null
                : type == "thick" ? "solid" : BorderStyleMap.TryGetValue(type, out var style) ? style.CssName : null;
            var sides = borders?.Elements().Where(side => Style(side) != null).ToList();
            if (sides == null || sides.Count == 0) yield break;
            decimal Number(XElement side, XName name) =>
                decimal.TryParse((string?)side.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0m;
            var compatibility = SettingsRoot(wordDoc);
            yield return new XAttribute("data-page-borders", string.Join(" ", new[]
            {
                (string?)borders!.Attribute(W.offsetFrom) ?? "text",
                (string?)borders.Attribute(W.display) ?? "allPages",
                (string?)borders.Attribute(W.zOrder) ?? "front",
                IsOnOffPropertyEnabled(compatibility?.Element(W.bordersDoNotSurroundHeader)) ? null : "header",
                IsOnOffPropertyEnabled(compatibility?.Element(W.bordersDoNotSurroundFooter)) ? null : "footer",
            }.Where(word => word != null)));
            foreach (var side in sides)
            {
                var color = ResolveThemeColor(side, W.color, W.themeColor, W.themeTint, W.themeShade, GetThemeColorScheme(side));
                yield return new XAttribute("data-page-border-" + side.Name.LocalName, string.Format(NumberFormatInfo.InvariantInfo,
                    "{0:0.##} {1:0.###} {2} {3}", Number(side, W.space), Math.Min(96m, Math.Max(2m, Number(side, W.sz))) / 8m,
                    Style(side),
                    color is null or "auto" ? "black" : ConvertColor(color)));
            }
        }

        private static int ReadCompatibilityMode(WordprocessingDocument wordDoc)
        {
            var value = (string?)wordDoc.MainDocumentPart?.DocumentSettingsPart?.GetXDocument().Root?
                .Elements(W.compat).Elements(W.compatSetting)
                .FirstOrDefault(s => (string?)s.Attribute(W.name) == "compatibilityMode")?
                .Attribute(W.val);
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var mode) && mode > 0
                ? mode : 14;
        }

        /// <summary>
        /// States on each table the two inputs to Word's horizontal table placement that the converter
        /// cannot read from the table alone (issue #1219; measured in <c>docs/ooxml_corner_cases.md</c>).
        /// </summary>
        /// <remarks>
        /// A table that names no style, or names one the document does not define, is formatted by the
        /// document's default table style, so that style's indent and cell margins are copied onto the
        /// table wherever the table states none. A document with no default table style has no cell
        /// margins to inherit, and its cells have none. Before compatibility mode 15 (and when the
        /// document states no mode at all) Word aligns the first cell's text, not the table edge, with
        /// the indent whenever the table states <c>w:tblInd</c> or the table style that governs it (its
        /// own or the default one) states an indent or cell margins; otherwise it centres the leading
        /// border on the indent. That choice is recorded for <see cref="ProcessTable"/> on top-level
        /// tables aligned at the start: Word places nested and centred tables as in mode 15 (measured),
        /// and end-aligned ones are left alone too, unmeasured. It runs before formatting assembly,
        /// which removes the <c>w:tblStyle</c> reference this depends on.
        /// </remarks>
        private static void ResolveTableIndentInputs(WordprocessingDocument wordDoc)
        {
            var styles = wordDoc.MainDocumentPart!.StyleDefinitionsPart?.GetXDocument().Root;
            var tableStyleIds = styles?.Elements(W.style)
                .Where(s => (string?)s.Attribute(W.type) == "table")
                .Select(s => (string?)s.Attribute(W.styleId))
                .OfType<string>()
                .ToHashSet(StringComparer.Ordinal) ?? new HashSet<string>();
            var defaultStyleId = (string?)styles?.Elements(W.style)
                .FirstOrDefault(s => (string?)s.Attribute(W.type) == "table" && s.Attribute(W._default).ToBoolean() == true)?
                .Attribute(W.styleId);
            var defaultTblPr = defaultStyleId == null
                ? null
                : FormattingAssembler.ResolveTableStyle(wordDoc, defaultStyleId).Element(W.tblPr);
            var legacy = ReadCompatibilityMode(wordDoc) < 15;
            var namedTblPr = new Dictionary<string, XElement?>(StringComparer.Ordinal);

            var parts = wordDoc.ContentParts().Append(wordDoc.MainDocumentPart.WordprocessingCommentsPart).OfType<OpenXmlPart>();
            foreach (var part in parts)
            {
                foreach (var tbl in part.GetXDocument().Descendants(W.tbl))
                {
                    var tblPr = tbl.Element(W.tblPr);
                    if (tblPr == null)
                        tbl.AddFirst(tblPr = new XElement(W.tblPr));
                    var styleId = (string?)tblPr.Elements(W.tblStyle).Attributes(W.val).FirstOrDefault();
                    var styleTblPr = styleId != null && tableStyleIds.Contains(styleId)
                        ? (namedTblPr.TryGetValue(styleId, out var known) ? known
                            : namedTblPr[styleId] = FormattingAssembler.ResolveTableStyle(wordDoc, styleId).Element(W.tblPr))
                        : defaultTblPr;
                    if (styleTblPr == defaultTblPr && defaultTblPr != null)
                    {
                        if (tblPr.Element(W.tblInd) == null && defaultTblPr.Element(W.tblInd) is { } indent)
                            tblPr.Add(new XElement(indent));
                        if (defaultTblPr.Element(W.tblCellMar) is { } inherited)
                        {
                            var margins = tblPr.Element(W.tblCellMar);
                            if (margins == null)
                                tblPr.Add(margins = new XElement(W.tblCellMar));
                            // A side the table states under either of its names is the table's. The pairs are
                            // the ones CellMarginTwips reads together: left with start and right with end, but
                            // left with end and right with start in a right-to-left (w:bidiVisual) table.
                            var rtl = IsOnOffPropertyEnabled(tblPr.Element(W.bidiVisual));
                            foreach (var side in inherited.Elements().Where(side => margins.Element(side.Name) == null
                                         && margins.Element(SideAlias(side.Name, rtl)) == null))
                                margins.Add(new XElement(side));
                        }
                    }
                    // Measured: nested and centred tables are not pulled out; end-aligned ones are unmeasured.
                    var jc = (string?)tblPr.Elements(W.jc).Attributes(W.val).FirstOrDefault();
                    var stylePlaces = styleTblPr?.Element(W.tblInd) != null || styleTblPr?.Element(W.tblCellMar) != null;
                    if (legacy && !tbl.Ancestors(W.tbl).Any() && (jc is null or "left" or "start" || tblPr.Element(W.tblpPr) != null))
                        tbl.SetAttributeValue(LegacyTableIndentAttribute,
                            stylePlaces || tblPr.Element(W.tblInd) != null ? "text" : "border");
                }
            }
        }

        private static XName SideAlias(XName side, bool rtl) =>
            side == W.left ? (rtl ? W.end : W.start)
            : side == W.right ? (rtl ? W.start : W.end)
            : side == W.start ? (rtl ? W.right : W.left)
            : side == W.end ? (rtl ? W.left : W.right) : side;

        private static void MarkStructuralTableEndParagraphs(WordprocessingDocument wordDoc)
        {
            // Inspect source formatting before assembly expands inherited paragraph/run
            // defaults. An explicitly formatted blank paragraph remains a real blank line.
            foreach (var part in wordDoc.ContentParts())
            {
                foreach (var paragraph in part.GetXDocument().Descendants(W.p))
                {
                    if (paragraph.Parent?.Name != W.tc || paragraph.ElementsAfterSelf().Any() ||
                        paragraph.ElementsBeforeSelf().LastOrDefault()?.Name != W.tbl ||
                        paragraph.Element(W.pPr)?.HasElements == true)
                        continue;
                    var empty = paragraph.Elements().Where(e => e.Name != W.pPr).All(e =>
                        e.Name == W.r && e.Elements().All(child =>
                            (child.Name == W.t && child.Value.Length == 0) ||
                            (child.Name == W.rPr && !child.HasElements)));
                    if (empty)
                        paragraph.SetAttributeValue(StructuralParagraphAttribute, "table-end");
                }
            }
        }

        /// <summary>
        /// OOXML auto line spacing is a multiple of the font's native single-line height, not a
        /// percentage of its em square. CSS percentages and unitless line-height values both use
        /// font-size as their base, which makes common values such as 259/240 render too tightly.
        ///
        /// The paragraph retains <c>line-height: normal</c>, so <c>1lh</c> on each direct inline
        /// child resolves to the browser's native line box for the paragraph font. Multiplying that
        /// length preserves the OOXML semantics without hard-coding a font-independent approximation.
        /// Applying the calculated height to the direct children also avoids a self-reference in the
        /// paragraph's own line-height property.
        ///
        /// Word places the extra height of a multiple above 1 entirely BELOW the text: a line's
        /// baseline sits where single spacing puts it, whatever the multiple (issue #908, measured
        /// from Word's own PDF output; see <c>npm/tests/fixtures/line-baselines.word.json</c>). The
        /// multiplied line-height instead splits the extra half above and half below the glyphs. So
        /// each direct child is also moved up by half the extra with relative positioning: the line
        /// boxes, and with them pagination, are exactly what they were, and only the glyphs move to
        /// the top of their line. In <c>top</c>, <c>1lh</c> is the child's own multiplied height mN,
        /// so <c>1lh * (1/m - 1) / 2</c> is -(m-1)N/2; a multiple below 1 is not moved. A child that
        /// already carries a relative <c>top</c> keeps it, and the two offsets are added (a raised or
        /// lowered run uses <c>vertical-align</c>, which composes on its own). A child positioned
        /// some other way, or holding an image or drawing (which can be the tallest thing on its
        /// line, so moving it up would overlap the line above), or holding an absolutely positioned
        /// descendant such as a floating drawing (a relative child would become its containing
        /// block), is not moved.
        /// </summary>
        private static void ApplyAutomaticLineSpacingToInlineContent(
            XElement paragraph,
            Dictionary<string, string> paragraphStyle)
        {
            if (!paragraphStyle.TryGetValue(AutomaticLineSpacingMultiplierCssProperty, out var multiplier)
                || multiplier == "1")
                return;

            foreach (var child in paragraph.Elements())
            {
                var childStyle = child.Annotation<Dictionary<string, string>>();
                if (childStyle == null)
                {
                    childStyle = new Dictionary<string, string>();
                    child.AddAnnotation(childStyle);
                }

                // Never overwrite a line-height a child set for its own reasons. The compacted
                // pieces of a <w:br> carry `line-height: 0` precisely so they cannot contribute a
                // line box; replacing that with the paragraph's multiple would resurrect the
                // spurious line the compaction removed.
                if (childStyle.ContainsKey("line-height"))
                    continue;

                childStyle["line-height"] =
                    $"calc(1lh * var({AutomaticLineSpacingMultiplierCssProperty}))";

                if ((childStyle.TryGetValue("position", out var position) && position != "relative") ||
                    child.DescendantsAndSelf().Any(PinsOrPlacesMedia))
                    continue;
                var lift = $"min(0px, calc(1lh * (1 / var({AutomaticLineSpacingMultiplierCssProperty}) - 1) / 2))";
                childStyle["position"] = "relative";
                childStyle["top"] = childStyle.TryGetValue("top", out var top) ? $"calc({top} + {lift})" : lift;
            }
        }

        /// <summary>An image, inline SVG/text box, or an absolutely positioned element (a floating drawing).</summary>
        private static bool PinsOrPlacesMedia(XElement element)
        {
            if (element.Name == Xhtml.img || element.Name == XhtmlNoNamespace.img || element.Name.LocalName == "svg" ||
                element.Attribute("data-docx-textbox") != null)
                return true;
            var style = element.Annotation<Dictionary<string, string>>();
            return style != null && style.TryGetValue("position", out var position) &&
                position is "absolute" or "fixed";
        }

        /// <summary>Whether <paramref name="run"/> holds a tab that takes part in tab layout: one in a field's code is
        /// hidden, as the rest of the code is, and renders no tab (issue #1875).</summary>
        private static bool HasShownTab(XElement run) =>
            run.Elements(W.tab).Any(tab => tab.Attribute(HiddenFieldInstructionAttribute) == null);

        private static bool CanFlexTabRun(WmlToHtmlConverterSettings settings, XElement run)
        {
            var rPr = run.Element(W.rPr);
            return rPr != null && run.Elements().Count(e => e.Name != W.rPr) == 1 && run.Element(W.tab) != null &&
                RunShows(settings, rPr) &&
                rPr.Element(W.rPrChange) == null && rPr.Element(W.bdr) == null &&
                rPr.Element(W.position) == null && rPr.Element(W.vertAlign) == null &&
                !GetBoolProp(rPr, W.rtl) && !GetBoolProp(rPr, W.cs);
        }

        private static XElement? CreateFlexibleTabRun(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement run)
        {
            // Reuse the run renderer so font/color properties and presentation metadata survive.
            // The wrapper receives the flex space; its tab rule fills that wrapper's actual width.
            var rendered = ConvertToHtmlTransform(wordDoc, settings, run, false, 0m);
            if (rendered == null) return null;
            if (rendered is not XElement wrapper)
                return (XElement?)ProcessTab(run.Element(W.tab)!);
            var tab = wrapper.DescendantsAndSelf().First(e => e.Attribute("data-docx-tab") != null);
            var style = wrapper.Annotation<Dictionary<string, string>>();
            if (style == null)
            {
                style = new Dictionary<string, string>();
                wrapper.AddAnnotation(style);
            }
            style["display"] = "inline-block";
            style["flex-grow"] = "1";
            style["flex-shrink"] = "1";
            style["flex-basis"] = "0";
            style["min-width"] = "0";
            tab.Annotation<Dictionary<string, string>>()!["width"] = "100%";
            return wrapper;
        }

        /// <summary>Each stretch between tabs converts its fields on its own, so a field open across a tab is cut in
        /// two. That is harmless for a field drawn as its result's runs, but not for one the converter wraps whole: a
        /// HYPERLINK's link, a page-number marker, with <see cref="WmlToHtmlConverterSettings.StampReferenceFields"/> a
        /// cross-reference's marker, or with <see cref="WmlToHtmlConverterSettings.StampAnchors"/> the atom a field whose
        /// code hides text becomes (<see cref="FieldAtom"/>). Every field open across the tab is cut, a nested one too.
        /// <paramref name="outerField"/>, the field whose result the stretches are, stays whole: its caller wraps it
        /// around all of them.</summary>
        private static bool CutsAWrappedField(WmlToHtmlConverterSettings settings, XElement tabRun, int? outerField)
        {
            var root = tabRun.Ancestors().Last();
            var paragraph = tabRun.Ancestors(W.p).FirstOrDefault();
            return tabRun.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?
                .Where(info => info.Id > (outerField ?? 0)).Select(info => info.Id).Distinct()
                .Any(id =>
                {
                    var instrText = FieldRetriever.InstrText(root, id).TrimStart('{').TrimEnd('}');
                    return IsHyperlinkField(instrText) && !tabRun.Ancestors(W.hyperlink).Any() ||
                        Internal.PageNumberFieldInstr.TryParse(instrText) != null ||
                        settings.StampReferenceFields && Internal.ReferenceFieldInstr.TryParse(instrText) != null ||
                        settings.StampAnchors && IsFieldAtom(root, paragraph, id);
                }) == true;
        }

        /// <summary>Whether field <paramref name="id"/> renders as one atom in <paramref name="paragraph"/> in HTML an
        /// editor addresses: its code there holds hidden text (<see cref="FieldAtom"/>). Only the field's own code is read,
        /// from the instruction elements the field annotations keep for it.</summary>
        private static bool IsFieldAtom(XElement root, XElement? paragraph, int id) =>
            root.Annotation<Dictionary<int, List<XElement>>>() is { } code && code.TryGetValue(id, out var elements) &&
            HidesCodeText(elements.Where(e => e.Ancestors(W.p).FirstOrDefault() == paragraph), field => field == id);

        /// <summary>The width, in inches, of the text a right tab aligns that lies past <paramref name="last"/>, the end
        /// of the content a segment holds: up to the paragraph's next tab or break, measured as the tab widths measure
        /// it, counting only the text this rendering shows and not the spaces that end it, which hang past the line as
        /// they do inside a segment. The tab widths also count hidden text, so subtracting this from the measured width
        /// leaves the segment ending where the shown text after it must start.</summary>
        private static decimal WidthOfShownTextPast(WmlToHtmlConverterSettings settings, XElement? paragraph,
            XElement last, XElement tabRun)
        {
            if (paragraph == null ||
                !last.AncestorsAndSelf().TakeWhile(e => e != paragraph).Any(e => e.ElementsAfterSelf().Any()))
                return 0m;
            var end = last.DescendantsAndSelf().Last();
            var shown = paragraph.Descendants().SkipWhile(e => e != end).Skip(1)
                .Where(e => !e.AncestorsAndSelf().TakeWhile(a => a != paragraph).Any(a =>
                    a.Name == W.txbxContent || a.Attribute(HiddenFieldInstructionAttribute) != null ||
                    !settings.ShowDeletedRevisionContent && (a.Name == W.del || a.Name == W.moveFrom)))
                .TakeWhile(e => e.Name != W.tab && e.Name != W.br && e.Name != W.cr)
                .Where(e => (e.Name == W.t || e.Name == W.delText) && RunShows(settings, e.Parent!.Element(W.rPr)))
                .Select(e => (Run: e.Parent!, Text: e.Value))
                .ToList();
            while (shown.Count > 0 && shown[^1].Text.TrimEnd(' ').Length == 0)
                shown.RemoveAt(shown.Count - 1);
            if (shown.Count > 0)
                shown[^1] = (shown[^1].Run, shown[^1].Text.TrimEnd(' '));
            var font = tabRun.Attribute(PtOpenXml.FontName) ?? paragraph.Attribute(PtOpenXml.FontName);
            return shown.Sum(t => (decimal)AlignedTextWidthInTwips(t.Run, t.Text, font)) / 1440m;
        }

        /// <summary>Whether a run with these properties shows in this rendering: it is not hidden (<c>w:vanish</c>
        /// without <c>w:specVanish</c>), nor web-hidden outside paginated HTML.</summary>
        private static bool RunShows(WmlToHtmlConverterSettings settings, XElement? rPr) =>
            rPr == null || !(GetBoolProp(rPr, W.vanish) && !GetBoolProp(rPr, W.specVanish)) &&
                !(rPr.Element(W.webHidden) != null && settings.RenderPagination != PaginationMode.Paginated);

        /// <summary>Keep each plain left/right tab segment pinned to its stop, including
        /// the following text in a right-aligned segment so real browser glyph widths are absorbed
        /// by the tab. Complex fields, breaks, and other inline containers retain their field-aware
        /// rendering path.</summary>
        /// <param name="outerField">The field whose result <paramref name="content"/> is, if it is one: the fields
        /// nested in it convert, that field does not again.</param>
        private static List<object?>? ConvertAlignedTabRuns(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, List<XElement> content, int? outerField = null)
        {
            var paragraph = content.FirstOrDefault()?.Ancestors(W.p).FirstOrDefault();
            if (paragraph != null && IsBidi(paragraph)) return null;
            var tabRuns = content.Where(e => e.Name == W.r && HasShownTab(e)).ToList();
            // Keep the established path for ranges and tab formatting whose visibility or
            // borders/vertical placement cannot be treated as an ordinary flex spacer.
            if (paragraph != null &&
                ((settings.RenderComments && GetCommentTracker(paragraph)?.OpenRanges.Any() == true) ||
                 (settings.RenderAnnotations && GetAnnotationTracker(paragraph)?.OpenRanges.Any() == true)))
                return null;
            foreach (var tabRun in tabRuns)
                if (!CanFlexTabRun(settings, tabRun)) return null;
            // A bookmark is an invisible marker, unless it opens a rendered annotation range. A
            // complex field's begin, instruction, separator and end runs draw nothing, so a page
            // number held in a PAGEREF field still gets a browser-sized segment (issue #1285); a
            // form field's begin carries its form data, which renders.
            bool Unsupported(XElement e) => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd
                ? settings.RenderAnnotations && ((string?)e.Attribute(W.name))?
                    .StartsWith(AnnotationManager.BookmarkPrefix, StringComparison.Ordinal) == true
                : e.Name != W.r || e.Elements().Any(c =>
                    c.Name != W.rPr && c.Name != W.t && c.Name != W.delText && c.Name != W.tab && c.Name != W.noBreakHyphen &&
                    c.Name != W.instrText && !(c.Name == W.fldChar && !c.HasElements));
            // Text that wraps before a tab keeps the run-aware path, unless it is the last tab and a
            // right one whose wrapped text can wrap inside its segment (see below).
            bool AfterUnsupportedWrap(XElement r) =>
                r.Element(W.tab)!.Attribute(TabFollowingTextWrapsAttribute) != null ||
                r.Element(W.tab)!.Attribute(PtOpenXml.TabAfterWrappedText) != null &&
                    (r != tabRuns[^1] || r.Element(W.tab)!.Attribute(TabWrappedSegmentWidthAttribute) == null);
            // A segment reaching a stop past the line end hands the overhang back to the line (see below). One that ends
            // short of the stop, leaving room for shown text past this content, cannot: that text would start the
            // overhang early and run over the leader. Such a tab keeps the run-aware path, where that text follows a
            // box as wide as the text and tab before it. A wrapping title keeps its segment: without that box nothing
            // wraps the title at the line end in flow HTML, and the text after it sits beside the title's first line,
            // clear of the leader on its last.
            bool OverhangsTextPastContent() =>
                tabRuns[^1].Element(W.tab)!.Attribute(TabOverhangAttribute) != null &&
                tabRuns[^1].Element(W.tab)!.Attribute(TabWrappedSegmentWidthAttribute) == null &&
                (string?)tabRuns[^1].Element(W.tab)!.Attribute(PtOpenXml.TabAlignment) == "right" &&
                WidthOfShownTextPast(settings, paragraph, content[^1], tabRuns[^1]) > 0m;
            if (tabRuns.Count == 0 || content.Any(Unsupported) || tabRuns.Any(r => CutsAWrappedField(settings, r, outerField)) ||
                tabRuns.Any(r => r.Elements().Count(e => e.Name != W.rPr) != 1 || AfterUnsupportedWrap(r) ||
                    ((string?)r.Element(W.tab)!.Attribute(PtOpenXml.TabAlignment) ?? "left") is not ("left" or "right")) ||
                OverhangsTextPastContent())
                return null;

            var result = new List<object?>();
            XElement? tail = null;
            void Emit(object? item)
            {
                if (tail != null) tail.Add(item);
                else result.Add(item);
            }
            var start = 0;
            while (start < content.Count)
            {
                var tabIndex = content.FindIndex(start, HasShownTab);
                if (tabIndex < 0)
                {
                    Emit(ConvertContentThatCanContainFields(wordDoc, settings, content.Skip(start), outerField));
                    break;
                }
                var preceding = content.Skip(start).Take(tabIndex - start).ToList();
                var tabRun = content[tabIndex];
                var tab = tabRun.Element(W.tab)!;
                if ((string?)tab.Attribute(PtOpenXml.TabAlignment) != "right")
                {
                    Emit(TransformElementsPrecedingTab(wordDoc, settings, preceding, tabRun, outerField));
                    start = tabIndex + 1;
                    continue;
                }

                var nextTab = content.FindIndex(tabIndex + 1, HasShownTab);
                if (nextTab < 0) nextTab = content.Count;
                var following = content.Skip(tabIndex + 1).Take(nextTab - tabIndex - 1).ToList();
                var precedingWidth = preceding.Elements().Attributes(PtOpenXml.TabWidth)
                    .Sum(a => (decimal)a);
                // The tab aligns the text up to the paragraph's next tab or break, which can lie past this content:
                // a link that ends after its tab while the paragraph's text goes on. That text follows the segment, so
                // the segment ends its width before the stop (issue #1877).
                var past = nextTab == content.Count ? WidthOfShownTextPast(settings, paragraph, content[^1], tabRun) : 0m;
                var width = Math.Max(precedingWidth, precedingWidth + ((decimal?)tab.Attribute(PtOpenXml.TabWidth) ?? 0m) +
                    ((decimal?)tab.Attribute(TabFollowingWidthAttribute) ?? 0m) - past);
                XElement TextSpan(List<XElement> runs)
                {
                    var span = new XElement(Xhtml.span,
                        ConvertContentThatCanContainFields(wordDoc, settings, runs, outerField));
                    if (!span.Nodes().Any()) span.Add(new XText(""));
                    span.AddAnnotation(new Dictionary<string, string>
                    {
                        { "flex-shrink", "0" }, { "white-space", "nowrap" }, { "text-decoration", "inherit" }
                    });
                    return span;
                }
                var tabSpan = CreateFlexibleTabRun(wordDoc, settings, tabRun)!;
                var followingSpan = TextSpan(following);
                // Font estimates can still be narrower than the browser's glyphs. Allow
                // that short tail to wrap within the segment instead of clipping it.
                var followingStyle = followingSpan.Annotation<Dictionary<string, string>>()!;
                followingStyle["flex-shrink"] = "1";
                followingStyle["min-width"] = "0";
                followingStyle["white-space"] = "normal";
                var overhang = (decimal?)tab.Attribute(TabOverhangAttribute);
                var wrappedWidth = (decimal?)tab.Attribute(TabWrappedSegmentWidthAttribute) - past;
                var segment = wrappedWidth is { } wrapped
                    ? WrappedSegment(wordDoc, settings, preceding, tabSpan, followingSpan, wrapped, overhang ?? 0m, outerField)
                    : new XElement(Xhtml.span, TextSpan(preceding), tabSpan, followingSpan);
                var segmentStyle = segment.Annotation<Dictionary<string, string>>() ?? new Dictionary<string, string>
                {
                    { "display", "inline-flex" }, { "align-items", "baseline" },
                    { "text-indent", "0" }, { "width", InchesCss(width) }
                };
                // Decorations do not cross an atomic inline flex box. Carry the revision
                // wrapper's underline/strike through the neutral segment and its text items.
                segmentStyle["text-decoration"] = "inherit";
                // Reaching a stop past the line end, the segment hands the overhang back
                // to the line so it does not break before the segment.
                if (overhang != null && tail == null)
                    segmentStyle["margin-right"] = InchesCss(-overhang.Value);
                if (segment.Annotation<Dictionary<string, string>>() == null)
                    segment.AddAnnotation(segmentStyle);
                Emit(segment);
                start = nextTab;
                // Past the line end the line has no room left, but LibreOffice keeps what follows on
                // it, the next stop included (issue #1285). So everything after this segment goes in
                // one box that starts where the segment ends (its left margin undoes the overhang the
                // segment handed back) and takes no room on the line (its right margin is at least
                // its own width). The box is as wide as its content, so the text in it cannot wrap,
                // even in a run whose own white-space allows it.
                if (overhang != null && tail == null && start < content.Count)
                {
                    tail = new XElement(Xhtml.span);
                    tail.AddAnnotation(new Dictionary<string, string>
                    {
                        { "display", "inline-block" }, { "width", "max-content" }, { "white-space", "nowrap" },
                        { "text-indent", "0" }, { "text-decoration", "inherit" },
                        { "margin-left", InchesCss(overhang.Value) }, { "margin-right", "-100%" },
                    });
                    result.Add(tail);
                }
            }
            return result;
        }

        /// <summary>
        /// A right-aligned segment whose text wraps, such as a long table-of-contents title. Its text
        /// began at the left indent, where its later lines begin too, so the text can wrap inside a
        /// box that starts there and ends at the line end. The segment reaches on to the stop, and
        /// aligns the tab and the following text with the text's last line: the following text ends
        /// on the stop, and the tab, which takes no room, draws its leader from the end of the
        /// text's last line, clipped where the following text begins (issue #1285).
        /// </summary>
        private static XElement WrappedSegment(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            List<XElement> preceding, XElement tabRun, XElement followingSpan, decimal width, decimal overhang, int? outerField)
        {
            var tabStyle = tabRun.Annotation<Dictionary<string, string>>()!;
            foreach (var flex in new[] { "flex-grow", "flex-shrink", "flex-basis", "min-width" })
                tabStyle.Remove(flex);
            tabStyle["width"] = "0";
            tabStyle["height"] = "0";
            tabRun.DescendantsAndSelf().First(e => e.Attribute("data-docx-tab") != null)
                .Annotation<Dictionary<string, string>>()!["width"] = InchesCss(width);

            var text = new XElement(Xhtml.span, ConvertContentThatCanContainFields(wordDoc, settings, preceding, outerField), tabRun);
            text.AddAnnotation(new Dictionary<string, string>
            {
                { "display", "block" }, { "max-width", InchesCss(width - overhang) },
                { "text-decoration", "inherit" },
            });
            var clip = new XElement(Xhtml.span, text);
            clip.AddAnnotation(new Dictionary<string, string>
            {
                { "flex-grow", "1" }, { "flex-shrink", "1" }, { "flex-basis", "0" }, { "min-width", "min-content" },
                { "overflow-x", "clip" }, { "text-decoration", "inherit" },
            });
            var segment = new XElement(Xhtml.span, clip, followingSpan);
            // The segment's first line shares the paragraph's line, so its top meets the line top.
            segment.AddAnnotation(new Dictionary<string, string>
            {
                { "display", "inline-flex" }, { "flex-wrap", "wrap" },
                { "align-items", "last baseline" }, { "vertical-align", "top" },
                { "text-indent", "0" }, { "width", InchesCss(width) },
            });
            return segment;
        }

        private static List<object?> TransformElementsPrecedingTab(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            List<XElement> elementsPrecedingTab, XElement? firstTabRun, int? outerField = null)
        {
            var tabElement = firstTabRun?.Elements(W.tab).FirstOrDefault();
            var tabWidth = tabElement != null
                ? (decimal?) tabElement.Attribute(PtOpenXml.TabWidth) ?? 0m
                : 0m;
            // When the tab is the suffix tab of a list-item marker, tag the wrapper span so the
            // whole marker (number/bullet glyph AND this tab) is excluded from editor offset math.
            // The number run is tagged in ConvertRun, but the tab span renders via ProcessTab and
            // would otherwise contribute a stray character to caret offsets (breaks Enter at EOL).
            var listMarkerAttr = firstTabRun?.Attribute(PtOpenXml.ListItemRun) != null
                ? new XAttribute("data-list-marker", "true")
                : null;
            var precedingElementsWidth = elementsPrecedingTab
                .Elements()
                .Where(c => c.Attributes(PtOpenXml.TabWidth).Any())
                // The Where clause above already verified the attribute exists.
                .Select(e => (decimal) e.Attribute(PtOpenXml.TabWidth)!)
                .Sum();
            var totalWidth = precedingElementsWidth + tabWidth;

            var txElementsPrecedingTab = ConvertInline(wordDoc, settings, elementsPrecedingTab, outerField).ToList();

            // Text before the tab that wraps (issue #891), or that a line break ends a line of, takes more than one line,
            // so it cannot sit in a box pinned to the tab stop: that box would hold every line of it, and the tab and the
            // text after it would stand beside the first line instead of the last (issue #1961). Such text is laid out in
            // normal flow, and the tab advances from wherever its last line ends, which is what its measured width is from.
            var flows = tabElement?.Attribute(PtOpenXml.TabAfterWrappedText) != null ||
                elementsPrecedingTab.Any(e => e.DescendantsAndSelf().Any(d => d.Name == W.br || d.Name == W.cr));

            // Process the tab element to get leader characters
            object? tabSpan = null;
            if (tabElement != null)
            {
                tabSpan = txElementsPrecedingTab.Count > 0 && !flows && CanFlexTabRun(settings, firstTabRun!)
                    ? CreateFlexibleTabRun(wordDoc, settings, firstTabRun!)
                    : ConvertRun(wordDoc, settings, firstTabRun!);
            }

            if (flows)
                return txElementsPrecedingTab.Append(tabSpan).ToList();

            if (txElementsPrecedingTab.Count > 1 || (txElementsPrecedingTab.Count > 0 && tabSpan != null))
            {
                var precedingSpan = new XElement(Xhtml.span, txElementsPrecedingTab);
                precedingSpan.AddAnnotation(new Dictionary<string, string>
                {
                    { "flex-shrink", "0" },
                    { "white-space", "nowrap" }, { "text-decoration", "inherit" },
                });

                if (tabSpan is XElement tabSpanElement)
                {
                    var tabStyle = tabSpanElement.Annotation<Dictionary<string, string>>();
                    if (tabStyle != null)
                    {
                        tabStyle["flex-grow"] = "1";
                        tabStyle["flex-shrink"] = "1";
                    }
                }

                var span = new XElement(Xhtml.span, listMarkerAttr, precedingSpan, tabSpan);
                // The wrapper owns the aligned segment's total advance. Let the browser assign
                // any font-metric difference to the tab itself, so leaders fill from the actual
                // rendered label to the target instead of leaving invisible padding after them.
                var spanStyle = new Dictionary<string, string>
                {
                    { "align-items", "baseline" },
                    { "display", "inline-flex" }, { "text-decoration", "inherit" },
                    { "text-indent", "0" },
                    { "width", InchesCss(totalWidth) }
                };
                span.AddAnnotation(spanStyle);
                return new List<object?> { span };
            }
            else if (txElementsPrecedingTab.Count == 1)
            {
                var element = txElementsPrecedingTab.First() as XElement;
                if (element != null)
                {
                    var spanStyle = element.Annotation<Dictionary<string, string>>();
                    if (spanStyle != null)
                    {
                        spanStyle.AddIfMissing("display", "inline-block");
                        spanStyle.AddIfMissing("text-indent", "0");
                        // Use min-width instead of width to allow content to expand naturally
                        spanStyle.AddIfMissing("min-width", InchesCss(totalWidth));
                    }
                }
                // If we have a tab span with leaders, add it after the element
                if (tabSpan != null)
                {
                    var wrapperSpan = new XElement(Xhtml.span, listMarkerAttr, element, tabSpan);
                    var wrapperStyle = new Dictionary<string, string>
                    {
                        { "display", "inline-block" },
                        { "text-indent", "0" },
                        { "min-width", InchesCss(totalWidth) }
                    };
                    wrapperSpan.AddAnnotation(wrapperStyle);
                    return new List<object?> { wrapperSpan };
                }
            }
            else if (tabSpan != null)
            {
                // Only the tab, no preceding content
                var wrapperSpan = new XElement(Xhtml.span, listMarkerAttr, tabSpan);
                var wrapperStyle = new Dictionary<string, string>
                {
                    { "display", "inline-block" },
                    { "text-indent", "0" },
                    { "min-width", InchesCss(totalWidth) }
                };
                wrapperSpan.AddAnnotation(wrapperStyle);
                return new List<object?> { wrapperSpan };
            }
            return txElementsPrecedingTab;
        }

        private static Dictionary<string, string> DefineParagraphStyle(XElement paragraph, XName elementName,
            bool suppressTrailingWhiteSpace, decimal currentMarginLeft, bool isBidi, int absorbedSpaceBefore = 0)
        {
            var style = new Dictionary<string, string>();

            var styleName = (string?) paragraph.Attribute(PtOpenXml.StyleName);
            if (styleName != null)
                style.Add("PtStyleName", styleName);

            var pPr = paragraph.Element(W.pPr);
            if (pPr == null) return style;

            CreateStyleFromSpacing(style, pPr.Element(W.spacing), elementName, suppressTrailingWhiteSpace,
                absorbedSpaceBefore);
            CreateStyleFromInd(style, pPr.Element(W.ind), elementName, currentMarginLeft, isBidi);

            // todo need to handle
            // - both
            // - mediumKashida
            // - distribute
            // - numTab
            // - highKashida
            // - lowKashida
            // - thaiDistribute

            CreateStyleFromJc(style, pPr.Element(W.jc), isBidi);
            CreateStyleFromShd(style, pPr.Element(W.shd), paragraph);

            DefineStrutFont(style, paragraph);
            DefineLineHeight(style, paragraph);
            Internal.ParagraphLineGrid.AddStyle(paragraph, style);

            // vertical text alignment as of December 2013 does not work in any major browsers.
            CreateStyleFromTextAlignment(style, pPr.Element(W.textAlignment));

            style.AddIfMissing("margin-top", "0");
            style.AddIfMissing("margin-left", "0");
            style.AddIfMissing("margin-right", "0");
            style.AddIfMissing("margin-bottom", ".001pt");

            return style;
        }

        private static void CreateStyleFromInd(Dictionary<string, string> style, XElement? ind, XName elementName,
            decimal currentMarginLeft, bool isBidi)
        {
            if (ind == null) return;

            // Points at twip precision: a 0.01in quantum turned w:left="1417" (70.85pt) into
            // 70.56pt (issue #1128). currentMarginLeft is the enclosing border wrapper's indent in inches.
            var left = WordprocessingMLUtil.AttributeToDecimalTwips(WordprocessingMLUtil.IndLeadingAttribute(ind)) ?? 0m;
            if (elementName != Xhtml.span)
            {
                var leftInPoints = left/20m - currentMarginLeft*72m;
                style.AddIfMissing(isBidi ? "margin-right" : "margin-left",
                    PointsCss(leftInPoints));
            }

            var right = WordprocessingMLUtil.AttributeToDecimalTwips(WordprocessingMLUtil.IndTrailingAttribute(ind));
            if (right != null)
            {
                var rightInPoints = (decimal) right/20m;
                // A signed trailing indent can extend the line into the margin.
                // Clamping it changes which words fit at a justification boundary.
                style.AddIfMissing(isBidi ? "margin-left" : "margin-right",
                    PointsCss(rightInPoints));
            }

            var firstLine = WordprocessingMLUtil.AttributeToTwips(ind.Attribute(W.firstLine));
            if (firstLine != null && elementName != Xhtml.span)
                style.AddIfMissing("text-indent", PointsCss((decimal) firstLine/20m));

            var hanging = WordprocessingMLUtil.AttributeToTwips(ind.Attribute(W.hanging));
            if (hanging != null && elementName != Xhtml.span)
                style.AddIfMissing("text-indent", PointsCss((decimal) -hanging/20m));
        }

        private static void CreateStyleFromJc(Dictionary<string, string> style, XElement? jc, bool isBidi)
        {
            if (jc != null)
            {
                var jcVal = (string?)jc.Attributes(W.val).FirstOrDefault() ?? "left";
                if (jcVal == "left")
                    style.AddIfMissing("text-align", isBidi ? "right" : "left");
                else if (jcVal == "right")
                    style.AddIfMissing("text-align", isBidi ? "left" : "right");
                else if (jcVal == "center")
                    style.AddIfMissing("text-align", "center");
                else if (jcVal == "both")
                    style.AddIfMissing("text-align", "justify");
            }
        }

        private static void CreateStyleFromSpacing(Dictionary<string, string> style, XElement? spacing, XName elementName,
            bool suppressTrailingWhiteSpace, int absorbedSpaceBefore = 0)
        {
            if (spacing == null) return;

            var spacingBefore = Internal.ParagraphLineGrid.Spacing(spacing, W.beforeLines,
                WordprocessingMLUtil.AttributeToTwips(spacing.Attribute(W.before)));
            if (absorbedSpaceBefore > 0) spacingBefore = Math.Max(0, (spacingBefore ?? 0) - absorbedSpaceBefore);
            if (spacingBefore != null && elementName != Xhtml.span)
                style.AddIfMissing("margin-top",
                    spacingBefore > 0m
                        ? string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", spacingBefore/20.0m)
                        : "0");

            // Per OOXML spec (ISO/IEC 29500), when lineRule is absent the default is "auto"
            var lineRule = (string?) spacing.Attribute(W.lineRule) ?? (spacing.Attribute(W.line) != null ? "auto" : null);
            // Word also permits point-suffixed line values (for example, 12.95pt) in
            // compatibility-produced packages.  Normalize all line measures to twips before
            // deriving their CSS value, just as before/after spacing already does below.
            var line = WordprocessingMLUtil.AttributeToTwips(spacing.Attribute(W.line));
            if (lineRule == "auto" && line is { } autoLine)
            {
                // 240ths of a LINE, where a line is the font's own single-line height. `240` needs
                // no declaration at all: CSS `line-height: normal` already resolves to exactly
                // that box, which is why the multiplier is emitted only when it is not 1.
                if (autoLine != 240m)
                {
                    var multiple = autoLine / 240m;
                    style.Add(AutomaticLineSpacingMultiplierCssProperty,
                        string.Format(NumberFormatInfo.InvariantInfo, "{0:0.###}", multiple));
                    style.Add("line-height", "normal");
                }
                else
                {
                    // Single spacing still records its multiple, so the paginated text renderer can
                    // place its lines on Word's twip grid (issue #1123). Nothing else reads a unit
                    // multiple: the line box and inline content stay exactly as before.
                    style.Add(AutomaticLineSpacingMultiplierCssProperty, "1");
                }
            }
            if (lineRule == "exact" && line is { } exactLine)
            {
                var points = exactLine/20m;
                style.Add("line-height", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0#}pt", points));
                style.Add(ExactLineSpacingCssProperty, string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0#}pt", points));
            }
            if (lineRule == "atLeast" && line is { } atLeastLine)
            {
                var points = atLeastLine/20m;
                style.Add("--docx-min-line-height", PointsCss(points));
                if (points >= 14m)
                    style.Add("line-height", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0#}pt", points));
            }

            var spacingAfter = suppressTrailingWhiteSpace ? 0 : Internal.ParagraphLineGrid.Spacing(spacing, W.afterLines,
                WordprocessingMLUtil.AttributeToTwips(spacing.Attribute(W.after)));
            if (spacingAfter != null)
                style.AddIfMissing("margin-bottom",
                    spacingAfter > 0m
                        ? string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", spacingAfter/20.0m)
                        : "0");
        }

        private static void CreateStyleFromTextAlignment(Dictionary<string, string> style, XElement? textAlignment)
        {
            if (textAlignment == null) return;

            var verticalTextAlignment = (string?)textAlignment.Attributes(W.val).FirstOrDefault();
            if (verticalTextAlignment == null || verticalTextAlignment == "auto") return;

            if (verticalTextAlignment == "top")
                style.AddIfMissing("vertical-align", "top");
            else if (verticalTextAlignment == "center")
                style.AddIfMissing("vertical-align", "middle");
            else if (verticalTextAlignment == "baseline")
                style.AddIfMissing("vertical-align", "baseline");
            else if (verticalTextAlignment == "bottom")
                style.AddIfMissing("vertical-align", "bottom");
        }

        /// <summary>
        /// The paragraph's own font, which sizes its strut: its share of every line box, and the <c>1lh</c> that
        /// auto line multiples are built on. Family and size come from one real run, the first of the largest
        /// size, so the strut is never taller than that run's own line (issue #940). Taking the family from the
        /// paragraph mark and the size from the largest run paired, say, the default Calibri with the 12 pt of
        /// Arial runs, and the strut outgrew every line. A paragraph with no runs keeps its mark's font.
        /// A generated list marker sits on its first line only, so it sizes the paragraph only when
        /// nothing else does (#1565): a larger number, or a bullet in a symbol font, set every line.
        /// </summary>
        private static void DefineStrutFont(Dictionary<string, string> style, XElement paragraph)
        {
            XElement? strutRun = null;
            decimal? sz = null;
            // Empty text does not size a nonempty paragraph. Blank paragraphs retain
            // their existing mark/placeholder metrics, as do structural runs.
            var runs = paragraph.DescendantsTrimmed(W.txbxContent).Where(e => e.Name == W.r &&
                ((bool?)paragraph.Attribute(PtOpenXml.EmptyParagraph) == true ||
                 !(e.Elements().All(c => c.Name == W.rPr || (c.Name == W.t && c.Value.Length == 0)) ||
                   IsOrdinarySpaceRun(e)))).ToList();
            var content = runs.Where(run => run.Attribute(PtOpenXml.ListItemRun) == null).ToList();
            foreach (var run in content.Count > 0 ? content : runs)
            {
                var runSize = GetFontSize(run);
                if (runSize != null && (sz == null || runSize > sz))
                {
                    sz = runSize;
                    strutRun = run;
                }
            }

            var font = (string?)strutRun?.Attribute(PtOpenXml.FontName) ??
                       (string?)paragraph.Attribute(PtOpenXml.FontName);
            if (font != null)
                CreateFontCssProperty(font, null, null, style, paragraph);
            if (sz != null)
                style.AddIfMissing("font-size", string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", sz / 2.0m));
        }

        // A larger ordinary space advances horizontally but does not size the line (#1565).
        // Blank paragraphs and painted, raised, structural or nested content keep their metrics.
        private sealed record SpaceRunParagraph(bool HasVisibleText);

        private static bool IsOrdinarySpaceRun(XElement run)
        {
            var paragraph = run.Parent;
            var rule = (string?)paragraph?.Element(W.pPr)?.Element(W.spacing)?.Attribute(W.lineRule);
            if (paragraph?.Name != W.p || rule is not (null or "auto") ||
                (bool?)paragraph.Attribute(PtOpenXml.EmptyParagraph) == true ||
                run.Attribute(PtOpenXml.ListItemRun) != null ||
                !run.Elements(W.t).Any(e => e.Value.Length > 0) ||
                run.Elements().Any(e => e.Name != W.rPr && (e.Name != W.t || e.Value.Any(c => c != ' '))))
                return false;
            var context = paragraph.Annotation<SpaceRunParagraph>();
            if (context == null)
            {
                context = new SpaceRunParagraph(paragraph.Elements().Where(e => e.Name != W.pPr)
                    .SelectMany(e => InFlowDescendantsAndSelf(e)).Any(e => e.Name == W.t &&
                        e.Ancestors(W.p).FirstOrDefault() == paragraph && e.Value.Any(c => !char.IsWhiteSpace(c)) &&
                        !e.Ancestors(W.r).Any(r => r.Element(W.rPr)?.Element(W.webHidden) != null)));
                paragraph.AddAnnotation(context);
            }
            if (!context.HasVisibleText) return false;
            return !run.Elements(W.rPr).Elements().Any(e =>
                e.Name == W.bdr || e.Name == W.u || e.Name == W.strike || e.Name == W.dstrike ||
                e.Name == W.highlight || e.Name == W.shd || e.Name == W.position || e.Name == W.vertAlign ||
                e.Name == W.rtl || e.Name == W.cs || e.Name == W.vanish || e.Name == W.webHidden ||
                e.Name == W.em || e.Name == W.emboss || e.Name == W.imprint || e.Name == W.outline ||
                e.Name == W.shadow || e.Name == W.rPrChange);
        }

        /// <summary>
        /// An empty, zero-width box <paramref name="ascent"/> ems tall standing on the baseline: it gives
        /// a mapped symbol marker's line the ascent of the font the glyph no longer renders in, which
        /// Word sizes that line by, and no descent (#1567). The layout pass reads it as marker ascent.
        /// </summary>
        private static XElement GlyphAscentBox(decimal ascent)
        {
            var box = new XElement(Xhtml.span,
                new XAttribute("data-docx-glyph-ascent", ascent.ToString("0.####", NumberFormatInfo.InvariantInfo)),
                new XAttribute("aria-hidden", "true"), new XAttribute("contenteditable", "false"),
                new XText(string.Empty));
            box.AddAnnotation(new Dictionary<string, string>
            {
                { "display", "inline-block" }, { "width", "0" },
                { "height", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}em", ascent) },
                { "vertical-align", "baseline" },
            });
            return box;
        }

        /// <summary>
        /// <paramref name="text"/>, set in the symbol font <paramref name="font"/>, mapped to Unicode. A list
        /// marker is generated chrome, so it is plain text. In body text each character that maps to
        /// something else is a non-editable span that keeps the stored character in
        /// <c>data-docx-symbol-text</c>: the editor and the annotation projector count that, so offsets and
        /// edits stay in the document's own text. One span per character, so a line or page break between
        /// two glyphs never splits a span. <paramref name="glyphFont"/>, when given, is the family those
        /// spans render in while the run itself keeps the symbol face.
        /// </summary>
        private static object SymbolFontText(string text, string font, bool atoms, string? glyphFont)
        {
            if (!atoms) return new XText(Internal.SymbolFontMapper.MapText(text, font));
            var nodes = new List<object>();
            var plain = new StringBuilder();
            foreach (var ch in text)
            {
                var mapped = Internal.SymbolFontMapper.Map(ch, font);
                if (mapped == null || mapped.Length == 1 && mapped[0] == ch)
                {
                    plain.Append(ch);
                    continue;
                }
                if (plain.Length > 0) nodes.Add(new XText(plain.ToString()));
                plain.Clear();
                var glyph = new XElement(Xhtml.span, new XAttribute("data-docx-symbol-text", ch.ToString()),
                    new XAttribute("contenteditable", "false"), mapped);
                if (glyphFont != null)
                    glyph.AddAnnotation(new Dictionary<string, string> { { "font-family", glyphFont } });
                nodes.Add(glyph);
            }
            if (plain.Length > 0) nodes.Add(new XText(plain.ToString()));
            return nodes;
        }

        private static void DefineLineHeight(Dictionary<string, string> style, XElement paragraph)
        {
            // Don't set a default line-height. LibreOffice doesn't set explicit line-height,
            // and browser defaults (~1.2) provide reasonable spacing. The previous 108% default
            // made text too tight compared to LibreOffice's HTML output.
            // Line-height is only set explicitly when w:lineRule is specified in the document
            // (handled by CreateStyleFromSpacing).
        }

        /*
         * Handle:
         * - b
         * - bdr
         * - caps
         * - color
         * - dstrike
         * - highlight
         * - i
         * - position
         * - rFonts
         * - shd
         * - smallCaps
         * - spacing
         * - strike
         * - sz
         * - u
         * - vanish
         * - vertAlign
         *
         * Don't handle:
         * - em
         * - emboss
         * - fitText
         * - imprint
         * - kern
         * - outline
         * - shadow
         * - w
         *
         */

        private static object? ConvertRun(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, XElement run)
        {
            var rPr = run.Element(W.rPr);

            // List-marker runs (the generated number/bullet + its suffix tab, both tagged by
            // FormattingAssembler with PtOpenXml.ListItemRun) are not part of the paragraph's
            // editable content. Stamp data-list-marker so an editor can make them
            // non-editable and exclude them from caret/offset math.
            var isListMarker = run.Attribute(PtOpenXml.ListItemRun) != null;

            // Skip runs that only contain w:footnoteRef or w:endnoteRef.
            // These are placeholder elements in footnote/endnote text that Word uses to display
            // the note number. Since we add the note number separately (via footnote-number span
            // in paginated mode, or via <ol> value attribute in non-paginated mode), we skip
            // these runs to avoid creating empty styled spans.
            var contentElements = run.Elements().Where(e => e.Name != W.rPr).ToList();
            if (contentElements.Count == 1 &&
                (contentElements[0].Name == W.footnoteRef || contentElements[0].Name == W.endnoteRef))
            {
                return null;
            }

            // For runs containing only w:footnoteReference or w:endnoteReference,
            // return just the anchor without span wrapper (like LibreOffice does).
            // This prevents whitespace issues from nested elements.
            if (contentElements.Count == 1 &&
                (contentElements[0].Name == W.footnoteReference || contentElements[0].Name == W.endnoteReference))
            {
                return ConvertToHtmlTransform(wordDoc, settings, contentElements[0], false, 0m);
            }

            // Under exact paragraph spacing, generated break-only runs must not contribute
            // default-font metrics. FormattingAssembler gives otherwise-unformatted break
            // runs the document default rPr; wrapping that <br> in (for example) an 11pt span
            // makes Chromium enlarge every 10pt line even though CSS line-height is exact.
            // A bare break matches Word/LibreOffice and leaves ordinary (auto-spaced)
            // paragraphs untouched.
            // (A break in a field's code is hidden, issue #1875: it takes the ordinary path, which hides it.)
            var isBreakOnlyRun = contentElements.Count > 0 &&
                contentElements.All(e => (e.Name == W.br || e.Name == W.cr) && e.Attribute(HiddenFieldInstructionAttribute) == null);
            var paragraphHasExactLineHeight = run.Ancestors(W.p)
                .Select(p => p.Element(W.pPr)?.Element(W.spacing))
                .Any(spacing => spacing != null &&
                    (string?)spacing.Attribute(W.lineRule) == "exact" &&
                    spacing.Attribute(W.line) != null);
            if (isBreakOnlyRun && paragraphHasExactLineHeight)
                return contentElements.Select(e => ProcessBreak(e, settings, compactDirectionMark: true));

            if (rPr == null)
            {
                var unstyledContent = run.Elements()
                    .Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, 0m));
                if (!paragraphHasExactLineHeight)
                    return unstyledContent;

                var exactRun = new XElement(Xhtml.span, new XAttribute("data-docx-exact-run", "true"), unstyledContent);
                exactRun.AddAnnotation(new Dictionary<string, string>
                {
                    { "vertical-align", "top" },
                    { "margin", "0" },
                    { "padding", "0" },
                });
                return exactRun;
            }

            // w:webHidden is view-specific: it suppresses the run in Web layout, but the same
            // run remains visible in Print layout. Paginated output models the latter (and is
            // also what Chromium captures/prints), so hiding TOC PAGEREF results here removed
            // both their page numbers and the leader tabs that precede them.
            if (rPr.Element(W.webHidden) != null &&
                settings.RenderPagination != PaginationMode.Paginated)
                return null;

            var style = DefineRunStyle(run, out var secondaryDecoration);
            ApplyFieldResultPresentation(run, style);
            if (TakesRevisionColor(settings, run))
                style.Remove("color");
            if (IsOrdinarySpaceRun(run))
            {
                style["line-height"] = "0";
                style["vertical-align"] = "top";
            }
            if (paragraphHasExactLineHeight)
            {
                // CSS line boxes are allowed to grow when baseline-aligned runs use font
                // metrics that differ from the paragraph strut. Word's exact line spacing is
                // fixed instead. Top-aligning run boxes preserves their declared line-height
                // without changing glyph size, including when the paragraph default is larger.
                style["vertical-align"] = "top";
            }

            // Text in a symbol font (Word's default bullet U+F0B7 in Symbol, a Wingdings check box
            // U+F0FE, Greek typed in Symbol, a w:sym) renders as a blank box without the proprietary
            // font installed. Map what has a faithful Unicode equivalent and render it in the generic
            // family the font's stack falls back to (#1707). If nothing maps, the original text and
            // font are left as-is; an unmapped character always keeps both. Deleted text maps like live
            // text wherever it is shown: Word draws a deleted check box as a struck-through check box.
            object content = run.Elements().Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false, 0m));
            if (style.TryGetValue("font-family", out var symbolFont) && Internal.SymbolFontMapper.IsSymbolFont(symbolFont))
            {
                // What a field's code holds is hidden (HiddenFieldCode), a symbol there too.
                string? SymbolSource(XElement e) => e.Attribute(HiddenFieldInstructionAttribute) != null ? null
                    : e.Name == W.t || e.Name == W.delText && settings.ShowDeletedRevisionContent ? e.Value
                    : e.Name == W.sym ? Internal.XmlText.SymbolText(e) : null;
                var sources = run.Elements().Select(SymbolSource).OfType<string>().ToList();
                if (sources.Any(s => Internal.SymbolFontMapper.MapText(s, symbolFont) != s))
                {
                    // A run that maps entirely drops the symbol face, keeping the rest of its stack; the
                    // paragraph no longer takes its font from a marker (#1565), so a mapped bullet keeps
                    // the generic family it fell back to before rather than the text's font. A run that
                    // still holds unmapped characters keeps the face for them and gives its mapped
                    // glyphs the fallback.
                    var fallback = Internal.SymbolFontMapper.FallbackFamilies(symbolFont);
                    var dropFace = isListMarker || sources.All(s => s.All(ch => Internal.SymbolFontMapper.Map(ch, symbolFont) != null));
                    var glyphFont = dropFace ? null : fallback ?? "initial";
                    content = run.Elements().Select(e => SymbolSource(e) is { } source
                            && (e.Name != W.sym || Internal.SymbolFontMapper.MapText(source, symbolFont) != source)
                        ? SymbolFontText(source, symbolFont, !isListMarker, glyphFont)
                        : ConvertToHtmlTransform(wordDoc, settings, e, false, 0m)).ToList();
                    if (dropFace)
                    {
                        if (fallback == null) style.Remove("font-family");
                        else style["font-family"] = fallback;
                    }
                    // Word still lifts the line to the replaced font's ascent (#1567). An empty box that
                    // tall, standing on the baseline, keeps it wherever the glyph renders. An exact line
                    // never grows, so it gets none.
                    if (!paragraphHasExactLineHeight)
                        content = new object?[] { GlyphAscentBox(Internal.SymbolFontMapper.Ascent(symbolFont)) }
                            .Concat((List<object?>)content).ToList();
                }
            }

            // Wrap content in h:sup or h:sub elements as necessary.
            if (rPr.Element(W.vertAlign) != null)
            {
                XElement? newContent = null;
                var vertAlignVal = (string?)rPr.Elements(W.vertAlign).Attributes(W.val).FirstOrDefault();
                switch (vertAlignVal)
                {
                    case "superscript":
                        newContent = ScriptElement(Xhtml.sup, content);
                        break;
                    case "subscript":
                        newContent = ScriptElement(Xhtml.sub, content);
                        break;
                }
                if (newContent != null && newContent.Nodes().Any())
                    content = newContent;
            }

            if (secondaryDecoration != null)
            {
                var decorated = new XElement(Xhtml.span, content);
                decorated.AddAnnotation(secondaryDecoration);
                content = decorated;
            }

            var langAttribute = GetLangAttribute(run);

            XEntity? runStartMark;
            XEntity? runEndMark;
            DetermineRunMarks(run, rPr, style, out runStartMark, out runEndMark);

            if (style.Any() || langAttribute != null || runStartMark != null || isListMarker)
            {
                style.AddIfMissing("margin", "0");
                style.AddIfMissing("padding", "0");
                var xe = new XElement(Xhtml.span,
                    paragraphHasExactLineHeight ? new XAttribute("data-docx-exact-run", "true") : null,
                    isListMarker ? new XAttribute("data-list-marker", "true") : null,
                    langAttribute,
                    runStartMark,
                    content,
                    runEndMark);

                if (run.Attribute(PtOpenXml.pt + "FitTextGroup") is { } fitGroup)
                {
                    var fitWidth = (int)rPr.Element(W.fitText)!.Attribute(W.val)!;
                    xe.SetAttributeValue("data-docx-fit-text-width", (fitWidth / 20m).ToString(CultureInfo.InvariantCulture));
                    xe.SetAttributeValue("data-docx-fit-text-id", fitGroup.Value);
                    xe.SetAttributeValue("data-docx-fit-text-count", (string?)run.Attribute(PtOpenXml.pt + "FitTextCount"));
                }

                xe.AddAnnotation(style);
                content = xe;
            }

            // Handle run property changes (formatting revisions)
            if (settings.RenderTrackedChanges && rPr != null)
            {
                var rPrChange = rPr.Element(W.rPrChange);
                if (rPrChange != null)
                {
                    var formatChangeSpan = new XElement(Xhtml.span);
                    var className = (settings.RevisionCssClassPrefix ?? "rev-") + "format-change";
                    formatChangeSpan.Add(new XAttribute("class", className));

                    // Generate a title describing the change
                    // The Word presentation's tooltip is the text of the change's balloon.
                    var changeDescription = Internal.WordFormatWording.BalloonText(rPrChange) ?? DescribeFormatChange(rPr, rPrChange);
                    if (!string.IsNullOrEmpty(changeDescription))
                        formatChangeSpan.Add(new XAttribute("title", changeDescription));
                    // A list number only shows its paragraph mark's formatting: no balloon of its own.
                    formatChangeSpan.Add(isListMarker ? null : BalloonData(rPrChange));

                    if (settings.IncludeRevisionMetadata)
                    {
                        var author = (string?)rPrChange.Attribute(W.author);
                        var date = (string?)rPrChange.Attribute(W.date);
                        if (author != null)
                            formatChangeSpan.Add(new XAttribute("data-author", author));
                        if (date != null)
                            formatChangeSpan.Add(new XAttribute("data-date", date));
                    }

                    formatChangeSpan.Add(content);
                    content = formatChangeSpan;
                }
            }

            // Wrap content in comment highlight spans if inside an open comment range
            if (settings.RenderComments)
            {
                var tracker = GetCommentTracker(run);
                if (tracker != null && tracker.OpenRanges.Any())
                {
                    var prefix = settings.CommentCssClassPrefix ?? "comment-";

                    // For each open comment range, wrap the content
                    foreach (var commentId in tracker.OpenRanges.OrderBy(id => id))
                    {
                        tracker.RenderedRangeIds.Add(commentId);
                        // A resolved comment's range must not read as a live objection in any
                        // presentation mode (issue #540).
                        var highlightClass = prefix + "highlight";
                        if (tracker.Comments.TryGetValue(commentId, out var rangeComment)
                            && rangeComment.Resolved)
                        {
                            highlightClass += " " + prefix + "resolved";
                        }

                        var highlightSpan = new XElement(Xhtml.span,
                            new XAttribute("class", highlightClass),
                            new XAttribute("data-comment-id", commentId.ToString()));

                        // Add tooltip in inline mode
                        if (settings.CommentRenderMode == CommentRenderMode.Inline)
                        {
                            if (tracker.Comments.TryGetValue(commentId, out var comment))
                            {
                                highlightSpan.Add(SourceAnchorIdentityAttribute(
                                    settings, comment.SourceElement));

                                // Inline mode presents the comment through its highlighted range
                                // rather than through a separate body. Map each comment paragraph
                                // to that same visible range so p:cmt scoped searches have an exact
                                // presentation fragment instead of silently missing from the map.
                                foreach (var commentParagraph in comment.ContentParagraphs)
                                {
                                    var paragraphIdentity = SourceAnchorIdentityAttribute(
                                        settings, commentParagraph);
                                    if (paragraphIdentity != null)
                                        content = new XElement(Xhtml.span, paragraphIdentity, content);
                                }

                                // Build inline tooltip
                                var tooltipText = comment.ContentParagraphs
                                    .SelectMany(p => p.Descendants(W.t)
                                        .Where(t => !t.Ancestors(W.r).Any(r => r.Elements(W.annotationRef).Any())))
                                    .Select(t => t.Value)
                                    .StringConcatenate();

                                if (!string.IsNullOrEmpty(tooltipText))
                                {
                                    var tooltip = comment.Author != null
                                        ? $"{comment.Author}: {tooltipText}"
                                        : tooltipText;
                                    highlightSpan.Add(new XAttribute("title", tooltip));
                                }

                                if (settings.IncludeCommentMetadata)
                                {
                                    highlightSpan.Add(new XAttribute("data-comment", tooltipText ?? ""));
                                    if (comment.Author != null)
                                        highlightSpan.Add(new XAttribute("data-author", comment.Author));
                                    if (comment.Date != null)
                                        highlightSpan.Add(new XAttribute("data-date", comment.Date));
                                }
                            }
                        }

                        highlightSpan.Add(content);
                        content = highlightSpan;
                    }
                }
            }

            // Wrap content in annotation highlight spans if inside an open annotation range
            if (settings.RenderAnnotations)
            {
                var annotTracker = GetAnnotationTracker(run);
                if (annotTracker != null && annotTracker.OpenRanges.Any())
                {
                    var prefix = settings.AnnotationCssClassPrefix ?? "annot-";

                    // For each open annotation range, wrap the content
                    foreach (var annotationId in annotTracker.OpenRanges.OrderBy(id => id))
                    {
                        if (annotTracker.Annotations.TryGetValue(annotationId, out var annotation))
                        {
                            var highlightSpan = new XElement(Xhtml.span,
                                new XAttribute("class", prefix + "highlight"),
                                new XAttribute("data-annotation-id", annotationId));

                            // Set the color as a CSS custom property
                            var inlineStyle = new Dictionary<string, string>();
                            if (!string.IsNullOrEmpty(annotation.Color))
                            {
                                inlineStyle["--annot-color"] = annotation.Color;
                            }

                            // Add label mode
                            var labelMode = settings.AnnotationLabelMode.ToString().ToLowerInvariant();
                            highlightSpan.Add(new XAttribute("data-label-mode", labelMode));

                            // Add metadata if requested
                            if (settings.IncludeAnnotationMetadata)
                            {
                                highlightSpan.Add(new XAttribute("data-label-id", annotation.LabelId ?? ""));
                                if (annotation.Author != null)
                                    highlightSpan.Add(new XAttribute("data-author", annotation.Author));
                                if (annotation.Created.HasValue)
                                    highlightSpan.Add(new XAttribute("data-created", annotation.Created.Value.ToString("o")));
                                if (annotation.StartPage.HasValue)
                                    highlightSpan.Add(new XAttribute("data-start-page", annotation.StartPage.Value.ToString()));
                                if (annotation.EndPage.HasValue)
                                    highlightSpan.Add(new XAttribute("data-end-page", annotation.EndPage.Value.ToString()));
                            }

                            // Add floating label if this is the first segment of the annotation
                            // and label mode is not None
                            if (settings.AnnotationLabelMode != AnnotationLabelMode.None &&
                                !annotTracker.FirstSegmentRendered.Contains(annotationId))
                            {
                                annotTracker.FirstSegmentRendered.Add(annotationId);
                                var labelSpan = new XElement(Xhtml.span,
                                    new XAttribute("class", prefix + "label"),
                                    new XText(annotation.Label ?? annotation.LabelId ?? ""));
                                highlightSpan.AddFirst(labelSpan);
                            }
                            else if (annotTracker.FirstSegmentRendered.Contains(annotationId))
                            {
                                // Mark as continuation for CSS styling
                                var existingClass = (string?)highlightSpan.Attribute("class");
                                highlightSpan.SetAttributeValue("class", existingClass + " " + prefix + "continuation");
                            }

                            // Apply inline style
                            if (inlineStyle.Any())
                            {
                                highlightSpan.AddAnnotation(inlineStyle);
                            }

                            highlightSpan.Add(content);
                            content = highlightSpan;
                        }
                    }
                }
            }

            return content;
        }

        /// <summary>
        /// Applies presentation semantics that belong to a cached field result rather than to an
        /// individual run. Word suppresses hyperlink color and underline inside cached TOC
        /// results, even when those runs reference the Hyperlink character style. The same run
        /// outside the TOC field keeps its declared character style. A color or underline the
        /// run sets itself stays (issue #1878).
        /// </summary>
        private static void ApplyFieldResultPresentation(
            XElement run,
            Dictionary<string, string> style)
        {
            if (!IsTocLinkResult(run))
                return;

            // Formatting assembly has merged every style into the run, so this drops a color from any
            // style: the Hyperlink style's, and a TOC paragraph style's too (Word was not measured for
            // that); the text then takes the color around it, as no black is written. A color or
            // underline the run sets itself stays, and so does any decoration other than the underline.
            if (!SetsItself(run, DirectColor))
                style.Remove("color");
            if (SetsItself(run, DirectUnderline) || !style.TryGetValue("text-decoration", out var decoration))
                return;

            var remaining = decoration
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .Where(value => !string.Equals(value, "underline", StringComparison.OrdinalIgnoreCase))
                .ToArray();
            if (!remaining.Any(value => value == "line-through" || value == "overline"))
            {
                style.Remove("text-decoration");
                style.Remove("text-decoration-color");
                style.Remove("text-decoration-thickness");
            }
            else
                style["text-decoration"] = string.Join(" ", remaining);
        }

        /// <summary>Whether a run is in a link in a cached TOC result: a <c>w:hyperlink</c> or a HYPERLINK field,
        /// simple or complex, as Word writes a contents entry in either form (issue #1870).</summary>
        private static bool IsTocLinkResult(XElement run) =>
            FieldRetriever.IsFieldResult(run, "TOC") && IsInsideLink(run);

        private static readonly XName DirectColor = XNamespace.Get("urn:docxodus:rendering") + "directColor";
        private static readonly XName DirectUnderline = XNamespace.Get("urn:docxodus:rendering") + "directUnderline";

        /// <summary>Records on each run's properties whether the run sets its own color and underline. Formatting
        /// assembly merges a run's styles into its properties, after which a cached TOC result could not tell the color
        /// and underline the Hyperlink style gives its runs, which Word drops there, from the run's own, which Word keeps
        /// (issue #1878). Balloon wording records direct properties before assembly for the same reason (issue
        /// #1300). Only a part that holds a TOC field is read, as only a TOC's result asks.</summary>
        private static void StampDirectColorAndUnderline(WordprocessingDocument wordDoc)
        {
            foreach (var part in wordDoc.ContentParts())
            {
                if (part.GetXDocument().Root is not { } root || !HasField(root, kind => kind == "TOC"))
                    continue;
                foreach (var rPr in root.Descendants(W.r).Elements(W.rPr))
                {
                    if (rPr.Element(W.color) != null) rPr.SetAttributeValue(DirectColor, "true");
                    if (rPr.Element(W.u) != null) rPr.SetAttributeValue(DirectUnderline, "true");
                }
            }
        }

        /// <summary>Whether the run sets the property <see cref="StampDirectColorAndUnderline"/> recorded as
        /// <paramref name="mark"/> itself, rather than getting it from a style.</summary>
        private static bool SetsItself(XElement run, XName mark) => run.Element(W.rPr)?.Attribute(mark) != null;

        private static string DescribeFormatChange(XElement currentRPr, XElement rPrChange)
        {
            var changes = new List<string>();
            var previousRPr = rPrChange.Element(W.rPr);

            // Check for bold change
            var currentBold = GetBoolProp(currentRPr, W.b);
            var previousBold = previousRPr != null && GetBoolProp(previousRPr, W.b);
            if (currentBold != previousBold)
                changes.Add(currentBold ? "Bold added" : "Bold removed");

            // Check for italic change
            var currentItalic = GetBoolProp(currentRPr, W.i);
            var previousItalic = previousRPr != null && GetBoolProp(previousRPr, W.i);
            if (currentItalic != previousItalic)
                changes.Add(currentItalic ? "Italic added" : "Italic removed");

            // Check for underline change
            var currentUnderline = currentRPr.Element(W.u) != null;
            var previousUnderline = previousRPr?.Element(W.u) != null;
            if (currentUnderline != previousUnderline)
                changes.Add(currentUnderline ? "Underline added" : "Underline removed");

            // Check for strikethrough change
            var currentStrike = GetBoolProp(currentRPr, W.strike);
            var previousStrike = previousRPr != null && GetBoolProp(previousRPr, W.strike);
            if (currentStrike != previousStrike)
                changes.Add(currentStrike ? "Strikethrough added" : "Strikethrough removed");

            // Check for font size change
            var currentSz = (string?)currentRPr.Elements(W.sz).Attributes(W.val).FirstOrDefault();
            var previousSz = (string?)previousRPr?.Elements(W.sz).Attributes(W.val).FirstOrDefault();
            if (currentSz != previousSz)
                changes.Add("Font size changed");

            // Check for font change
            var currentFont = (string?)currentRPr.Elements(W.rFonts).Attributes(W.ascii).FirstOrDefault();
            var previousFont = (string?)previousRPr?.Elements(W.rFonts).Attributes(W.ascii).FirstOrDefault();
            if (currentFont != previousFont)
                changes.Add("Font changed");

            // Check for color change
            var currentColor = (string?)currentRPr.Elements(W.color).Attributes(W.val).FirstOrDefault();
            var previousColor = (string?)previousRPr?.Elements(W.color).Attributes(W.val).FirstOrDefault();
            if (currentColor != previousColor)
                changes.Add("Color changed");

            if (changes.Count == 0)
                return "Format changed";

            return string.Join(", ", changes);
        }

        [SuppressMessage("ReSharper", "FunctionComplexityOverflow")]
        private static Dictionary<string, string> DefineRunStyle(XElement run, out Dictionary<string, string>? secondaryDecoration)
        {
            secondaryDecoration = null;
            var style = new Dictionary<string, string>();

            var rPr = run.Elements(W.rPr).FirstOrDefault();
            if (rPr == null)
                return style;

            var styleName = (string?) run.Attribute(PtOpenXml.StyleName);
            if (styleName != null)
                style.Add("PtStyleName", styleName);

            // W.bdr
            if (rPr.Element(W.bdr) != null && (string?) rPr.Elements(W.bdr).Attributes(W.val).FirstOrDefault() is not ("none" or "nil"))
            {
                style.AddIfMissing("border", "solid windowtext 1.0pt");
                style.AddIfMissing("padding", "0");
            }

            // W.color - with theme color support
            var colorElement = rPr.Element(W.color);
            if (colorElement != null)
            {
                var themeScheme = GetThemeColorScheme(run);
                var color = ResolveThemeColor(colorElement, W.val, W.themeColor, W.themeTint, W.themeShade, themeScheme);
                if (color != null)
                    CreateColorProperty("color", color, style);
            }

            // W.highlight
            var highlight = (string?) rPr.Elements(W.highlight).Attributes(W.val).FirstOrDefault();
            if (highlight != null)
                CreateColorProperty("background", highlight, style);

            // W.shd - with theme fill support
            var shdElement = rPr.Element(W.shd);
            if (shdElement != null)
            {
                var themeScheme = GetThemeColorScheme(run);
                var shade = ResolveThemeColor(shdElement, W.fill, W.themeFill, W.themeFillTint, W.themeFillShade, themeScheme);
                if (shade != null)
                    CreateColorProperty("background", shade, style);
            }

            // Get language type first (needed for font and font size)
            var languageType = (string?)run.Attribute(PtOpenXml.LanguageType);

            // Pt.FontName
            var sym = run.Element(W.sym);
            var font = sym != null
                ? (string?) sym.Attributes(W.font).FirstOrDefault()
                : (string?) run.Attributes(PtOpenXml.FontName).FirstOrDefault();
            if (font != null)
            {
                // For CJK text, get the east Asian language code for font fallback chain
                string? langCode = null;
                if (languageType == "eastAsia")
                {
                    langCode = (string?)rPr.Elements(W.lang).Attributes(W.eastAsia).FirstOrDefault();
                }
                CreateFontCssProperty(font, languageType, langCode, style, run);
            }

            // W.sz
            var sz = GetFontSize(languageType, rPr);
            if (sz != null)
                style.AddIfMissing("font-size", string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", sz/2.0m));

            // Kerning and ligatures are off in the layout stylesheet. Word kerns a run only when
            // its w:kern minimum (half-points) is positive and no larger than the run's size:
            // 12pt text kerns at 24, but not at 25 or at 0.
            var kern = (decimal?)rPr.Element(W.kern)?.Attribute(W.val);
            if (kern > 0 && sz >= kern)
                style["font-kerning"] = "normal";

            // Each w14:ligatures set is one OpenType feature, named in the value ("all" is every set).
            var ligatures = (string?)rPr.Element(W14.ligatures)?.Attribute(W14.val);
            var ligatureFeatures = new[] { ("standard", "liga"), ("contextual", "clig"), ("historical", "hlig"), ("discretional", "dlig") }
                .Where(set => ligatures == "all" || ligatures?.Contains(set.Item1, StringComparison.OrdinalIgnoreCase) == true)
                .Select(set => $"\"{set.Item2}\" 1")
                .ToList();
            if (ligatureFeatures.Count > 0)
                style["font-feature-settings"] = string.Join(", ", ligatureFeatures);

            // Character width scales glyphs and advances together; font-stretch
            // selects a different face instead. The export text owner consumes this.
            if (int.TryParse((string?)rPr.Element(W._w)?.Attribute(W.val), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out var characterWidth) && characterWidth > 0)
                style["--docx-character-scale"] = (characterWidth / 100m).ToString(CultureInfo.InvariantCulture);

            // W.caps
            if (GetBoolProp(rPr, W.caps))
                style.AddIfMissing("text-transform", "uppercase");

            // W.smallCaps
            if (GetBoolProp(rPr, W.smallCaps))
                style.AddIfMissing("font-variant", "small-caps");

            // W.spacing
            var spacingInTwips = (decimal?) rPr.Elements(W.spacing).Attributes(W.val).FirstOrDefault();
            if (spacingInTwips != null)
                style.AddIfMissing("letter-spacing",
                    string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", spacingInTwips/20));

            // W.position. Word grows a line to make room for a shifted run, as recorded from its own PDFs (see
            // npm/tests/fixtures/line-baselines.word.json). For a raised run (CASE6, issue #941) it keeps the
            // raised text at the line's usual top and moves the baseline down by the raise. For a lowered run
            // (CASE7, issue #948) it keeps the baseline and grows the line downward by the drop, so every later
            // line moves down by it. vertical-align does both, where relative positioning moved the glyphs
            // without growing the line.
            var position = (decimal?) rPr.Elements(W.position).Attributes(W.val).FirstOrDefault();
            if (position is { } halfPoints && halfPoints != 0)
                style.AddIfMissing("vertical-align", string.Format(NumberFormatInfo.InvariantInfo, "{0}pt", halfPoints / 2));

            // W.vanish
            if (GetBoolProp(rPr, W.vanish) && !GetBoolProp(rPr, W.specVanish))
                style.AddIfMissing("display", "none");

            // W.i
            style.AddIfMissing("font-style", GetBoolProp(rPr, W.i) ? "italic" : "normal");

            // W.b
            style.AddIfMissing("font-weight", GetBoolProp(rPr, W.b) ? "bold" : "normal");

            secondaryDecoration = DefineRunDecorations(run, rPr, style);

            return style;
        }

        // One CSS decoration can draw several lines only when they share a pattern and color.
        // Keep differing underline/strike decorations on nested inline spans so both survive.
        private static Dictionary<string, string>? DefineRunDecorations(
            XElement run, XElement rPr, Dictionary<string, string> style)
        {
            var lines = GetRunLines(run, rPr);
            if (lines.Underline == null)
            {
                if (lines.Strike != null)
                    style["text-decoration"] = "line-through" + (lines.Strike == "double" ? " double" : "");
                return null;
            }

            var shared = lines.Strike == lines.Underline && !lines.HeavyUnderline && lines.UnderlineColor == null;
            // A shorthand resets its longhands. Insert it first: fabricated class CSS preserves
            // dictionary order, while inline CSS sorts declarations by name.
            style["text-decoration"] = "underline" + (shared ? " line-through" : "") +
                (lines.Underline == "solid" ? "" : " " + lines.Underline);
            if (lines.UnderlineColor != null)
                CreateColorProperty("text-decoration-color", lines.UnderlineColor, style);
            if (lines.HeavyUnderline)
                style["text-decoration-thickness"] = "0.12em";
            return lines.Strike != null && !shared
                ? new Dictionary<string, string> { { "text-decoration", "line-through" + (lines.Strike == "double" ? " double" : "") } }
                : null;
        }

        /// <summary>The underline and strikethrough a run draws. Line styles are CSS
        /// <c>text-decoration-style</c> values; a null style is no line.</summary>
        private sealed record RunLines(
            string? Underline, string? UnderlineColor, bool HeavyUnderline, bool UnderlinesWordsOnly, string? Strike);

        private static RunLines GetRunLines(XElement run, XElement rPr)
        {
            var underline = rPr.Element(W.u);
            var underlineValue = (string?)underline?.Attribute(W.val);
            var underlineStyle = underline == null || underlineValue == "none" ? null : underlineValue switch
            {
                "double" => "double",
                "dotted" or "dottedHeavy" => "dotted",
                "dash" or "dashedHeavy" or "dashLong" or "dashLongHeavy" or
                    "dotDash" or "dashDotHeavy" or "dotDotDash" or "dashDotDotHeavy" => "dashed",
                "wave" or "wavyHeavy" or "wavyDouble" => "wavy",
                _ => "solid",
            };
            var color = underlineStyle == null
                ? null
                : ResolveThemeColor(underline!, W.color, W.themeColor, W.themeTint, W.themeShade,
                    GetThemeColorScheme(run));
            return new RunLines(
                underlineStyle,
                color is null or "auto" ? null : color,
                underlineValue == "thick" || underlineValue?.EndsWith("Heavy", StringComparison.Ordinal) == true,
                underlineValue == "words",
                GetBoolProp(rPr, W.dstrike) ? "double" : GetBoolProp(rPr, W.strike) ? "solid" : null);
        }

        private static decimal? GetFontSize(XElement e)
        {
            var languageType = (string?)e.Attribute(PtOpenXml.LanguageType);
            if (e.Name == W.p)
            {
                return GetFontSize(languageType, e.Elements(W.pPr).Elements(W.rPr).FirstOrDefault());
            }
            if (e.Name == W.r)
            {
                return GetFontSize(languageType, e.Element(W.rPr));
            }
            return null;
        }

        private static decimal? GetFontSize(string? languageType, XElement? rPr)
        {
            if (rPr == null) return null;
            return languageType == "bidi"
                ? (decimal?) rPr.Elements(W.szCs).Attributes(W.val).FirstOrDefault()
                : (decimal?) rPr.Elements(W.sz).Attributes(W.val).FirstOrDefault();
        }

        /// <summary>
        /// Word draws a <c>w:vertAlign</c> superscript or subscript at about 0.65 of the run's size,
        /// raised about 0.345 of the size (superscript) or lowered about 0.085 (subscript), measured in
        /// Word reference PDFs (issue #1016). Word's exact raise varies by face, so these are the values
        /// with the smallest worst-case error across Calibri, Aptos, Times New Roman and Arial. The
        /// browser's own <c>vertical-align: super</c> raises by about a third of the size plus a pixel
        /// at 0.83 of the size, well above Word.
        /// </summary>
        private const decimal ScriptSizeRatio = 0.65m;
        private const decimal SuperscriptRaiseRatio = 0.345m;
        private const decimal SubscriptDropRatio = 0.085m;

        private static string ScriptSizeCss => FormattableString.Invariant($"{ScriptSizeRatio}em");

        /// <summary>The raise as a <c>vertical-align</c> length. An em there is the shrunken element's
        /// own size, so the ratio to the run's size is divided by the script size.</summary>
        private static string ScriptRaiseCss(bool superscript) => string.Format(NumberFormatInfo.InvariantInfo,
            "{0:0.####}em", (superscript ? SuperscriptRaiseRatio : -SubscriptDropRatio) / ScriptSizeRatio);

        /// <summary>A superscript or subscript element sized and raised as Word draws it. The one place
        /// the converter shapes a <c>sup</c> or <c>sub</c>, so runs and note references agree.</summary>
        private static XElement ScriptElement(XName name, object? content) =>
            new XElement(name,
                new XAttribute("style", $"vertical-align: {ScriptRaiseCss(name == Xhtml.sup)}; font-size: {ScriptSizeCss}"),
                content);

        private static void DetermineRunMarks(XElement run, XElement? rPr, Dictionary<string, string> style, out XEntity? runStartMark, out XEntity? runEndMark)
        {
            runStartMark = null;
            runEndMark = null;

            // Only do the following for text runs.
            if (run.Element(W.t) == null) return;

            // Can't add directional marks if the font-family is symbol - they are visible, and display as a ?
            var addDirectionalMarks = true;
            if (style.ContainsKey("font-family"))
            {
                if (style["font-family"].ToLower() == "symbol")
                    addDirectionalMarks = false;
            }
            if (!addDirectionalMarks) return;

            var isRtl = IsOnOffPropertyEnabled(rPr?.Element(W.rtl));
            if (isRtl)
            {
                runStartMark = new XEntity("#x200f"); // RLM
                runEndMark = new XEntity("#x200f"); // RLM
            }
            else
            {
                var paragraph = run.Ancestors(W.p).First();
                var paraIsBidi = paragraph
                    .Elements(W.pPr)
                    .Elements(W.bidi)
                    .Any(b => b.Attribute(W.val) == null || b.Attribute(W.val).ToBoolean() == true);

                if (paraIsBidi)
                {
                    runStartMark = new XEntity("#x200e"); // LRM
                    runEndMark = new XEntity("#x200e"); // LRM
                }
            }
        }

        private static XAttribute? GetLangAttribute(XElement run)
        {
            // Get document default language from annotation (set during preprocessing)
            var docRoot = run.Document?.Root;
            var langAnnotation = docRoot?.Annotation<DocumentLanguageAnnotation>();
            var defaultLanguage = langAnnotation?.DefaultLanguage ?? "en-US";

            var rPr = run.Elements(W.rPr).FirstOrDefault();
            if (rPr == null)
                return null;
            var languageType = (string?)run.Attribute(PtOpenXml.LanguageType);

            string? lang = null;
            if (languageType == "western")
                lang = (string?) rPr.Elements(W.lang).Attributes(W.val).FirstOrDefault();
            else if (languageType == "bidi")
                lang = (string?) rPr.Elements(W.lang).Attributes(W.bidi).FirstOrDefault();
            else if (languageType == "eastAsia")
                lang = (string?) rPr.Elements(W.lang).Attributes(W.eastAsia).FirstOrDefault();

            // Only add lang attribute if run's language differs from document default
            if (string.IsNullOrEmpty(lang) || lang == defaultLanguage)
                return null;

            return new XAttribute("lang", lang);
        }

        /// <summary>
        /// Annotation class to store document default language for use by GetLangAttribute.
        /// </summary>
        private class DocumentLanguageAnnotation
        {
            required public string DefaultLanguage { get; set; }
        }

        /// <summary>
        /// Cache for resolved theme color scheme from the document's theme.
        /// Maps theme color names (e.g., "accent1", "dk1") to hex color values.
        /// </summary>
        private class ThemeColorScheme
        {
            public Dictionary<string, string> Colors { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The document's declared alternate names and generic font classes from
        /// <c>word/fontTable.xml</c>, keyed by font family.
        /// </summary>
        /// <remarks>
        /// ECMA-376 §17.8.3.1 defines <c>w:altName</c> as the family to use when the primary one is
        /// not available, and real documents lean on it for names no font vendor ships. The NVCA
        /// charter declares <c>(normal text)</c> — Word's UI label for the theme font, written into
        /// numbering as if it were a family — and <c>TimesNewRomanPSMT</c>, a PostScript spelling,
        /// each with <c>altName="Times New Roman"</c>, plus <c>SimSun</c> → <c>宋体</c>. Emitting only
        /// the primary name left the renderer asking for families that cannot exist, which
        /// standalone export reports as <c>font_unavailable</c> (issue #670).
        /// </remarks>
        private sealed class FontTableFallbacks
        {
            public Dictionary<string, string> ByFamily { get; } =
                new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            public Dictionary<string, GenericFontFamily> Classes { get; } =
                new Dictionary<string, GenericFontFamily>(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>Root elements of every non-body story the converter renders.</summary>
        private static IEnumerable<XElement> EnumerateStoryRoots(WordprocessingDocument wordDoc)
        {
            var main = wordDoc.MainDocumentPart;
            if (main is null) yield break;
            foreach (var header in main.HeaderParts)
                if (header.GetXDocument().Root is { } root) yield return root;
            foreach (var footer in main.FooterParts)
                if (footer.GetXDocument().Root is { } root) yield return root;
            if (main.FootnotesPart?.GetXDocument().Root is { } footnotes) yield return footnotes;
            if (main.EndnotesPart?.GetXDocument().Root is { } endnotes) yield return endnotes;
            if (main.WordprocessingCommentsPart?.GetXDocument().Root is { } comments) yield return comments;
        }

        private static FontTableFallbacks LoadFontTableFallbacks(WordprocessingDocument wordDoc)
        {
            var altNames = new FontTableFallbacks();

            var fontTablePart = wordDoc.MainDocumentPart?.FontTablePart;
            if (fontTablePart == null)
                return altNames;

            foreach (var font in fontTablePart.GetXDocument().Root?.Elements(W.font)
                ?? Enumerable.Empty<XElement>())
            {
                var name = (string?)font.Attribute(W.name);
                if (string.IsNullOrWhiteSpace(name)) continue;
                if (DeclaredFontClass(font) is { } family)
                    altNames.Classes[name] = family;
                var alt = (string?)font.Element(W.altName)?.Attribute(W.val);
                if (string.IsNullOrWhiteSpace(alt)) continue;
                // A self-referential entry adds nothing and would duplicate the family in the stack.
                if (string.Equals(name, alt, StringComparison.OrdinalIgnoreCase)) continue;
                altNames.ByFamily[name!] = alt!;
            }

            return altNames;
        }

        private static GenericFontFamily? DeclaredFontClass(XElement font)
        {
            if ((string?)font.Element(W.pitch)?.Attribute(W.val) == "fixed")
                return GenericFontFamily.Monospace;
            switch ((string?)font.Element(W.family)?.Attribute(W.val))
            {
                case "swiss": return GenericFontFamily.SansSerif;
                case "roman": return GenericFontFamily.Serif;
                case "modern": return GenericFontFamily.Monospace;
                case "script":
                case "decorative": return null;
            }
            var panose = (string?)font.Element(W.panose1)?.Attribute(W.val);
            if (panose?.Length != 20 || !panose.All(Uri.IsHexDigit)) return null;
            var bytes = Convert.FromHexString(panose);
            // PANOSE's text/display family defines serif style and monospaced proportion.
            // Other family kinds use different meanings for the same byte positions.
            if (bytes[0] != 2) return null;
            if (bytes[3] == 9) return GenericFontFamily.Monospace;
            return bytes[1] switch
            {
                >= 2 and <= 10 => GenericFontFamily.Serif,
                >= 11 and <= 15 => GenericFontFamily.SansSerif,
                _ => null,
            };
        }

        private static ThemeColorScheme LoadThemeColorScheme(WordprocessingDocument wordDoc)
        {
            var cache = new ThemeColorScheme();

            var themePart = wordDoc.MainDocumentPart?.ThemePart;
            if (themePart == null)
                return cache;

            var themeXDoc = themePart.GetXDocument();
            var clrScheme = themeXDoc.Root?.Element(A.themeElements)?.Element(A.clrScheme);
            if (clrScheme == null)
                return cache;

            // Theme color element names
            var colorNames = new[] { "dk1", "lt1", "dk2", "lt2",
                "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
                "hlink", "folHlink" };

            foreach (var colorName in colorNames)
            {
                var colorElement = clrScheme.Element(A.a + colorName);
                if (colorElement == null) continue;

                // Try srgbClr first (explicit hex color)
                var srgbClr = colorElement.Element(A.srgbClr);
                if (srgbClr != null)
                {
                    var val = (string?)srgbClr.Attribute("val");
                    if (!string.IsNullOrEmpty(val))
                    {
                        cache.Colors[colorName] = val;
                        continue;
                    }
                }

                // Try sysClr (system color reference)
                var sysClr = colorElement.Element(A.sysClr);
                if (sysClr != null)
                {
                    // Use lastClr if available (the saved color value)
                    var lastClr = (string?)sysClr.Attribute("lastClr");
                    if (!string.IsNullOrEmpty(lastClr))
                    {
                        cache.Colors[colorName] = lastClr;
                        continue;
                    }

                    // Fall back to system color name mapping
                    var sysColorName = (string?)sysClr.Attribute("val");
                    if (!string.IsNullOrEmpty(sysColorName))
                    {
                        cache.Colors[colorName] = MapSystemColor(sysColorName);
                    }
                }
            }

            return cache;
        }

        /// <summary>
        /// Builds the footnote and endnote numbering tracker by scanning
        /// the document for references in document order.
        /// </summary>
        private static void BuildFootnoteNumberingTracker(XElement rootElement, FootnoteNumberingTracker tracker)
        {
            int footnoteNumber = 0;
            int endnoteNumber = 0;

            // Scan for footnote and endnote references in document order
            foreach (var element in rootElement.Descendants().Where(e =>
                !e.AncestorsAndSelf().Any(a => a.Attribute(HiddenFieldInstructionAttribute) != null)))
            {
                if (element.Name == W.footnoteReference)
                {
                    var id = (string?)element.Attribute(W.id);
                    if (id != null && !tracker.FootnoteIdToDisplayNumber.ContainsKey(id))
                    {
                        footnoteNumber++;
                        tracker.FootnoteIdToDisplayNumber[id] = footnoteNumber;
                        tracker.FootnoteIdsInOrder.Add(id);
                    }
                }
                else if (element.Name == W.endnoteReference)
                {
                    var id = (string?)element.Attribute(W.id);
                    if (id != null && !tracker.EndnoteIdToDisplayNumber.ContainsKey(id))
                    {
                        endnoteNumber++;
                        tracker.EndnoteIdToDisplayNumber[id] = endnoteNumber;
                        tracker.EndnoteIdsInOrder.Add(id);
                    }
                }
            }
        }

        /// <summary>
        /// Resolves the effective ST_NumberFormat token for footnote or endnote markers.
        /// A w:numFmt inside a section's w:footnotePr/w:endnotePr wins over the document-wide
        /// declaration in settings.xml; with neither present, Word's spec defaults apply —
        /// decimal for footnotes but lowerRoman for endnotes (ECMA-376 §17.11.17/§17.11.19).
        /// </summary>
        private static string GetNoteNumberFormat(WordprocessingDocument wordDoc, XName notePrName, string specDefault)
        {
            var body = wordDoc.MainDocumentPart?.GetXDocument().Root?.Element(W.body);
            var sectionFormat = (body is null ? Enumerable.Empty<XElement>() : Internal.BlockMetadataOps.SectionBreaks(body))
                .Select(sectPr => (string?)sectPr.Element(notePrName)?.Element(W.numFmt)?.Attribute(W.val))
                .FirstOrDefault(v => v != null);
            if (sectionFormat != null)
                return sectionFormat;

            var settingsFormat = (string?)GetSettingsXDocumentOrDefault(wordDoc)?.Root
                ?.Element(notePrName)?.Element(W.numFmt)?.Attribute(W.val);
            return settingsFormat ?? specDefault;
        }

        /// <summary>
        /// Renders a note's sequential display number in the given ST_NumberFormat token
        /// (e.g. 1 → "i" for lowerRoman). Tokens without a numbering algorithm fall back
        /// to the decimal spelling so a marker never renders as empty text.
        /// </summary>
        private static string FormatNoteNumber(int number, string numFmt)
        {
            var text = ListItemTextGetter_Default.GetListItemText("en-US", number, numFmt);
            return string.IsNullOrEmpty(text) ? number.ToString() : text;
        }

        /// <summary>
        /// CSS list-style-type equivalent of an ST_NumberFormat token, for the footnotes/endnotes
        /// section &lt;ol&gt; — the li elements carry numeric value attributes, and the browser
        /// renders those values in this style. Unmapped tokens fall back to decimal.
        /// </summary>
        private static string NoteListStyleType(string numFmt) => numFmt switch
        {
            "lowerRoman" => "lower-roman",
            "upperRoman" => "upper-roman",
            "lowerLetter" => "lower-alpha",
            "upperLetter" => "upper-alpha",
            "decimalZero" => "decimal-leading-zero",
            _ => "decimal",
        };

        /// <summary>
        /// Maps Windows system color names to hex values.
        /// </summary>
        private static string MapSystemColor(string sysColorName)
        {
            return sysColorName.ToLowerInvariant() switch
            {
                "windowtext" => "000000",
                "window" => "FFFFFF",
                "highlight" => "0078D7",
                "highlighttext" => "FFFFFF",
                "graytext" => "6D6D6D",
                "btnface" => "F0F0F0",
                "btntext" => "000000",
                "captiontext" => "000000",
                "inactivecaptiontext" => "000000",
                _ => "000000" // Default to black
            };
        }

        /// <summary>
        /// Applies tint or shade modifier to a color.
        /// Tint lightens toward white, shade darkens toward black.
        /// Values are hex strings (00-FF) where FF = no change, 00 = full effect.
        /// </summary>
        private static string ApplyTintShade(string hexColor, string? tintHex, string? shadeHex)
        {
            if (string.IsNullOrEmpty(hexColor) || hexColor.Length != 6)
                return hexColor;

            if (!int.TryParse(hexColor.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int r) ||
                !int.TryParse(hexColor.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int g) ||
                !int.TryParse(hexColor.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int b))
                return hexColor;

            // Apply tint (lighten toward white)
            // OOXML tint formula: newVal = val + (255 - val) * (1 - tint/255)
            // When tint=FF (255), no change. When tint=00 (0), full white.
            if (!string.IsNullOrEmpty(tintHex) &&
                int.TryParse(tintHex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int tint))
            {
                double tintFactor = tint / 255.0;
                r = (int)(r + (255 - r) * (1 - tintFactor));
                g = (int)(g + (255 - g) * (1 - tintFactor));
                b = (int)(b + (255 - b) * (1 - tintFactor));
            }

            // Apply shade (darken toward black)
            // OOXML shade formula: newVal = val * (shade/255)
            // When shade=FF (255), no change. When shade=00 (0), full black.
            if (!string.IsNullOrEmpty(shadeHex) &&
                int.TryParse(shadeHex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int shade))
            {
                double shadeFactor = shade / 255.0;
                r = (int)(r * shadeFactor);
                g = (int)(g * shadeFactor);
                b = (int)(b * shadeFactor);
            }

            // Clamp values
            r = Math.Max(0, Math.Min(255, r));
            g = Math.Max(0, Math.Min(255, g));
            b = Math.Max(0, Math.Min(255, b));

            return $"{r:X2}{g:X2}{b:X2}";
        }

        /// <summary>
        /// Resolves a theme color to its hex value, applying tint/shade modifiers.
        /// Falls back to explicit color if theme color is not found.
        /// </summary>
        private static string? ResolveThemeColor(
            XElement? element,
            XName colorAttr,
            XName themeColorAttr,
            XName themeTintAttr,
            XName themeShadeAttr,
            ThemeColorScheme? scheme)
        {
            if (element == null)
                return null;

            // Get explicit color value as fallback
            var explicitColor = (string?)element.Attribute(colorAttr);

            // If no theme scheme or no themeColor attribute, return explicit color
            if (scheme == null || scheme.Colors.Count == 0)
                return explicitColor;

            var themeColorName = (string?)element.Attribute(themeColorAttr);
            if (string.IsNullOrEmpty(themeColorName))
                return explicitColor;

            // Look up theme color
            if (!scheme.Colors.TryGetValue(themeColorName, out string? themeColor))
                return explicitColor; // Fall back to explicit if theme color not found

            // Apply tint/shade modifiers
            var tint = (string?)element.Attribute(themeTintAttr);
            var shade = (string?)element.Attribute(themeShadeAttr);

            return ApplyTintShade(themeColor, tint, shade);
        }

        /// <summary>
        /// Gets the ThemeColorScheme annotation from the root element.
        /// </summary>
        private static ThemeColorScheme? GetThemeColorScheme(XElement element)
        {
            var root = element.AncestorsAndSelf().Last();
            return root.Annotation<ThemeColorScheme>();
        }

        /// <summary>Word's built-in default tab stop (in twips) used when no explicit
        /// w:defaultTabStop value is available, e.g. settings.xml is absent or lacks the element.</summary>
        private const int DefaultTabStopTwips = 720;
        private static readonly XName TabStopsAttribute = PtOpenXml.pt + "TabStops";
        private static readonly XName TabFollowingWidthAttribute = PtOpenXml.pt + "TabFollowingWidth";
        private static readonly XName TabOverhangAttribute = PtOpenXml.pt + "TabOverhang";
        private static readonly XName TabWrappedSegmentWidthAttribute = PtOpenXml.pt + "TabWrappedSegmentWidth";
        private static readonly XName TabFollowingTextWrapsAttribute = PtOpenXml.pt + "TabFollowingTextWraps";

        /// <summary>Gets the DocumentSettingsPart's XDocument, or null if the part is absent.
        /// DocumentSettingsPart is optional in OOXML — Word opens packages without
        /// word/settings.xml fine, so callers must not assume it is present.</summary>
        private static XDocument? GetSettingsXDocumentOrDefault(WordprocessingDocument wordDoc) =>
            wordDoc.MainDocumentPart?.DocumentSettingsPart?.GetXDocument();

        /// <summary>
        /// Extracts the document's default language from settings.
        /// Priority: 1) themeFontLang, 2) default paragraph style lang, 3) "en-US"
        /// </summary>
        private static string GetDocumentDefaultLanguage(WordprocessingDocument wordDoc)
        {
            const string fallbackLanguage = "en-US";

            // Try 1: themeFontLang in DocumentSettingsPart
            var settingsXDoc = GetSettingsXDocumentOrDefault(wordDoc);
            if (settingsXDoc != null)
            {
                var themeFontLang = settingsXDoc.Descendants(W.themeFontLang).FirstOrDefault();
                if (themeFontLang != null)
                {
                    // Prefer w:val (western), then w:eastAsia, then w:bidi
                    var lang = (string?)themeFontLang.Attribute(W.val);
                    if (!string.IsNullOrEmpty(lang))
                        return lang;

                    lang = (string?)themeFontLang.Attribute(W.eastAsia);
                    if (!string.IsNullOrEmpty(lang))
                        return lang;

                    lang = (string?)themeFontLang.Attribute(W.bidi);
                    if (!string.IsNullOrEmpty(lang))
                        return lang;
                }
            }

            // Try 2: Default paragraph style's language
            var stylesPart = wordDoc.MainDocumentPart?.StyleDefinitionsPart;
            if (stylesPart != null)
            {
                var stylesXDoc = stylesPart.GetXDocument();
                var defaultParaStyle = stylesXDoc.Root?
                    .Elements(W.style)
                    .FirstOrDefault(s =>
                        (string?)s.Attribute(W.type) == "paragraph" &&
                        s.Attribute(W._default).ToBoolean() == true);

                if (defaultParaStyle != null)
                {
                    var lang = (string?)defaultParaStyle
                        .Elements(W.rPr)
                        .Elements(W.lang)
                        .Attributes(W.val)
                        .FirstOrDefault();

                    if (!string.IsNullOrEmpty(lang))
                        return lang;
                }
            }

            return fallbackLanguage;
        }

        private static void AdjustTableBorders(WordprocessingDocument wordDoc)
        {
            // Tab measurement reconstructs the XML tree. Resolve metadata on the final nodes,
            // before the legacy whole-side fallback can spread a merged edge's winning border.
            foreach (var part in wordDoc.ContentParts())
                foreach (var table in part.GetXDocument().Descendants(W.tbl))
                    PrepareExactTableBorders(table);
            // Note: when implementing a paging version of the HTML transform, this needs to be done
            // for all content parts, not just the main document part.

            var xd = wordDoc.MainDocumentPart!.GetXDocument();
            foreach (var tbl in xd.Descendants(W.tbl))
                AdjustTableBorders(tbl);
            wordDoc.MainDocumentPart!.PutXDocument();
        }

        private static void AdjustTableBorders(XElement tbl)
        {
            // Cells with space between them share no border.
            if (Internal.TableCellSpacing.Of(tbl) > 0) return;
            var ta = tbl
                .Elements(W.tr)
                .Select(r => r
                    .Elements(W.tc)
                    .SelectMany(c =>
                        Enumerable.Repeat(c,
                            (int?) c.Elements(W.tcPr).Elements(W.gridSpan).Attributes(W.val).FirstOrDefault() ?? 1))
                    .ToArray())
                .ToArray();

            for (var y = 0; y < ta.Length; y++)
            {
                for (var x = 0; x < ta[y].Length; x++)
                {
                    var thisCell = ta[y][x];
                    FixTopBorder(ta, thisCell, x, y);
                    FixLeftBorder(ta, thisCell, x, y);
                    FixBottomBorder(ta, thisCell, x, y);
                    FixRightBorder(ta, thisCell, x, y);
                }
            }
        }

        private static void FixTopBorder(XElement[][] ta, XElement thisCell, int x, int y)
        {
            if (y > 0)
            {
                var rowAbove = ta[y - 1];
                if (x < rowAbove.Length - 1)
                {
                    XElement cellAbove = ta[y - 1][x];
                    if (cellAbove != null &&
                        thisCell.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null &&
                        cellAbove.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null)
                    {
                        ResolveCellBorder(
                            thisCell.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.top).FirstOrDefault(),
                            cellAbove.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.bottom).FirstOrDefault());
                    }
                }
            }
        }

        private static void FixLeftBorder(XElement[][] ta, XElement thisCell, int x, int y)
        {
            if (x > 0)
            {
                XElement cellLeft = ta[y][x - 1];
                if (cellLeft != null &&
                    thisCell.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null &&
                    cellLeft.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null)
                {
                    ResolveCellBorder(
                        thisCell.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.left).FirstOrDefault(),
                        cellLeft.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.right).FirstOrDefault());
                }
            }
        }

        private static void FixBottomBorder(XElement[][] ta, XElement thisCell, int x, int y)
        {
            if (y < ta.Length - 1)
            {
                var rowBelow = ta[y + 1];
                if (x < rowBelow.Length - 1)
                {
                    XElement cellBelow = ta[y + 1][x];
                    if (cellBelow != null &&
                        thisCell.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null &&
                        cellBelow.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null)
                    {
                        ResolveCellBorder(
                            thisCell.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.bottom).FirstOrDefault(),
                            cellBelow.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.top).FirstOrDefault());
                    }
                }
            }
        }

        private static void FixRightBorder(XElement[][] ta, XElement thisCell, int x, int y)
        {
            if (x < ta[y].Length - 1)
            {
                XElement cellRight = ta[y][x + 1];
                if (cellRight != null &&
                    thisCell.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null &&
                    cellRight.Elements(W.tcPr).Elements(W.tcBorders).FirstOrDefault() != null)
                {
                    ResolveCellBorder(
                        thisCell.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.right).FirstOrDefault(),
                        cellRight.Elements(W.tcPr).Elements(W.tcBorders).Elements(W.left).FirstOrDefault());
                }
            }
        }

        private static readonly Dictionary<string, int> BorderTypePriority = new Dictionary<string, int>()
        {
            { "single", 1 },
            { "thick", 2 },
            { "double", 3 },
            { "dotted", 4 },
        };

        private static readonly Dictionary<string, int> BorderNumber = new Dictionary<string, int>()
        {
            {"single", 1 },
            {"thick", 2 },
            {"double", 3 },
            {"dotted", 4 },
            {"dashed", 5 },
            {"dotDash", 5 },
            {"dotDotDash", 5 },
            {"triple", 6 },
            {"thinThickSmallGap", 6 },
            {"thickThinSmallGap", 6 },
            {"thinThickThinSmallGap", 6 },
            {"thinThickMediumGap", 6 },
            {"thickThinMediumGap", 6 },
            {"thinThickThinMediumGap", 6 },
            {"thinThickLargeGap", 6 },
            {"thickThinLargeGap", 6 },
            {"thinThickThinLargeGap", 6 },
            {"wave", 7 },
            {"doubleWave", 7 },
            {"dashSmallGap", 5 },
            {"dashDotStroked", 5 },
            {"threeDEmboss", 7 },
            {"threeDEngrave", 7 },
            {"outset", 7 },
            {"inset", 7 },
        };

        private static void ResolveCellBorder(XElement? border1, XElement? border2)
        {
            if (border1 == null || border2 == null)
                return;
            if ((string?)border1.Attribute(W.val) == "nil" || (string?)border2.Attribute(W.val) == "nil")
                return;
            if ((string?)border1.Attribute(W.sz) == "nil" || (string?)border2.Attribute(W.sz) == "nil")
                return;

            var border1Val = (string?)border1.Attribute(W.val);
            var border1Weight = 1;
            if (BorderNumber.ContainsKey(border1Val!))
                border1Weight = BorderNumber[border1Val!];

            var border2Val = (string?)border2.Attribute(W.val);
            var border2Weight = 1;
            if (BorderNumber.ContainsKey(border2Val!))
                border2Weight = BorderNumber[border2Val!];

            if (border1Weight != border2Weight)
            {
                if (border1Weight < border2Weight)
                    BorderOverride(border2, border1);
                else
                    BorderOverride(border1, border2);
            }

            // w:sz is OPTIONAL on a border and absent on w:val="none" borders (e.g. a borderless
            // layout table). Only "nil" is guarded above, so a "none" border reaches here; read sz
            // null-safe (missing = 0 width) rather than (decimal)Attribute(...), which throws
            // ArgumentNullException on the missing attribute and aborts the whole conversion.
            if (((decimal?)border1.Attribute(W.sz) ?? 0) > ((decimal?)border2.Attribute(W.sz) ?? 0))
            {
                BorderOverride(border1, border2);
                return;
            }

            if (((decimal?)border1.Attribute(W.sz) ?? 0) < ((decimal?)border2.Attribute(W.sz) ?? 0))
            {
                BorderOverride(border2, border1);
                return;
            }

            var border1Type = (string?)border1.Attribute(W.val);
            var border2Type = (string?)border2.Attribute(W.val);
            if (BorderTypePriority.ContainsKey(border1Type!) &&
                BorderTypePriority.ContainsKey(border2Type!))
            {
                var border1Pri = BorderTypePriority[border1Type!];
                var border2Pri = BorderTypePriority[border2Type!];
                if (border1Pri < border2Pri)
                {
                    BorderOverride(border2, border1);
                    return;
                }
                if (border2Pri < border1Pri)
                {
                    BorderOverride(border1, border2);
                    return;
                }
            }

            var color1Str = (string?)border1.Attribute(W.color);
            if (color1Str == "auto")
                color1Str = "000000";
            var color2Str = (string?)border2.Attribute(W.color);
            if (color2Str == "auto")
                color2Str = "000000";
            if (color1Str != null && color2Str != null && color1Str != color2Str)
            {
                try
                {
                    var color1 = Convert.ToInt32(color1Str, 16);
                    var color2 = Convert.ToInt32(color2Str, 16);
                    if (color1 < color2)
                    {
                        BorderOverride(border1, border2);
                        return;
                    }
                    if (color2 < color1)
                    {
                        BorderOverride(border2, border1);
                    }
                }
                // if the above throws ArgumentException, FormatException, or OverflowException, then abort
                catch (Exception)
                {
                    // Ignore
                }
            }
        }

        private static void BorderOverride(XElement fromBorder, XElement toBorder)
        {
            // w:val is required on a border element.
            toBorder.Attribute(W.val)!.Value = fromBorder.Attribute(W.val)!.Value;
            if (fromBorder.Attribute(W.color) != null)
                toBorder.SetAttributeValue(W.color, fromBorder.Attribute(W.color)!.Value);
            if (fromBorder.Attribute(W.sz) != null)
                toBorder.SetAttributeValue(W.sz, fromBorder.Attribute(W.sz)!.Value);
            if (fromBorder.Attribute(W.themeColor) != null)
                toBorder.SetAttributeValue(W.themeColor, fromBorder.Attribute(W.themeColor)!.Value);
            if (fromBorder.Attribute(W.themeTint) != null)
                toBorder.SetAttributeValue(W.themeTint, fromBorder.Attribute(W.themeTint)!.Value);
        }

        /// <summary>
        /// Resolve every tab in every story to the advance its stop demands, and annotate the runs
        /// with it. Runs over all content parts, not just the body: a header or footer paragraph of
        /// the shape <c>Last Updated October 2025 [tab] PAGE</c> is the standard legal running
        /// footer, and an unannotated tab collapses to zero width — which does not merely
        /// mis-position the page number, it paints it on top of the date (issue #688). Paginated
        /// mode renders those stories, so their tabs have to resolve like the body's.
        /// </summary>
        private static void CalculateSpanWidthForTabs(WordprocessingDocument wordDoc, bool includeDeletedText)
        {
            // w:defaultTabStop in settings. Settings is optional in OOXML — Word opens
            // packages without word/settings.xml fine. Missing DocumentSettingsPart used
            // to throw ArgumentNullException("part") via GetXDocument and abort conversion
            // for the bulk of minimal fixtures (id_paraid_overflow / style demos).
            // MainDocumentPart is non-null by this point in ConvertToHtml (used directly below).
            var defaultTabStop = DefaultTabStopTwips;
            var sxd = GetSettingsXDocumentOrDefault(wordDoc);
            if (sxd != null)
            {
                // w:defaultTabStop is a direct child of w:settings (not nested).
                var defaultTabStopValue = (string?)sxd.Root?.Element(W.defaultTabStop)?.Attribute(W.val);
                if (defaultTabStopValue != null)
                    defaultTabStop = WordprocessingMLUtil.StringToTwips(defaultTabStopValue);
            }
            // A zero interval means no automatic stops: Word gives a tab past the last custom stop
            // no width (issue #1269, docs/ooxml_corner_cases.md). A negative value is schema-invalid
            // (ST_TwipsMeasure) and Word's minimum is 0, so it is read as 0.
            if (defaultTabStop < 0)
                defaultTabStop = 0;

            // The width a paragraph's lines wrap at. Body paragraphs take their own section's
            // text width (resolved at w:body); running stories and notes take the final section's.
            // Other parts (comments) render outside the text column, so their width is unknown.
            var mainBody = wordDoc.MainDocumentPart!.GetXDocument().Root?.Element(W.body);
            int? finalSectionWidth = mainBody == null ? null : SectionTextWidthTwips(FinalSectionProperties(mainBody));
            foreach (var part in wordDoc.ContentParts())
            {
                var root = part.GetXDocument().Root;
                if (root == null) continue;

                int? partLineWidth = part is HeaderPart or FooterPart or FootnotesPart or EndnotesPart
                    ? finalSectionWidth
                    : null;
                var newRoot = (XElement)CalculateSpanWidthTransform(root, defaultTabStop, partLineWidth, includeDeletedText);
                // Measurement rebuilds the tree; rendering still needs the same font-table context.
                if (root.Annotation<FontTableFallbacks>() is { } fallbacks)
                    newRoot.AddAnnotation(fallbacks);
                root.ReplaceWith(newRoot);
                part.PutXDocument();
            }
        }

        /// <summary>Where a decimal stop aligns a text: at its first point, or else where its first number ends.</summary>
        private static readonly Regex DecimalAlignmentPoint = new(@"\.|(?<=[0-9])[^0-9,]", RegexOptions.CultureInvariant);

        // TODO: Refactor. This method is way too long.
        [SuppressMessage("ReSharper", "FunctionComplexityOverflow")]
        private static object CalculateSpanWidthTransform(XNode node, int defaultTabStop, int? lineWidthTwips, bool includeDeletedText)
        {
            var element = node as XElement;
            if (element == null) return node;

            if (element.Name == W.body)
                return CalculateSpanWidthForBody(element, defaultTabStop, includeDeletedText);
            if (element.Name == W.tc)
                lineWidthTwips = CellTextWidthTwips(element) ?? lineWidthTwips;
            else if (element.Name == W.txbxContent)
                lineWidthTwips = TextBoxTextWidthTwips(element);

            // if it is not a paragraph or if there are no tabs in the paragraph,
            // then no need to continue processing.
            if (element.Name != W.p ||
                !element.DescendantsTrimmed(W.txbxContent).Where(d => d.Name == W.r).Elements(W.tab).Any())
            {
                // TODO: Revisit. Can we just return the node if it is a paragraph that does not have any tab?
                return new XElement(element.Name,
                    element.Attributes(),
                    AlignsWithoutTab(element) || element.Name == W.p && element.DescendantsTrimmed(W.txbxContent).Any(d => d.Name == W.ptab) ? TabStops(element, defaultTabStop) : null,
                    element.Nodes().Select(n => CalculateSpanWidthTransform(n, defaultTabStop, lineWidthTwips, includeDeletedText)));
            }

            var clonedPara = new XElement(element);

            var leftInTwips = 0;
            var firstInTwips = 0;

            // Check both accumulated properties (pt:pPr) and original properties (w:pPr)
            // Accumulated properties take priority as they include merged styles from numbering levels
            var ind = clonedPara.Elements(PtOpenXml.pPr).Elements(W.ind).FirstOrDefault()
                ?? clonedPara.Elements(W.pPr).Elements(W.ind).FirstOrDefault();
            if (ind != null)
            {
                var left = WordprocessingMLUtil.AttributeToTwips(WordprocessingMLUtil.IndLeadingAttribute(ind));
                if (left != null)
                    leftInTwips = (int)left;

                var firstLine = 0;
                var firstLineAtt = WordprocessingMLUtil.AttributeToTwips(ind.Attribute(W.firstLine));
                if (firstLineAtt != null)
                    firstLine = (int)firstLineAtt;

                var hangingAtt = WordprocessingMLUtil.AttributeToTwips(ind.Attribute(W.hanging));
                if (hangingAtt != null)
                    firstLine = -(int)hangingAtt;

                firstInTwips = leftInTwips + firstLine;
            }
            var rightInTwips = ind == null
                ? 0
                : (int)(WordprocessingMLUtil.AttributeToTwips(WordprocessingMLUtil.IndTrailingAttribute(ind)) ?? 0);
            int? lineEndTwips = lineWidthTwips - rightInTwips;

            // calculate the tab stops, in twips
            // Check accumulated properties (pt:pPr) first as they include tabs from numbering levels
            var tabs = clonedPara
                .Elements(PtOpenXml.pPr)
                .Elements(W.tabs)
                .FirstOrDefault()
                ?? clonedPara
                    .Elements(W.pPr)
                    .Elements(W.tabs)
                    .FirstOrDefault();

            if (tabs == null)
            {
                if (leftInTwips == 0)
                {
                    tabs = new XElement(W.tabs, AutomaticTabStops(0, defaultTabStop));
                }
                else
                {
                    tabs = new XElement(W.tabs,
                        new XElement(W.tab,
                            new XAttribute(W.val, "left"),
                            new XAttribute(W.pos, leftInTwips)));
                    tabs = AddDefaultTabsAfterLastTab(tabs, defaultTabStop);
                }
            }
            else
            {
                if (leftInTwips != 0)
                {
                    tabs.Add(
                        new XElement(W.tab,
                            new XAttribute(W.val, "left"),
                            new XAttribute(W.pos, leftInTwips)));
                }
                tabs = AddDefaultTabsAfterLastTab(tabs, defaultTabStop);
            }

            var proportionalTabPrefixes = !IsBidi(element);
            foreach (var stop in tabs.Elements(W.tab))
            {
                var alignment = (string?)stop.Attribute(W.val);
                if (alignment is not ("left" or "start" or "right" or "end"))
                {
                    proportionalTabPrefixes = false;
                    break;
                }
            }
            var twipCounter = firstInTwips;
            // The furthest stop a right-aligned stretch on the current line ended on.
            var rightStopReached = 0;
            // Where the text since the last tab or break began; null until that text starts.
            int? stretchStart = firstInTwips;
            XElement? lastTab = null;
            var contentToMeasure = element.DescendantsTrimmed(z => z.Name == W.txbxContent || z.Name == W.pPr || z.Name == W.rPr ||
                z.Attribute(HiddenFieldInstructionAttribute) != null ||
                (!includeDeletedText && (z.Name == W.del || z.Name == W.moveFrom)))
                .Where(z => z.Attribute(HiddenFieldInstructionAttribute) == null).ToArray();
            var currentElementIdx = 0;
            while (true)
            {
                var currentElement = contentToMeasure[currentElementIdx];

                if (currentElement.Name == W.br)
                {
                    twipCounter = leftInTwips;
                    stretchStart = null;
                    rightStopReached = 0;

                    currentElementIdx++;
                    if (currentElementIdx >= contentToMeasure.Length)
                        break; // we're done
                }

                if (currentElement.Name == W.tab)
                {
                    lastTab = currentElement;
                    var runContainingTabToReplace = currentElement.Parent!; // a w:tab always has a w:r parent
                    var fontNameAtt = runContainingTabToReplace.Attribute(PtOpenXml.pt + "FontName") ??
                                      runContainingTabToReplace.Ancestors(W.p).FirstOrDefault()?.Attribute(PtOpenXml.pt + "FontName");

                    // Text that ran past the line wrapped: the tab advances from the pen on the last
                    // line, not from where one unwrapped line would end (issue #891). A stretch
                    // right-aligned on a stop inside the right indent ends past the line end without
                    // wrapping, so the pen may reach that stop (issue #1285).
                    var wrappedFromIndent = false;
                    if (lineEndTwips is { } lineEnd && twipCounter > Math.Max(lineEnd, rightStopReached))
                    {
                        wrappedFromIndent = (stretchStart ?? twipCounter) == leftInTwips;
                        twipCounter = PenAfterWrapping(contentToMeasure, currentElementIdx,
                            firstInTwips, leftInTwips, lineEnd);
                        currentElement.SetAttributeValue(PtOpenXml.TabAfterWrappedText, true);
                        rightStopReached = 0;
                    }
                    stretchStart = null;

                    var testAmount = twipCounter;

                    // Automatic stops continue across the line without end: past the ones generated
                    // up front, the next is the first interval multiple beyond the pen. With a zero
                    // interval there is none, and the tab advances nothing (issue #1269).
                    var tabAfterText = tabs
                        .Elements(W.tab)
                        .FirstOrDefault(t => WordprocessingMLUtil.StringToTwips((string)t.Attribute(W.pos)!) > testAmount)
                        ?? AutomaticTabStops(testAmount, defaultTabStop).FirstOrDefault()
                        ?? new XElement(W.tab,
                            new XAttribute(W.val, "left"),
                            new XAttribute(W.pos, testAmount));

                    var tabVal = (string?)tabAfterText.Attribute(W.val);
                    if (tabVal == "right" || tabVal == "end")
                    {
                        var textAfterElements = contentToMeasure
                            .Skip(currentElementIdx + 1);

                        // take all the content until another tab, br, or cr
                        var textElementsToMeasure = textAfterElements
                            .TakeWhile(z =>
                                z.Name != W.tab &&
                                z.Name != W.br &&
                                z.Name != W.cr)
                            .ToList();

                        // Following text can have a different size or font from the tab run.
                        var widthOfTextAfterTab = textElementsToMeasure
                            .Where(t => t.Name == W.t || t.Name == W.delText)
                            .Sum(t => AlignedTextWidthInTwips(t.Parent!, t.Value, fontNameAtt));
                        var delta2 = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) - widthOfTextAfterTab - twipCounter;
                        if (delta2 < 0)
                            delta2 = 0;
                        currentElement.Add(
                            new XAttribute(PtOpenXml.TabWidth,
                                TabWidthValue(delta2)),
                            new XAttribute(PtOpenXml.TabAlignment, "right"),
                            new XAttribute(TabFollowingWidthAttribute, TabWidthValue(widthOfTextAfterTab)),
                            GetLeader(tabAfterText));
                        var stopTwips = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!);
                        twipCounter = Math.Max(stopTwips, twipCounter + widthOfTextAfterTab);
                        // A following stretch wider than the line must wrap as ordinary runs,
                        // not become an unbounded atomic flex box. Preserve authored overhangs.
                        if (lineWidthTwips is { } followingLineEnd && twipCounter > Math.Max(followingLineEnd, stopTwips))
                            currentElement.SetAttributeValue(TabFollowingTextWrapsAttribute, true);
                        rightStopReached = Math.Max(rightStopReached, stopTwips);
                        // A right stop may lie inside the right indent or past the column edge: the
                        // right-aligned text then ends past the line, on the stop. Text estimated to
                        // run past the stop gets no more room than at a stop inside the line.
                        if (lineEndTwips is { } end && stopTwips > end)
                            currentElement.SetAttributeValue(TabOverhangAttribute, TabWidthValue(stopTwips - end));
                        // The wrapped text began at the left indent, where its later lines begin too,
                        // so it can wrap inside one box that reaches from there to the stop.
                        if (wrappedFromIndent)
                            currentElement.SetAttributeValue(TabWrappedSegmentWidthAttribute,
                                TabWidthValue(stopTwips - leftInTwips));

                        var lastElement = textElementsToMeasure.LastOrDefault();
                        if (lastElement == null)
                            break; // we're done

                        currentElementIdx = Array.IndexOf(contentToMeasure, lastElement) + 1;
                        if (currentElementIdx >= contentToMeasure.Length)
                            break; // we're done

                        continue;
                    }
                    if (tabVal == "decimal")
                    {
                        var textAfterElements = contentToMeasure
                            .Skip(currentElementIdx + 1);

                        // take all the content until another tab, br, or cr
                        var textElementsToMeasure = textAfterElements
                            .TakeWhile(z =>
                                z.Name != W.tab &&
                                z.Name != W.br &&
                                z.Name != W.cr)
                            .ToList();

                        var textAfterTab = textElementsToMeasure
                            .Where(z => (z.Name == W.t || z.Name == W.delText))
                            .Select(t => (string)t)
                            .StringConcatenate();

                        if (DecimalAlignmentPoint.Match(textAfterTab) is { Success: true } point)
                        {
                            var mantissa = textAfterTab[..point.Index];

                            var dummyRun4 = new XElement(W.r,
                                fontNameAtt,
                                runContainingTabToReplace.Elements(W.rPr),
                                new XElement(W.t, mantissa));

                            var widthOfMantissa = CalcWidthOfRunInTwips(dummyRun4);
                            var delta2 = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) - widthOfMantissa - twipCounter;
                            if (delta2 < 0)
                                delta2 = 0;
                            currentElement.Add(
                                new XAttribute(PtOpenXml.TabWidth,
                                    TabWidthValue(delta2)),
                                new XAttribute(PtOpenXml.TabAlignment, "decimal"),
                                GetLeader(tabAfterText));

                            var decims = textAfterTab[point.Index..];
                            dummyRun4 = new XElement(W.r,
                                fontNameAtt,
                                runContainingTabToReplace.Elements(W.rPr),
                                new XElement(W.t, decims));

                            var widthOfDecims = CalcWidthOfRunInTwips(dummyRun4);
                            twipCounter = Math.Max(WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) + widthOfDecims, twipCounter + widthOfMantissa + widthOfDecims);

                            var lastElement = textElementsToMeasure.LastOrDefault();
                            if (lastElement == null)
                                break; // we're done

                            currentElementIdx = Array.IndexOf(contentToMeasure, lastElement) + 1;
                            if (currentElementIdx >= contentToMeasure.Length)
                                break; // we're done

                            continue;
                        }
                        else
                        {
                            var dummyRun2 = new XElement(W.r,
                                fontNameAtt,
                                runContainingTabToReplace.Elements(W.rPr),
                                new XElement(W.t, textAfterTab));

                            var widthOfTextAfterTab = CalcWidthOfRunInTwips(dummyRun2);
                            var delta2 = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) - widthOfTextAfterTab - twipCounter;
                            if (delta2 < 0)
                                delta2 = 0;
                            currentElement.Add(
                                new XAttribute(PtOpenXml.TabWidth,
                                    TabWidthValue(delta2)),
                                new XAttribute(PtOpenXml.TabAlignment, "decimal"),
                                GetLeader(tabAfterText));
                            twipCounter = Math.Max(WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!), twipCounter + widthOfTextAfterTab);

                            var lastElement = textElementsToMeasure.LastOrDefault();
                            if (lastElement == null)
                                break; // we're done

                            currentElementIdx = Array.IndexOf(contentToMeasure, lastElement) + 1;
                            if (currentElementIdx >= contentToMeasure.Length)
                                break; // we're done

                            continue;
                        }
                    }
                    if ((string?)tabAfterText.Attribute(W.val) == "center")
                    {
                        var textAfterElements = contentToMeasure
                            .Skip(currentElementIdx + 1);

                        // take all the content until another tab, br, or cr
                        var textElementsToMeasure = textAfterElements
                            .TakeWhile(z =>
                                z.Name != W.tab &&
                                z.Name != W.br &&
                                z.Name != W.cr)
                            .ToList();

                        var textAfterTab = textElementsToMeasure
                            .Where(z => (z.Name == W.t || z.Name == W.delText))
                            .Select(t => (string)t)
                            .StringConcatenate();

                        var dummyRun4 = new XElement(W.r,
                            fontNameAtt,
                            runContainingTabToReplace.Elements(W.rPr),
                            new XElement(W.t, textAfterTab));

                        var widthOfText = CalcWidthOfRunInTwips(dummyRun4);
                        var delta2 = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) - (widthOfText / 2) - twipCounter;
                        if (delta2 < 0)
                            delta2 = 0;
                        currentElement.Add(
                            new XAttribute(PtOpenXml.TabWidth,
                                TabWidthValue(delta2)),
                            new XAttribute(PtOpenXml.TabAlignment, "center"),
                            GetLeader(tabAfterText));
                        twipCounter = Math.Max(WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) + widthOfText / 2, twipCounter + widthOfText);

                        var lastElement = textElementsToMeasure.LastOrDefault();
                        if (lastElement == null)
                            break; // we're done

                        currentElementIdx = Array.IndexOf(contentToMeasure, lastElement) + 1;
                        if (currentElementIdx >= contentToMeasure.Length)
                            break; // we're done

                        continue;
                    }
                    if (tabVal == "left" || tabVal == "start" || tabVal == "num")
                    {
                        var delta = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!) - twipCounter;
                        currentElement.Add(
                            new XAttribute(PtOpenXml.TabWidth,
                                TabWidthValue(delta)),
                            new XAttribute(PtOpenXml.TabAlignment, "left"),
                            GetLeader(tabAfterText));
                        twipCounter = WordprocessingMLUtil.StringToTwips((string)tabAfterText.Attribute(W.pos)!);

                        currentElementIdx++;
                        if (currentElementIdx >= contentToMeasure.Length)
                            break; // we're done

                        continue;
                    }
                }

                if (currentElement.Name == W.t || currentElement.Name == W.delText)
                {
                    stretchStart ??= twipCounter;
                    // Measure text width to properly position subsequent tabs
                    // Uses estimation fallback when fonts are unavailable (Azure, WASM)
                    var runContainingTabToReplace = currentElement.Parent!; // a w:t always has a w:r parent
                    var paragraphForRun = runContainingTabToReplace.Ancestors(W.p).First();
                    var fontNameAtt = runContainingTabToReplace.Attribute(PtOpenXml.FontName) ??
                                      paragraphForRun.Attribute(PtOpenXml.FontName);
                    var languageTypeAtt = runContainingTabToReplace.Attribute(PtOpenXml.LanguageType) ??
                                          paragraphForRun.Attribute(PtOpenXml.LanguageType);

                    var dummyRun3 = new XElement(W.r, fontNameAtt, languageTypeAtt,
                        runContainingTabToReplace.Elements(W.rPr),
                        currentElement);
                    // A generated list-number run measures with the narrow-glyph-aware estimate
                    // so its suffix tab resolves against a realistic pen position (issue #415).
                    var widthOfText = CalcWidthOfRunInTwips(dummyRun3,
                        isListMarker: runContainingTabToReplace.Attribute(PtOpenXml.ListItemRun) != null,
                        isTabPrefix: proportionalTabPrefixes, fontOwner: runContainingTabToReplace);

                    currentElement.Add(new XAttribute(PtOpenXml.TabWidth,
                        TabWidthValue(widthOfText)));
                    twipCounter += widthOfText;

                    currentElementIdx++;
                    if (currentElementIdx >= contentToMeasure.Length)
                        break; // we're done

                    continue;
                }

                currentElementIdx++;
                if (currentElementIdx >= contentToMeasure.Length)
                    break; // we're done
            }

            // A short stretch after an overhanging right stop can stay beside it, but longer text
            // after the final left tab must wrap back into the column. Keep that paragraph on the
            // ordinary flow path instead of putting its tail in an unbounded no-wrap box.
            if (lastTab != null && (string?)lastTab.Attribute(PtOpenXml.TabAlignment) == "left" &&
                lineWidthTwips is { } columnEnd && lineEndTwips is { } paragraphEnd &&
                rightStopReached > paragraphEnd && twipCounter > columnEnd)
                lastTab.SetAttributeValue(TabFollowingTextWrapsAttribute, true);

            return new XElement(element.Name,
                element.Attributes(),
                TabStops(element, defaultTabStop),
                element.Nodes().Select(n => CalculateSpanWidthTransform(n, defaultTabStop, lineWidthTwips, includeDeletedText)));
        }

        private static XElement? ResolvedParagraphProperty(XElement paragraph, XName name) =>
            paragraph.Elements(PtOpenXml.pPr).Elements(name).FirstOrDefault() ?? paragraph.Elements(W.pPr).Elements(name).FirstOrDefault();

        private static IEnumerable<XElement> OwnTabStops(XElement paragraph) =>
            (ResolvedParagraphProperty(paragraph, W.tabs)?.Elements(W.tab) ?? Enumerable.Empty<XElement>())
                .Where(stop => (string?)stop.Attribute(W.val) is not ("clear" or "bar"));

        /// <summary>A table cell's paragraph whose one tab stop is a decimal one is aligned on it without a tab.</summary>
        private static bool AlignsWithoutTab(XElement element) => element.Name == W.p &&
            element.Ancestors().FirstOrDefault(a => a.Name == W.tc || a.Name == W.txbxContent)?.Name == W.tc &&
            OwnTabStops(element).Take(2).ToList() is [var stop] && (string?)stop.Attribute(W.val) == "decimal";

        /// <summary>The paragraph's left indent, the automatic stops' interval and its own stops, in twips: what
        /// <c>npm/src/tab-stops.ts</c> needs to put text on its stops from the glyphs' real places. The widths given to tabs
        /// here come from estimated text widths.</summary>
        private static XAttribute TabStops(XElement paragraph, int defaultTabStop)
        {
            var left = ResolvedParagraphProperty(paragraph, W.ind) is { } ind
                ? (int?)WordprocessingMLUtil.AttributeToTwips(WordprocessingMLUtil.IndLeadingAttribute(ind)) : null;
            return new XAttribute(TabStopsAttribute, string.Join(" ", new[] { $"{left ?? 0} {defaultTabStop}" }.Concat(
                OwnTabStops(paragraph).Select(stop => WordprocessingMLUtil.StringToTwips((string)stop.Attribute(W.pos)!) +
                    TabKind((string?)stop.Attribute(W.val))))));
        }

        private static string TabKind(string? alignment) =>
            alignment switch { "center" => "c", "right" or "end" => "r", "decimal" => "d", _ => "" };

        /// <summary>Pages put the text after a tab on its stop, in paragraphs that run from left to right.</summary>
        private static bool StatesTabStops(WmlToHtmlConverterSettings settings, XElement paragraph) =>
            settings.RenderPagination == PaginationMode.Paginated && paragraph.Attribute(TabStopsAttribute) != null && !IsBidi(paragraph);

        /// <summary>
        /// Run the tab pass over a body, giving each block the text width of the section it belongs
        /// to: a paragraph carrying <c>w:sectPr</c> closes a section, and the body's own
        /// <c>w:sectPr</c> governs everything after the last such paragraph.
        /// </summary>
        private static XElement CalculateSpanWidthForBody(XElement body, int defaultTabStop, bool includeDeletedText)
        {
            var children = body.Nodes().ToList();
            var widths = new int?[children.Count];
            int? width = SectionTextWidthTwips(body.Element(W.sectPr));
            for (var i = children.Count - 1; i >= 0; i--)
            {
                if (children[i] is XElement { } block && block.Name == W.p &&
                    (block.Elements(W.pPr).Elements(W.sectPr).FirstOrDefault()
                     ?? block.Elements(PtOpenXml.pPr).Elements(W.sectPr).FirstOrDefault()) is { } sectPr)
                    width = SectionTextWidthTwips(sectPr);
                widths[i] = width;
            }
            return new XElement(body.Name, body.Attributes(),
                children.Select((n, i) => CalculateSpanWidthTransform(n, defaultTabStop, widths[i], includeDeletedText)));
        }

        private static XElement? FinalSectionProperties(XElement body) =>
            body.Element(W.sectPr)
            ?? body.Elements(W.p).LastOrDefault()?.Elements(W.pPr).Elements(W.sectPr).FirstOrDefault();

        /// <summary>The width of one text column of a section, in twips: page width less the left and
        /// right margins and the gutter, divided among equal-width columns. A missing
        /// <c>w:sectPr</c> is US Letter with one-inch margins, as elsewhere in the converter.</summary>
        private static int SectionTextWidthTwips(XElement? sectPr)
        {
            static int Twips(XElement? element, XName attribute, int fallback) =>
                (int)(WordprocessingMLUtil.AttributeToTwips(element?.Attribute(attribute)) ?? fallback);

            var pgMar = sectPr?.Element(W.pgMar);
            var width = Twips(sectPr?.Element(W.pgSz), W._w, 12240)
                        - Twips(pgMar, W.left, 1440) - Twips(pgMar, W.right, 1440) - Twips(pgMar, W.gutter, 0);
            var cols = sectPr?.Element(W.cols);
            var count = (int?)cols?.Attribute(W.num) ?? 1;
            if (count > 1)
                width = (width - Twips(cols, W.space, 720) * (count - 1)) / count;
            return Math.Max(width, 0);
        }

        /// <summary>
        /// A table cell's margin on one physical side, in twips: its <c>w:tcMar</c>, else its table's
        /// <c>w:tblCellMar</c>, else zero. The table's margins already carry its style's, and those of
        /// the document's default table style when it names none (<see cref="ResolveTableIndentInputs"/>);
        /// Word gives a cell that inherits no margin from anywhere none at all (issue #1219). Left and
        /// right also answer to the logical <c>w:start</c>/<c>w:end</c>, which swap in an RTL table.
        /// </summary>
        private static decimal CellMarginTwips(XElement tc, XName side)
        {
            var table = tc.Ancestors(W.tbl).FirstOrDefault();
            var rtlTable = IsOnOffPropertyEnabled(table?.Element(W.tblPr)?.Element(W.bidiVisual));
            var logical = side == W.left ? (rtlTable ? W.end : W.start)
                : side == W.right ? (rtlTable ? W.start : W.end) : side;
            var cellMargins = tc.Element(W.tcPr)?.Element(W.tcMar);
            var tableMargins = table?.Element(W.tblPr)?.Element(W.tblCellMar);
            var margin = new[] { cellMargins?.Element(logical), cellMargins?.Element(side),
                    tableMargins?.Element(logical), tableMargins?.Element(side) }
                .FirstOrDefault(m => m != null && (string?)m.Attribute(W.type) is null or "dxa" or "nil");
            return (string?)margin?.Attribute(W.type) == "nil"
                ? 0m
                : WordprocessingMLUtil.AttributeToTwips(margin?.Attribute(W._w)) ?? 0m;
        }

        /// <summary>
        /// The <c>w:gridCol</c>s a table cell spans; null when the table's grid does not cover the cell.
        /// </summary>
        private static List<XElement>? SpannedGridColumns(XElement tc)
        {
            var tr = tc.Ancestors(W.tr).FirstOrDefault();
            var tbl = tc.Ancestors(W.tbl).FirstOrDefault();
            if (tr == null || tbl == null)
                return null;

            static int Span(XElement cell) =>
                (int?)cell.Elements(W.tcPr).Elements(W.gridSpan).Attributes(W.val).FirstOrDefault() ?? 1;

            var gridColumns = tbl.Elements(W.tblGrid).Elements(W.gridCol).ToList();
            var column = ((int?)tr.Elements(W.trPr).Elements(W.gridBefore).Attributes(W.val).FirstOrDefault() ?? 0)
                         + tr.Descendants(W.tc)
                             .Where(c => c.Ancestors(W.tr).First() == tr)
                             .TakeWhile(c => c != tc)
                             .Sum(Span);
            var span = Span(tc);
            return column >= 0 && span > 0 && column <= gridColumns.Count - span
                ? gridColumns.Skip(column).Take(span).ToList() : null;
        }

        private static bool IsZeroWidthFixedCell(XElement tc)
        {
            var width = tc.Elements(W.tcPr).Elements(W.tcW).FirstOrDefault();
            return (string?)width?.Attribute(W.type) == "dxa"
                && WordprocessingMLUtil.AttributeToTwips(width?.Attribute(W._w)) == 0
                && tc.Ancestors(W.tbl).FirstOrDefault() is { } table && IsFixedLayoutTable(table)
                && SpannedGridColumns(tc) is { Count: > 0 } columns
                && columns.All(c => WordprocessingMLUtil.AttributeToTwips(c.Attribute(W._w)) == 0);
        }

        // A text-box story wraps at its own rendered content width, independently of the
        // surrounding paragraph or table. Unknown dimensions retain the existing unknown-width path.
        private static int? TextBoxTextWidthTwips(XElement content)
        {
            decimal width;
            var owner = content.Ancestors().FirstOrDefault(e => e.Name == W.drawing || e.Name == W.pict || e.Name == W._object);
            var drawing = owner?.Name == W.drawing ? owner : null;
            var container = drawing?.Elements().FirstOrDefault(e => e.Name == WP.inline || e.Name == WP.anchor);
            if (container?.Name == WP.anchor
                && DrawingRelativeSize(container.Element(WP14.sizeRelH), WP14.pctWidth)?.Percentage > 0)
                return null; // Pagination resolves the final width from the page/margin reference.
            if ((long?)container?.Element(WP.extent)?.Attribute(NoNamespace.cx) is { } extent)
            {
                var body = drawing!.Descendants(WPS.bodyPr).FirstOrDefault();
                // Negative padding and border widths are rejected by CSS, so they consume no width.
                width = ((decimal)extent - Math.Max(0L, (long?)body?.Attribute("lIns") ?? 0)
                    - Math.Max(0L, (long?)body?.Attribute("rIns") ?? 0)) / 635m;
                var line = drawing.Descendants(WPS.spPr).Elements(A.ln).FirstOrDefault();
                if (IsHexColor((string?)line?.Element(A.solidFill)?.Element(A.srgbClr)?.Attribute("val")))
                    width -= 2m * Math.Max(0L, (long?)line!.Attribute("w") ?? 12700) / 635m;
            }
            else if (content.Ancestors().FirstOrDefault(IsVmlShape) is { } shape
                && WidthInPoints(((string?)shape.Attribute("style") ?? "").Split(';')) is { } points
                && float.IsFinite(points))
            {
                width = (decimal)Math.Clamp(points, -int.MaxValue, int.MaxValue) * 20m;
                if (NormalizeVmlCssColor((string?)shape.Attribute("strokecolor")) != null) width -= 40m;
            }
            else return null;
            return (int)Math.Clamp(decimal.Round(width), 1m, int.MaxValue);
        }

        /// <summary>
        /// The width a table cell's paragraphs wrap at, in twips: the grid columns the cell spans
        /// (or its <c>w:tcW</c> when the grid does not cover it), less its left and right margins
        /// (<see cref="CellMarginTwips"/>).
        /// Null when neither the grid nor an absolute <c>w:tcW</c> gives a width.
        /// </summary>
        private static int? CellTextWidthTwips(XElement tc)
        {
            var tbl = tc.Ancestors(W.tbl).FirstOrDefault();
            if (tbl == null)
                return null;
            if (IsZeroWidthFixedCell(tc))
                return 20; // The one-point content width excludes the cell's padding.

            int width;
            var tcW = tc.Elements(W.tcPr).Elements(W.tcW).FirstOrDefault();
            var spanned = SpannedGridColumns(tc)?
                .Select(c => (int)(WordprocessingMLUtil.AttributeToTwips(c.Attribute(W._w)) ?? 0)).ToList();
            if (spanned != null && spanned.All(w => w > 0))
                width = spanned.Sum();
            else if (tcW != null && ((string?)tcW.Attribute(W.type) ?? "dxa") == "dxa"
                     && WordprocessingMLUtil.AttributeToTwips(tcW.Attribute(W._w)) is { } absolute)
                width = (int)absolute;
            else
                return null;

            var borders = tc.Annotation<ExactTableCellBorders>();
            var left = Math.Max(CellMarginTwips(tc, W.left), (borders?.Left ?? 0m) * 10m);
            var right = Math.Max(CellMarginTwips(tc, W.right), (borders?.Right ?? 0m) * 10m);
            return Math.Max(width - (int)decimal.Ceiling(left + right), 0);
        }

        /// <summary>
        /// Where the pen stands when it reaches <c>contentToMeasure[tabIndex]</c>, if the text since
        /// the line began wraps at <paramref name="lineEnd"/>: words are laid greedily, a word that
        /// does not fit moves to a new line starting at <paramref name="leftIndent"/>, and trailing
        /// spaces hang past the edge as they do in Word. Earlier tabs keep the advance already
        /// resolved for them.
        /// </summary>
        private static int PenAfterWrapping(XElement[] contentToMeasure, int tabIndex,
            int firstLineStart, int leftIndent, int lineEnd)
        {
            var start = tabIndex;
            while (start > 0 && contentToMeasure[start - 1].Name != W.br && contentToMeasure[start - 1].Name != W.cr)
                start--;
            var pen = start == 0 ? firstLineStart : leftIndent;
            var lineStart = pen;

            void Place(int visibleWidth, int fullWidth)
            {
                if (pen + visibleWidth > lineEnd && pen > lineStart)
                    pen = lineStart = leftIndent;
                pen += fullWidth;
            }

            for (var i = start; i < tabIndex; i++)
            {
                var element = contentToMeasure[i];
                if (element.Name == W.tab)
                {
                    var advance = (int)Math.Round(((decimal?)element.Attribute(PtOpenXml.TabWidth) ?? 0m) * 1440m);
                    Place(advance, advance);
                }
                else if (element.Name == W.t || element.Name == W.delText)
                {
                    var run = element.Parent!;
                    var paragraph = run.Ancestors(W.p).First();
                    int Measure(string text) => CalcWidthOfRunInTwips(new XElement(W.r,
                        run.Attribute(PtOpenXml.FontName) ?? paragraph.Attribute(PtOpenXml.FontName),
                        run.Attribute(PtOpenXml.LanguageType) ?? paragraph.Attribute(PtOpenXml.LanguageType),
                        run.Elements(W.rPr),
                        new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text)));

                    foreach (System.Text.RegularExpressions.Match word in
                             System.Text.RegularExpressions.Regex.Matches(element.Value, @"\s*\S+\s*"))
                    {
                        var visible = word.Value.TrimEnd();
                        Place(Measure(visible), Measure(word.Value));
                    }
                }
            }
            return pen;
        }

        private static XAttribute? GetLeader(XElement tabAfterText)
        {
            var leader = (string?)tabAfterText.Attribute(W.leader);
            if (leader == null)
                return null;
            return new XAttribute(PtOpenXml.Leader, leader);
        }

        private static XElement AddDefaultTabsAfterLastTab(XElement tabs, int defaultTabStop)
        {
            var lastTabElement = tabs
                .Elements(W.tab)
                .Where(t => (string?)t.Attribute(W.val) != "clear" && (string?)t.Attribute(W.val) != "bar")
                .OrderBy(t => WordprocessingMLUtil.StringToTwips((string)t.Attribute(W.pos)!))
                .LastOrDefault();
            if (lastTabElement != null)
            {
                var tempTabs = new XElement(W.tabs,
                    tabs.Elements().Where(t => (string?)t.Attribute(W.val) != "clear" && (string?)t.Attribute(W.val) != "bar"),
                    AutomaticTabStops(WordprocessingMLUtil.StringToTwips((string)lastTabElement.Attribute(W.pos)!), defaultTabStop));
                tempTabs = new XElement(W.tabs,
                    tempTabs.Elements().OrderBy(t => WordprocessingMLUtil.StringToTwips((string)t.Attribute(W.pos)!)));
                return tempTabs;
            }
            else
            {
                tabs = new XElement(W.tabs, AutomaticTabStops(0, defaultTabStop));
            }
            return tabs;
        }

        /// <summary>
        /// The first 100 automatic tab stops after <paramref name="afterTwips"/>: left stops at the
        /// following multiples of the <c>w:defaultTabStop</c> interval. A zero interval has none.
        /// The first index is the floor of the quotient plus one, so a position left of the margin
        /// (a negative indent) does not skip the multiple just after it.
        /// </summary>
        private static IEnumerable<XElement> AutomaticTabStops(int afterTwips, int defaultTabStop) =>
            defaultTabStop <= 0
                ? Enumerable.Empty<XElement>()
                : Enumerable.Range((int)Math.Floor((double)afterTwips / defaultTabStop) + 1, 100)
                    .Select(r => new XElement(W.tab,
                        new XAttribute(W.val, "left"),
                        new XAttribute(W.pos, r * defaultTabStop)));

        private static HashSet<string> KnownFamilies => FontFamilyHelper.KnownFamilies;

        private static int CalcWidthOfRunInTwips(XElement r, bool isListMarker = false, bool isTabPrefix = false,
            XElement? fontOwner = null)
        {
            // A run with no resolvable font (WordprocessingMLUtil.MeasurementFontName returns null) takes
            // the character-width estimate below, the same fallback as an unknown font family; one
            // unmeasurable run must never fail the conversion (issue #847).
            var fontName = WordprocessingMLUtil.MeasurementFontName(r);
            var rPr = r.Element(W.rPr) ?? new XElement(W.rPr);

            var sz = GetFontSize(r) ?? 22m;

            var bold = GetBoolProp(rPr, W.b) || GetBoolProp(rPr, W.bCs);
            var italic = GetBoolProp(rPr, W.i) || GetBoolProp(rPr, W.iCs);

            var textElements = r.DescendantsTrimmed(W.txbxContent)
                .Where(e => (e.Name == W.t || e.Name == W.delText)
                    && !e.AncestorsAndSelf().Any(a => a.Attribute(HiddenFieldInstructionAttribute) != null))
                .ToList();
            var checkboxWidth = textElements.Where(e => e.Attribute(FormCheckboxAttribute) != null)
                .Sum(e => ((decimal?)e.Attribute(FormCheckboxSizeAttribute) ?? sz) * 10m);
            var runText = textElements.Where(e => e.Attribute(FormCheckboxAttribute) == null)
                .Select(t => (string) t)
                .StringConcatenate();

            // FormattingAssembler has already annotated every w:tab with PtOpenXml.TabWidth
            // by the time this rendering path runs.
            var tabLength = r.DescendantsTrimmed(W.txbxContent)
                .Where(e => e.Name == W.tab)
                .Select(t => (decimal)t.Attribute(PtOpenXml.TabWidth)!)
                .Sum();

            if (runText.Length == 0 && tabLength == 0)
                return (int)checkboxWidth;

            // The rendered run's letter spacing also advances the pen, including in
            // the font-estimation path used by WASM. Count text elements before repetition.
            var spacingWidth = new StringInfo(runText).LengthInTextElements *
                ((decimal?)rPr.Element(W.spacing)?.Attribute(W.val) ?? 0m);

            int multiplier = 1;
            if (runText.Length <= 2)
                multiplier = 100;
            else if (runText.Length <= 4)
                multiplier = 50;
            else if (runText.Length <= 8)
                multiplier = 25;
            else if (runText.Length <= 16)
                multiplier = 12;
            else if (runText.Length <= 32)
                multiplier = 6;
            if (multiplier != 1)
            {
                StringBuilder sb = new StringBuilder();
                for (int i = 0; i < multiplier; i++)
                    sb.Append(runText);
                runText = sb.ToString();
            }

            // For unknown fonts, use character-based estimation instead of returning 0.
            // MetricsGetter.GetTextWidth now has estimation fallback for unavailable fonts.
            // If font is completely unknown, use estimation directly.
            int w;
            if (fontName == null || FontFamilyHelper.IsMarkedUnknown(fontName) || !KnownFamilies.Contains(fontName))
            {
                // Proportional fallback fonts need narrow-glyph-aware widths when choosing
                // a stop: a flat average can consume an available left stop (issue #1224).
                // Aligned prefixes use flex tabs to absorb real glyph-width differences.
                // Preserve conservative reservations for following text on complex inline paths,
                // and fixed-pitch advances for the monospace fallback emitted in CSS.
                // Estimates are in points; this method consumes CSS pixels at 96 DPI.
                if (isListMarker || (isTabPrefix && ClassifyFont(fontName ?? "", fontOwner ?? r) != GenericFontFamily.Monospace))
                {
                    w = MetricsGetter.EstimateTextWidth(sz, runText) * 96 / 72;
                }
                else
                {
                    float charWidth = (float)sz * 0.6f / 2f;
                    w = (int)(runText.Length * charWidth * 96f / 72f);
                }
            }
            else
            {
                w = MetricsGetter.GetTextWidth(fontName, bold, italic, sz, runText);
            }

            return (int)Math.Max(0m, w / 96m * 1440m / multiplier + spacingWidth + tabLength * 1440m + checkboxWidth);
        }

        private static void InsertAppropriateNonbreakingSpaces(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings)
        {
            var math = MathContext(wordDoc);
            foreach (var part in wordDoc.ContentParts())
            {
                var pxd = part.GetXDocument();
                var root = pxd.Root;
                if (root == null) return;

                var newRoot = (XElement)InsertAppropriateNonbreakingSpacesTransform(root, settings, math);
                root.ReplaceWith(newRoot);
                part.PutXDocument();
            }
        }

        // We only need to make sure that visually empty w:p elements are translated into non-empty
        // h:p elements, because an h:p with no rendered inline content produces no line box.
        //
        // Ordinary run whitespace stays unchanged: the intrinsic pre-wrap rule preserves its width
        // and its original breaking semantics. An otherwise empty paragraph still needs the literal
        // NBSP placeholder below so HTML produces a line box.
        private static object InsertAppropriateNonbreakingSpacesTransform(XNode node, WmlToHtmlConverterSettings settings, MathRenderingContext math)
        {
            XElement? element = node as XElement;
            if (element != null)
            {
                // child content of run to look for
                // W.br
                // W.cr
                // W.dayLong
                // W.dayShort
                // W.drawing
                // W.monthLong
                // W.monthShort
                // W.noBreakHyphen
                // W.object
                // W.pgNum
                // W.pTab
                // W.separator
                // W.softHyphen
                // W.sym
                // W.t
                // W.tab
                // W.yearLong
                // W.yearShort
                if (element.Name == W.p)
                {
                    // Translate visually empty paragraphs into paragraphs carrying one placeholder
                    // run, so the paragraph mark keeps a line box.
                    //
                    // A `w:t` with no characters is not content. Word commonly serializes a blank
                    // paragraph that way (signature-table spacer rows, for instance), and counting
                    // it left the paragraph with nothing but a span the converter had already
                    // emptied — no line box, a canonical paragraph anchor with zero geometry, and a
                    // strict PageMap rejecting an otherwise-valid document. The emptied span itself
                    // is removed in ProcessParagraph, so both spellings of "blank paragraph" reach
                    // the browser as exactly one placeholder span.
                    //
                    // A floating (wp:anchor) drawing is not content either: it leaves the text flow, and
                    // the paginated view lifts it into the page box, so a paragraph holding nothing else
                    // lost its line. Word and LibreOffice keep the paragraph mark's line (issue #880).
                    // Deleted text shown as Word prints it is content. Counted as empty, a wholly deleted
                    // paragraph got the placeholder after its struck text, which can wrap to a new line.
                    // The Docxodus presentation keeps that placeholder: the editor types into it.
                    bool hasContent = ParagraphHasInFlowContent(element, settings, math) ||
                        (settings.RenderPagination == PaginationMode.Paginated &&
                        element.Elements().Where(e => e.Name != W.pPr).SelectMany(e => InFlowDescendantsAndSelf(e))
                            .Any(e => e.Name == W.br && (string?)e.Attribute(W.type) == "page"
                                && e.Ancestors(W.p).FirstOrDefault() == element));
                    // Structural paragraphs get a one-twip minimum box in ConvertParagraph.
                    // A full-size placeholder would extend beyond it and trip export clipping checks.
                    var sectionMark = hasContent == false && IsSectionMarkOnly(element);
                    if (hasContent == false && element.Attribute(StructuralParagraphAttribute) == null)
                        return new XElement(element.Name,
                            element.Attributes(),
                            new XAttribute(PtOpenXml.EmptyParagraph, true),
                            sectionMark ? new XAttribute(StructuralParagraphAttribute, SectionMarkParagraph) : null,
                            element.Nodes().Select(n => InsertAppropriateNonbreakingSpacesTransform(n, settings, math)),
                            sectionMark ? null : new XElement(W.r,
                                element.Elements(W.pPr).Elements(W.rPr),
                                new XElement(W.t, "\u00A0")));
                }

                return new XElement(element.Name,
                    element.Attributes(),
                    element.Nodes().Select(n => InsertAppropriateNonbreakingSpacesTransform(n, settings, math)));
            }
            return node;
        }

        /// <summary>
        /// Whether an empty paragraph only carries a section break. Word sets its mark at the end of
        /// the preceding paragraph's last line, so it takes no line and no spacing of its own (#1572).
        /// With no paragraph before it (first in its container, after a table, or after another
        /// section's mark), Word gives it a line. Called before the body's final sectPr moves onto
        /// the last paragraph, so only a section break inside the body qualifies.
        /// </summary>
        private static bool IsSectionMarkOnly(XElement paragraph) =>
            Internal.BlockMetadataOps.SectionBreakIn(paragraph) != null
            && paragraph.ElementsBeforeSelf().LastOrDefault(e => !IsBlockBoundaryMarker(e)) is { } previous
            && previous.Name == W.p && Internal.BlockMetadataOps.SectionBreakIn(previous) == null;

        private static bool ParagraphHasInFlowContent(XElement element,
            WmlToHtmlConverterSettings settings, MathRenderingContext math) => element.Elements()
            .Where(e => e.Name != W.pPr).SelectMany(child => InFlowDescendantsAndSelf(child))
            .Any(e => e.Name == W.dayLong || e.Name == W.dayShort || e.Name == W.drawing ||
                e.Name == W.monthLong || e.Name == W.monthShort || e.Name == W.noBreakHyphen ||
                e.Name == W._object || e.Name == W.pgNum || e.Name == W.ptab || e.Name == W.separator ||
                e.Name == W.softHyphen || e.Name == W.sym ||
                ((e.Name == W.t || (e.Name == W.delText && settings.ShowDeletedRevisionContent &&
                    settings.RevisionPresentation == RevisionPresentation.Word)) && e.Value.Length != 0) ||
                e.Name == W.tab || e.Name == W.yearLong || e.Name == W.yearShort ||
                ((e.Name == M.oMath || e.Name == M.oMathPara)
                    && !e.Ancestors().Any(a => a.Name == M.oMath || a.Name == M.oMathPara)
                    && ProcessMath(e, math) != null));

        /// <summary><paramref name="element"/> and its descendants, leaving out hidden runs and
        /// unselected compatibility branches. Floating drawings are excluded unless the caller
        /// inventories all rendered stories rather than just the host paragraph's line.</summary>
        private static IEnumerable<XElement> InFlowDescendantsAndSelf(XElement element, bool includeFloating = false)
        {
            if (element.Attribute(HiddenFieldInstructionAttribute) != null || element.Attribute(HiddenRevisionContentAttribute) != null)
                yield break;
            if (!includeFloating && element.Name == W.drawing && element.Elements(WP.anchor).Any())
                yield break;
            // Match run rendering after formatting assembly has resolved inherited properties.
            // Hidden text cannot supply the paragraph mark's line; keep its ordinary placeholder.
            if (element.Name == W.r && element.Element(W.rPr) is XElement runProperties &&
                GetBoolProp(runProperties, W.vanish) && !GetBoolProp(runProperties, W.specVanish))
                yield break;
            yield return element;
            // Of an mc:AlternateContent, only the branch the renderer selects is content: a drawing
            // in an unselected Choice renders nothing.
            var children = element.Name == MC.AlternateContent
                ? SelectedMarkupBranch(element)?.Elements() ?? Enumerable.Empty<XElement>()
                : element.Elements();
            foreach (var child in children)
                foreach (var descendant in InFlowDescendantsAndSelf(child, includeFloating))
                    yield return descendant;
        }

        // This source inventory belongs to the host, so losing a drawing member during HTML
        // projection cannot also erase its expected paragraphs from export completeness checks.
        private static XAttribute? TextBoxSourceInventory(WmlToHtmlConverterSettings settings, XElement paragraph)
        {
            if (settings.SourceAnchorIdentityProvider == null || !paragraph.Descendants(W.txbxContent).Any()) return null;
            var ids = InFlowDescendantsAndSelf(paragraph, includeFloating: true)
                .Where(element => element.Name == W.p && element.Parent?.Name == W.txbxContent
                    && !IsUnpaintedHiddenParagraph(element)
                    && !element.Ancestors().Any(settings.ImageRepresentations.Contains))
                .Select(settings.SourceAnchorIdentityProvider).OfType<string>().Distinct().ToArray();
            return ids.Length == 0 ? null : new XAttribute("data-docx-required-source-anchors", string.Join(" ", ids));
        }

        private class SectionAnnotation
        {
            public XElement? SectionElement;
            public XElement? DocumentSettings;
        }

        /// <summary>
        /// Represents page dimensions extracted from w:sectPr.
        /// All values are in points (1/72 inch) for CSS compatibility.
        /// </summary>
        private class PageDimensions
        {
            /// <summary>Page width in points (from w:pgSz w:w)</summary>
            public double PageWidthPt { get; set; }

            /// <summary>Page height in points (from w:pgSz w:h)</summary>
            public double PageHeightPt { get; set; }

            /// <summary>Top margin in points (from w:pgMar w:top)</summary>
            public double MarginTopPt { get; set; }

            /// <summary>Right margin in points (from w:pgMar w:right)</summary>
            public double MarginRightPt { get; set; }

            /// <summary>Bottom margin in points (from w:pgMar w:bottom)</summary>
            public double MarginBottomPt { get; set; }

            /// <summary>Left margin in points (from w:pgMar w:left)</summary>
            public double MarginLeftPt { get; set; }

            /// <summary>Header distance in points (from w:pgMar w:header)</summary>
            public double HeaderPt { get; set; }

            /// <summary>Footer distance in points (from w:pgMar w:footer)</summary>
            public double FooterPt { get; set; }

            /// <summary>Content width (page width minus left and right margins)</summary>
            public double ContentWidthPt => PageWidthPt - MarginLeftPt - MarginRightPt;

            /// <summary>Content height (page height minus top and bottom margins)</summary>
            public double ContentHeightPt => PageHeightPt - MarginTopPt - MarginBottomPt;

            /// <summary>
            /// Creates PageDimensions from a w:sectPr element.
            /// Returns US Letter defaults (8.5"x11" with 1" margins) if sectPr is null.
            /// </summary>
            public static PageDimensions FromSectionProperties(XElement? sectPr, XElement? documentSettings = null)
            {
                // Default to US Letter: 8.5" x 11" (612pt x 792pt) with 1" margins (72pt)
                var dims = new PageDimensions
                {
                    PageWidthPt = 612,   // 8.5 inches
                    PageHeightPt = 792,  // 11 inches
                    MarginTopPt = 72,    // 1 inch
                    MarginRightPt = 72,
                    MarginBottomPt = 72,
                    MarginLeftPt = 72,
                    HeaderPt = 36,       // 0.5 inch
                    FooterPt = 36
                };

                if (sectPr == null) return dims;

                // Parse page size (w:pgSz)
                // w:w and w:h are in twips (1/20 of a point, or 1/1440 of an inch)
                var pgSz = sectPr.Element(W.pgSz);
                if (pgSz != null)
                {
                    dims.PageWidthPt = PagePoints(pgSz, W._w) ?? dims.PageWidthPt;
                    dims.PageHeightPt = PagePoints(pgSz, W.h) ?? dims.PageHeightPt;
                }

                // Parse page margins (w:pgMar)
                var pgMar = sectPr.Element(W.pgMar);
                if (pgMar != null)
                {
                    dims.MarginTopPt = MarginPoints(pgMar, W.top, dims.MarginTopPt);
                    dims.MarginRightPt = MarginPoints(pgMar, W.right, dims.MarginRightPt);
                    dims.MarginBottomPt = MarginPoints(pgMar, W.bottom, dims.MarginBottomPt);
                    dims.MarginLeftPt = MarginPoints(pgMar, W.left, dims.MarginLeftPt);
                    dims.HeaderPt = MarginPoints(pgMar, W.header, dims.HeaderPt);
                    dims.FooterPt = MarginPoints(pgMar, W.footer, dims.FooterPt);

                    // The gutter widens the margin on the side the pages are bound at. Bound at the top, it
                    // moves the header down too; facing pages are always bound at a side (ECMA-376 17.15.1.50).
                    var gutter = MarginPoints(pgMar, W.gutter, 0);
                    bool Setting(XName name) => IsOnOffPropertyEnabled(documentSettings?.Element(name));
                    var atTop = Setting(W.gutterAtTop) && !Setting(W.mirrorMargins) && !Setting(W.bookFoldPrinting)
                        && !Setting(W.bookFoldRevPrinting) && !Setting(W.printTwoOnOne);
                    // One that leaves no room for the text is not counted.
                    if (gutter <= 0 || gutter >= (atTop ? dims.ContentHeightPt : dims.ContentWidthPt)) return dims;
                    if (atTop)
                    {
                        dims.MarginTopPt += gutter;
                        dims.HeaderPt += gutter;
                    }
                    else if (IsOnOffPropertyEnabled(sectPr.Element(W.rtlGutter)))
                        dims.MarginRightPt += gutter;
                    else
                        dims.MarginLeftPt += gutter;
                }

                return dims;
            }
        }

        private static void AnnotateForSections(WordprocessingDocument wordDoc)
        {
            var xd = wordDoc.MainDocumentPart!.GetXDocument();

            var document = xd.Root;
            if (document == null) return;

            var body = document.Element(W.body);
            if (body == null) return;

            // move last sectPr into last paragraph
            var lastSectPr = body.Elements(W.sectPr).LastOrDefault();
            if (lastSectPr != null)
            {
                // if the last thing in the document is a table, Word will always insert a paragraph following that.
                var lastPara = body
                    .DescendantsTrimmed(W.txbxContent)
                    .LastOrDefault(p => p.Name == W.p);

                if (lastPara != null)
                {
                    var lastParaProps = lastPara.Element(W.pPr);
                    if (lastParaProps != null)
                        lastParaProps.Add(lastSectPr);
                    else
                        lastPara.Add(new XElement(W.pPr, lastSectPr));

                    lastSectPr.Remove();
                }
            }

            var reverseDescendants = xd.Descendants().Reverse().ToList();
            var documentSettings = SettingsRoot(wordDoc);
            var currentSection = InitializeSectionAnnotation(reverseDescendants);
            currentSection.DocumentSettings = documentSettings;

            foreach (var d in reverseDescendants)
            {
                if (d.Name == W.sectPr && Internal.BlockMetadataOps.IsSectionBreak(d))
                {
                    if (d.Attribute(XNamespace.Xmlns + "w") == null)
                        d.Add(new XAttribute(XNamespace.Xmlns + "w", W.w));

                    currentSection = new SectionAnnotation()
                    {
                        SectionElement = d,
                        DocumentSettings = documentSettings
                    };
                }
                else
                    d.AddAnnotation(currentSection);
            }
        }

        private static SectionAnnotation InitializeSectionAnnotation(IEnumerable<XElement> reverseDescendants)
        {
            var currentSection = new SectionAnnotation()
            {
                SectionElement = reverseDescendants.FirstOrDefault(e => e.Name == W.sectPr && Internal.BlockMetadataOps.IsSectionBreak(e))
            };
            if (currentSection.SectionElement != null &&
                currentSection.SectionElement.Attribute(XNamespace.Xmlns + "w") == null)
                currentSection.SectionElement.Add(new XAttribute(XNamespace.Xmlns + "w", W.w));

            // todo what should the default section props be?
            if (currentSection.SectionElement == null)
                currentSection = new SectionAnnotation()
                {
                    SectionElement = new XElement(W.sectPr,
                        new XAttribute(XNamespace.Xmlns + "w", W.w),
                        new XElement(W.pgSz,
                            new XAttribute(W._w, 12240),
                            new XAttribute(W.h, 15840)),
                        new XElement(W.pgMar,
                            new XAttribute(W.top, 1440),
                            new XAttribute(W.right, 1440),
                            new XAttribute(W.bottom, 1440),
                            new XAttribute(W.left, 1440),
                            new XAttribute(W.header, 720),
                            new XAttribute(W.footer, 720),
                            new XAttribute(W.gutter, 0)),
                        new XElement(W.cols,
                            new XAttribute(W.space, 720)),
                        new XElement(W.docGrid,
                            new XAttribute(W.linePitch, 360)))
                };

            return currentSection;
        }

        /// <summary>
        /// True when a <c>w:pBdr</c> declares at least one visible border side. A side is invisible
        /// when its <c>w:val</c> is absent, <c>"nil"</c>, or <c>"none"</c>. Word renders no border for
        /// an all-nil pBdr, so for grouping purposes it must be treated as "no border".
        /// </summary>
        private static bool HasVisibleBorder(XElement pBdr) => pBdr.Elements().Any(IsVisibleBorder);

        private static bool IsVisibleBorder(XElement? side) =>
            (string?)side?.Attribute(W.val) is { } val && val != "nil" && val != "none";

        /// <summary>The rule a paragraph draws below itself when the next paragraph shares its border
        /// box (<c>w:between</c>), or null.</summary>
        private static XElement? BetweenBorder(XElement paragraph) =>
            paragraph.Element(W.pPr)?.Element(W.pBdr)?.Element(W.between) is { } between && IsVisibleBorder(between) ? between : null;

        /// <summary>
        /// The key adjacent body blocks are grouped by before they render: blocks with the same
        /// key share one border <c>&lt;div&gt;</c>. Only an actually-visible border groups
        /// paragraphs into a border div. A pBdr whose sides are all "nil"/"none" (e.g. the empty
        /// pBdr Google Docs stamps on every paragraph) is no border at all — wrapping such a
        /// paragraph in a div would relocate its left indent onto the div and force the
        /// paragraph's own margin-left to 0, so a single-block re-render (the editor's
        /// incremental path) silently loses indentation. Tables are never grouped; an unbordered
        /// paragraph's key is the empty string. The render plan carries this grouping so a
        /// windowed mount never cuts a window through a border box; it keys on the paragraph's
        /// style-resolved properties, because by the time this runs the formatting assembler has
        /// folded the style chain into <c>w:pPr</c> and a border a style contributes groups too.
        /// <c>w:between</c> is no part of the key: Word keeps paragraphs that differ only in it in one
        /// box, and each draws its own rule below itself (issue #1692).
        /// </summary>
        internal static string BorderGroupKey(XElement e) => BorderGroupKey(e, e.Element(W.pPr));

        /// <summary>The key for <paramref name="e"/> read through <paramref name="pPr"/> in place
        /// of its own properties.</summary>
        internal static string BorderGroupKey(XElement e, XElement? pPr)
        {
            var pBdr = pPr?.Element(W.pBdr);
            if (pBdr != null && HasVisibleBorder(pBdr))
            {
                var indStr = string.Empty;
                var ind = pPr!.Element(W.ind);
                if (ind != null)
                    indStr = WithoutUnids(ind);
                // A right-to-left paragraph mirrors its box (leading indent on the right), so with unequal
                // leading and trailing indents it cannot share a box with a left-to-right paragraph. The
                // direction joins the key only then: paragraphs whose boxes coincide still join, with
                // between borders, as LibreOffice joins them (issue #1155).
                var direction = HasBidi(pPr) && !BorderBoxIsMirrorSymmetric(ind) ? "|rtl" : string.Empty;
                return WithoutUnids(pBdr, W.between) + indStr + direction;
            }
            return e.Name == W.tbl ? "table" : string.Empty;
        }

        /// <summary>Whether a bordered paragraph with these properties starts a box of its own whatever
        /// precedes it: one that starts a page does, because Word closes the box before the page break
        /// (issue #1692). The render plan splits its groups by the same rule.</summary>
        internal static bool StartsBorderBox(XElement? pPr) => IsOnOffPropertyEnabled(pPr?.Element(W.pageBreakBefore));

        private static bool HasBidi(XElement pPr) =>
            pPr.Elements(W.bidi).Any(b => b.Attribute(W.val) == null || b.Attribute(W.val).ToBoolean() == true);

        /// <summary>Whether a border box laid out from <paramref name="ind"/> is the same in either
        /// direction: its leading edge (the leading indent less any hanging indent, as
        /// <see cref="CreateBorderDivs"/> places it) and its trailing edge are equally far in.</summary>
        private static bool BorderBoxIsMirrorSymmetric(XElement? ind)
        {
            if (ind == null) return true;
            var leading = WordprocessingMLUtil.AttributeToDecimalTwips(WordprocessingMLUtil.IndLeadingAttribute(ind)) ?? 0m;
            var hanging = WordprocessingMLUtil.AttributeToDecimalTwips(ind.Attribute(W.hanging)) ?? 0m;
            var trailing = WordprocessingMLUtil.AttributeToDecimalTwips(WordprocessingMLUtil.IndTrailingAttribute(ind)) ?? 0m;
            return leading - hanging == Math.Max(0m, trailing);
        }

        /// <summary>The element's markup with the projector's per-element Unid bookkeeping
        /// removed. Two paragraphs with the same borders must key alike whether or not a session
        /// has stamped their property elements — otherwise a document rendered from a session
        /// never groups its boxed paragraphs while the same bytes rendered cold do.</summary>
        private static string WithoutUnids(XElement element, XName? ignored = null)
        {
            var copy = new XElement(element);
            copy.DescendantsAndSelf().Attributes(PtOpenXml.Unid).Remove();
            copy.Elements(ignored).Remove();
            return copy.ToXmlString(SaveOptions.DisableFormatting);
        }

        private static List<XElement> CreateBorderDivs(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            IEnumerable<XElement> elements)
        {
            // Equal frame properties on adjacent paragraphs identify one text frame. Inline
            // frames either reserve a flow slot or exclude text beside their painted rectangle.
            var groups = elements.GroupAdjacent(e =>
            {
                var frame = e.Name == W.p ? e.Element(W.pPr)?.Element(W.framePr) : null;
                if (frame == null || ((string?)frame.Attribute(W.dropCap) is string dropCap && dropCap != "none"))
                    return string.Empty;
                if ((string?)frame.Attribute(W.yAlign) == "inline" &&
                    e.Ancestors().TakeWhile(a => a.Name != W.txbxContent).Any(a => a.Name == W.tc))
                    return string.Empty;
                // Empty/default-only properties inherited from a style do not activate a
                // separate text story. Direct declarations and nondefault style placement
                // still form frames; their original dimensions and offsets are retained.
                if ((string?)e.Attribute(PtOpenXml.InheritedFrame) == "true" &&
                    frame.Attributes().All(a => a.Name.Namespace != W.w || (a.Name == W.wrap && a.Value == "auto")))
                    return string.Empty;
                return "frame|" + string.Join("|", frame.Attributes().Where(a => a.Name.Namespace == W.framePr.Namespace)
                    .OrderBy(a => a.Name.LocalName).Select(a => a.Name.LocalName + "=" + a.Value));
            });
            var result = new List<object?>();
            foreach (var group in groups)
            {
                if (group.Key == string.Empty)
                    result.Add(CreateBorderDivsCore(wordDoc, settings, group));
                else if (CreateTextFrame(wordDoc, settings, group, result.LastOrDefault() as XElement) is { } placeholder)
                    result.Add(placeholder);
            }
            // Flatten nested projections once, then detach before their final insertion. Letting
            // XElement clone parented nodes would discard the style annotations on these elements.
            var container = new XElement(Xhtml.div, result);
            var content = container.Elements().ToList();
            container.RemoveNodes();
            return content;

            // A frame's placeholder, or null when it joined the exclusion grid of the preceding one. A
            // function of its own because its temporaries are KBs of stack in unoptimized code, which
            // CreateBorderDivs would otherwise hold at every nesting level of the document (issue #1659).
            static XElement? CreateTextFrame(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
                IGrouping<string, XElement> group, XElement? preceding)
            {
                var frame = group.First().Element(W.pPr)!.Element(W.framePr)!;
                var inline = (string?)frame.Attribute(W.yAlign) == "inline";
                var wrap = (string?)frame.Attribute(W.wrap) ?? "auto";
                var horizontalOffset = (WordprocessingMLUtil.AttributeToDecimalTwips(frame.Attribute(W.x)) ?? 0m) / 20m;
                var textWrap = inline && wrap != "none";
                var verticalDistance = WordprocessingMLUtil.AttributeToDecimalTwips(frame.Attribute(W.vSpace)) ?? 0m;
                var leftWrap = ((string?)frame.Attribute(W.hAnchor) ?? "text") == "text" &&
                    (string?)frame.Attribute(W.xAlign) is null or "left";
                var approximate = textWrap && (verticalDistance > 0 || wrap != "notBeside" && !leftWrap);
                var inFlow = textWrap && wrap == "notBeside" && verticalDistance <= 0;
                var excludes = textWrap && !inFlow;
                var interior = excludes && frame.Attribute(W.xAlign) == null && horizontalOffset > 0;
                var style = new Dictionary<string, string>
                {
                    { "position", inFlow || excludes ? "relative" : "absolute" }, { "box-sizing", "border-box" },
                    { "left", PointsCss(inline && frame.Attribute(W.xAlign) != null ? 0m : horizontalOffset) },
                    { "top", PointsCss((WordprocessingMLUtil.AttributeToDecimalTwips(frame.Attribute(W.y)) ?? 0m) / 20m) },
                    { "line-height", "normal" },
                };
                if (inFlow || excludes)
                {
                    style["display"] = "flow-root";
                    style["top"] = "0pt";
                }
                var width = WordprocessingMLUtil.AttributeToDecimalTwips(frame.Attribute(W._w));
                if (width > 0m) style["width"] = PointsCss(width.Value / 20m);
                var height = WordprocessingMLUtil.AttributeToDecimalTwips(frame.Attribute(W.h));
                if (height > 0m && (string?)frame.Attribute(W.hRule) != "auto")
                    style[(string?)frame.Attribute(W.hRule) == "exact" ? "height" : "min-height"] = PointsCss(height.Value / 20m);
                var rendered = new XElement(Xhtml.div, new XAttribute("data-docx-text-frame", "true"),
                    new XAttribute("data-docx-frame-h-anchor", (string?)frame.Attribute(W.hAnchor) ?? "text"),
                    new XAttribute("data-docx-frame-v-anchor", (string?)frame.Attribute(W.vAnchor) ?? "text"),
                    CreateBorderDivsCore(wordDoc, settings, group));
                if (excludes && verticalDistance > 0)
                    rendered.Add(new XAttribute("data-docx-frame-clearance", verticalDistance / 20m));
                if (approximate || interior)
                {
                    ReportShapeLayoutLoss(rendered, settings, "Paragraph frame wrapping requires verified line layout", "framePr");
                    if (excludes) rendered.Add(new XAttribute("data-docx-frame-pending", "true"));
                }
                foreach (var name in new[] { W.x, W.y, W.xAlign, W.yAlign, W.wrap, W.hSpace, W.vSpace })
                    if (frame.Attribute(name) is XAttribute value)
                        rendered.Add(new XAttribute("data-docx-frame-" + name.LocalName.ToLowerInvariant(), value.Value));
                rendered.AddAnnotation(style);
                var placeholder = new XElement(Xhtml.div,
                    new XAttribute("data-docx-frame-container", "true"),
                    inFlow ? new XAttribute("data-docx-frame-flow", "true") : new XAttribute("data-keep-with-next", "true"));
                if (excludes)
                {
                    style["grid-area"] = "1 / 1";
                    style["align-self"] = "start";
                    style["margin-left"] = style["left"];
                    var horizontalDistance = WordprocessingMLUtil.AttributeToDecimalTwips(frame.Attribute(W.hSpace)) ?? 0m;
                    if (horizontalDistance > 0) style["margin-right"] = PointsCss(horizontalDistance / 20m);
                    style["left"] = "0pt";
                    // Distinct adjacent frames share the following ordinary anchor. Overlay
                    // their exclusions in one grid so their union, rather than summed widths,
                    // determines the available line width; each frame keeps its own identity.
                    var shared = preceding?.Elements().FirstOrDefault(e => e.Attribute("data-docx-frame-exclusion") != null);
                    if (shared != null)
                    {
                        shared.Add(rendered);
                        return null;
                    }
                    var exclusion = new XElement(Xhtml.div, new XAttribute("data-docx-frame-exclusion", "true"), rendered);
                    exclusion.AddAnnotation(new Dictionary<string, string>
                    {
                        { "float", "left" }, { "display", "grid" },
                    });
                    placeholder.Add(exclusion);
                }
                else placeholder.Add(rendered);
                var placeholderStyle = new Dictionary<string, string>
                {
                    { "position", "relative" }, { "height", inFlow ? "auto" : "0" }, { "margin", "0" }, { "padding", "0" },
                };
                // The last paragraph's after-space belongs between the frame and the next
                // paragraph, where Word collapses it with that paragraph's before-space.
                if (inFlow) MoveOuterSpacing(rendered, placeholderStyle, "margin-bottom");
                placeholder.AddAnnotation(placeholderStyle);
                return placeholder;
            }
        }

        private static object CreateBorderDivsCore(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings, IEnumerable<XElement> elements)
        {
            // A paragraph's neighbours for contextual spacing are its siblings, whichever box they are in.
            var siblings = elements.ToList();
            var next = 0;
            var box = 0;
            string Box(XElement e)
            {
                var key = BorderGroupKey(e);
                if (key.Length == 0 || key == "table") return key;
                if (StartsBorderBox(e.Element(W.pPr))) box++;
                return key + "|" + box;
            }
            return siblings.GroupAdjacent(Box)
                .Select(g =>
                {
                    var first = next;
                    next += g.Count();
                    if (g.Key == string.Empty)
                    {
                        return (object) ApplyContextualSpacing(wordDoc, settings, siblings, first, next, 0m);
                    }
                    if (g.Key == "table")
                    {
                        return g.Select(gc => ConvertToHtmlTransform(wordDoc, settings, gc, false, 0));
                    }
                    var pPr = g.First().Elements(W.pPr).First();
                    var pBdr = pPr.Element(W.pBdr);
                    var style = new Dictionary<string, string>();
                    // w:left and w:right are physical even on a right-to-left paragraph (ISO/IEC 29500-1,
                    // "Left Paragraph Border"), unlike w:ind's, which a bidi paragraph reads as start/end
                    // (issue #1154).
                    GenerateBorderStyle(pBdr, W.top, style, BorderType.Paragraph);
                    GenerateBorderStyle(pBdr, W.right, style, BorderType.Paragraph);
                    GenerateBorderStyle(pBdr, W.bottom, style, BorderType.Paragraph);
                    GenerateBorderStyle(pBdr, W.left, style, BorderType.Paragraph);

                    var currentMarginLeft = 0m;
                    var trailingIndentInPoints = 0m;
                    var ind = pPr.Element(W.ind);
                    if (ind != null)
                    {
                        var leftInInches = WordprocessingMLUtil.AttributeToDecimalTwips(WordprocessingMLUtil.IndLeadingAttribute(ind))/1440m ?? 0;
                        var hangingInInches = -WordprocessingMLUtil.AttributeToDecimalTwips(ind.Attribute(W.hanging))/1440m ?? 0;
                        currentMarginLeft = leftInInches + hangingInInches;
                        trailingIndentInPoints = Math.Max(0m,
                            WordprocessingMLUtil.AttributeToDecimalTwips(WordprocessingMLUtil.IndTrailingAttribute(ind))/20m ?? 0m);
                    }
                    // A right-to-left paragraph's leading indent is its right margin and its
                    // trailing indent its left margin (CreateStyleFromInd), so its box mirrors
                    // the left-to-right one (issue #1129).
                    var isBidi = IsBidi(g.First());
                    var leadingSide = isBidi ? W.right : W.left;
                    var trailingSide = isBidi ? W.left : W.right;

                    // The wrapper's content box is the paragraphs' text box: its margins are the
                    // group's indentation less each side's border outset, and its padding is
                    // w:space, so the borders sit outside the text and the text keeps its
                    // indentation (issue #1126). The group shares one w:ind (BorderGroupKey), so
                    // the trailing indent moves from its paragraphs onto the wrapper.
                    style["margin-" + leadingSide.LocalName] = PointsCss(currentMarginLeft * 72m - ParagraphBorderOutsetInPoints(pBdr, leadingSide));
                    style["margin-" + trailingSide.LocalName] = PointsCss(trailingIndentInPoints - ParagraphBorderOutsetInPoints(pBdr, trailingSide));

                    // Materialize the (lazy) paragraph projections once, so the adjusted elements
                    // are the ones the wrapper holds.
                    var content = ApplyContextualSpacing(wordDoc, settings, siblings, first, next, currentMarginLeft).ToList();
                    if (trailingIndentInPoints > 0m)
                    {
                        // Each paragraph wrote its trailing indent on its own direction's side.
                        foreach (var paragraph in content.OfType<XElement>())
                        {
                            var paragraphTrailingMargin = (string?)paragraph.Attribute("dir") == "rtl" ? "margin-left" : "margin-right";
                            if (paragraph.Annotation<Dictionary<string, string>>() is { } paragraphStyle &&
                                paragraphStyle.TryGetValue(paragraphTrailingMargin, out var trailing) && trailing != "0")
                                paragraphStyle[paragraphTrailingMargin] = "0";
                        }
                    }

                    // Word draws the box around the text and w:space only: the group's space before
                    // and after lie outside it, where they meet the neighbours' spacing (issue #1677).
                    // Each paragraph's first and last element in the box: a paragraph a page or column
                    // break splits renders as several.
                    var div = new XElement(Xhtml.div);
                    var members = g.Zip(content, (source, html) =>
                    {
                        var preceding = div.LastNode;
                        div.Add(html);
                        return (Source: source, First: (preceding == null ? div.FirstNode : preceding.NextNode) as XElement, Last: div.LastNode as XElement);
                    }).Where(member => StyleOf(member.First) != null && StyleOf(member.Last) != null).ToList();
                    MoveOuterSpacing(div, style, "margin-top");
                    MoveOuterSpacing(div, style, "margin-bottom");
                    if (RecordExactParagraphBorderWidths(pBdr, style))
                        div.Add(new XAttribute(ExactParagraphBorderAttribute, "true"));

                    // The box stands for its paragraphs wherever a reader takes the block as a whole
                    // (issue #1692): the paginator reads a page start from the first one and a keep
                    // from the last.
                    if (members.Count > 0)
                        div.Add(members[0].First!.Attribute("data-page-break-before"), members[^1].Last!.Attribute("data-keep-with-next"));

                    // Inside the box Word treats each paragraph as a slab that reaches from the slab
                    // above it to the next paragraph's first line and from side border to side border,
                    // and fills it with that paragraph's shading. So the spacing between the
                    // paragraphs is their padding: a paragraph's space after, and what the next one's
                    // space before adds to that. Each w:between is the rule below its paragraph, drawn
                    // as the top border of the next one, which takes it to the next page when the box
                    // splits there, as Word does; the rule's w:space lies on both of its sides.
                    var ruled = new List<XElement>();
                    foreach (var (upper, lower) in members.Zip(members.Skip(1)))
                    {
                        var (upperStyle, lowerStyle) = (StyleOf(upper.Last)!, StyleOf(lower.First)!);
                        var (after, before) = (Points(upperStyle, "margin-bottom"), Points(lowerStyle, "margin-top"));
                        (upperStyle["margin-bottom"], lowerStyle["margin-top"]) = ("0", "0");
                        if (BetweenBorder(upper.Source) is { } rule)
                        {
                            GenerateBorderStyle(rule.Parent, W.between, lowerStyle, BorderType.Paragraph);
                            if (RecordExactParagraphBorderWidth(rule, "top", lowerStyle))
                                lower.First!.SetAttributeValue(ExactParagraphBorderAttribute, "true");
                            ruled.Add(lower.First!);
                        }
                        Pad(upper.Last, "bottom", after + ((decimal?)BetweenBorder(lower.Source)?.Attribute(W.space) ?? 0m));
                        // The paginator drops this much of the padding where a page starts with the paragraph.
                        if (before > after) lower.First!.SetAttributeValue("data-docx-space-before", PointsCss(before - after));
                        Pad(lower.First, "top", before - after);
                    }
                    // The box's own w:space stays its padding, one length beside its border, which
                    // keeps the text edge exact (issue #1126). A paragraph that paints at an edge of
                    // the box, a fill or a rule, reaches through that band with a negative margin
                    // and as much padding. Word leaves the w:space of a left border unfilled unless
                    // the box has a right border too; only a rule crosses that band.
                    var leftOpen = IsVisibleBorder(pBdr!.Element(W.left)) && !IsVisibleBorder(pBdr.Element(W.right));
                    foreach (var side in new[] { "top", "right", "bottom", "left" }.Take(members.Count * 4))
                    {
                        var space = Points(style, "padding-" + side);
                        var edge = side == "top" ? new[] { members[0].First! } : side == "bottom" ? new[] { members[^1].Last! } : div.Elements();
                        foreach (var html in edge.Where(_ => space > 0m))
                        {
                            if (StyleOf(html) is not { } css) continue;
                            var fills = css.ContainsKey("background") && !(side == "left" && leftOpen);
                            if (!fills && !(side is "left" or "right" && ruled.Contains(html))) continue;
                            css["margin-" + side] = PointsCss(Points(css, "margin-" + side) - space);
                            css["padding-" + side] = PointsCss(Points(css, "padding-" + side) + space);
                        }
                    }
                    div.AddAnnotation(style);
                    return div;

                    static Dictionary<string, string>? StyleOf(XElement? html) => html?.Annotation<Dictionary<string, string>>();
                    static decimal Points(Dictionary<string, string> css, string property) => css.TryGetValue(property, out var value)
                        && decimal.TryParse(value.Replace("pt", ""), NumberStyles.Number, CultureInfo.InvariantCulture, out var points) ? points : 0m;
                    static void Pad(XElement? html, string side, decimal points)
                    {
                        if (points > 0m && StyleOf(html) is { } css) css["padding-" + side] = PointsCss(Points(css, "padding-" + side) + points);
                    }
                })
            .ToList();
        }

        /// <summary>
        /// Moves the vertical margin at a box's outer edge (<paramref name="margin"/> is
        /// <c>margin-top</c> or <c>margin-bottom</c>) from the block that begins or ends the box onto
        /// <paramref name="boxStyle"/>. A margin left on that block stays inside the box's border or
        /// formatting context, so it enlarges the box and never collapses with the spacing of the
        /// block beside the box, as Word collapses a bordered or framed paragraph's spacing.
        /// </summary>
        private static void MoveOuterSpacing(XElement box, Dictionary<string, string> boxStyle, string margin)
        {
            XElement? Edge(XElement e) => margin == "margin-top" ? e.Elements().FirstOrDefault() : e.Elements().LastOrDefault();
            for (var block = Edge(box); block != null; block = Edge(block))
            {
                if (block.Annotation<Dictionary<string, string>>() is { } blockStyle && blockStyle.TryGetValue(margin, out var space))
                {
                    boxStyle[margin] = space;
                    blockStyle[margin] = "0";
                    return;
                }
                if (block.Name.LocalName is "p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6") return;
            }
        }

        /// <summary>Whether a block-level element takes part in paragraph spacing; a bookmark does not.</summary>
        internal static bool HoldsBlock(XElement element) =>
            element.DescendantsAndSelf().Any(d => d.Name == W.p || d.Name == W.tbl);

        /// <summary>Renders <paramref name="items"/> from <paramref name="first"/> up to
        /// <paramref name="end"/>, each with the spacing its neighbours in the whole list leave it.</summary>
        private static IEnumerable<object?> ApplyContextualSpacing(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            IReadOnlyList<XElement> items, int first, int end, decimal currentMarginLeft)
        {
            // Each enabled paragraph removes its own spacing beside a paragraph of the same style
            // (#1553), and the after-space it gives up still absorbs that much of the next
            // paragraph's before-space: Word prints max(0, before - after) there. Markup holding no
            // block, such as a bookmark, does not separate the two. List membership alone removes
            // nothing (#1151). FormattingAssembler records the resolved default style when
            // w:pStyle is omitted.
            string? Style(XElement e) => (string?)e.Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val)
                ?? (string?)e.Attribute(PtOpenXml.StyleName);
            bool Contextual(XElement e) => IsOnOffPropertyEnabled(e.Element(W.pPr)?.Element(W.contextualSpacing));
            XElement? Beside(int i, int step)
            {
                for (var j = i + step; j >= 0 && j < items.Count; j += step)
                    if (HoldsBlock(items[j]))
                        return items[j].Name == W.p && Style(items[j]) == Style(items[i]) ? items[j] : null;
                return null;
            }
            return Enumerable.Range(first, end - first).Select(i =>
            {
                var e = items[i];
                if (e.Name != W.p) return ConvertToHtmlTransform(wordDoc, settings, e, false, currentMarginLeft);
                var previous = Beside(i, -1);
                var absorbed = previous == null ? 0 : Contextual(e) ? int.MaxValue : Contextual(previous)
                    ? (int)(Internal.ParagraphLineGrid.Spacing(previous.Element(W.pPr)?.Element(W.spacing), W.afterLines,
                        WordprocessingMLUtil.AttributeToTwips(previous.Element(W.pPr)?.Element(W.spacing)?.Attribute(W.after))) ?? 0)
                    : 0;
                return ConvertToHtmlTransform(wordDoc, settings, e, Contextual(e) && Beside(i, 1) != null,
                    currentMarginLeft, absorbedSpaceBefore: absorbed);
            });
        }

        private class BorderMappingInfo
        {
            required public string CssName;
            public decimal CssSize;
        }

        private static readonly Dictionary<string, BorderMappingInfo> BorderStyleMap = new Dictionary<string, BorderMappingInfo>()
        {
            { "single", new BorderMappingInfo() { CssName = "solid", CssSize = 1.0m }},
            { "dotted", new BorderMappingInfo() { CssName = "dotted", CssSize = 1.0m }},
            { "dashSmallGap", new BorderMappingInfo() { CssName = "dashed", CssSize = 1.0m }},
            { "dashed", new BorderMappingInfo() { CssName = "dashed", CssSize = 1.0m }},
            { "dotDash", new BorderMappingInfo() { CssName = "dashed", CssSize = 1.0m }},
            { "dotDotDash", new BorderMappingInfo() { CssName = "dashed", CssSize = 1.0m }},
            { "double", new BorderMappingInfo() { CssName = "double", CssSize = 2.5m }},
            { "triple", new BorderMappingInfo() { CssName = "double", CssSize = 2.5m }},
            { "thinThickSmallGap", new BorderMappingInfo() { CssName = "double", CssSize = 4.5m }},
            { "thickThinSmallGap", new BorderMappingInfo() { CssName = "double", CssSize = 4.5m }},
            { "thinThickThinSmallGap", new BorderMappingInfo() { CssName = "double", CssSize = 6.0m }},
            { "thickThinMediumGap", new BorderMappingInfo() { CssName = "double", CssSize = 6.0m }},
            { "thinThickMediumGap", new BorderMappingInfo() { CssName = "double", CssSize = 6.0m }},
            { "thinThickThinMediumGap", new BorderMappingInfo() { CssName = "double", CssSize = 9.0m }},
            { "thinThickLargeGap", new BorderMappingInfo() { CssName = "double", CssSize = 5.25m }},
            { "thickThinLargeGap", new BorderMappingInfo() { CssName = "double", CssSize = 5.25m }},
            { "thinThickThinLargeGap", new BorderMappingInfo() { CssName = "double", CssSize = 9.0m }},
            { "wave", new BorderMappingInfo() { CssName = "solid", CssSize = 3.0m }},
            { "doubleWave", new BorderMappingInfo() { CssName = "double", CssSize = 5.25m }},
            { "dashDotStroked", new BorderMappingInfo() { CssName = "solid", CssSize = 3.0m }},
            { "threeDEmboss", new BorderMappingInfo() { CssName = "ridge", CssSize = 6.0m }},
            { "threeDEngrave", new BorderMappingInfo() { CssName = "groove", CssSize = 6.0m }},
            { "outset", new BorderMappingInfo() { CssName = "outset", CssSize = 1.0m }},
            { "inset", new BorderMappingInfo() { CssName = "inset", CssSize = 1.0m }},
        };

        /// <summary>The CSS width, in points, painted for a border of type <paramref name="type"/>
        /// and eighth-point size <paramref name="sz"/>.</summary>
        private static decimal BorderWidthInPoints(string? type, int sz)
        {
            decimal borderWidthInPoints = Math.Max(1m, Math.Min(96m, Math.Max(2m, sz)) / 8m);
            if (type == null || !BorderStyleMap.TryGetValue(type, out var borderInfo))
                return borderWidthInPoints;
            if (type == "double")
                return sz <= 8 ? 2.5m : sz <= 18 ? 6.75m : sz / 3m;
            if (type == "triple")
                return sz <= 8 ? 8m : 11.25m;
            if (type.ToLower().Contains("dash"))
                return sz <= 4 ? 1m : sz <= 12 ? 1.5m : 2m;
            return type is "single" or "outset" or "inset" ? borderWidthInPoints : borderInfo.CssSize;
        }

        private const string ExactParagraphBorderAttribute = "data-docx-exact-border";

        /// <summary>
        /// Record the declared physical width of each explicitly sized single or dashed paragraph
        /// border as <c>--docx-border-{side}-width</c>. CSS lays borders out in whole CSS pixels, so
        /// a 0.25pt (<c>w:sz="2"</c>) border is drawn and spaced as 0.75pt; the paginated export
        /// lays these sides out and paints them at the recorded width instead (issue #1116). An
        /// omitted or zero size has an application-defined default and keeps the CSS rendering.
        /// </summary>
        private static bool RecordExactParagraphBorderWidths(XElement? pBdr, Dictionary<string, string> style)
        {
            var recorded = false;
            foreach (var side in new[] { W.top, W.right, W.bottom, W.left })
                recorded |= RecordExactParagraphBorderWidth(pBdr?.Element(side), side.LocalName, style);
            return recorded;
        }

        private static bool RecordExactParagraphBorderWidth(XElement? border, string side, Dictionary<string, string> style)
        {
            var type = (string?)border?.Attribute(W.val);
            var sz = WordprocessingMLUtil.BorderSize(border);
            if (type is not ("single" or "dashed") || sz <= 0)
                return false;
            style["--docx-border-" + side + "-width"] = PointsCss(Math.Min(96, Math.Max(2, sz)) / 8m);
            return true;
        }

        /// <summary>Points as CSS at the four decimals the format keeps; a value that rounds to
        /// zero (such as the residue of an inch round trip) is <c>0</c>, never <c>0pt</c>.</summary>
        private static string PointsCss(decimal points)
        {
            var rounded = Math.Round(points, 4);
            return rounded == 0m ? "0" : string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}pt", rounded);
        }

        /// <summary>A length in inches (how the converter carries tab advances) as CSS points. Tab advances
        /// are whole twips carried at six decimals of an inch, so the value is rounded back to its twip:
        /// summing two of them could otherwise leave 70.8499pt for 70.85pt.</summary>
        private static string InchesCss(decimal inches) => PointsCss(Math.Round(inches * 1440m) / 20m);

        /// <summary>A page dimension or margin, measured in points, as CSS points. Page geometry keeps twip
        /// precision: hundredths of an inch made A4 about a quarter point short (issue #1153).</summary>
        private static string PageLengthCss(double points) => PointsCss((decimal)points);

        /// <summary>A page dimension or margin, measured in points, as a section's page-geometry data attribute
        /// (issue #1164): the exact points <see cref="PageLengthCss"/> writes, at the same four decimals (a
        /// twip value needs two, a margin authored in another unit can need more), as a bare number that keeps
        /// at least one decimal (<c>612.0</c>, <c>70.85</c>), the attribute's established form.</summary>
        private static string PageGeometryValue(double points) => PageGeometryValue((decimal)points);

        private static string PageGeometryValue(decimal points) =>
            Math.Round(points, 4).ToString("0.0###", NumberFormatInfo.InvariantInfo);

        /// <summary>The width of text a right tab aligns, in its run's font and size, or in
        /// <paramref name="fallbackFont"/> when the run names none.</summary>
        private static int AlignedTextWidthInTwips(XElement run, string text, XAttribute? fallbackFont) =>
            CalcWidthOfRunInTwips(new XElement(W.r, run.Attribute(PtOpenXml.FontName) ?? fallbackFont,
                run.Attribute(PtOpenXml.LanguageType), run.Elements(W.rPr), new XElement(W.t, text)));

        /// <summary>
        /// The <c>pt:TabWidth</c> value for an advance of <paramref name="twips"/>, in inches. Six decimals keep
        /// the advance twip-exact once it is written as points; three made a 1417-twip stop 0.002pt short
        /// (issue #1153).
        /// </summary>
        private static string TabWidthValue(decimal twips) =>
            string.Format(NumberFormatInfo.InvariantInfo, "{0:0.000000}", twips / 1440m);

        /// <summary>
        /// How far a paragraph's visible border on <paramref name="sideXName"/> extends beyond its
        /// text edge: the border's <c>w:space</c> plus its painted width. Word draws left and right
        /// paragraph borders outside the text, which keeps its indentation (issue #1126).
        /// </summary>
        private static decimal ParagraphBorderOutsetInPoints(XElement? pBdr, XName sideXName)
        {
            var side = pBdr?.Element(sideXName);
            var type = (string?)side?.Attribute(W.val);
            if (side == null || type == "nil" || type == "none")
                return 0m;
            return ((decimal?)side.Attribute(W.space) ?? 0m)
                + ParagraphBorderLayoutWidthInPoints(type, WordprocessingMLUtil.BorderSize(side));
        }

        /// <summary>
        /// The width a browser lays out for a paragraph border: CSS floors border widths to whole
        /// CSS pixels (0.75pt), never below one. The paragraph border is written at that width so
        /// its outset, and therefore the text edge, is exact (issue #1126).
        /// </summary>
        private static decimal ParagraphBorderLayoutWidthInPoints(string? type, int sz) =>
            Math.Max(1m, Math.Floor(BorderWidthInPoints(type, sz) / 0.75m)) * 0.75m;

        private static void GenerateBorderStyle(XElement? pBdr, XName sideXName, Dictionary<string, string> style, BorderType borderType)
        {
            // A paragraph's w:between is the top border of the paragraph below it.
            var whichSide = sideXName == W.between ? "top" : sideXName.LocalName;
            if (pBdr == null)
            {
                style["border-" + whichSide] = "none";
                return;
            }

            var side = pBdr.Element(sideXName);
            if (side == null)
            {
                style["border-" + whichSide] = "none";
                return;
            }
            // A cell's padding is its margin, which ProcessTableCell sets; w:space spaces only a
            // paragraph border from its text.
            var type = (string?)side.Attribute(W.val);
            if (type == "nil" || type == "none")
            {
                style["border-" + whichSide + "-style"] = "none";

                var space = (decimal?)side.Attribute(W.space) ?? 0;
                if (borderType != BorderType.Cell)
                    style["padding-" + whichSide] =
                        space == 0 ? "0" : string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0}pt", space);
            }
            else
            {
                // CT_Border/@sz is optional with an application-defined default
                // (ECMA-376-1 §17.3.4). Default to zero, consistent with Word's
                // documented bar default, before the existing width mapping/minimum.
                var sz = WordprocessingMLUtil.BorderSize(side);
                var space = (decimal?)side.Attribute(W.space) ?? 0;
                // `w:color` is a CACHE of the last theme resolution, not the authority: when
                // `w:themeColor` is present the theme entry (plus any tint/shade) is what the
                // border is. Shading already resolved this way, so a table style whose fill and
                // border both reference the same theme colour used to resolve them from two
                // different sources — indistinguishable in a Word-written file, where the cache
                // agrees, and wrong in one whose theme was changed without rewriting it.
                var color = ResolveThemeColor(side, W.color, W.themeColor, W.themeTint, W.themeShade,
                    GetThemeColorScheme(side));
                if (color == null || color == "auto")
                    color = "windowtext";
                else
                    color = ConvertColor(color);

                var borderWidthInPoints = borderType == BorderType.Paragraph
                    ? ParagraphBorderLayoutWidthInPoints(type, sz)
                    : BorderWidthInPoints(type, sz);
                var borderStyle = type != null && BorderStyleMap.TryGetValue(type, out var borderInfo)
                    ? borderInfo.CssName
                    : "solid";
                if (type == "outset" || type == "inset")
                    color = "";
                var borderWidth = string.Format(NumberFormatInfo.InvariantInfo,
                    borderType == BorderType.Paragraph ? "{0:0.##}pt" : "{0:0.0}pt", borderWidthInPoints);

                style["border-" + whichSide] = borderStyle + " " + color + " " + borderWidth;
                if (borderType != BorderType.Cell)
                    style["padding-" + whichSide] =
                        space == 0 ? "0" : string.Format(NumberFormatInfo.InvariantInfo, "{0:0.0}pt", space);
            }
        }

        private static readonly Dictionary<string, Func<string, string, string>> ShadeMapper = new Dictionary<string,Func<string, string, string>>()
        {
            { "auto", (c, f) => c },
            { "clear", (c, f) => f },
            { "nil", (c, f) => f },
            { "solid", (c, f) => c },
            { "diagCross", (c, f) => ConvertColorFillPct(c, f, .75) },
            { "diagStripe", (c, f) => ConvertColorFillPct(c, f, .75) },
            { "horzCross", (c, f) => ConvertColorFillPct(c, f, .5) },
            { "horzStripe", (c, f) => ConvertColorFillPct(c, f, .5) },
            { "pct10", (c, f) => ConvertColorFillPct(c, f, .1) },
            { "pct12", (c, f) => ConvertColorFillPct(c, f, .125) },
            { "pct15", (c, f) => ConvertColorFillPct(c, f, .15) },
            { "pct20", (c, f) => ConvertColorFillPct(c, f, .2) },
            { "pct25", (c, f) => ConvertColorFillPct(c, f, .25) },
            { "pct30", (c, f) => ConvertColorFillPct(c, f, .3) },
            { "pct35", (c, f) => ConvertColorFillPct(c, f, .35) },
            { "pct37", (c, f) => ConvertColorFillPct(c, f, .375) },
            { "pct40", (c, f) => ConvertColorFillPct(c, f, .4) },
            { "pct45", (c, f) => ConvertColorFillPct(c, f, .45) },
            { "pct50", (c, f) => ConvertColorFillPct(c, f, .50) },
            { "pct55", (c, f) => ConvertColorFillPct(c, f, .55) },
            { "pct60", (c, f) => ConvertColorFillPct(c, f, .60) },
            { "pct62", (c, f) => ConvertColorFillPct(c, f, .625) },
            { "pct65", (c, f) => ConvertColorFillPct(c, f, .65) },
            { "pct70", (c, f) => ConvertColorFillPct(c, f, .7) },
            { "pct75", (c, f) => ConvertColorFillPct(c, f, .75) },
            { "pct80", (c, f) => ConvertColorFillPct(c, f, .8) },
            { "pct85", (c, f) => ConvertColorFillPct(c, f, .85) },
            { "pct87", (c, f) => ConvertColorFillPct(c, f, .875) },
            { "pct90", (c, f) => ConvertColorFillPct(c, f, .9) },
            { "pct95", (c, f) => ConvertColorFillPct(c, f, .95) },
            { "reverseDiagStripe", (c, f) => ConvertColorFillPct(c, f, .5) },
            { "thinDiagCross", (c, f) => ConvertColorFillPct(c, f, .5) },
            { "thinDiagStripe", (c, f) => ConvertColorFillPct(c, f, .25) },
            { "thinHorzCross", (c, f) => ConvertColorFillPct(c, f, .3) },
            { "thinHorzStripe", (c, f) => ConvertColorFillPct(c, f, .25) },
            { "thinReverseDiagStripe", (c, f) => ConvertColorFillPct(c, f, .25) },
            { "thinVertStripe", (c, f) => ConvertColorFillPct(c, f, .25) },
        };

        // Thread-safe cache for shade color calculations
        private static readonly ConcurrentDictionary<string, string> ShadeCache = new ConcurrentDictionary<string, string>();

        // fill is the background, color is the foreground
        private static string ConvertColorFillPct(string color, string fill, double pct)
        {
            if (color == "auto")
                color = "000000";
            if (fill == "auto")
                fill = "ffffff";
            var key = color + fill + pct.ToString(CultureInfo.InvariantCulture);

            return ShadeCache.GetOrAdd(key, _ =>
            {
                var fillRed = Convert.ToInt32(fill.Substring(0, 2), 16);
                var fillGreen = Convert.ToInt32(fill.Substring(2, 2), 16);
                var fillBlue = Convert.ToInt32(fill.Substring(4, 2), 16);
                var colorRed = Convert.ToInt32(color.Substring(0, 2), 16);
                var colorGreen = Convert.ToInt32(color.Substring(2, 2), 16);
                var colorBlue = Convert.ToInt32(color.Substring(4, 2), 16);
                var finalRed = (int)(fillRed - (fillRed - colorRed) * pct);
                var finalGreen = (int)(fillGreen - (fillGreen - colorGreen) * pct);
                var finalBlue = (int)(fillBlue - (fillBlue - colorBlue) * pct);
                return string.Format("{0:x2}{1:x2}{2:x2}", finalRed, finalGreen, finalBlue);
            });
        }

        /// <summary>
        /// Clears the shade color cache.
        /// Useful for long-running processes to free memory.
        /// </summary>
        public static void ClearShadeCache()
        {
            ShadeCache.Clear();
        }

        private static void CreateStyleFromShd(Dictionary<string, string> style, XElement? shd, XElement? contextElement)
        {
            if (shd == null)
                return;
            // Word and other producers sometimes omit w:val for a plain cell fill.  OOXML's
            // effective behavior is a clear shading pattern, so retain the fill rather than
            // passing a null key to the shade lookup.
            var shadeType = (string?)shd.Attribute(W.val) ?? "clear";

            // Resolve color and fill with theme support
            var themeScheme = contextElement != null ? GetThemeColorScheme(contextElement) : null;
            var color = ResolveThemeColor(shd, W.color, W.themeColor, W.themeTint, W.themeShade, themeScheme);
            var fill = ResolveThemeColor(shd, W.fill, W.themeFill, W.themeFillTint, W.themeFillShade, themeScheme);

            if (ShadeMapper.TryGetValue(shadeType, out var shadeMapper))
                color = shadeMapper(color!, fill!);
            if (color != null)
            {
                var cvtColor = ConvertColor(color);
                if (!string.IsNullOrEmpty(cvtColor))
                    style.AddIfMissing("background", cvtColor);
            }
        }

        private static readonly Dictionary<string, string> NamedColors = new Dictionary<string, string>()
        {
            {"black", "black"},
            {"blue", "blue" },
            {"cyan", "aqua" },
            {"green", "green" },
            {"magenta", "fuchsia" },
            {"red", "red" },
            {"yellow", "yellow" },
            {"white", "white" },
            {"darkBlue", "#00008B" },
            {"darkCyan", "#008B8B" },
            {"darkGreen", "#006400" },
            {"darkMagenta", "#800080" },
            {"darkRed", "#8B0000" },
            {"darkYellow", "#808000" },
            {"darkGray", "#A9A9A9" },
            {"lightGray", "#D3D3D3" },
            {"none", "" },
        };

        private static void CreateColorProperty(string propertyName, string color, Dictionary<string, string> style)
        {
            if (color == null)
                return;

            // "auto" color is black for "color" and white for "background" property.
            if (color == "auto")
                color = propertyName == "color" ? "black" : "white";

            if (NamedColors.ContainsKey(color))
            {
                var lc = NamedColors[color];
                if (lc == "")
                    return;
                style.AddIfMissing(propertyName, lc);
                return;
            }
            style.AddIfMissing(propertyName, "#" + color);
        }

        private static string ConvertColor(string color)
        {
            // "auto" color is black for "color" and white for "background" property.
            // As this method is only called for "background" colors, "auto" is translated
            // to "white" and never "black".
            if (color == "auto")
                color = "white";

            if (NamedColors.ContainsKey(color))
            {
                var lc = NamedColors[color];
                if (lc == "")
                    return "black";
                return lc;
            }
            return "#" + color;
        }

        #region Font Fallback

        private enum GenericFontFamily
        {
            Serif,
            SansSerif,
            Monospace
        }

        private static readonly string[] MonospacePatterns =
        {
            "mono", "courier", "consolas", "code", "terminal", "fixed",
            "typewriter", "console", "menlo", "inconsolata", "fira code", "source code",
            "dejavu mono", "ubuntu mono", "roboto mono", "sf mono", "cascadia"
        };

        private static readonly string[] SansSerifPatterns =
        {
            "sans", "arial", "helvetica", "verdana", "tahoma", "calibri",
            "segoe", "trebuchet", "gill", "gothic", "grotesk", "grotesque",
            "futura", "avenir", "open sans", "roboto", "lato", "montserrat",
            "proxima", "nunito", "poppins", "inter", "source sans", "noto sans"
        };

        private static readonly string[] SerifPatterns =
        {
            "times", "georgia", "palatino", "garamond", "baskerville",
            "bookman", "cambria", "constantia", "minion", "caslon", "bembo",
            "bodoni", "century", "cochin", "didot", "antiqua", "roman",
            "noto serif", "source serif", "pt serif", "libre baskerville"
        };

        private static GenericFontFamily ClassifyFont(string fontName, XElement owner)
        {
            var fallbacks = owner.AncestorsAndSelf().Last().Annotation<FontTableFallbacks>();
            if (fallbacks?.Classes.TryGetValue(fontName, out var family) == true)
                return family;
            if (string.IsNullOrWhiteSpace(fontName))
                return GenericFontFamily.Serif;

            var lowerName = fontName.ToLowerInvariant();

            // Check monospace first (most specific patterns)
            foreach (var pattern in MonospacePatterns)
            {
                if (lowerName.Contains(pattern))
                    return GenericFontFamily.Monospace;
            }

            // Check sans-serif patterns
            foreach (var pattern in SansSerifPatterns)
            {
                if (lowerName.Contains(pattern))
                    return GenericFontFamily.SansSerif;
            }

            // Check serif patterns
            foreach (var pattern in SerifPatterns)
            {
                if (lowerName.Contains(pattern))
                    return GenericFontFamily.Serif;
            }

            // Default to serif (most common for body text)
            return GenericFontFamily.Serif;
        }

        private static string GetGenericFallback(GenericFontFamily family)
        {
            return family switch
            {
                GenericFontFamily.Monospace => "monospace",
                GenericFontFamily.SansSerif => "sans-serif",
                _ => "serif"
            };
        }

        // CJK font fallback chains by language
        private static readonly Dictionary<string, string> CjkFontChains = new Dictionary<string, string>()
        {
            // Japanese - prioritize fonts with Japanese glyphs
            { "ja", "'Noto Serif CJK JP', 'Noto Sans CJK JP', 'Yu Mincho', 'Yu Gothic', 'Hiragino Mincho ProN', 'Hiragino Sans', 'MS Mincho', 'MS Gothic', 'Meiryo'" },

            // Simplified Chinese
            { "zh-hans", "'Noto Serif CJK SC', 'Noto Sans CJK SC', 'Microsoft YaHei', 'SimSun', 'SimHei', 'PingFang SC', 'Hiragino Sans GB'" },

            // Traditional Chinese
            { "zh-hant", "'Noto Serif CJK TC', 'Noto Sans CJK TC', 'Microsoft JhengHei', 'PMingLiU', 'PingFang TC', 'Heiti TC'" },

            // Korean
            { "ko", "'Noto Serif CJK KR', 'Noto Sans CJK KR', 'Malgun Gothic', 'Batang', 'Gulim', 'AppleGothic', 'Apple SD Gothic Neo'" },

            // Generic CJK fallback (when specific language not known)
            { "cjk", "'Noto Serif CJK SC', 'Noto Sans CJK SC', 'Noto Sans CJK JP', 'Noto Sans CJK KR', 'Microsoft YaHei', 'SimSun', 'MS Gothic', 'Malgun Gothic'" }
        };

        private static string? NormalizeCjkLanguage(string? langCode)
        {
            if (string.IsNullOrEmpty(langCode))
                return null;

            var lower = langCode.ToLowerInvariant();

            if (lower.StartsWith("ja"))
                return "ja";
            if (lower == "zh-hans" || lower.StartsWith("zh-cn") || lower == "zh-sg")
                return "zh-hans";
            if (lower == "zh-hant" || lower.StartsWith("zh-tw") || lower.StartsWith("zh-hk") || lower.StartsWith("zh-mo"))
                return "zh-hant";
            if (lower.StartsWith("ko"))
                return "ko";

            return null;
        }

        private static void CreateFontCssProperty(string font, string? languageType, string? langCode,
            Dictionary<string, string> style, XElement owner)
        {
            if (string.IsNullOrEmpty(font))
                return;
            style.AddIfMissing("font-family", FontFamilyCss(font, languageType, langCode, owner));
        }

        private static string FontFamilyCss(string font, string? languageType, string? langCode, XElement owner)
        {
            static string Quote(string family) => "'" + family.Replace("\\", "\\\\").Replace("'", "\\'")
                .Replace("\r", "\\d ").Replace("\n", "\\a ").Replace("\f", "\\c ") + "'";
            var fontParts = new List<string> { Quote(font) };

            // The document's own declared stand-in comes first among the fallbacks: a family the
            // package itself says to substitute is a better answer than anything inferred from the
            // name. See FontTableFallbacks.
            var altNames = owner.AncestorsAndSelf().Last().Annotation<FontTableFallbacks>();
            if (altNames != null && altNames.ByFamily.TryGetValue(font, out var altName))
                fontParts.Add(Quote(altName));

            // Add CJK fallback chain for East Asian content
            if (languageType == "eastAsia")
            {
                var normalizedLang = NormalizeCjkLanguage(langCode);
                var cjkKey = normalizedLang ?? "cjk";

                if (CjkFontChains.TryGetValue(cjkKey, out var cjkChain))
                {
                    fontParts.Add(cjkChain);
                }
            }

            fontParts.Add(GetGenericFallback(ClassifyFont(font, owner)));

            return string.Join(", ", fontParts);
        }

        #endregion

        private static bool GetBoolProp(XElement runProps, XName xName) => WordprocessingMLUtil.GetBoolProp(runProps, xName);

        private static readonly XName FormCheckboxAttribute = PtOpenXml.pt + "FormCheckbox";
        private static readonly XName FormCheckboxSizeAttribute = PtOpenXml.pt + "FormCheckboxSize";
        private static readonly XName FormFieldNameAttribute = PtOpenXml.pt + "FormFieldName";
        private static readonly XName UnsupportedFormFieldAttribute = PtOpenXml.pt + "UnsupportedFormField";

        private static readonly XName UnsupportedDocumentFieldAttribute = PtOpenXml.pt + "UnsupportedDocumentField";
        private static readonly XName HiddenFieldInstructionAttribute = PtOpenXml.pt + "HiddenFieldInstruction";

        private static string FieldKind(string instruction) => instruction.TrimStart()
            .Split((char[]?)null, 2, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault()?.ToUpperInvariant() ?? "";

        private static bool ResolvesField(string kind) => kind.StartsWith("FORM", StringComparison.Ordinal)
            || kind is "TITLE" or "DOCPROPERTY" or "STYLEREF";

        private static bool HasResolvableFields(XElement root) => HasField(root, ResolvesField, formFields: true);

        /// <summary>Whether <paramref name="root"/> holds a field, simple or complex, whose kind (its code's first word,
        /// upper-cased, as <see cref="FieldKind"/> reads it, up to twelve letters) <paramref name="kind"/> accepts; with
        /// <paramref name="formFields"/>, a form field's data counts too. A complex field's code is read across its
        /// instruction runs as the converter's field reader reads it (<see cref="FieldRetriever.IsCodeText"/>): a live
        /// field's live code, and a deleted field's deleted code.</summary>
        private static bool HasField(XElement root, Func<string, bool> kind, bool formFields = false)
        {
            var prefix = new StringBuilder(12);
            var finished = false;
            // Whether each complex field open here is deleted, the innermost on top.
            var deleted = new Stack<bool>();
            foreach (var element in root.Descendants())
            {
                if (formFields && element.Name == W.ffData) return true;
                if (element.Name == W.fldSimple && kind(FieldKind((string?)element.Attribute(W.instr) ?? "")))
                    return true;
                if (element.Name == W.fldChar)
                {
                    if (kind(prefix.ToString())) return true;
                    prefix.Clear(); finished = false;
                    var type = (string?)element.Attribute(W.fldCharType);
                    if (type == "begin") deleted.Push(FieldRetriever.IsDeletedBegin(element));
                    else if (type == "end") deleted.TryPop(out _);
                }
                if (finished || !FieldRetriever.IsCodeText(element, deleted.TryPeek(out var inDeletedField) && inDeletedField))
                    continue;
                foreach (var c in element.Value)
                {
                    if (prefix.Length == 0 && char.IsWhiteSpace(c)) continue;
                    if (prefix.Length == 12 || char.IsWhiteSpace(c))
                    {
                        if (kind(prefix.ToString())) return true;
                        finished = true; break;
                    }
                    prefix.Append(char.ToUpperInvariant(c));
                }
                if (formFields && prefix.ToString().StartsWith("FORM", StringComparison.Ordinal)) return true;
            }
            return kind(prefix.ToString());
        }

        /// <summary>Whether a paragraph of <paramref name="root"/> starts while a field is open in its code, as one in the code
        /// of a field begun in an earlier paragraph does: the annotation pass then marks the paragraphs that lie wholly in a
        /// field's code (<see cref="FieldCodeParagraphAttribute"/>).</summary>
        private static bool HasParagraphInFieldCode(XElement root)
        {
            var open = new Stack<bool>(); // For each open field: whether its code is still running.
            foreach (var element in root.Descendants())
            {
                if (element.Name == W.p && open.Contains(true)) return true;
                if (element.Name != W.fldChar) continue;
                switch ((string?)element.Attribute(W.fldCharType))
                {
                    case "begin":
                        open.Push(true);
                        break;
                    case "separate" when open.Count > 0:
                        open.Pop();
                        open.Push(false);
                        break;
                    case "end" when open.Count > 0:
                        open.Pop();
                        break;
                }
            }
            return false;
        }

        /// <summary>Whether a field's code holds something a nested field would show: a nested field's result (from its
        /// separate character on), or a simple field. That content is part of the code and does not show (issue #1875).
        /// A nested field with no result, such as the data field a citation manager nests in its citation's code, shows
        /// nothing either way.</summary>
        private static bool HasFieldInInstruction(XElement root)
        {
            // For each open field: whether its separate character is still to come, and whether it is in a field's code.
            Stack<(bool InCode, bool InOuterCode)>? open = null;
            foreach (var element in root.Descendants())
            {
                var hidden = open?.Count > 0 && (open.Peek().InCode || open.Peek().InOuterCode);
                if (element.Name == W.fldSimple && hidden) return true;
                if (element.Name != W.fldChar) continue;
                switch ((string?)element.Attribute(W.fldCharType))
                {
                    case "begin":
                        (open ??= new()).Push((true, hidden));
                        break;
                    case "separate" when open?.Count > 0:
                        if (open.Peek().InOuterCode) return true;
                        open.Push((false, open.Pop().InOuterCode));
                        break;
                    case "end":
                        open?.TryPop(out _);
                        break;
                }
            }
            return false;
        }

        /// <summary>The text the session counts for content of a field's code that the HTML hides (a nested field's
        /// result, a simple field): what Word shows of it is nothing, but the session counts every run's text.</summary>
        private static string HiddenCodeText(XElement hidden)
        {
            if (InDeletedContent(hidden)) return "";
            var paragraph = hidden.Ancestors(W.p).FirstOrDefault();
            return hidden.Name != W.fldSimple ? DocxSession.TextOf(hidden)
                : string.Concat(hidden.Descendants(W.r).Where(r => r.Ancestors(W.p).FirstOrDefault() == paragraph
                    && !InDeletedContent(r)).Select(DocxSession.RunText));
        }

        /// <summary>Hidden code content in HTML an editor addresses (<see cref="WmlToHtmlConverterSettings.StampAnchors"/>)
        /// that no field atom (<see cref="FieldAtom"/>) holds: the code of a HYPERLINK field, which is no atom, as a merged
        /// address is (issue #1899), and otherwise content converted outside its field's grouping. It renders as an empty
        /// field marker whose <c>data-field-cached</c> holds the session's text for it, which the editor counts, so its
        /// offsets stay the session's (issue #1875). An atom drops these.</summary>
        private static XElement? HiddenFieldCode(XElement hidden) =>
            HiddenCodeText(hidden) is { Length: > 0 } text
                ? new XElement(Xhtml.span, new XAttribute("data-field", HiddenCodeKind), new XAttribute("data-field-cached", text), new XText(""))
                : null;

        private const string HiddenCodeKind = "code";

        /// <summary>Whether <paramref name="paragraph"/> lies wholly in the code of a field begun in an earlier paragraph
        /// (<see cref="FieldCodeParagraphAttribute"/>).</summary>
        private static bool IsWhollyFieldCode(XElement paragraph) => paragraph.Attribute(FieldCodeParagraphAttribute) != null;

        /// <summary>Set by <see cref="ReadRenderableFields"/> on a paragraph that starts in the code of a field that closes and
        /// whose run content, if any, is all what the code hides (<see cref="HiddenInFieldCode"/>). An attribute, unlike the
        /// annotations, survives the tree rewrites before the paragraph is converted.</summary>
        private static readonly XName FieldCodeParagraphAttribute = PtOpenXml.pt + "FieldCodeParagraph";

        /// <summary>Whether a run's child <paramref name="element"/> is something a field's code hides: code text, or a field
        /// character or a result the converter hides in the code of a field around it.</summary>
        private static bool HiddenInFieldCode(XElement element) =>
            element.Name == W.instrText || element.Name == W.delInstrText
            || element.Attribute(HiddenFieldInstructionAttribute) != null
            || (element.Name == W.fldChar && element.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.FirstOrDefault()
                ?.FieldElementType == FieldRetriever.FieldElementTypeEnum.InstrText);

        private const string FieldAtomKind = "atom";

        /// <summary>Whether <paramref name="source"/> holds text the HTML hides in the code of a field <paramref name="field"/>
        /// accepts, text the session counts.</summary>
        private static bool HidesCodeText(IEnumerable<XElement> source, Func<int, bool> field) =>
            source.SelectMany(e => e.DescendantsAndSelf()).Any(e => e.Attribute(HiddenFieldInstructionAttribute) != null
                && e.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.Any(info => field(info.Id)
                    && info.FieldElementType == FieldRetriever.FieldElementTypeEnum.InstrText) == true
                && HiddenCodeText(e).Length > 0);

        /// <summary>
        /// In HTML an editor addresses, a field whose code holds hidden text renders as one atom, as a stamped reference
        /// does: a field marker holding the field's result, whose <c>data-field-cached</c> is the text the session counts
        /// for all of <paramref name="source"/> (the field's elements in one paragraph, hidden code text and result
        /// together). The editor counts that text and keeps the caret out of the marker, so its offsets stay the
        /// session's, deleting beside it takes the whole field, and typing goes before or after the field (issue #1875).
        /// Its kind is <see cref="FieldAtomKind"/>, one the paginator never fills in, even for a PAGE field; the field's
        /// type is <c>data-field-type</c>. Elsewhere, and for a field with nothing hidden, <paramref name="content"/> is
        /// unchanged.
        /// </summary>
        private static object FieldAtom(WmlToHtmlConverterSettings settings, IEnumerable<XElement> source,
            Func<string> instruction, Func<int, bool> field, object content)
        {
            if (!settings.StampAnchors || !HidesCodeText(source, field)) return content;
            var kind = FieldKind(instruction());
            var atom = new XElement(Xhtml.span, new XAttribute("data-field", FieldAtomKind),
                kind.Length > 0 && char.IsLetter(kind[0]) ? new XAttribute("data-field-type", kind) : null,
                new XAttribute("data-field-cached", SessionText(source)), content);
            return PreserveJoinedFieldSources(InsideRevision(EditorAtom(atom)));
        }

        /// <summary>A field marker the editor keeps whole counts its field's text, so it needs no marker for hidden text
        /// inside. A link in its result keeps its target: the editor, not the HTML, keeps a click on it from following it.</summary>
        private static XElement EditorAtom(XElement atom)
        {
            atom.Descendants().Where(e => (string?)e.Attribute("data-field") == HiddenCodeKind).ToList().ForEach(e => e.Remove());
            return atom;
        }

        private static bool InDeletedContent(XElement element) =>
            element.Ancestors().Any(a => a.Name == W.del || a.Name == W.moveFrom);

        private static bool IsFieldResultLeaf(XElement element) => element.Parent?.Name == W.r
            && element.Name != W.rPr && element.Name != W.commentReference
            && element.Name != W.footnoteReference && element.Name != W.endnoteReference;

        private static bool IsFieldLocked(XElement element) =>
            WordprocessingMLUtil.OnOffValue((string?)element.Attribute(W.fldLock)) == true;

        private static bool InFieldInstruction(XElement element)
        {
            var stack = element.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>();
            var enclosing = element.Name == W.fldSimple ? stack : stack?.Skip(1);
            return enclosing?.Any(info => info.FieldElementType is
                FieldRetriever.FieldElementTypeEnum.Begin or FieldRetriever.FieldElementTypeEnum.InstrText) == true;
        }

        private sealed record RenderField(XElement Root, XElement Begin, string Instruction,
            List<XElement> Results, List<XElement> NestedSimple, bool Complete, bool Locked)
        {
            public string Kind => FieldKind(Instruction);
        }

        // Resolves the fields the converter evaluates, and hides what a field nested in another field's code would
        // show: Word shows a field's result only, and its code is fed by the nested field's result (issue #1875).
        private static void NormalizeFieldResults(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings)
        {
            var rendered = wordDoc.ContentParts().Where(part =>
                !(part is HeaderPart or FooterPart && !settings.RenderHeadersAndFooters)
                && !(part is FootnotesPart or EndnotesPart && !settings.RenderFootnotesAndEndnotes)
                && part.GetXDocument().Root != null).ToList();
            var resolving = rendered.Where(part => HasResolvableFields(part.GetXDocument().Root!)).ToList();
            var parts = rendered.Where(part => resolving.Contains(part) || HasFieldInInstruction(part.GetXDocument().Root!)
                || HasParagraphInFieldCode(part.GetXDocument().Root!)).ToList();
            if (parts.Count == 0) return;
            // Main is also the source of running style references. Its field annotations are
            // always required by body conversion, even if it has no supported field of its own.
            // Hiding a field's code alone needs no other part.
            if (resolving.Count > 0 && !parts.Contains(wordDoc.MainDocumentPart!)) parts.Insert(0, wordDoc.MainDocumentPart!);
            var fields = new List<RenderField>();
            foreach (var part in parts)
            {
                FieldRetriever.AnnotateWithFieldInfo(part);
                fields.AddRange(ReadRenderableFields(part.GetXDocument().Root!));
            }
            // Package/form values can occur inside a heading. Resolve those before a STYLEREF
            // reads the heading, including a forward body reference and running stories.
            foreach (var field in fields.Where(field => field.Kind != "STYLEREF"))
                NormalizeFieldResult(field, wordDoc.PackageProperties.Title, null, settings);
            if (!fields.Any(field => field.Kind == "STYLEREF")) return;
            var styles = new StyleReferenceResolver(wordDoc, settings);
            // Property replacement may have changed a style field's cached result subtree.
            // Read ownership again rather than keeping references to removed result leaves.
            foreach (var part in parts)
            {
                FieldRetriever.AnnotateWithFieldInfo(part);
                foreach (var field in ReadRenderableFields(part.GetXDocument().Root!).Where(field => field.Kind == "STYLEREF").ToList())
                    NormalizeFieldResult(field, null, styles, settings);
            }
            styles.StampSources();
        }

        // Index the complete result region, including nested field syntax. An authoritative outer
        // result replaces that syntax too; an unsupported outer leaves its child fields available.
        // Range markers, reference anchors, run formatting and revision containers stay in place.
        // This runs before empty-paragraph and tab measurement; internal XML attributes survive
        // those tree rewrites, unlike annotations.
        private static IEnumerable<RenderField> ReadRenderableFields(XElement root)
        {
            var begins = new Dictionary<int, XElement>();
            var complete = new HashSet<int>();
            var open = new Stack<int>();
            var results = new Dictionary<int, List<XElement>>();
            var simpleResults = new Dictionary<int, List<XElement>>();
            foreach (var element in root.Descendants())
            {
                var stack = element.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>();
                var info = stack?.FirstOrDefault();
                if ((element.Parent?.Name == W.r || element.Name == W.fldSimple) && InFieldInstruction(element))
                    element.SetAttributeValue(HiddenFieldInstructionAttribute, true);
                if (element.Name == W.fldChar)
                {
                    if ((string?)element.Attribute(W.fldCharType) == "begin" && info != null)
                    {
                        begins[info.Id] = element;
                        open.Push(info.Id);
                    }
                    else if ((string?)element.Attribute(W.fldCharType) == "end" && open.TryPop(out var id))
                        complete.Add(id);
                }
                if (stack == null) continue;
                foreach (var owner in stack.Where(i => i.FieldElementType == FieldRetriever.FieldElementTypeEnum.Result))
                {
                    var index = element.Name == W.fldSimple ? simpleResults : results;
                    if (element.Name != W.fldSimple && !IsFieldResultLeaf(element)) continue;
                    if (!index.TryGetValue(owner.Id, out var list)) index[owner.Id] = list = new List<XElement>();
                    list.Add(element);
                }
            }
            // A paragraph that starts in the code of a field that closes (a paragraph's annotation is the field state where it
            // starts), and whose run content, if any, is all what that code hides, lies wholly in the code: an empty paragraph
            // there too. Text written directly in a field's code shows, and a field left open has no code region.
            foreach (var paragraph in root.Descendants(W.p))
            {
                var codeOf = paragraph.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?
                    .Where(i => i.FieldElementType == FieldRetriever.FieldElementTypeEnum.InstrText).ToList();
                if (codeOf is { Count: > 0 } && codeOf.All(i => complete.Contains(i.Id))
                    && paragraph.Descendants(W.r).Where(run => run.Ancestors(W.p).First() == paragraph)
                        .SelectMany(run => run.Elements()).Where(e => e.Name != W.rPr).All(HiddenInFieldCode))
                    paragraph.SetAttributeValue(FieldCodeParagraphAttribute, true);
            }
            var fields = root.Descendants().Where(e => e.Name == W.fldSimple
                || (e.Name == W.fldChar && (string?)e.Attribute(W.fldCharType) == "begin")).ToList();
            foreach (var begin in fields)
            {
                var simple = begin.Name == W.fldSimple;
                var id = simple ? 0 : begin.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()!.First().Id;
                var instruction = simple ? (string?)begin.Attribute(W.instr) ?? ""
                    : FieldRetriever.InstrText(root, id).Trim('{', '}');
                if (!ResolvesField(FieldKind(instruction))) continue;
                var cached = simple ? begin.Descendants().Where(IsFieldResultLeaf).ToList()
                    : results.GetValueOrDefault(id, new List<XElement>());
                var nestedSimple = simple ? begin.Descendants(W.fldSimple).ToList()
                    : simpleResults.GetValueOrDefault(id, new List<XElement>());
                var locked = IsFieldLocked(begin) || begin.Ancestors(W.fldSimple).Any(IsFieldLocked)
                    || begin.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?.Any(i =>
                        begins.TryGetValue(i.Id, out var outer) && IsFieldLocked(outer)) == true;
                yield return new RenderField(root, begin, instruction, cached, nestedSimple, simple || complete.Contains(id), locked);
            }
        }

        private static void NormalizeFieldResult(RenderField field, string? title,
            StyleReferenceResolver? styles, WmlToHtmlConverterSettings settings)
        {
            var begin = field.Begin;
            // An earlier authoritative outer result may have removed this nested field.
            if (begin.AncestorsAndSelf().Last() != field.Root || InFieldInstruction(begin)) return;
            var kind = field.Kind;
            var form = kind.StartsWith("FORM", StringComparison.Ordinal);
            var deleted = InDeletedContent(begin);
            if (deleted && (!settings.ShowDeletedRevisionContent || !form) || !form && field.Locked) return;
            var cached = field.Results.Where(e => InDeletedContent(e) == deleted).ToList();
            // A deleted-only cache stays inside its revision; do not resurrect it in live text.
            if (field.Results.Count > 0 && cached.Count == 0) return;
            if (kind == "FORMTEXT" && cached.Any(e => e.Value.Length > 0)) return;
            var value = !field.Complete ? null : form ? ResolveFormField(kind, begin.Element(W.ffData))
                : kind == "STYLEREF" ? styles!.Resolve(field.Instruction, begin)
                : ResolveDocumentProperty(field.Instruction, title);
            if (value == null)
            {
                begin.SetAttributeValue(form ? UnsupportedFormFieldAttribute : UnsupportedDocumentFieldAttribute, true);
                return;
            }
            var host = kind == "FORMCHECKBOX" ? begin
                : cached.FirstOrDefault(e => (e.Name == W.t || e.Name == W.delText)
                    && !e.AncestorsAndSelf().Any(a => a.Attribute(HiddenFieldInstructionAttribute) != null)) ?? begin;
            foreach (var element in cached)
                if (element == host)
                {
                    value.Name = element.Name;
                    element.ReplaceWith(value);
                }
                else element.Remove();
            if (host == begin)
            {
                if (deleted) value.Name = W.delText;
                if (begin.Name == W.fldSimple) begin.AddFirst(new XElement(W.r, value));
                else begin.AddAfterSelf(value);
            }
            foreach (var nested in field.NestedSimple.Where(e => e.Parent != null).Reverse())
                nested.ReplaceWith(nested.Nodes());
        }

        private static readonly XName StyleReferenceAttribute = PtOpenXml.pt + "StyleReference";
        private static readonly XName StyleReferenceLastAttribute = PtOpenXml.pt + "StyleReferenceLast";
        private static readonly XName StyleReferenceSourceAttribute = PtOpenXml.pt + "StyleReferenceSource";
        private static readonly XName StyleReferenceTextAttribute = PtOpenXml.pt + "StyleReferenceText";

        private sealed class StyleReferenceResolver
        {
            private readonly List<XElement> styles;
            private readonly List<XElement> paragraphs;
            private readonly Dictionary<XElement, int> positions;
            private readonly Dictionary<string, List<(XElement Paragraph, int Ordinal)>> byStyle;
            private readonly WmlToHtmlConverterSettings settings;
            private readonly HashSet<string> runningStyles = new HashSet<string>(StringComparer.Ordinal);
            private readonly string? defaultStyle;

            internal StyleReferenceResolver(WordprocessingDocument document, WmlToHtmlConverterSettings settings)
            {
                this.settings = settings;
                styles = document.MainDocumentPart!.StyleDefinitionsPart?.GetXDocument().Root?.Elements(W.style).ToList()
                    ?? new List<XElement>();
                defaultStyle = (string?)styles.FirstOrDefault(s => (string?)s.Attribute(W.type) == "paragraph"
                    && WordprocessingMLUtil.OnOffValue((string?)s.Attribute(W._default)) == true)?.Attribute(W.styleId);
                paragraphs = document.MainDocumentPart.GetXDocument().Root!.Element(W.body)!.Descendants(W.p)
                    .Where(p => !p.Ancestors(W.txbxContent).Any()).ToList();
                positions = paragraphs.Select((paragraph, ordinal) => (paragraph, ordinal))
                    .ToDictionary(item => item.paragraph, item => item.ordinal);
                byStyle = paragraphs.Select((paragraph, ordinal) => (Paragraph: paragraph, Ordinal: ordinal))
                    .Where(item => ParagraphStyle(item.Paragraph) != null)
                    .GroupBy(item => ParagraphStyle(item.Paragraph)!)
                    .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.Ordinal);
            }

            private string? ParagraphStyle(XElement paragraph) =>
                (string?)paragraph.Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val) ?? defaultStyle;

            internal XElement? Resolve(string instruction, XElement field)
            {
                var match = Regex.Match(instruction,
                    @"\A\s*STYLEREF\s+(?:""(?<style>[^""]+)""|(?<style>[^\s""\\]+))(?<switches>(?:\s+\\(?:l|\*\s+MERGEFORMAT))*)\s*\z",
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                if (!match.Success) return null;
                var name = match.Groups["style"].Value;
                if (name.Length == 1 && name[0] >= '1' && name[0] <= '9') name = "heading " + name;
                var style = styles.FirstOrDefault(s => string.Equals((string?)s.Element(W.name)?.Attribute(W.val), name, StringComparison.OrdinalIgnoreCase))
                    ?? styles.FirstOrDefault(s => string.Equals((string?)s.Attribute(W.styleId), name, StringComparison.OrdinalIgnoreCase));
                if ((string?)style?.Attribute(W.type) != "paragraph") return null;
                var id = (string?)style.Attribute(W.styleId);
                if (id == null || field.Ancestors(W.txbxContent).Any()) return null;
                var root = field.AncestorsAndSelf().Last();
                var running = root.Name == W.hdr || root.Name == W.ftr;
                if (!running && root.Name != W.document) return null;
                var paragraph = field.Ancestors(W.p).FirstOrDefault();
                var position = paragraph != null && positions.TryGetValue(paragraph, out var ordinal) ? ordinal : -1;
                var source = Source(id, position, running);
                if (source == null) return null;
                var result = new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), Text(source));
                if (running && (settings.RenderPagination == PaginationMode.Paginated || settings.StampPageNumberFields))
                {
                    runningStyles.Add(id);
                    result.SetAttributeValue(StyleReferenceAttribute, id);
                    if (Regex.IsMatch(match.Groups["switches"].Value, @"\\l(?:\s|$)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                        result.SetAttributeValue(StyleReferenceLastAttribute, true);
                }
                return result;
            }

            private XElement? Source(string style, int position, bool running)
            {
                if (!byStyle.TryGetValue(style, out var candidates)) return null;
                if (running) return candidates[0].Paragraph;
                if (position < 0) return null;
                var low = 0;
                var high = candidates.Count;
                while (low < high)
                {
                    var middle = low + (high - low) / 2;
                    if (candidates[middle].Ordinal < position) low = middle + 1;
                    else high = middle;
                }
                if (low > 0) return candidates[low - 1].Paragraph;
                if (candidates[low].Ordinal == position) low++; // Do not reference the field's own paragraph.
                return low < candidates.Count ? candidates[low].Paragraph : null;
            }

            private string Text(XElement paragraph) => string.Concat(paragraph.Descendants()
                .Where(e => e.Ancestors(W.p).FirstOrDefault() == paragraph
                    && !e.AncestorsAndSelf().Any(a => a.Attribute(HiddenFieldInstructionAttribute) != null)
                    && !e.Ancestors(W.r).Any(r => r.Element(W.rPr) is { } properties
                        && GetBoolProp(properties, W.vanish) && !GetBoolProp(properties, W.specVanish))
                    && (!InDeletedContent(e) || settings.ShowDeletedRevisionContent))
                .Select(e => e.Name == W.delText ? e.Value : DocxSession.TextOf(e)));

            internal void StampSources()
            {
                foreach (var paragraph in paragraphs)
                    if (ParagraphStyle(paragraph) is { } id && runningStyles.Contains(id))
                    {
                        paragraph.SetAttributeValue(StyleReferenceSourceAttribute, id);
                        paragraph.SetAttributeValue(StyleReferenceTextAttribute, Text(paragraph));
                    }
            }
        }

        private static XElement? ResolveDocumentProperty(string instruction, string? title)
        {
            // TITLE's optional argument writes a property. Unsupported instructions retain their
            // cache and diagnostic rather than mutating the input or silently ignoring arguments.
            const string pattern = "\\A\\s*(?:TITLE|DOCPROPERTY\\s+(?:Title|\"Title\"))\\s*(?:\\\\\\*\\s+MERGEFORMAT\\s*)?\\z";
            return title != null && Regex.IsMatch(instruction, pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)
                ? new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), title) : null;
        }

        private static XElement? ResolveFormField(string instruction, XElement? data)
        {
            if (instruction == "FORMDROPDOWN" && data?.Element(W.ddList) is { } dropdown)
            {
                var entries = dropdown.Elements(W.listEntry).Select(e => (string?)e.Attribute(W.val)).ToList();
                foreach (var index in new[] { (string?)dropdown.Element(W.result)?.Attribute(W.val),
                    (string?)dropdown.Element(W._default)?.Attribute(W.val), "0" })
                    if (int.TryParse(index, NumberStyles.Integer, CultureInfo.InvariantCulture, out var selected)
                        && selected >= 0 && selected < entries.Count && entries[selected] is { } text)
                        return new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text);
            }
            if (instruction != "FORMCHECKBOX" || data?.Element(W.checkBox) is not { } checkbox)
                return null;
            bool isChecked;
            try
            {
                isChecked = IsOnOffPropertyEnabled(checkbox.Element(W._checked) ?? checkbox.Element(W._default));
            }
            catch (FormatException) { return null; }
            decimal? size = null;
            if (checkbox.Element(W.size) is { } fixedSize)
            {
                if (!decimal.TryParse((string?)fixedSize.Attribute(W.val), NumberStyles.Number,
                    CultureInfo.InvariantCulture, out var halfPoints) || halfPoints <= 0)
                    return null;
                size = halfPoints;
            }
            return new XElement(W.t, new XAttribute(FormCheckboxAttribute, isChecked ? "true" : "false"),
                new XAttribute(FormFieldNameAttribute, (string?)data.Element(W.name)?.Attribute(W.val) ?? "Checkbox"),
                size == null ? null : new XAttribute(FormCheckboxSizeAttribute, size.Value), "\u2003");
        }

        private static XElement RenderFormCheckbox(XElement source, bool isChecked)
        {
            var size = (decimal?)source.Attribute(FormCheckboxSizeAttribute);
            // Keep a font strut beside the graphic: an otherwise graphic-only run has a
            // different top-aligned baseline under exact paragraph spacing. A zero-width space
            // strut adds no advance or visible PDF text; the whole control stays nonbreaking.
            var boxStyle = "display:inline-block;overflow:hidden;box-sizing:border-box;width:1em;height:1em;"
                + "border:0.06em solid currentColor;vertical-align:-0.15em";
            // Borders survive background-free printing and forced colors, unlike a gradient X.
            var cross = isChecked ? new XElement(Xhtml.span,
                new XAttribute("style", "display:grid;width:100%;height:100%"),
                new[] { "45", "-45" }.Select(angle => new XElement(Xhtml.span, new XAttribute("style",
                    "grid-area:1/1;align-self:center;border-top:0.06em solid currentColor;transform:rotate(" + angle + "deg)")))) : null;
            return new XElement(Xhtml.span,
                new XAttribute("role", "checkbox"), new XAttribute("aria-checked", isChecked ? "true" : "false"),
                new XAttribute("aria-label", (string)source.Attribute(FormFieldNameAttribute)!),
                new XAttribute("aria-readonly", "true"), new XAttribute("contenteditable", "false"),
                new XAttribute("style", "white-space:nowrap" + (size == null ? "" :
                    ";font-size:" + (size.Value / 2).ToString(CultureInfo.InvariantCulture) + "pt")),
                new XElement(Xhtml.span, new XAttribute("aria-hidden", "true"),
                    new XAttribute("style", "display:inline-block;width:0"), "\u00a0"),
                new XElement(Xhtml.span, new XAttribute("aria-hidden", "true"), new XAttribute("style", boxStyle), cross));
        }

        /// <summary>The marker <see cref="WmlToHtmlConverterSettings.StampReferenceFields"/> puts around a
        /// REF / PAGEREF / NOTEREF result.</summary>
        /// <remarks><c>data-field-cached</c> is the text the session counts for <paramref name="source"/>: a tab or
        /// break is one character there, and the rendered result shows none.</remarks>
        private static XElement ReferenceFieldSpan((string Kind, string Target, bool Hyperlink) field,
            IEnumerable<XElement> source, object content) =>
            new XElement(Xhtml.span,
                new XAttribute("data-field", field.Kind),
                new XAttribute("data-field-target", field.Target),
                new XAttribute("data-field-cached", SessionText(source)),
                field.Hyperlink ? new XAttribute("data-field-hyperlink", "true") : null,
                content);

        /// <summary>The text the session counts for <paramref name="source"/>, a field's elements in one paragraph: the
        /// text of every run there that is not removed (in a <c>w:del</c> or <c>w:moveFrom</c>).</summary>
        private static string SessionText(IEnumerable<XElement> source) =>
            string.Concat(source.SelectMany(e => e.DescendantsAndSelf(W.r)
                    .Where(r => ReferenceEquals(r.Ancestors(W.p).FirstOrDefault(), e.Ancestors(W.p).FirstOrDefault())))
                .Where(r => !r.Ancestors().TakeWhile(a => a.Name != W.p).Any(a => a.Name == W.del || a.Name == W.moveFrom))
                .Select(DocxSession.RunText));

        /// <param name="outerField">The field whose content <paramref name="elements"/> are, when its nested fields
        /// are to be converted: a nested field's id is the greater.</param>
        private static object ConvertContentThatCanContainFields(WordprocessingDocument wordDoc, WmlToHtmlConverterSettings settings,
            IEnumerable<XElement> elements, int? outerField = null)
        {
            var grouped = elements
                .GroupAdjacent(e => e.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?
                    .Select(st => (int?)st.Id).Where(id => outerField == null || id > outerField).Min())
                .ToList();

            var txformed = grouped
                .Select(g =>
                {
                    var key = g.Key;
                    if (key == null)
                        return (object)g.Select(n => ConvertToHtmlTransform(wordDoc, settings, n, false, 0m));

                    var instrText = FieldRetriever.InstrText(g.First().Ancestors().Last(), (int)key)
                        .TrimStart('{').TrimEnd('}');
                    // The code as Word reads it, each nested field's result in place of that field (issue #1875).
                    List<(string Text, bool Result)> Evaluated() =>
                        FieldRetriever.EvaluatedInstrText(g.First().Ancestors().Last(), (int)key);

                    // Mark PAGE/NUMPAGES results so the paginator can substitute each page's real
                    // number: a header/footer is cloned onto every page, so the field's single
                    // cached result would otherwise read the same on all of them. Paginated mode,
                    // or a caller that paginates a block render itself (StampPageNumberFields) —
                    // every other mode's HTML stays untouched.
                    if ((settings.RenderPagination == PaginationMode.Paginated || settings.StampPageNumberFields)
                        && Internal.PageNumberFieldInstr.TryParse(instrText) is { } pageField)
                    {
                        var fieldContent = g.Select(n => ConvertToHtmlTransform(wordDoc, settings, n, false, 0m));
                        // With deleted content hidden, a deleted field shows nothing, so there is
                        // no number for the paginator to fill in.
                        if (!settings.ShowDeletedRevisionContent && FieldRetriever.IsDeletedField(g.First().Ancestors().Last(), (int)key))
                            return fieldContent;
                        // A code that holds hidden text makes the marker count the field's text (FieldAtom).
                        return PreserveJoinedFieldSources(InsideRevision(EditorAtom(new XElement(Xhtml.span,
                            new XAttribute("data-field", pageField.Kind),
                            pageField.FormatSwitch is null
                                ? null
                                : new XAttribute("data-field-format", pageField.FormatSwitch),
                            settings.StampAnchors && HidesCodeText(g, id => id == key)
                                ? new XAttribute("data-field-cached", SessionText(g)) : null,
                            fieldContent))));
                    }

                    // A cross-reference field, for an editor that keeps it whole (StampReferenceFields).
                    // A field nested in its code names the bookmark with its result ({ REF Mark{ PAGE } }); the
                    // code holds a brace only then.
                    if (settings.StampReferenceFields && Internal.ReferenceFieldInstr.TryParse(instrText) is { } raw
                        && (!instrText.Contains('{') ? raw : Internal.ReferenceFieldInstr.TryParse(
                            string.Concat(Evaluated().Select(piece => piece.Text)))) is { } reference)
                    {
                        // (a reference inside the result is marked in its turn, not one in the code)
                        var referenceContent = Nested();
                        if (!settings.ShowDeletedRevisionContent && FieldRetriever.IsDeletedField(g.First().Ancestors().Last(), (int)key))
                            return referenceContent;
                        return PreserveJoinedFieldSources(InsideRevision(EditorAtom(ReferenceFieldSpan(reference, g, referenceContent))));
                    }

                    // A field nested in the result converts as it would outside it: a HYPERLINK there, as a
                    // contents entry written as a field is, is a link (issue #1870), and with
                    // StampReferenceFields a reference there, as the entry's PAGEREF is, is marked. A field
                    // nested in the instruction only feeds it: its content is hidden (NormalizeFieldResults,
                    // HiddenFieldCode), and it is no link, page-number or reference marker, which the paginator
                    // would fill in (issue #1875). The instruction converts element by element, so its bookmarks
                    // and revision marks stay. A link's result lays out its tabs as a w:hyperlink's runs do
                    // (issue #1877).
                    object Nested(bool link = false) => g.GroupAdjacent(e => IsResultOf(e, (int)key))
                        .Select(part => link && part.Key
                            ? ConvertLinkTabs(wordDoc, settings, part.ToList(), key)
                                ?? ConvertContentThatCanContainFields(wordDoc, settings, part, key)
                            : part.Key
                            ? ConvertContentThatCanContainFields(wordDoc, settings, part, key)
                            : part.Select(n => ConvertToHtmlTransform(wordDoc, settings, n, false, 0m)))
                        .ToList();
                    // A HYPERLINK field already inside a w:hyperlink renders as that link's content:
                    // an anchor cannot hold another.
                    if (!IsHyperlinkField(instrText) || g.First().Ancestors(W.hyperlink).Any())
                        return FieldAtom(settings, g, () => instrText, id => id == key, Nested());

                    // Convert the field's own children, as a w:hyperlink does, so a tracked change,
                    // bookmark or comment range inside the link keeps its rendering, and its tabs too. The link
                    // goes where Word's does: to the address a field nested in the code gives (issue #1875).
                    // A link is no atom, even when its code holds hidden text (a merged address): that code
                    // converts to the hidden code markers that count the text, at the link's start, and the
                    // display text after them is edited in place, as any link's is (issue #1899).
                    return HyperlinkFieldLink(HyperlinkInstruction.Target(Evaluated()), Nested(link: true));
                })
                .ToList();

            return txformed;
        }

        /// <summary>Whether a field instruction is a HYPERLINK, in any case, as Word reads a field's name.</summary>
        private static bool IsHyperlinkField(string instruction) =>
            string.Equals(FieldRetriever.FieldType(instruction), "HYPERLINK", StringComparison.OrdinalIgnoreCase);

        /// <summary>Whether an element is in the result of the field <paramref name="id"/>, not its instruction.</summary>
        private static bool IsResultOf(XElement element, int id) =>
            element.Annotation<Stack<FieldRetriever.FieldElementTypeInfo>>()?
                .Any(info => info.Id == id && info.FieldElementType == FieldRetriever.FieldElementTypeEnum.Result) == true;

        /// <summary>The <c>&lt;a&gt;</c> a HYPERLINK field's result renders in, the field simple or complex. An
        /// anchor cannot hold another: a bookmark target inside the link keeps its id on a span, and a
        /// w:hyperlink inside the result gives up its own link. The anchors generated for note references
        /// and comment markers stay as they are, and the link is split around them (see
        /// <see cref="DocumentLink"/>). <paramref name="target"/> is where it goes; null for nowhere.</summary>
        private static object HyperlinkFieldLink(string? target, object content)
        {
            var a = target is { } href
                ? new XElement(Xhtml.a, new XAttribute("href", href), content)
                : new XElement(Xhtml.a, content);
            foreach (var inner in a.Descendants(Xhtml.a).ToList())
            {
                if (inner.Attributes().All(attribute => attribute.Name == "id"))
                    inner.Name = Xhtml.span;
                else if (inner.Annotation<WordHyperlinkAnchor>() != null)
                    inner.ReplaceWith(TakeNodes(inner));
            }
            return DocumentLink(a);
        }

        /// <summary>
        /// Word often writes a deleted or inserted field as one revision per run, each with its
        /// own id and sometimes its own date, so the marker built around the field's runs holds a
        /// row of <c>&lt;del&gt;</c> (or <c>&lt;ins&gt;</c>) elements. When every part that shows
        /// text is the same kind of revision, the marker moves inside the one that holds the
        /// result: the paginator replaces a marker's text, and outside the revision it would drop
        /// the revision's styling, and the editor would count deleted text (issue #1272).
        /// </summary>
        private static XElement InsideRevision(XElement marker)
        {
            static bool IsRevision(XNode node) => node is XElement { Name.LocalName: "del" or "ins" };
            var parts = marker.Nodes().ToList();
            var shown = parts.Where(part => part is XElement e ? e.Value.Length > 0 : part is XText t && t.Value.Length > 0).ToList();
            if (shown.Count == 0 || !shown.All(IsRevision)
                || shown.Cast<XElement>().Any(part => part.Name != ((XElement)shown[0]).Name))
                return marker;

            var host = (XElement)shown[0];
            var content = parts.SelectMany(part => IsRevision(part) ? ((XElement)part).Nodes() : new[] { part }).ToList();
            foreach (var node in content)
                node.Remove(); // detach, so the move keeps each node's style annotations
            marker.RemoveNodes();
            marker.Add(content);
            host.Add(marker);
            return host;
        }

        #region Image Processing

        // Keep this deliberately small: it describes namespaces that are meaningful to this HTML
        // projection, not every namespace Word itself can consume. In particular, an obsolete
        // pre-release wps namespace must fall through to its VML fallback (as Word does).
        private static readonly HashSet<string> HtmlSupportedMarkupNamespaces = new HashSet<string>(StringComparer.Ordinal)
        {
            "urn:schemas-microsoft-com:vml",
            "urn:schemas-microsoft-com:office:office",
            "urn:schemas-microsoft-com:office:word",
            WPS.wps.NamespaceName,
            WPG.wpg.NamespaceName,
            WPC.wpc.NamespaceName,
            WP14.wp14.NamespaceName,
            W14.w14.NamespaceName,
        };

        private static object? ProcessAlternateContent(WordprocessingDocument wordDoc,
            WmlToHtmlConverterSettings settings, XElement alternateContent, decimal currentMarginLeft)
        {
            // Markup Compatibility requires readers to use the Fallback whenever none of the
            // available Choice branches advertises only namespaces they understand. This also
            // gives older draft DrawingML shapes a portable VML representation instead of
            // silently dropping the entire logical object.
            var selected = SelectedMarkupBranch(alternateContent);

            return selected == null
                ? null
                : selected.Elements().Select(e => ConvertToHtmlTransform(wordDoc, settings, e, false,
                    currentMarginLeft));
        }

        /// <summary>The branch of an <c>mc:AlternateContent</c> this converter renders, if any.</summary>
        internal static XElement? SelectedMarkupBranch(XElement alternateContent) =>
            alternateContent.Elements(MC.Choice).FirstOrDefault(IsSupportedMarkupChoice)
                ?? alternateContent.Element(MC.Fallback);

        private static bool IsSupportedMarkupChoice(XElement choice)
        {
            var requires = (string?)choice.Attribute("Requires");
            if (string.IsNullOrWhiteSpace(requires))
                return true;

            return requires.Split(' ', StringSplitOptions.RemoveEmptyEntries)
                .Select(prefix => choice.GetNamespaceOfPrefix(prefix)?.NamespaceName ?? string.Empty)
                .All(HtmlSupportedMarkupNamespaces.Contains);
        }


        public static XElement? ProcessImage(WordprocessingDocument wordDoc,
            XElement element, Func<ImageInfo, XElement?>? imageHandler, WmlToHtmlConverterSettings? settings = null)
        {
            if (element.Name == W.drawing)
            {
                var group = ProcessDrawingTextGroup(wordDoc, element, imageHandler, settings);
                if (group != null) return group;
                var chart = ProcessChart(wordDoc, element);
                if (chart != null)
                {
                    RecordImageRepresentation(settings, element);
                    return chart;
                }

                // Preserve established image output for the uncommon shape that carries both an
                // image and textbox body. A textbox-only drawing falls through when no image can
                // be resolved (including a malformed/missing relationship).
                if (imageHandler != null)
                {
                    var image = ProcessDrawing(wordDoc, element, imageHandler, settings);
                    if (image != null)
                    {
                        RecordImageRepresentation(settings, element);
                        return image;
                    }
                }
                return ProcessTextBox(wordDoc, element, settings)
                    ?? ProcessDrawingShape(wordDoc, element, imageHandler != null, settings);
            }
            if (element.Name == W.pict || element.Name == W._object)
            {
                if (element.Elements(VML.group).Any() || element.Elements().Where(IsVmlShape).Skip(1).Any()
                    || element.Elements(MC.AlternateContent).Any())
                    return ProcessVmlMembers(wordDoc, element, imageHandler, settings);
                if (imageHandler != null)
                {
                    var image = ProcessPictureOrObject(wordDoc, element, imageHandler, settings);
                    if (image != null)
                    {
                        RecordImageRepresentation(settings, element);
                        return image;
                    }
                }
                return ProcessTextBox(wordDoc, element, settings)
                    ?? ProcessVmlShape(element, settings);
            }
            return null;
        }

        private static void RecordImageRepresentation(WmlToHtmlConverterSettings? settings, XElement source)
        {
            if (settings?.SourceAnchorIdentityProvider != null) settings.ImageRepresentations.Add(source);
        }

        private sealed class LinkedTextBoxStoryIds
        {
            internal HashSet<string> Values { get; }
            internal HashSet<string> VmlTargets { get; }
            internal Dictionary<string, XElement> VmlShapeTypes { get; }

            internal LinkedTextBoxStoryIds(OpenXmlPart part)
            {
                Values = new HashSet<string>(part.GetXDocument().Descendants(WPS.wps + "linkedTxbx")
                    .Select(TextBoxStoryId), StringComparer.Ordinal);
                VmlTargets = part.GetXDocument().Descendants(VML.textbox)
                    .Select(box => ParseVmlStyle((string?)box.Attribute("style")).GetValueOrDefault("mso-next-textbox"))
                    .OfType<string>().Select(target => target.TrimStart('#')).ToHashSet(StringComparer.Ordinal);
                VmlShapeTypes = new Dictionary<string, XElement>(StringComparer.Ordinal);
                foreach (var type in part.GetXDocument().Descendants(VML.shapetype))
                    if ((string?)type.Attribute("id") is { } id) VmlShapeTypes.TryAdd(id, type);
            }
        }

        private static string TextBoxStoryId(XElement box)
        {
            var raw = (string?)box.Attribute("id") ?? "0";
            return ushort.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id)
                ? id.ToString(CultureInfo.InvariantCulture) : raw;
        }

        /// <summary>
        /// Projects a DrawingML or VML text box into valid inline HTML. Word commonly stores the
        /// same logical box in an <c>mc:Choice</c> and a VML fallback; callers select one branch
        /// before reaching here. This models dimensions, simple fill/border and its Word paragraphs.
        /// Supported page/margin VML coordinates use the shared DrawingML anchor model during
        /// pagination; other legacy placement keeps its established inline fallback.
        /// </summary>
        private static XElement? ProcessTextBox(WordprocessingDocument wordDoc, XElement element,
            WmlToHtmlConverterSettings? settings, ShapeBox? groupFrame = null, ShapeBox? drawingFrame = null)
        {
            var textBoxContent = element.Descendants(W.txbxContent).FirstOrDefault();
            var continuation = element.Descendants(WPS.wps + "linkedTxbx").FirstOrDefault();
            if (textBoxContent == null && continuation == null)
                return null;

            var owner = GetOwningPart(wordDoc, element);
            var stories = owner.Annotation<LinkedTextBoxStoryIds>();
            if (stories == null)
            {
                stories = new LinkedTextBoxStoryIds(owner);
                owner.AddAnnotation(stories);
            }
            var start = textBoxContent?.Ancestors(WPS.txbx).FirstOrDefault();
            var linked = continuation != null || (start != null && stories.Values.Contains(TextBoxStoryId(start)));

            var wrapper = new XElement(Xhtml.span, new XAttribute("data-docx-textbox", "true"));
            if (linked)
            {
                wrapper.SetAttributeValue("data-docx-textbox-linked", "true");
                if (owner is HeaderPart or FooterPart) wrapper.SetAttributeValue("data-docx-textbox-repeat", "true");
                wrapper.SetAttributeValue("data-docx-textbox-story", owner.Uri + "#" + TextBoxStoryId(continuation ?? start!));
                wrapper.SetAttributeValue("data-docx-textbox-seq", continuation == null ? "0" : (string?)continuation.Attribute("seq") ?? "");
            }
            var style = new Dictionary<string, string>
            {
                { "display", "inline-block" },
                { "box-sizing", "border-box" },
                { "vertical-align", "top" },
                { "overflow", "hidden" },
                // A text box is a separate text story. Its paragraphs must not inherit the
                // containing run's computed line height; explicit inner spacing still wins.
                { "line-height", "normal" },
            };

            var drawingContainer = element.Elements()
                .FirstOrDefault(e => e.Name == WP.inline || e.Name == WP.anchor);
            var vmlShape = textBoxContent?.Ancestors().FirstOrDefault(IsVmlShape);
            var bodyPr = (textBoxContent ?? continuation)?.Ancestors(WPS.wsp).FirstOrDefault()?.Element(WPS.bodyPr);
            var drawingFit = ResolveDrawingTextBoxFit(wordDoc, bodyPr);
            var autoFit = vmlShape != null ? HasVmlTextBoxAutoFit(vmlShape) : drawingFit == A.spAutoFit;
            // ProcessImage's settings parameter defaults to null for callers with no pagination
            // config, but AddDrawingTextBoxStyle dereferences settings.RenderPagination once the
            // drawing has an anchor, and ConvertToHtmlTransform requires non-null settings
            // throughout. This mirrors pre-existing behavior: a null settings here has always
            // been able to NRE downstream when a text box is actually present.
            if (drawingContainer != null)
                AddDrawingTextBoxStyle(style, wrapper, element, drawingContainer, settings!, autoFit, bodyPr);
            else if (drawingFrame is { } drawingBounds)
            {
                // Keep the original member attached to its owning part; only its frame is synthetic.
                var frame = new XElement(WP.inline, new XElement(WP.extent,
                    new XAttribute(NoNamespace.cx, (long)Math.Round(drawingBounds.Width)),
                    new XAttribute(NoNamespace.cy, (long)Math.Round(drawingBounds.Height))));
                AddDrawingTextBoxStyle(style, wrapper, element, frame,
                    settings ?? new WmlToHtmlConverterSettings(), autoFit, bodyPr);
                // The group's SVG member paints the actual geometry, theme fill and outline.
                style.Remove("background-color");
                style.Remove("border");
            }
            else if (vmlShape != null)
            {
                if (groupFrame == null && settings?.RenderPagination == PaginationMode.Paginated && CreateVmlDrawingAnchor(vmlShape) is XElement anchor)
                    AddDrawingFrameStyle(style, wrapper, anchor, settings, autoFit);
                AddVmlTextBoxStyle(style, vmlShape);
                if (groupFrame is { } frame)
                {
                    style["width"] = VmlPointLength(frame.Width);
                    if (!autoFit) style["height"] = VmlPointLength(frame.Height);
                }
            }

            // A fixed source-authored text box intentionally clips overflow. Preserve that
            // provenance so pagination can distinguish an unpainted blank line from content loss.
            if (!linked && !autoFit && style.ContainsKey("height"))
                wrapper.SetAttributeValue("data-docx-textbox-clip", "true");
            // Internal clipping needs an explicitly fixed DrawingML box, or a legacy box with
            // no fit/shrink/link directives. Effective fixed sizing also permits a separate
            // page-placement proof, which binds the original ink geometry to the authored position.
            if (!linked && !autoFit && (string?)wrapper.Attribute("data-docx-shape") != "partial"
                && TryVmlPointEmu(style.GetValueOrDefault("width"), out var clipWidth) && clipWidth > 0
                && TryVmlPointEmu(style.GetValueOrDefault("height"), out var clipHeight) && clipHeight > 0)
            {
                var fixedVml = vmlShape != null && HasFixedVmlTextBoxSizing(vmlShape, stories);
                if (fixedVml || (vmlShape == null && drawingFit == A.noAutofit && bodyPr?.Element(A.noAutofit) != null
                    && (string?)bodyPr.Attribute("vertOverflow") is null or "clip"
                    && (string?)bodyPr.Attribute("horzOverflow") is null or "clip"))
                    wrapper.SetAttributeValue("data-docx-textbox-source-clip", "true");
                if ((string?)wrapper.Attribute("data-docx-drawing-anchor") == "true"
                    && (fixedVml || (vmlShape == null && drawingFit == A.noAutofit)))
                    wrapper.SetAttributeValue("data-docx-textbox-source-position", "true");
            }

            // Resizing changes the box dimensions, not an explicit page offset. This narrower
            // provenance permits paper-placement proof only; it never certifies internal clipping.
            if (!linked && owner is MainDocumentPart && (string?)wrapper.Attribute("data-docx-shape") != "partial"
                && IsResizingPageOffsetTextBox(element, drawingContainer, bodyPr, drawingFit))
                wrapper.SetAttributeValue("data-docx-textbox-source-position", "page-offset");

            var renderedBlocks = new List<object>();
            foreach (var group in (textBoxContent?.Elements() ?? Enumerable.Empty<XElement>()).GroupAdjacent(child => child.Name == W.p))
            {
                if (group.Key)
                {
                    // Text-box paragraphs share the same contextual-spacing rules as ordinary
                    // paragraphs. Converting them one at a time retained inter-paragraph space
                    // that Word suppresses, pushing visible text below a fixed box's clip.
                    var projected = new XElement(Xhtml.span,
                        ApplyContextualSpacing(wordDoc, settings!, group.ToList(), 0, group.Count(), 0m));
                    var paragraphs = projected.Elements().ToList();
                    projected.RemoveNodes(); // Detach without losing the style annotations.
                    foreach (var paragraph in paragraphs)
                    {
                        // A block-level span keeps the enclosing run/paragraph valid HTML.
                        paragraph.Name = Xhtml.span;
                        if (linked) paragraph.SetAttributeValue("data-docx-textbox-paragraph", "true");
                        var paragraphStyle = paragraph.Annotation<Dictionary<string, string>>();
                        if (paragraphStyle == null)
                        {
                            paragraphStyle = new Dictionary<string, string>();
                            paragraph.AddAnnotation(paragraphStyle);
                        }
                        paragraphStyle.AddIfMissing("display", "block");
                        if (autoFit)
                        {
                            // An automatically fitted shape excludes the document style's
                            // trailing paragraph spacing from its content-driven height.
                            paragraphStyle["margin-bottom"] = "0";
                        }
                        renderedBlocks.Add(paragraph);
                    }
                    continue;
                }

                foreach (var child in group.Where(child => child.Name == W.tbl))
                {
                    // Tables cannot legally live inside a span. Keep their text visible rather
                    // than emitting invalid nested block markup; full table projection inside a
                    // floating text box remains a separate layout feature.
                    var text = child.Descendants(W.t).Select(t => t.Value).StringConcatenate();
                    if (!string.IsNullOrEmpty(text))
                    {
                        var tableText = new XElement(Xhtml.span, new XText(text));
                        tableText.AddAnnotation(new Dictionary<string, string>
                        {
                            { "display", "block" },
                        });
                        renderedBlocks.Add(tableText);
                    }
                }
            }

            if (renderedBlocks.Count == 0 && continuation == null)
                return null;

            wrapper.Add(renderedBlocks);
            wrapper.AddAnnotation(style);
            return wrapper;
        }

        // Word 2008's external textbox part uses this namespace rather than the W14 namespace
        // used elsewhere in the document. Keep it local because the namespace only exists to
        // normalize this compatibility representation into standard w:txbxContent markup.
        private static readonly XName LegacyExternalTextBox = XName.Get("txbx",
            "http://schemas.microsoft.com/office/word/2008/9/12/wordml");

        private static readonly XName ExternalTextBoxRelationshipId = R.r + "txbx";

        private static void InlineExternalTextBoxBodies(WordprocessingDocument wordDoc)
        {
            foreach (var ownerPart in wordDoc.ContentParts())
            {
                var ownerDocument = ownerPart.GetXDocument();
                var textBoxes = ownerDocument.Descendants(WPS.txbx)
                    .Where(textBox => !textBox.Descendants(W.txbxContent).Any())
                    .ToList();
                var changed = false;

                foreach (var textBox in textBoxes)
                {
                    var relationshipId = (string?)textBox.Attribute(ExternalTextBoxRelationshipId);
                    if (string.IsNullOrWhiteSpace(relationshipId))
                        continue;

                    var relatedPart = ownerPart.Parts
                        .Where(pair => pair.RelationshipId == relationshipId)
                        .Select(pair => pair.OpenXmlPart)
                        .FirstOrDefault();
                    if (relatedPart == null || !IsXmlPart(relatedPart))
                        continue;

                    try
                    {
                        var textBoxContent = GetExternalTextBoxContent(relatedPart);
                        if (textBoxContent == null)
                            continue;

                        RemapExternalTextBoxRelationships(relatedPart, ownerPart, textBoxContent);
                        textBox.Add(textBoxContent);
                        changed = true;
                    }
                    catch (System.Xml.XmlException)
                    {
                        // A broken compatibility part must not prevent the rest of the document
                        // from rendering. Leave the selected Choice empty rather than promoting
                        // its VML fallback.
                    }
                    catch (System.IO.IOException)
                    {
                        // Treat unreadable related parts like missing textbox content.
                    }
                    catch (InvalidOperationException)
                    {
                        // Some malformed package relationships cannot provide a readable part.
                    }
                }

                if (changed)
                    ownerPart.PutXDocument();
            }
        }

        private static bool IsXmlPart(OpenXmlPart part)
        {
            var contentType = part.ContentType;
            return contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(contentType, "application/xml", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(contentType, "text/xml", StringComparison.OrdinalIgnoreCase);
        }

        private static XElement? GetExternalTextBoxContent(OpenXmlPart part)
        {
            var root = part.GetXDocument().Root;
            if (root == null)
                return null;

            // Be tolerant of a producer that writes normal inline textbox markup into the
            // relationship target.
            var inlineContent = root.Name == W.txbxContent
                ? root
                : root.Descendants(W.txbxContent).FirstOrDefault();
            if (inlineContent != null)
                return new XElement(inlineContent);

            // Legacy external textbox parts place paragraphs/tables directly under w14:txbx.
            // Wrap those cloned blocks in the standard inline container expected downstream.
            if (root.Name != LegacyExternalTextBox && root.Name != W14.w14 + "txbx")
                return null;

            var blocks = root.Elements()
                .Where(element => element.Name == W.p || element.Name == W.tbl)
                .Select(element => new XElement(element))
                .ToList();
            return blocks.Count == 0 ? null : new XElement(W.txbxContent, blocks);
        }

        /// <summary>
        /// External text-box XML is cloned into its referring story. Relationship ids in that
        /// clone must move with it: ids are local to the external part and can legally collide
        /// with unrelated ids in document.xml/header.xml. Import each referenced relationship
        /// into the destination story and rewrite the clone before it is serialized there.
        /// </summary>
        private static void RemapExternalTextBoxRelationships(
            OpenXmlPart sourcePart,
            OpenXmlPart destinationPart,
            XElement clonedContent)
        {
            var attributes = clonedContent.DescendantsAndSelf()
                .Attributes()
                .Where(attribute => attribute.Name.Namespace == R.r &&
                    !string.IsNullOrWhiteSpace(attribute.Value))
                .ToList();
            var remappedIds = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var sourceId in attributes.Select(attribute => attribute.Value)
                .Distinct(StringComparer.Ordinal))
            {
                string? destinationId = null;
                var hyperlink = sourcePart.HyperlinkRelationships
                    .FirstOrDefault(relationship => relationship.Id == sourceId);
                if (hyperlink != null)
                {
                    var existing = destinationPart.HyperlinkRelationships.FirstOrDefault(relationship =>
                        relationship.IsExternal == hyperlink.IsExternal &&
                        string.Equals(relationship.Uri?.OriginalString,
                            hyperlink.Uri?.OriginalString, StringComparison.Ordinal));
                    destinationId = (existing ?? destinationPart.AddHyperlinkRelationship(
                        hyperlink.Uri, hyperlink.IsExternal)).Id;
                }
                else
                {
                    var external = sourcePart.ExternalRelationships
                        .FirstOrDefault(relationship => relationship.Id == sourceId);
                    if (external != null)
                    {
                        var existing = destinationPart.ExternalRelationships.FirstOrDefault(relationship =>
                            relationship.RelationshipType == external.RelationshipType &&
                            string.Equals(relationship.Uri?.OriginalString,
                                external.Uri?.OriginalString, StringComparison.Ordinal));
                        destinationId = (existing ?? destinationPart.AddExternalRelationship(
                            external.RelationshipType, external.Uri)).Id;
                    }
                    else
                    {
                        var child = sourcePart.Parts
                            .FirstOrDefault(pair => pair.RelationshipId == sourceId).OpenXmlPart;
                        if (child != null)
                        {
                            var existing = destinationPart.Parts.FirstOrDefault(pair =>
                                ReferenceEquals(pair.OpenXmlPart, child));
                            try
                            {
                                destinationId = existing.OpenXmlPart != null
                                    ? existing.RelationshipId
                                    : destinationPart.CreateRelationshipToPart(child);
                            }
                            catch (Exception exception) when (exception is ArgumentException or
                                InvalidOperationException or OpenXmlPackageException)
                            {
                                // Some producer-specific part types cannot be children of a story
                                // part. Removing the dangling reference below preserves surrounding
                                // text without allowing a same-id collision to select wrong content.
                            }
                        }
                    }
                }

                if (destinationId != null)
                    remappedIds[sourceId] = destinationId;
            }

            // Rewrite only after every mapping is known. A destination-generated id can
            // legitimately equal a different source id; mutating during discovery would then
            // remap the first relationship a second time to the wrong target.
            foreach (var attribute in attributes.Where(attribute => attribute.Parent != null))
            {
                if (remappedIds.TryGetValue(attribute.Value, out var destinationId))
                    attribute.Value = destinationId;
                else
                    attribute.Remove();
            }
        }

        private static bool IsResizingPageOffsetTextBox(XElement drawing, XElement? anchor, XElement? bodyPr, XName? fit)
        {
            // Running stories can reuse one source identity on differently sized pages. Keep
            // their existing fixed-box contract until placement proof is scoped per story clone.
            if (anchor?.Name != WP.anchor || drawing.Ancestors(W.p).FirstOrDefault()?.Parent?.Name != W.body
                || (fit != A.spAutoFit && fit != A.noAutofit) || IsTrueAttribute(anchor, "simplePos")
                || anchor.Element(WP.wrapNone) == null) return false;
            var shape = anchor.Element(A.graphic)?.Element(A.graphicData)?.Element(WPS.wsp);
            if (shape == null || bodyPr == null || ((long?)bodyPr.Attribute("rot") ?? 0) != 0
                || (string?)bodyPr.Attribute("vert") is not (null or "horz")) return false;
            var transform = shape.Element(WPS.spPr)?.Element(A.xfrm);
            if (((long?)transform?.Attribute("rot") ?? 0) != 0
                || (transform != null && (IsTrueAttribute(transform, "flipH") || IsTrueAttribute(transform, "flipV")))) return false;
            foreach (var axis in new[] { WP.positionH, WP.positionV })
            {
                var position = anchor.Element(axis);
                if ((string?)position?.Attribute("relativeFrom") != "page" || position.Element(WP.align) != null
                    || position.Element(WP.posOffset) == null) return false;
            }
            var resizing = fit == A.spAutoFit;
            foreach (var (name, value) in new[] { (WP14.sizeRelH, WP14.pctWidth), (WP14.sizeRelV, WP14.pctHeight) })
            {
                if (anchor.Element(name) is not { } relative) continue;
                if (DrawingRelativeSize(relative, value) is not { } size || size.Percentage < 0
                    || (size.Percentage > 0 && size.RelativeFrom != "page")) return false;
                resizing |= size.Percentage > 0;
            }
            return resizing;
        }

        private static void AddDrawingTextBoxStyle(Dictionary<string, string> style, XElement wrapper,
            XElement drawing, XElement drawingContainer, WmlToHtmlConverterSettings settings, bool autoFit, XElement? bodyProperties)
        {
            AddDrawingFrameStyle(style, wrapper, drawingContainer, settings, autoFit);
            if (drawingContainer.Name == WP.anchor &&
                drawing.Descendants().Any(e => e.Name == WpgGroup || e.Name == WpcCanvas))
                ReportShapeLayoutLoss(wrapper, settings, "Non-text members of this drawing group are not rendered");

            var shapeProperties = drawing.Descendants(WPS.spPr).FirstOrDefault();
            if (shapeProperties != null)
            {
                if (shapeProperties.Element(A.custGeom) != null)
                    ReportShapeLayoutLoss(wrapper, settings, "Custom textbox geometry and text region are approximated");
                var fill = (string?)shapeProperties.Element(A.solidFill)?.Element(A.srgbClr)?.Attribute("val");
                if (IsHexColor(fill))
                    style.AddIfMissing("background-color", "#" + fill);

                var line = shapeProperties.Element(A.ln);
                var lineColor = (string?)line?.Element(A.solidFill)?.Element(A.srgbClr)?.Attribute("val");
                if (IsHexColor(lineColor))
                {
                    // lineColor is only non-null (per IsHexColor's [NotNullWhen(true)]) when
                    // line itself was non-null, since lineColor is derived via line?.Element(...).
                    var widthEmu = (long?)line!.Attribute("w") ?? 12700L;
                    style.AddIfMissing("border", string.Format(NumberFormatInfo.InvariantInfo,
                        "{0:0.##}pt solid #{1}", widthEmu / 12700.0, lineColor));
                }
            }

            if (bodyProperties != null)
            {
                // LibreOffice honors DrawingML's automatic shape fitting: a one-line text box
                // with a large stored extent shrinks to its content height. Leaving the fixed
                // extent here creates a visibly oversized rectangle in the visual oracle.
                if (autoFit)
                    style.Remove("height");
                AddEmuPadding(style, "padding-left", (long?)bodyProperties.Attribute("lIns"));
                AddEmuPadding(style, "padding-top", (long?)bodyProperties.Attribute("tIns"));
                AddEmuPadding(style, "padding-right", (long?)bodyProperties.Attribute("rIns"));
                AddEmuPadding(style, "padding-bottom", (long?)bodyProperties.Attribute("bIns"));
            }
        }

        private static void AddDrawingFrameStyle(Dictionary<string, string> style, XElement wrapper,
            XElement drawingContainer, WmlToHtmlConverterSettings settings, bool autoFit)
        {
            var extentCx = (long?)drawingContainer.Elements(WP.extent)
                .Attributes(NoNamespace.cx).FirstOrDefault();
            var extentCy = (long?)drawingContainer.Elements(WP.extent)
                .Attributes(NoNamespace.cy).FirstOrDefault();
            AddEmuDimensions(style, extentCx, extentCy);

            if (drawingContainer.Name == WP.anchor)
            {
                AddDrawingAnchorMetadata(wrapper, drawingContainer, extentCx, extentCy, autoFit,
                    settings.RenderPagination == PaginationMode.Paginated);

                // A floating DrawingML object is outside the text flow. Pagination resolves the
                // stored bases/offsets after the paragraph has landed on a concrete page, then
                // promotes the object into that page's coordinate space. Keeping it absolute in
                // staging is equally important: otherwise its extent incorrectly consumes body
                // height before that page context exists.
                if (settings.RenderPagination == PaginationMode.Paginated)
                {
                    style["position"] = "absolute";
                }
                else
                {
                    // Standalone conversion has no page box in which to resolve an anchor. Keep
                    // the established column-alignment fallback there; paginated output must not
                    // flatten these bases because its runtime can position them exactly.
                    var horizontalAlign = drawingContainer.Element(WP.positionH)?
                        .Element(WP.align)?.Value;
                    if (horizontalAlign == "center")
                    {
                        style["display"] = "block";
                        style.AddIfMissing("margin-left", "auto");
                        style.AddIfMissing("margin-right", "auto");
                    }
                    else if (horizontalAlign == "right")
                    {
                        style["display"] = "block";
                        style.AddIfMissing("margin-left", "auto");
                    }
                }
            }

        }

        private static XElement? TextWrap(XElement anchor) => anchor.Elements().FirstOrDefault(e => e.Name == WP.wrapTopAndBottom ||
            e.Name == WP.wrapSquare || e.Name == WP.wrapTight || e.Name == WP.wrapThrough);

        /// <summary>
        /// Whether the paginator lays the body's text out around this drawing. Cells, text boxes, frames, notes and
        /// columns keep the approximation that continuous HTML uses.
        /// </summary>
        private static bool WrapsPageText(XElement anchor)
        {
            if (anchor.Name != WP.anchor || TextWrap(anchor) == null) return false;
            var paragraph = anchor.Ancestors(W.p).FirstOrDefault();
            return paragraph != null && paragraph.Ancestors().All(e => e.Name != W.tc && e.Name != W.txbxContent)
                && paragraph.Ancestors(W.body).Any() && paragraph.Element(W.pPr)?.Element(W.framePr) == null
                && ((int?)anchor.Annotation<SectionAnnotation>()?.SectionElement?.Element(W.cols)?.Attribute(W.num) ?? 1) <= 1;
        }

        /// <summary>
        /// States the area a floating drawing keeps clear of text: the side its text may use, the clearance around
        /// it and, for tight and through wrapping, its outline as fractions of its width and height.
        /// </summary>
        private static void AddTextExclusionMetadata(XElement wrapper, XElement anchor)
        {
            var wrap = TextWrap(anchor)!;
            wrapper.SetAttributeValue("data-docx-anchor-exclusion", wrap.Name == WP.wrapTopAndBottom ? "topAndBottom"
                : (string?)wrap.Attribute(NoNamespace.wrapText) ?? "bothSides");
            // An outline already says where the text may come; a box also keeps clear of what its effects add (ECMA-376 20.4.2.6).
            var outline = wrap.Name == WP.wrapTight || wrap.Name == WP.wrapThrough;
            var effects = outline ? null : wrap.Element(WP.effectExtent) ?? anchor.Element(WP.effectExtent);
            wrapper.SetAttributeValue("data-docx-anchor-clearance", string.Join(" ",
                new[] { (NoNamespace.distT, "t"), (NoNamespace.distR, "r"), (NoNamespace.distB, "b"), (NoNamespace.distL, "l") }
                    .Select(side => outline && side.Item2 is "t" or "b" ? 0
                        : (DrawingWrapDistance((long?)wrap.Attribute(side.Item1) ?? (long?)anchor.Attribute(side.Item1)) ?? 0)
                            + ((long?)effects?.Attribute(side.Item2) ?? 0))
                    .Select(emu => (emu / 12700m).ToString("0.####", NumberFormatInfo.InvariantInfo))));
            var points = wrap.Element(WP.wrapPolygon)?.Elements().Where(e => e.Name == WP.start || e.Name == WP.lineTo)
                .Select(e => ((long?)e.Attribute(NoNamespace.x), (long?)e.Attribute(NoNamespace.y))).ToList();
            if (points?.Count >= 3 && points.All(p => p.Item1 != null && p.Item2 != null))
                wrapper.SetAttributeValue("data-docx-anchor-contour", string.Join(" ", points.Select(p =>
                    string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####},{1:0.####}", p.Item1!.Value / 21600m, p.Item2!.Value / 21600m))));
        }

        private static long? DrawingWrapDistance(long? value)
        {
            // Some DrawingML writers serialize negative text clearance as uint32, while the
            // paired VML representation retains its signed distance. Decode only this field;
            // positions, extents and text-box insets have separate coordinate semantics.
            return value is > int.MaxValue and <= uint.MaxValue ? value - (1L << 32) : value;
        }

        /// <summary>
        /// Preserves the geometry of a floating DrawingML object for the browser paginator. Page,
        /// margin, column, paragraph, line, and character bases cannot be collapsed to one static
        /// CSS offset during XML conversion: several of them only exist after pagination. Wrap
        /// distances are emitted separately because they are text-clearance values, not additions
        /// to the object's position or to the text box's <c>wps:bodyPr</c> insets.
        /// </summary>
        private static void AddDrawingAnchorMetadata(XElement wrapper, XElement anchor,
            long? extentCx, long? extentCy, bool autoFit, bool paginated)
        {
            wrapper.Add(new XAttribute("data-docx-drawing-anchor", "true"));
            wrapper.SetAttributeValue("data-docx-anchor-behind", (bool?)anchor.Attribute("behindDoc") == true ? "true" : "false");
            wrapper.SetAttributeValue("data-docx-anchor-order", (uint?)anchor.Attribute("relativeHeight") ?? 0);
            AddEmuDataAttribute(wrapper, "data-docx-anchor-extent-width", extentCx);
            AddEmuDataAttribute(wrapper, "data-docx-anchor-extent-height", extentCy);

            if (IsTrueAttribute(anchor, "simplePos"))
            {
                wrapper.SetAttributeValue("data-docx-anchor-h-relative", "page");
                wrapper.SetAttributeValue("data-docx-anchor-v-relative", "page");
                AddEmuDataAttribute(wrapper, "data-docx-anchor-h-offset", (long?)anchor.Element(WP.simplePos)?.Attribute(NoNamespace.x) ?? 0);
                AddEmuDataAttribute(wrapper, "data-docx-anchor-v-offset", (long?)anchor.Element(WP.simplePos)?.Attribute(NoNamespace.y) ?? 0);
            }
            else
            {
                AddAnchorAxisMetadata(wrapper, anchor.Element(WP.positionH), "h");
                AddAnchorAxisMetadata(wrapper, anchor.Element(WP.positionV), "v");
            }

            var verticalWrap = anchor.Element(WP.wrapTopAndBottom);
            var sideWrap = anchor.Elements().FirstOrDefault(e => e.Name == WP.wrapSquare || e.Name == WP.wrapTight || e.Name == WP.wrapThrough);
            var wrap = verticalWrap ?? sideWrap ?? anchor.Element(WP.wrapNone);
            if (wrap != null) wrapper.SetAttributeValue("data-docx-anchor-wrap", wrap.Name.LocalName);
            AddEmuDataAttribute(wrapper, "data-docx-anchor-wrap-top",
                DrawingWrapDistance((long?)verticalWrap?.Attribute(NoNamespace.distT) ?? (long?)anchor.Attribute(NoNamespace.distT)));
            AddEmuDataAttribute(wrapper, "data-docx-anchor-wrap-right",
                DrawingWrapDistance((long?)sideWrap?.Attribute(NoNamespace.distR) ?? (long?)anchor.Attribute(NoNamespace.distR)));
            AddEmuDataAttribute(wrapper, "data-docx-anchor-wrap-bottom",
                DrawingWrapDistance((long?)verticalWrap?.Attribute(NoNamespace.distB) ?? (long?)anchor.Attribute(NoNamespace.distB)));
            AddEmuDataAttribute(wrapper, "data-docx-anchor-wrap-left",
                DrawingWrapDistance((long?)sideWrap?.Attribute(NoNamespace.distL) ?? (long?)anchor.Attribute(NoNamespace.distL)));

            if (paginated && WrapsPageText(anchor)) AddTextExclusionMetadata(wrapper, anchor);

            AddRelativeSizeMetadata(wrapper, anchor.Element(WP14.sizeRelH), WP14.pctWidth,
                "width");
            if (!autoFit)
            {
                AddRelativeSizeMetadata(wrapper, anchor.Element(WP14.sizeRelV), WP14.pctHeight,
                    "height");
            }
            else
            {
                wrapper.Add(new XAttribute("data-docx-anchor-autofit", "true"));
            }
        }

        private static void AddAnchorAxisMetadata(XElement wrapper, XElement? position, string axis)
        {
            if (position == null)
                return;

            var relativeFrom = (string?)position.Attribute(NoNamespace.relativeFrom);
            if (!string.IsNullOrWhiteSpace(relativeFrom))
                wrapper.Add(new XAttribute($"data-docx-anchor-{axis}-relative", relativeFrom));

            var align = position.Element(WP.align)?.Value;
            if (!string.IsNullOrWhiteSpace(align))
                wrapper.Add(new XAttribute($"data-docx-anchor-{axis}-align", align));

            AddEmuDataAttribute(wrapper, $"data-docx-anchor-{axis}-offset",
                (long?)position.Element(WP.posOffset));
        }

        private static (string RelativeFrom, decimal Percentage)? DrawingRelativeSize(XElement? relativeSize,
            XName percentageName)
        {
            if (relativeSize == null ||
                !decimal.TryParse(relativeSize.Element(percentageName)?.Value,
                    NumberStyles.Integer, NumberFormatInfo.InvariantInfo, out var rawPercentage))
                return null;
            var relativeFrom = (string?)relativeSize.Attribute(NoNamespace.relativeFrom);
            return string.IsNullOrWhiteSpace(relativeFrom) ? null : (relativeFrom, rawPercentage / 1000m);
        }

        private static void AddRelativeSizeMetadata(XElement wrapper, XElement? relativeSize,
            XName percentageName, string dimension)
        {
            if (DrawingRelativeSize(relativeSize, percentageName) is not { } size) return;
            wrapper.Add(new XAttribute($"data-docx-anchor-{dimension}-relative", size.RelativeFrom));
            wrapper.Add(new XAttribute($"data-docx-anchor-{dimension}-percent",
                size.Percentage.ToString("0.###", NumberFormatInfo.InvariantInfo)));
        }

        private static void AddEmuDataAttribute(XElement element, string name, long? emu)
        {
            if (emu == null)
                return;

            element.Add(new XAttribute(name,
                (emu.Value / 12700m).ToString("0.####", NumberFormatInfo.InvariantInfo)));
        }

        private static void AddVmlTextBoxStyle(Dictionary<string, string> style, XElement shape)
        {
            AddVmlDimensions(style, shape);

            var fill = NormalizeVmlCssColor((string?)shape.Attribute("fillcolor"));
            if (fill != null)
                style.AddIfMissing("background-color", fill);
            var stroke = NormalizeVmlCssColor((string?)shape.Attribute("strokecolor"));
            if (stroke != null)
                style.AddIfMissing("border", "1pt solid " + stroke);

            if (HasVmlTextBoxAutoFit(shape))
                style.Remove("height");
        }

        private static void AddVmlDimensions(Dictionary<string, string> style, XElement shape)
        {
            var vmlStyle = (string?)shape.Attribute("style");
            if (!string.IsNullOrEmpty(vmlStyle))
            {
                var tokens = vmlStyle.Split(';');
                var width = WidthInPoints(tokens);
                var height = HeightInPoints(tokens);
                if (width != null)
                    style.AddIfMissing("width", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.##}pt", width));
                if (height != null)
                    style.AddIfMissing("height", string.Format(NumberFormatInfo.InvariantInfo, "{0:0.##}pt", height));
            }

        }

        private static XName? ResolveDrawingTextBoxFit(WordprocessingDocument document, XElement? bodyPr)
        {
            if (bodyPr == null) return null; // Required shape context is missing.
            var ambiguous = false;
            XElement? Child(XElement? parent, XName name)
            {
                var matches = parent?.Elements(name).Take(2).ToList();
                ambiguous |= matches?.Count > 1;
                return matches?.FirstOrDefault();
            }
            bodyPr = Child(bodyPr.Parent, WPS.bodyPr);
            var theme = document.MainDocumentPart?.ThemePart?.GetXDocument().Root;
            var defaults = Child(theme, A.objectDefaults);
            var hierarchy = new[] { bodyPr, Child(Child(defaults, A.txDef), A.bodyPr),
                Child(Child(defaults, A.lnDef), A.bodyPr), Child(Child(defaults, A.spDef), A.bodyPr) };
            if (ambiguous || (theme != null && theme.Name != A.theme)) return null;
            // Office resolves omitted fit through the text-style hierarchy (MS-OE376 bodyPr
            // and noAutofit notes). Word has no master tier; theme overrides cannot contain bodyPr.
            foreach (var properties in hierarchy)
            {
                var choices = properties?.Elements().Where(e => e.Name == A.noAutofit
                    || e.Name == A.normAutofit || e.Name == A.spAutoFit).ToList();
                if (choices?.Count > 0) return choices.Count == 1 ? choices[0].Name : null;
            }
            return A.noAutofit;
        }

        private static bool HasVmlTextBoxAutoFit(XElement element) =>
            element.Descendants(VML.textbox)
                .Select(textBox => ParseVmlStyle((string?)textBox.Attribute("style"))
                    .GetValueOrDefault("mso-fit-shape-to-text")?.ToLowerInvariant())
                .Any(value => value is "t" or "true");

        private static bool HasFixedVmlTextBoxSizing(XElement shape, LinkedTextBoxStoryIds stories)
        {
            var boxes = shape.Elements(VML.textbox).ToList();
            var typeId = ((string?)shape.Attribute("type"))?.TrimStart('#');
            if (typeId != null && stories.VmlShapeTypes.TryGetValue(typeId, out var type))
                boxes.AddRange(type.Elements(VML.textbox));
            foreach (var box in boxes)
            {
                var style = ParseVmlStyle((string?)box.Attribute("style"));
                if (!string.IsNullOrWhiteSpace(style.GetValueOrDefault("mso-next-textbox"))) return false;
                foreach (var property in new[] { "mso-fit-shape-to-text", "mso-fit-text-to-shape" })
                    if (style.GetValueOrDefault(property)?.ToLowerInvariant() is { } value && value is not ("f" or "false"))
                        return false;
            }
            return !shape.Elements(VML.textbox).Append(shape).Attributes("id")
                .Any(id => stories.VmlTargets.Contains(id.Value));
        }

        private static void AddEmuDimensions(Dictionary<string, string> style, long? widthEmu, long? heightEmu)
        {
            if (widthEmu != null)
                style.AddIfMissing("width", string.Format(NumberFormatInfo.InvariantInfo,
                    "{0:0.##}pt", widthEmu.Value / 12700.0));
            if (heightEmu != null)
                style.AddIfMissing("height", string.Format(NumberFormatInfo.InvariantInfo,
                    "{0:0.##}pt", heightEmu.Value / 12700.0));
        }

        private static void AddEmuPadding(Dictionary<string, string> style, string cssName, long? emu)
        {
            if (emu != null)
                style.AddIfMissing(cssName, string.Format(NumberFormatInfo.InvariantInfo,
                    "{0:0.##}pt", emu.Value / 12700.0));
        }

        private static bool IsHexColor([NotNullWhen(true)] string? color) =>
            color != null && color.Length == 6 && color.All(Uri.IsHexDigit);

        private static string? NormalizeVmlCssColor(string? color)
        {
            if (string.IsNullOrWhiteSpace(color))
                return null;

            // VML theme colors can carry a Word-specific palette suffix, e.g.
            // "#156082 [3204]" or "white [3212]". Retain only the actual colour token;
            // accepting the complete attribute would both yield invalid CSS and allow a
            // malformed document to inject additional style declarations.
            var token = color.Trim().Split(' ')[0];
            if (token.Length > 1 && token[0] == '#' &&
                (token.Length == 4 || token.Length == 7 || token.Length == 9) &&
                token.Skip(1).All(Uri.IsHexDigit))
                return token;

            return token.All(char.IsLetter) &&
                   !string.Equals(token, "none", StringComparison.OrdinalIgnoreCase)
                ? token
                : null;
        }

        /// <summary>
        /// Relationships are scoped to the OOXML part that owns the source element. Header,
        /// footer, note, and comment parts commonly reuse relationship ids from document.xml;
        /// resolving through MainDocumentPart can therefore select the wrong resource or silently
        /// drop a valid one.
        /// </summary>
        private static void AnnotateOwningContentParts(WordprocessingDocument wordDoc)
        {
            foreach (var owner in Internal.OwnedPartRelationships.StoryParts(wordDoc))
            {
                var part = owner.Part;
                var root = part.GetXDocument().Root;
                if (root == null || ReferenceEquals(root.Annotation<OpenXmlPart>(), part))
                    continue;
                root.RemoveAnnotations<OpenXmlPart>();
                root.AddAnnotation(part);
            }
        }

        private static OpenXmlPart GetOwningPart(WordprocessingDocument wordDoc, XElement element) =>
            element?.AncestorsAndSelf().Select(candidate => candidate.Annotation<OpenXmlPart>())
                .FirstOrDefault(part => part != null) ??
            (element == null ? null : Internal.OwnedPartRelationships.FindOwner(wordDoc, element)?.Part) ??
            wordDoc.MainDocumentPart!;

        private static XElement? ProcessDrawing(WordprocessingDocument wordDoc,
            XElement element, Func<ImageInfo, XElement?> imageHandler, WmlToHtmlConverterSettings? settings = null)
        {
            var ownerPart = GetOwningPart(wordDoc, element);
            var containerElement = element.Elements()
                .FirstOrDefault(e => e.Name == WP.inline || e.Name == WP.anchor);
            if (containerElement == null) return null;

            string? hyperlinkUri = null;
            var hyperlinkElement = element
                .Elements(WP.inline)
                .Elements(WP.docPr)
                .Elements(A.hlinkClick)
                .FirstOrDefault();
            if (hyperlinkElement != null)
            {
                var rId = (string?)hyperlinkElement.Attribute(R.id);
                if (rId != null)
                {
                    var hyperlinkRel = ownerPart.HyperlinkRelationships.FirstOrDefault(hlr => hlr.Id == rId);
                    if (hyperlinkRel != null)
                    {
                        hyperlinkUri = PackageOpenRepair.TargetText(hyperlinkRel.Uri);
                    }
                }
            }

            var extentCx = (int?)containerElement.Elements(WP.extent)
                .Attributes(NoNamespace.cx).FirstOrDefault();
            var extentCy = (int?)containerElement.Elements(WP.extent)
                .Attributes(NoNamespace.cy).FirstOrDefault();
            var altText = (string?)containerElement.Elements(WP.docPr).Attributes(NoNamespace.descr).FirstOrDefault() ??
                          ((string?)containerElement.Elements(WP.docPr).Attributes(NoNamespace.name).FirstOrDefault() ?? "");

            var blipFill = containerElement.Elements(A.graphic)
                .Elements(A.graphicData)
                .Elements(Pic._pic).Elements(Pic.blipFill).FirstOrDefault();
            if (blipFill == null) return null;

            var imageRid = (string?)blipFill.Elements(A.blip).Attributes(R.embed).FirstOrDefault();
            if (imageRid == null) return null;

            var pp3 = ownerPart.Parts.FirstOrDefault(pp => pp.RelationshipId == imageRid);

            // Broken packages can point drawing image markup at any relationship target (for
            // example custom XML). Treat a non-image target the same as a missing image instead
            // of allowing a cast failure to abort the whole HTML conversion.
            var imagePart = pp3.OpenXmlPart as ImagePart;
            if (imagePart == null) return null;

            // If the image markup points to a NULL image, then following will throw an ArgumentOutOfRangeException
            try
            {
                imagePart = ownerPart.GetPartById(imageRid) as ImagePart;
            }
            catch (ArgumentOutOfRangeException)
            {
                return null;
            }
            if (imagePart == null) return null;

            var style = extentCx != null && extentCy != null
                ? new XAttribute("style", string.Format(NumberFormatInfo.InvariantInfo,
                    "width: {0}in; height: {1}in", (float)extentCx / ImageInfo.EmusPerInch,
                    (float)extentCy / ImageInfo.EmusPerInch)) : null;
            var image = RenderImagePart(imagePart, element, imageHandler, settings, style, altText);
            if (image != null && containerElement.Name == WP.inline)
                AlignPictureOnlyParagraph(image, element);
            if (hyperlinkUri != null && image != null && !Internal.LinkTarget.IsScript(hyperlinkUri))
                image = new XElement(XhtmlNoNamespace.a, new XAttribute(XhtmlNoNamespace.href, hyperlinkUri), image);
            return ApplyAnchorTextWrap(image, containerElement, settings);
        }

        private static void AlignPictureOnlyParagraph(XElement image, XElement drawing)
        {
            var paragraph = drawing.Ancestors(W.p).FirstOrDefault();
            if (paragraph == null || paragraph.Descendants(W.drawing).Skip(1).Any() ||
                paragraph.Descendants(W.r).SelectMany(run => run.Elements()).Any(e =>
                    e.Name != W.rPr && e.Name != W.drawing && !(e.Name == W.t && e.Value.Length == 0)))
                return;
            var spacing = paragraph.Element(W.pPr)?.Element(W.spacing);
            var line = WordprocessingMLUtil.AttributeToTwips(spacing?.Attribute(W.line)) ?? 240m;
            if (((string?)spacing?.Attribute(W.lineRule) ?? "auto") != "auto" || line < 240m)
                return;
            // The picture occupies the whole line. Bottom alignment avoids a phantom text
            // descent; an auto multiple adds only the extra natural text-line height below it.
            var css = ";vertical-align:bottom" + (line > 240m
                ? $";margin-bottom:calc(1lh * (1 - 1 / var({AutomaticLineSpacingMultiplierCssProperty})))" : "");
            image.SetAttributeValue("style", ((string?)image.Attribute("style") ?? "") + css);
        }

        /// <summary>
        /// Word flows body text around a floating picture whose anchor requests wrapSquare,
        /// wrapTight, or wrapThrough; without a flow exclusion the picture behaves as an inline
        /// object and every following line resumes below it. A CSS float is the closest
        /// flow-level equivalent: it excludes the anchored rect from the line layout of the
        /// current and following blocks in both continuous and paginated rendering. Tight and
        /// through wrapping retain the source contour as a CSS shape rather than excluding the
        /// entire picture rectangle. In paginated output, pictures that do not wrap, and those the
        /// paginator lays the body's text out around, use the shared drawing anchor instead.
        /// </summary>
        private static XElement? ApplyAnchorTextWrap(XElement? imageHtml, XElement drawingContainer,
            WmlToHtmlConverterSettings? settings = null)
        {
            if (imageHtml == null || drawingContainer == null || drawingContainer.Name != WP.anchor)
                return imageHtml;

            if (settings?.RenderPagination == PaginationMode.Paginated
                && (drawingContainer.Element(WP.wrapNone) != null || WrapsPageText(drawingContainer)))
            {
                var positioned = new XElement(Xhtml.span, imageHtml);
                var frameStyle = new Dictionary<string, string> { { "display", "inline-block" } };
                AddDrawingFrameStyle(frameStyle, positioned, drawingContainer, settings, false);
                // Relative anchor sizing changes the frame later. Its bitmap follows that frame;
                // an absent extent keeps the handler's intrinsic dimension instead of collapsing it.
                var imageSize = string.Join(" ", new[] { "width", "height" }
                    .Where(frameStyle.ContainsKey).Select(dimension => dimension + ":100%;"));
                foreach (var image in positioned.Descendants().Where(e => e.Attribute("data-docx-vector-frame") != null
                    || e.Name.LocalName == "img" && !e.Ancestors().Any(a => a.Attribute("data-docx-vector-frame") != null)))
                    image.SetAttributeValue("style", ((string?)image.Attribute("style") ?? "") + ";" + imageSize);
                positioned.AddAnnotation(frameStyle);
                return positioned;
            }

            var wrap = drawingContainer.Elements().FirstOrDefault(e =>
                e.Name == WP.wrapSquare || e.Name == WP.wrapTight || e.Name == WP.wrapThrough);
            if (wrap == null)
                return imageHtml;

            var side = GetAnchorFloatSide(drawingContainer, wrap);
            if (side == null)
                return imageHtml;

            // The anchor's dist* attributes are text clearance around the object, which is
            // exactly what CSS margins are on a float. A picture placed below its paragraph's
            // top also carries that offset in its top margin (see the inset below).
            var style = new Dictionary<string, string> { { "float", side } };
            var positionV = drawingContainer.Element(WP.positionV);
            var paragraphOffset = (string?)positionV?.Attribute(NoNamespace.relativeFrom) == "paragraph"
                ? (long?)positionV?.Element(WP.posOffset) : null;
            var lowered = paragraphOffset is > 0 ? paragraphOffset.Value : 0L;
            var topDistance = DrawingWrapDistance((long?)drawingContainer.Attribute(NoNamespace.distT));
            AddEmuPadding(style, "margin-top", lowered > 0 ? (topDistance ?? 0) + lowered : topDistance);
            var rightDistance = DrawingWrapDistance((long?)wrap.Attribute(NoNamespace.distR)
                ?? (long?)drawingContainer.Attribute(NoNamespace.distR));
            var leftDistance = DrawingWrapDistance((long?)wrap.Attribute(NoNamespace.distL)
                ?? (long?)drawingContainer.Attribute(NoNamespace.distL));
            AddEmuPadding(style, "margin-right", rightDistance);
            AddEmuPadding(style, "margin-bottom", DrawingWrapDistance((long?)drawingContainer.Attribute(NoNamespace.distB)));
            AddEmuPadding(style, "margin-left", leftDistance);

            // A column-edge picture starts at its anchor, not at the text-clearance inset.
            // There is no text outside that edge for the outer margin to exclude. Retain the
            // established fallback for offset anchors that cannot be placed by an edge float.
            var positionH = drawingContainer.Element(WP.positionH);
            var relativeFrom = (string?)positionH?.Attribute(NoNamespace.relativeFrom);
            var alignment = positionH?.Element(WP.align)?.Value;
            var offset = (long?)positionH?.Element(WP.posOffset);
            if (relativeFrom == "column" && side == "left" &&
                (alignment == "left" || offset == 0))
                style["margin-left"] = "0pt";
            if (relativeFrom == "column" && side == "right" && alignment == "right")
                style["margin-right"] = "0pt";

            var extent = drawingContainer.Element(WP.extent);
            var width = (long?)extent?.Attribute(NoNamespace.cx);
            var height = (long?)extent?.Attribute(NoNamespace.cy);
            var polygon = wrap.Element(WP.wrapPolygon);
            if (polygon != null && width is > 0 && height is > 0)
            {
                var points = polygon.Elements().Where(e => e.Name == WP.start || e.Name == WP.lineTo)
                    .Select(e => new { X = (long?)e.Attribute(NoNamespace.x), Y = (long?)e.Attribute(NoNamespace.y) })
                    .ToList();
                if (points.Count >= 3 && points.All(p => p.X != null && p.Y != null))
                {
                    // DrawingML contour coordinates are relative to a 21600 by 21600 box.
                    // Explicit float dimensions keep CSS from resolving the contour against
                    // an inline image's extra baseline/descent space.
                    AddEmuDimensions(style, width, height);
                    style["shape-outside"] = "polygon(" + string.Join(", ", points.Select(p =>
                        string.Format(NumberFormatInfo.InvariantInfo, "{0:0.####}% {1:0.####}%",
                            p.X!.Value / 216m, p.Y!.Value / 216m))) + ") border-box";
                    var clearance = Math.Max(leftDistance ?? 0, rightDistance ?? 0);
                    if (clearance > 0)
                        style["shape-margin"] = (clearance / 12700m).ToString("0.####", NumberFormatInfo.InvariantInfo) + "pt";
                }
            }

            var wrapper = new XElement(Xhtml.span, imageHtml);
            // Every wrapping float rests against a column edge, an offset one behind its clearance
            // margin. One placed from its paragraph's top keeps that place below the top of whichever
            // page fragment holds it, so pagination can split the paragraph around it (#1736).
            if (paragraphOffset >= 0)
                wrapper.SetAttributeValue("data-docx-edge-picture", "true");
            if (style.ContainsKey("shape-outside"))
            {
                wrapper.SetAttributeValue("data-docx-wrap-text", (string?)wrap.Attribute(NoNamespace.wrapText) ?? "bothSides");
                style["--docx-wrap-distance-left"] = ((leftDistance ?? 0) / 12700m).ToString("0.####", NumberFormatInfo.InvariantInfo) + "pt";
                style["--docx-wrap-distance-right"] = ((rightDistance ?? 0) / 12700m).ToString("0.####", NumberFormatInfo.InvariantInfo) + "pt";
            }
            // Text above a lowered picture is not wrapped: its rectangle excludes text only from the
            // picture's own clearance down. A contour is drawn from the picture's border box already.
            else if (lowered > 0)
                style["shape-outside"] = "inset(" + (lowered / 12700m).ToString("0.####", NumberFormatInfo.InvariantInfo) + "pt 0 0 0) margin-box";
            wrapper.AddAnnotation(style);
            return wrapper;
        }

        /// <summary>
        /// Picks the edge the floated object hugs. An explicitly one-sided wrapText names where
        /// the TEXT goes, so the object floats to the opposite edge; otherwise the anchor's own
        /// horizontal position decides — an alignment token directly, or an offset-placed
        /// object's center measured against the governing section's column (or page) center.
        /// A centered object has no float equivalent and keeps its inline placement.
        /// </summary>
        private static string? GetAnchorFloatSide(XElement anchor, XElement wrap)
        {
            var wrapText = (string?)wrap.Attribute(NoNamespace.wrapText);
            if (wrapText == "left")
                return "right";
            if (wrapText == "right")
                return "left";

            var positionH = anchor.Element(WP.positionH);
            switch (positionH?.Element(WP.align)?.Value)
            {
                case "left":
                case "inside":
                    return "left";
                case "right":
                case "outside":
                    return "right";
                case "center":
                    return null;
            }

            var offsetEmu = (long?)positionH?.Element(WP.posOffset) ?? 0L;
            var extentEmu = (long?)anchor.Elements(WP.extent)
                .Attributes(NoNamespace.cx).FirstOrDefault() ?? 0L;

            var section = anchor.Annotation<SectionAnnotation>();
            var dims = PageDimensions.FromSectionProperties(section?.SectionElement, section?.DocumentSettings);
            var referencePt = (string?)positionH?.Attribute(NoNamespace.relativeFrom) == "page"
                ? dims.PageWidthPt
                : dims.ContentWidthPt;

            var objectCenterEmu = offsetEmu + extentEmu / 2.0;
            return objectCenterEmu <= referencePt * 12700.0 / 2.0 ? "left" : "right";
        }

        private static XElement? ApplyVmlImageAnchor(XElement? image, XElement shape,
            WmlToHtmlConverterSettings? settings)
        {
            if (image == null || settings?.RenderPagination != PaginationMode.Paginated) return image;
            var anchor = CreateVmlDrawingAnchor(shape);
            return anchor == null ? image : ApplyAnchorTextWrap(image, anchor, settings);
        }

        private static Dictionary<string, string> ParseVmlStyle(string? style)
        {
            var declarations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var token in (style ?? "").Split(';'))
            {
                var colon = token.IndexOf(':');
                if (colon > 0) declarations[token[..colon].Trim()] = token[(colon + 1)..].Trim();
            }
            return declarations;
        }

        private static XElement? CreateVmlDrawingAnchor(XElement shape)
        {
            var declarations = ParseVmlStyle((string?)shape.Attribute("style"));
            if (!string.Equals(declarations.GetValueOrDefault("position"), "absolute", StringComparison.OrdinalIgnoreCase)
                || !TryVmlPointEmu(declarations.GetValueOrDefault("width"), out var width) || width <= 0
                || !TryVmlPointEmu(declarations.GetValueOrDefault("height"), out var height) || height <= 0
                || !TryVmlAnchorAxis(declarations, "horizontal", out var horizontal)
                || !TryVmlAnchorAxis(declarations, "vertical", out var vertical)
                || !int.TryParse(declarations.GetValueOrDefault("z-index") ?? "0", NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out var order)) return null;
            // Explicit wrapping needs a clearance model regardless of the picture's z-order.
            // Retain that established fallback; only nonwrapping objects use this anchor path.
            if (shape.Elements(XName.Get("wrap", "urn:schemas-microsoft-com:office:word"))
                .Any(wrap => (string?)wrap.Attribute("type") is not (null or "none"))) return null;
            return new XElement(WP.anchor,
                new XAttribute("behindDoc", order < 0),
                new XAttribute("relativeHeight", (uint)((long)order - int.MinValue)),
                new XElement(WP.extent, new XAttribute(NoNamespace.cx, width), new XAttribute(NoNamespace.cy, height)),
                horizontal, vertical, new XElement(WP.wrapNone));
        }

        private static bool TryVmlAnchorAxis(Dictionary<string, string> declarations, string axis, out XElement? position)
        {
            position = null;
            var reference = declarations.GetValueOrDefault($"mso-position-{axis}-relative")?.ToLowerInvariant();
            // These explicit bases have the same meaning in VML and DrawingML. Do not infer a
            // page position for missing or unsupported legacy coordinate systems.
            if (reference is not ("page" or "margin")) return false;
            var horizontal = axis == "horizontal";
            var align = declarations.GetValueOrDefault($"mso-position-{axis}")?.ToLowerInvariant();
            var offset = declarations.GetValueOrDefault(horizontal ? "margin-left" : "margin-top") ?? "0";
            if (!TryVmlPointEmu(offset, out var offsetEmu)) return false;
            var aligned = horizontal ? align is "left" or "center" or "right" or "inside" or "outside"
                : align is "top" or "center" or "bottom" or "inside" or "outside";
            if (!aligned && align is not (null or "absolute")) return false;
            position = new XElement(horizontal ? WP.positionH : WP.positionV,
                new XAttribute(NoNamespace.relativeFrom, reference),
                aligned ? new XElement(WP.align, align) : new XElement(WP.posOffset, offsetEmu));
            return true;
        }

        private static bool TryVmlPointEmu(string? value, out long emu)
        {
            emu = 0;
            if (value == "0") return true;
            if (value == null || !value.EndsWith("pt", StringComparison.OrdinalIgnoreCase)
                || !decimal.TryParse(value[..^2], NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                    CultureInfo.InvariantCulture, out var points)
                || points < long.MinValue / 12700m || points > long.MaxValue / 12700m) return false;
            emu = (long)decimal.Round(points * 12700m);
            return true;
        }

        private static XElement? ProcessPictureOrObject(WordprocessingDocument wordDoc,
            XElement element, Func<ImageInfo, XElement?> imageHandler, WmlToHtmlConverterSettings? settings = null)
        {
            var ownerPart = GetOwningPart(wordDoc, element);
            var shape = (IsVmlShape(element) ? new[] { element } : element.Elements().Where(IsVmlShape))
                .FirstOrDefault(candidate => candidate.Elements(VML.imagedata).Attributes(R.id).Any());
            var imageRid = (string?)shape?.Elements(VML.imagedata).Attributes(R.id).FirstOrDefault();
            if (imageRid == null) return null;

            var imagePart = ownerPart.Parts.FirstOrDefault(part => part.RelationshipId == imageRid).OpenXmlPart as ImagePart;
            if (imagePart == null) return null;
            XAttribute? styleAttribute = null;
            var style = (string?)shape!.Attribute("style");
            if (style != null)
            {
                var tokens = style.Split(';');
                var width = WidthInPoints(tokens); var height = HeightInPoints(tokens);
                if (width != null && height != null)
                    styleAttribute = new XAttribute("style", string.Format(NumberFormatInfo.InvariantInfo,
                        "width: {0}pt; height: {1}pt", width, height));
            }
            return ApplyVmlImageAnchor(RenderImagePart(imagePart, element, imageHandler, settings, styleAttribute), shape, settings);
        }

        private static float? HeightInPoints(IEnumerable<string> tokens)
        {
            return SizeInPoints(tokens, "height");
        }

        private static float? WidthInPoints(IEnumerable<string> tokens)
        {
            return SizeInPoints(tokens, "width");
        }

        private static float? SizeInPoints(IEnumerable<string> tokens, string name)
        {
            var sizeString = tokens
                .Select(t => new
                {
                    Name = t.Split(':').First(),
                    Value = t.Split(':').Skip(1).Take(1).FirstOrDefault()
                })
                .Where(p => p.Name == name)
                .Select(p => p.Value)
                .FirstOrDefault();

            if (sizeString != null &&
                sizeString.Length > 2 &&
                sizeString.Substring(sizeString.Length - 2) == "pt")
            {
                float size;
                if (float.TryParse(sizeString.Substring(0, sizeString.Length - 2), NumberStyles.Float,
                    CultureInfo.InvariantCulture, out size))
                    return size;
            }
            return null;
        }

        #endregion
    }

    public static class HtmlConverterExtensions
    {
        public static void AddIfMissing(this Dictionary<string, string> style, string propName, string value)
        {
            if (style.ContainsKey(propName))
                return;
            style.Add(propName, value);
        }
    }
}
