#nullable enable

// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// Pure resolvers for the block-metadata read surface — no mutation, no undo
/// snapshots. Each method takes a live <see cref="WordprocessingDocument"/>
/// and an <see cref="AnchorTarget"/> and walks the OOXML tree to assemble
/// the requested record.
/// </summary>
internal static class BlockMetadataOps
{
    /// <summary>Resolve <see cref="BlockMetadata"/> for the given anchor target.</summary>
    public static BlockMetadata? GetBlockMetadata(WordprocessingDocument doc, AnchorTarget target) =>
        target.Resolve(doc) is { } element ? GetBlockMetadata(doc, target, element) : null;

    /// <summary><see cref="GetBlockMetadata(WordprocessingDocument, AnchorTarget)"/> for an already
    /// resolved <paramref name="element"/>.</summary>
    public static BlockMetadata GetBlockMetadata(WordprocessingDocument doc, AnchorTarget target, XElement element)
    {

        var styleId = ResolveStyleId(element);
        var styleName = styleId is null ? null : ResolveStyleName(doc, styleId);
        var outlineLevel = ResolveOutlineLevel(element, styleId);
        var list = ResolveListMembership(doc, element, target);
        var hasFormatting = HasInlineFormatting(element);

        return new BlockMetadata
        {
            AnchorId = target.Anchor.Id,
            Kind = target.Anchor.Kind,
            Scope = target.Anchor.Scope,
            StyleId = styleId,
            StyleName = styleName,
            OutlineLevel = outlineLevel,
            List = list,
            HasInlineFormatting = hasFormatting,
        };
    }

    /// <summary>Resolve <see cref="ListMembership"/> for the given target, or null if not a list item.</summary>
    public static ListMembership? GetListMembership(WordprocessingDocument doc, AnchorTarget target)
    {
        var element = target.Resolve(doc);
        return element is null ? null : ResolveListMembership(doc, element, target);
    }

    /// <summary>Resolve <see cref="SectionInfo"/> for the given target, or null for non-body anchors.</summary>
    public static SectionInfo? GetSectionInfo(WordprocessingDocument doc, AnchorTarget target)
    {
        // Only body anchors have a sectPr to look up.
        if (target.Anchor.Scope != "body") return null;

        var element = target.Resolve(doc);
        if (element is null) return null;

        var sectPr = FindGoverningSectPr(element);
        if (sectPr is null) return null;

        var pgSz = sectPr.Element(W.pgSz);
        var pgMar = sectPr.Element(W.pgMar);
        var cols = sectPr.Element(W.cols);

        // The width attribute is `w:w` — exposed in the W class as `W._w` to avoid
        // collision with the namespace alias `W.w`. Height is just `W.h`. See
        // WmlToHtmlConverter for the same usage pattern. Twips, or a universal measure.
        int width = Twips(pgSz?.Attribute(W._w)) ?? 12240;   // 8.5"
        int height = Twips(pgSz?.Attribute(W.h)) ?? 15840;  // 11"
        bool landscape = string.Equals((string?)pgSz?.Attribute(W.orient), "landscape",
            System.StringComparison.Ordinal);

        int top = Twips(pgMar?.Attribute(W.top)) ?? 1440;
        int bottom = Twips(pgMar?.Attribute(W.bottom)) ?? 1440;
        int left = Twips(pgMar?.Attribute(W.left)) ?? 1440;
        int right = Twips(pgMar?.Attribute(W.right)) ?? 1440;
        int headerDistance = Twips(pgMar?.Attribute(W.header))
            ?? SectionInfo.DefaultHeaderFooterDistanceTwips;
        int footerDistance = Twips(pgMar?.Attribute(W.footer))
            ?? SectionInfo.DefaultHeaderFooterDistanceTwips;

        // Both flags are CT_OnOff: present-and-bare or w:val="1"/"true"/"on" means on; an explicit
        // off value reads as off even though the element is there (Word writes w:titlePg w:val="0"
        // when the checkbox is cleared in some builds).
        bool titlePage = WordprocessingMLUtil.GetBoolProp(sectPr, W.titlePg);
        var settingsRoot = doc.MainDocumentPart?.DocumentSettingsPart?.GetXDocument().Root;
        bool evenAndOddHeaders = settingsRoot is not null
            && WordprocessingMLUtil.GetBoolProp(settingsRoot, W.evenAndOddHeaders);

        int colCount = 1;
        if (cols is not null && int.TryParse((string?)cols.Attribute(W.num), out var parsedCols))
            colCount = parsedCols;

        var (ownHeaderRefs, ownFooterRefs) = ResolveSectionHeaderFooterRefs(doc, sectPr);
        var (headerRefs, footerRefs) = AddInheritedRefs(doc, element, sectPr, ownHeaderRefs, ownFooterRefs);

        // Page numbering is reported per ATTRIBUTE, not per element: an absent w:start or w:fmt
        // means "inherit" and must read back as null, so a UI can tell it from an explicit value.
        var pgNumType = sectPr.Element(W.pgNumType);
        int? pageNumberStart = ParseInt((string?)pgNumType?.Attribute(W.start));
        NumberFormat? pageNumberFormat = (string?)pgNumType?.Attribute(W.fmt) is { } fmtToken
            ? NumberFormats.ParseOoxml(fmtToken)
            : null;

        // The anchor-index walk normally assigned this already. For unusual/custom projection
        // scopes, derive the same deterministic identity without mutating the live package.
        var sectionUnid = UnidHelper.ReadOrDeriveUnid(sectPr);

        return new SectionInfo
        {
            AnchorId = target.Anchor.Id,
            SectionUnid = sectionUnid,
            PageWidthTwips = width,
            PageHeightTwips = height,
            Landscape = landscape,
            MarginTopTwips = top,
            MarginBottomTwips = bottom,
            MarginLeftTwips = left,
            MarginRightTwips = right,
            HeaderDistanceTwips = headerDistance,
            FooterDistanceTwips = footerDistance,
            TitlePage = titlePage,
            EvenAndOddHeaders = evenAndOddHeaders,
            Columns = colCount,
            // The URI lists keep their original meaning — this section's OWN references — so only
            // the (new) *Refs lists carry inherited stories.
            HeaderPartUris = ownHeaderRefs.Select(r => r.PartUri).ToList(),
            FooterPartUris = ownFooterRefs.Select(r => r.PartUri).ToList(),
            HeaderRefs = headerRefs,
            FooterRefs = footerRefs,
            PageNumberStart = pageNumberStart,
            PageNumberFormat = pageNumberFormat,
        };
    }

    /// <summary>
    /// The <c>w:sectPr</c> that governs <paramref name="element"/> (anything in the body): the
    /// first section break (<see cref="IsSectionBreak"/>) at or after the main-story block holding
    /// it. A <c>sec</c> anchor's own <c>w:sectPr</c> governs itself, a paragraph that carries a
    /// break belongs to the section it ends, a table whose cell paragraph carries one belongs to
    /// that one, and content inside a paragraph (a text box's, or properties a pending change
    /// keeps) belongs to that paragraph's section. With no break after it, the body's trailing
    /// <c>w:sectPr</c>; <c>null</c> only when the body has none. Shared by every section read and
    /// edit: <c>GetSectionInfo</c>, <c>SetPageSetup</c>, the page-numbering and header/footer ops.
    /// With <paramref name="after"/>, the one that governs what is put right after the element, which
    /// is the next section's when the element ends its own.
    /// </summary>
    internal static XElement? FindGoverningSectPr(XElement element, bool after = false)
    {
        var body = element.AncestorsAndSelf(W.body).FirstOrDefault();
        if (body is null) return null;

        // The break the outermost enclosing paragraph or section properties carry (a sec anchor
        // is its own break), else the first one after it, climbing out of table cells and
        // content controls on the way.
        var block = element.AncestorsAndSelf().LastOrDefault(e => e.Name == W.p || e.Name == W.sectPr) ?? element;
        if (!after && SectionBreakIn(block) is { } carried) return carried;
        for (var node = block; node != body; node = node.Parent!)
            foreach (var next in node.ElementsAfterSelf())
                if (SectionBreakIn(next) is { } later) return later;
        // Content after the trailing sectPr (invalid, but seen in the wild) still belongs to it.
        return body.Element(W.sectPr);
    }

    /// <summary>The first section break <paramref name="block"/> carries: a paragraph's own
    /// <c>w:pPr/w:sectPr</c>, the body's trailing <c>w:sectPr</c> itself, or for a container (a
    /// table, a content control) the first break on a paragraph inside it.</summary>
    internal static XElement? SectionBreakIn(XElement block) =>
        block.Name == W.p ? block.Element(W.pPr)?.Element(W.sectPr) is { } own && IsSectionBreak(own) ? own : null
        : block.Name == W.sectPr ? (IsSectionBreak(block) ? block : null)
        : block.Descendants(W.sectPr).FirstOrDefault(IsSectionBreak);

    /// <summary>Whether <paramref name="sectPr"/> ends a section: the body's trailing one, or a
    /// main-story paragraph mark's (<c>w:p/w:pPr/w:sectPr</c>, in the body, a table cell or a
    /// content control). Not one: a paragraph's inside a text box (its own story), and the earlier
    /// properties a <c>w:sectPrChange</c> or <c>w:pPrChange</c> keeps. Mirrors
    /// <c>WmlToHtmlConverter.CollectSectionData</c>; see docs/ooxml_corner_cases.md. Names are
    /// matched in the element's own namespace, so a Strict-conformance package reads the same.</summary>
    internal static bool IsSectionBreak(XElement sectPr)
    {
        var w = sectPr.Name.Namespace;
        return sectPr.Parent is { } parent
            && (parent.Name == w + "body"
                || parent.Name == w + "pPr" && parent.Parent?.Name == w + "p" && !parent.Ancestors(w + "txbxContent").Any());
    }

    /// <summary>The section breaks under <paramref name="root"/> (a body, usually), in document
    /// order: one per section, the last being the body's trailing <c>w:sectPr</c>. The one place
    /// that enumerates sections; every walk that counts or indexes them goes through it.</summary>
    internal static IEnumerable<XElement> SectionBreaks(XElement root) =>
        root.Descendants().Where(e => e.Name.LocalName == "sectPr" && IsSectionBreak(e));

    /// <summary>
    /// Extend a section's own references with the ones it INHERITS. Per ECMA-376 §17.6.17 a
    /// section that declares no reference of a given type continues the nearest preceding
    /// section's, which is why a multi-section document commonly defines its headers once, in
    /// the first section, and leaves the rest empty. Reporting only a section's own references
    /// would tell a caller "this part of the document has no header" when it visibly does — and
    /// an editor acting on that would mint a redundant part and break the inheritance.
    /// </summary>
    private static (IReadOnlyList<HeaderFooterRef> headers, IReadOnlyList<HeaderFooterRef> footers)
        AddInheritedRefs(WordprocessingDocument doc, XElement element, XElement governing,
            IReadOnlyList<HeaderFooterRef> ownHeaders, IReadOnlyList<HeaderFooterRef> ownFooters)
    {
        var body = element.AncestorsAndSelf(W.body).FirstOrDefault();
        if (body is null) return (ownHeaders, ownFooters);

        // Every sectPr in document order — inline section breaks (w:pPr/w:sectPr) followed by the
        // body's trailing one, which is exactly the order sections apply in.
        var all = SectionBreaks(body).ToList();
        int idx = all.IndexOf(governing);
        if (idx <= 0) return (ownHeaders, ownFooters);

        var headers = ownHeaders.ToList();
        var footers = ownFooters.ToList();
        for (int i = idx - 1; i >= 0 && (headers.Count < 3 || footers.Count < 3); i--)
        {
            var (prevHeaders, prevFooters) = ResolveSectionHeaderFooterRefs(doc, all[i]);
            foreach (var r in prevHeaders)
                if (!headers.Any(h => h.Kind == r.Kind))
                    headers.Add(r with { Inherited = true });
            foreach (var r in prevFooters)
                if (!footers.Any(f => f.Kind == r.Kind))
                    footers.Add(r with { Inherited = true });
        }
        return (headers, footers);
    }

    /// <summary>The story kind a <c>w:headerReference</c>/<c>w:footerReference</c> supplies.
    /// The schema requires <c>w:type</c>; an absent or unrecognized value is read as the default story.</summary>
    private static HeaderFooterKind ParseRefKind(XElement reference)
        => (string?)reference.Attribute(W.type) switch
        {
            "first" => HeaderFooterKind.First,
            "even" => HeaderFooterKind.Even,
            _ => HeaderFooterKind.Default,
        };

    private static (IReadOnlyList<HeaderFooterRef> headers, IReadOnlyList<HeaderFooterRef> footers)
        ResolveSectionHeaderFooterRefs(WordprocessingDocument doc, XElement sectPr)
    {
        var main = doc.MainDocumentPart;
        if (main is null)
            return (System.Array.Empty<HeaderFooterRef>(), System.Array.Empty<HeaderFooterRef>());

        var headers = new List<HeaderFooterRef>();
        var footers = new List<HeaderFooterRef>();

        foreach (var headerRef in sectPr.Elements(W.headerReference))
        {
            var rId = (string?)headerRef.Attribute(R.id);
            if (rId is null) continue;
            if (main.GetPartById(rId) is HeaderPart part)
                headers.Add(new HeaderFooterRef
                {
                    Kind = ParseRefKind(headerRef),
                    PartUri = part.Uri.ToString(),
                });
        }
        foreach (var footerRef in sectPr.Elements(W.footerReference))
        {
            var rId = (string?)footerRef.Attribute(R.id);
            if (rId is null) continue;
            if (main.GetPartById(rId) is FooterPart part)
                footers.Add(new HeaderFooterRef
                {
                    Kind = ParseRefKind(footerRef),
                    PartUri = part.Uri.ToString(),
                });
        }
        return (headers, footers);
    }

    private static int? ParseInt(string? raw)
        => int.TryParse(raw, System.Globalization.NumberStyles.Any,
            System.Globalization.CultureInfo.InvariantCulture, out var v) ? v : null;

    private static int? Twips(XAttribute? attribute) => WordprocessingMLUtil.TryAttributeToTwips(attribute);

    // ─── Internals ──────────────────────────────────────────────────────

    private static string? ResolveStyleId(XElement element)
    {
        if (element.Name == W.p)
            return (string?)element.Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val);
        if (element.Name == W.tbl)
            return (string?)element.Element(W.tblPr)?.Element(W.tblStyle)?.Attribute(W.val);
        return null;
    }

    private static string? ResolveStyleName(WordprocessingDocument doc, string styleId)
    {
        var stylesPart = doc.MainDocumentPart?.StyleDefinitionsPart;
        var root = stylesPart?.GetXDocument().Root;
        if (root is null) return null;
        var style = root.Elements(W.style).FirstOrDefault(s => (string?)s.Attribute(W.styleId) == styleId);
        return (string?)style?.Element(W.name)?.Attribute(W.val);
    }

    private static int? ResolveOutlineLevel(XElement element, string? styleId)
    {
        if (element.Name != W.p) return null;

        var outlineLvl = element.Element(W.pPr)?.Element(W.outlineLvl);
        if (outlineLvl is not null && int.TryParse((string?)outlineLvl.Attribute(W.val), out var lvl))
            return lvl;

        // Infer from Heading1..Heading9 style id.
        if (styleId is { Length: > 7 }
            && styleId.StartsWith("Heading", System.StringComparison.Ordinal)
            && int.TryParse(styleId.AsSpan(7), out var hLvl)
            && hLvl >= 1 && hLvl <= 9)
        {
            return hLvl - 1;  // outlineLvl is 0-based
        }
        return null;
    }

    private static ListMembership? ResolveListMembership(
        WordprocessingDocument doc, XElement element, AnchorTarget target)
    {
        if (element.Name != W.p) return null;

        // Inline w:numPr beats style-inherited numPr.
        var pPr = element.Element(W.pPr);
        var numPr = pPr?.Element(W.numPr);
        bool fromStyle = false;

        if (numPr is null)
        {
            // Walk the pStyle chain looking for a style that contributes numPr.
            var styleId = (string?)pPr?.Element(W.pStyle)?.Attribute(W.val);
            numPr = ResolveStyleNumPr(doc, styleId);
            fromStyle = numPr is not null;
        }

        if (numPr is null) return null;

        var numIdEl = numPr.Element(W.numId);
        if (numIdEl is null) return null;
        if (!int.TryParse((string?)numIdEl.Attribute(W.val), out var numId)) return null;

        var ilvlEl = numPr.Element(W.ilvl);
        int level = 0;
        if (ilvlEl is not null) int.TryParse((string?)ilvlEl.Attribute(W.val), out level);

        var numberingPart = doc.MainDocumentPart?.NumberingDefinitionsPart;
        var numberingRoot = numberingPart?.GetXDocument().Root;
        if (numberingRoot is null) return null;

        var numEl = numberingRoot.Elements(W.num)
            .FirstOrDefault(n => (string?)n.Attribute(W.numId) == numId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        if (numEl is null) return null;

        var abstractNumIdEl = numEl.Element(W.abstractNumId);
        if (abstractNumIdEl is null) return null;
        if (!int.TryParse((string?)abstractNumIdEl.Attribute(W.val), out var abstractNumId)) return null;

        var abstractNumEl = numberingRoot.Elements(W.abstractNum)
            .FirstOrDefault(a => (string?)a.Attribute(W.abstractNumId) == abstractNumId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        if (abstractNumEl is null) return null;

        var abstractLvlEl = abstractNumEl.Elements(W.lvl)
            .FirstOrDefault(l => (string?)l.Attribute(W.ilvl) == level.ToString(System.Globalization.CultureInfo.InvariantCulture));

        // A concrete w:num can override either just the start value or the complete level. The
        // complete-level form supplies effective format/text/indentation; omitted pieces continue
        // to come from the abstract level.
        var lvlOverrideEl = numEl.Elements(W.lvlOverride)
            .FirstOrDefault(o => (string?)o.Attribute(W.ilvl) == level.ToString(System.Globalization.CultureInfo.InvariantCulture));
        var overrideLvlEl = lvlOverrideEl?.Element(W.lvl);
        var format = ParseNumberFormat(
            (string?)overrideLvlEl?.Element(W.numFmt)?.Attribute(W.val)
            ?? (string?)abstractLvlEl?.Element(W.numFmt)?.Attribute(W.val));
        var start = ParseInt(
            (string?)overrideLvlEl?.Element(W.start)?.Attribute(W.val)
            ?? (string?)abstractLvlEl?.Element(W.start)?.Attribute(W.val)) ?? 1;
        var startOverride = ParseInt((string?)lvlOverrideEl?.Element(W.startOverride)?.Attribute(W.val));
        var levelText = (string?)overrideLvlEl?.Element(W.lvlText)?.Attribute(W.val)
            ?? (string?)abstractLvlEl?.Element(W.lvlText)?.Attribute(W.val);
        var abstractInd = abstractLvlEl?.Element(W.pPr)?.Element(W.ind);
        var overrideInd = overrideLvlEl?.Element(W.pPr)?.Element(W.ind);
        int? Indent(XName name, XName alternate) =>
            Twips(overrideInd?.Attribute(name) ?? overrideInd?.Attribute(alternate)
                ?? abstractInd?.Attribute(name) ?? abstractInd?.Attribute(alternate));

        return new ListMembership
        {
            AnchorId = target.Anchor.Id,
            NumId = numId,
            AbstractNumId = abstractNumId,
            Level = level,
            Format = format,
            StartOverride = startOverride,
            Start = start,
            LevelText = levelText,
            LeftIndentTwips = Indent(W.start, W.left),
            RightIndentTwips = Indent(W.end, W.right),
            FirstLineIndentTwips = Indent(W.firstLine, W.firstLine),
            HangingIndentTwips = Indent(W.hanging, W.hanging),
            IsAutoNumbered = true,
            FromStyle = fromStyle,
            GeneratedLabel = target.AutoNumberPrefix ?? ListNumberResolver.Resolve(element, doc),
        };
    }

    private static XElement? ResolveStyleNumPr(WordprocessingDocument doc, string? styleId)
    {
        if (string.IsNullOrEmpty(styleId)) return null;
        var stylesPart = doc.MainDocumentPart?.StyleDefinitionsPart;
        var root = stylesPart?.GetXDocument().Root;
        if (root is null) return null;

        // Walk style → basedOn → ... up to 16 levels (cycle-guard depth).
        var visited = new HashSet<string>(System.StringComparer.Ordinal);
        var current = styleId;
        for (int i = 0; i < 16 && current is not null; i++)
        {
            if (!visited.Add(current)) return null;  // cycle
            var style = root.Elements(W.style).FirstOrDefault(s => (string?)s.Attribute(W.styleId) == current);
            if (style is null) return null;
            var numPr = style.Element(W.pPr)?.Element(W.numPr);
            if (numPr is not null) return numPr;
            current = (string?)style.Element(W.basedOn)?.Attribute(W.val);
        }
        return null;
    }

    private static NumberFormat ParseNumberFormat(string? raw) => NumberFormats.ParseOoxml(raw);

    private static bool HasInlineFormatting(XElement element)
    {
        return element.Descendants(W.r).Any(r =>
        {
            var rPr = r.Element(W.rPr);
            return rPr is not null && rPr.Elements().Any();
        });
    }
}
