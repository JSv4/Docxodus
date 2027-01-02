#nullable enable

using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// Synthesizes reusable numbering definitions (bullet, decimal, letter, roman — plain or
/// parenthesized) so a plain paragraph can be promoted to a real list item.
/// <see cref="DocxSession.ApplyListFormat"/> / <see cref="DocxSession.ApplyListFormatRange"/>
/// use this when no suitable numbering exists. Definitions are tagged with a fixed marker
/// <c>w:nsid</c> per format and resolved find-or-create, so the op is idempotent across calls,
/// save/reopen, and undo/redo. Session snapshots cover both the numbering part and paragraph
/// <c>w:numPr</c> references.
/// </summary>
internal static class NumberingFactory
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>
    /// Stable per-format marker (8-hex <c>w:nsid</c> value) used to find-or-create our own
    /// definition. Saved documents already carry these — a value, once shipped, is frozen.
    /// </summary>
    private static string NsidFor(ListFormat fmt) => fmt switch
    {
        ListFormat.Bullet => "0D0CB001",
        ListFormat.Decimal => "0D0CD001",
        ListFormat.DecimalParenthesis => "0D0CD002",
        ListFormat.LowerLetter => "0D0CA001",
        ListFormat.LowerLetterParenthesis => "0D0CA002",
        ListFormat.UpperLetter => "0D0CA101",
        ListFormat.UpperLetterParenthesis => "0D0CA102",
        ListFormat.LowerRoman => "0D0CC001",
        ListFormat.LowerRomanParenthesis => "0D0CC002",
        ListFormat.UpperRoman => "0D0CC101",
        ListFormat.UpperRomanParenthesis => "0D0CC102",
        _ => throw new ArgumentOutOfRangeException(nameof(fmt), fmt, "no numbering definition for this format"),
    };

    internal static bool IsDocxodusDefinition(XElement abstractNum)
    {
        var nsid = (string?)abstractNum.Element(W + "nsid")?.Attribute(W + "val");
        return Enum.GetValues<ListFormat>()
            .Where(format => format != ListFormat.None)
            .Any(format => string.Equals(nsid, NsidFor(format), StringComparison.OrdinalIgnoreCase));
    }

    // Standard Word bullet cycle (•, o, ▪) for synthesized nested levels — same glyph/font set
    // BuildAbstractNum emits for our own multi-level lists, so source and synthesized lists nest
    // identically.
    private static readonly string[] SynthBulletGlyphs = { "•", "o", "▪" };
    private static readonly string[] SynthBulletFonts = { "Symbol", "Courier New", "Wingdings" };

    /// <summary>
    /// Ensure a numbering definition for <paramref name="fmt"/> exists and return a numId
    /// pointing at it. <see cref="ListFormat.None"/> is not a numbering definition and throws.
    /// </summary>
    public static int EnsureNumbering(WordprocessingDocument doc, ListFormat fmt)
    {
        var (part, root, abstractId) = EnsureAbstractNum(doc, fmt);

        // Reuse an existing w:num pointing at our abstractNum, or create one.
        var num = root.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Element(W + "abstractNumId")?.Attribute(W + "val") == abstractId);
        if (num is null)
        {
            int numId = NextId(root, "num", "numId");
            num = new XElement(W + "num",
                new XAttribute(W + "numId", numId),
                new XElement(W + "abstractNumId", new XAttribute(W + "val", abstractId)));
            WordprocessingMLUtil.InsertNumberingChildInOrder(root, num);
        }

        // Flush the numbering part to its stream — the session's Save only persists the
        // projected parts (body/headers/...), not the numbering part we just mutated.
        part.PutXDocument();
        return (int)num.Attribute(W + "numId")!;
    }

    /// <summary>
    /// Create a NEW <c>w:num</c> instance of <paramref name="fmt"/>'s definition that starts at
    /// <paramref name="start"/> on <paramref name="level"/> — one list, sequenced on its own, the way Word gives
    /// each list its own instance. Unlike <see cref="EnsureNumbering"/> it mints no shared
    /// instance, so an instance that stops being referenced can be pruned together with the
    /// definition it was the only user of. Returns the new numId.
    /// </summary>
    public static int CreateNumberingInstance(WordprocessingDocument doc, ListFormat fmt, int start, int level = 0)
    {
        var (part, root, abstractId) = EnsureAbstractNum(doc, fmt);
        int numId = NextId(root, "num", "numId");
        var num = new XElement(W + "num",
            new XAttribute(W + "numId", numId),
            new XElement(W + "abstractNumId", new XAttribute(W + "val", abstractId)),
            new XElement(W + "lvlOverride",
                new XAttribute(W + "ilvl", level),
                new XElement(W + "startOverride", new XAttribute(W + "val", start))));
        WordprocessingMLUtil.InsertNumberingChildInOrder(root, num);
        part.PutXDocument();
        return numId;
    }

    /// <summary>Find our previously-synthesized abstractNum for <paramref name="fmt"/> (by
    /// marker nsid) or build one, creating the numbering part when the document has none.</summary>
    private static (NumberingDefinitionsPart Part, XElement Root, string AbstractId) EnsureAbstractNum(
        WordprocessingDocument doc, ListFormat fmt)
    {
        var main = doc.MainDocumentPart ?? throw new InvalidOperationException("no MainDocumentPart");
        var part = main.NumberingDefinitionsPart;
        if (part is null)
        {
            part = main.AddNewPart<NumberingDefinitionsPart>();
            part.PutXDocument(new XDocument(
                new XElement(W + "numbering", new XAttribute(XNamespace.Xmlns + "w", W.NamespaceName))));
        }

        var root = part.GetXDocument().Root!;
        string nsid = NsidFor(fmt);
        var abstractNum = root.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Element(W + "nsid")?.Attribute(W + "val") == nsid);
        if (abstractNum is null)
        {
            int absId = NextId(root, "abstractNum", "abstractNumId");
            abstractNum = BuildAbstractNum(fmt, absId, nsid);
            WordprocessingMLUtil.InsertNumberingChildInOrder(root, abstractNum);
        }

        return (part, root, (string)abstractNum.Attribute(W + "abstractNumId")!);
    }

    /// <summary>
    /// Return whether <see cref="EnsureNumbering"/> would have to add either the
    /// Docxodus-owned abstract definition or its concrete <c>w:num</c> instance.
    /// This is a read-only preflight for tracked operations: a paragraph revision can
    /// restore <c>w:numPr</c>, but cannot carry a before-image for numbering.xml.
    /// </summary>
    internal static bool WouldEnsureNumberingMutate(WordprocessingDocument doc, ListFormat fmt)
    {
        if (fmt == ListFormat.None) return false;
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        if (root is null) return true;

        string nsid = NsidFor(fmt);
        var abstractNum = root.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Element(W + "nsid")?.Attribute(W + "val") == nsid);
        if (abstractNum is null) return true;

        var abstractId = (string?)abstractNum.Attribute(W + "abstractNumId");
        return abstractId is null || !root.Elements(W + "num").Any(n =>
            (string?)n.Element(W + "abstractNumId")?.Attribute(W + "val") == abstractId);
    }

    private static int NextId(XElement root, string elemLocalName, string idAttrLocalName)
    {
        int max = 0;
        foreach (var e in root.Elements(W + elemLocalName))
        {
            if (int.TryParse((string?)e.Attribute(W + idAttrLocalName), out var v))
                max = Math.Max(max, v);
        }
        return max + 1;
    }

    /// <summary>The level text for a numbered level: <c>(%N)</c> when parenthesized, else <c>%N.</c></summary>
    private static string NumberedLvlText(bool paren, int lvl) =>
        paren ? $"(%{lvl + 1})" : $"%{lvl + 1}.";

    /// <summary>Build a spec-valid 9-level abstractNum for <paramref name="fmt"/>.</summary>
    private static XElement BuildAbstractNum(ListFormat fmt, int absId, string nsid)
    {
        var (baseFormat, paren) = NumberFormats.FromListFormat(fmt);
        bool bullet = baseFormat == NumberFormat.Bullet;
        string numFmtToken = NumberFormats.ToOoxml(baseFormat);

        var an = new XElement(W + "abstractNum",
            new XAttribute(W + "abstractNumId", absId),
            new XElement(W + "nsid", new XAttribute(W + "val", nsid)),
            new XElement(W + "multiLevelType", new XAttribute(W + "val", "hybridMultilevel")));

        // Bullet glyphs cycle (•, o, ▪) using Symbol / Courier New / Wingdings, like Word.
        var bulletGlyphs = new[] { "", "o", "" };
        var bulletFonts = new[] { "Symbol", "Courier New", "Wingdings" };

        for (int lvl = 0; lvl < 9; lvl++)
        {
            int indentLeft = 720 * (lvl + 1);
            var pPr = new XElement(W + "pPr",
                new XElement(W + "ind",
                    new XAttribute(W + "left", indentLeft),
                    new XAttribute(W + "hanging", 360)));

            XElement lvl_;
            if (bullet)
            {
                lvl_ = new XElement(W + "lvl",
                    new XAttribute(W + "ilvl", lvl),
                    new XElement(W + "start", new XAttribute(W + "val", 1)),
                    new XElement(W + "numFmt", new XAttribute(W + "val", "bullet")),
                    new XElement(W + "lvlText", new XAttribute(W + "val", bulletGlyphs[lvl % 3])),
                    new XElement(W + "lvlJc", new XAttribute(W + "val", "left")),
                    pPr,
                    new XElement(W + "rPr",
                        new XElement(W + "rFonts",
                            new XAttribute(W + "ascii", bulletFonts[lvl % 3]),
                            new XAttribute(W + "hAnsi", bulletFonts[lvl % 3]),
                            new XAttribute(W + "hint", "default"))));
            }
            else
            {
                lvl_ = new XElement(W + "lvl",
                    new XAttribute(W + "ilvl", lvl),
                    new XElement(W + "start", new XAttribute(W + "val", 1)),
                    new XElement(W + "numFmt", new XAttribute(W + "val", numFmtToken)),
                    new XElement(W + "lvlText", new XAttribute(W + "val", NumberedLvlText(paren, lvl))),
                    new XElement(W + "lvlJc", new XAttribute(W + "val", "left")),
                    pPr);
            }
            an.Add(lvl_);
        }

        return an;
    }

    /// <summary>Build one spec-valid <c>w:lvl</c> at level <paramref name="lvl"/>. A
    /// <paramref name="numFmtToken"/> of <c>bullet</c> uses the glyph/font pair; any other token
    /// gets a numbered level text (parenthesized when <paramref name="paren"/>).</summary>
    private static XElement BuildLevel(string numFmtToken, bool paren, int lvl, string glyph, string font)
    {
        var pPr = new XElement(W + "pPr",
            new XElement(W + "ind",
                new XAttribute(W + "left", 720 * (lvl + 1)),
                new XAttribute(W + "hanging", 360)));

        if (numFmtToken == "bullet")
            return new XElement(W + "lvl",
                new XAttribute(W + "ilvl", lvl),
                new XElement(W + "start", new XAttribute(W + "val", 1)),
                new XElement(W + "numFmt", new XAttribute(W + "val", "bullet")),
                new XElement(W + "lvlText", new XAttribute(W + "val", glyph)),
                new XElement(W + "lvlJc", new XAttribute(W + "val", "left")),
                pPr,
                new XElement(W + "rPr",
                    new XElement(W + "rFonts",
                        new XAttribute(W + "ascii", font),
                        new XAttribute(W + "hAnsi", font),
                        new XAttribute(W + "hint", "default"))));

        return new XElement(W + "lvl",
            new XAttribute(W + "ilvl", lvl),
            new XElement(W + "start", new XAttribute(W + "val", 1)),
            new XElement(W + "numFmt", new XAttribute(W + "val", numFmtToken)),
            new XElement(W + "lvlText", new XAttribute(W + "val", NumberedLvlText(paren, lvl))),
            new XElement(W + "lvlJc", new XAttribute(W + "val", "left")),
            pPr);
    }

    /// <summary>
    /// The number format level <paramref name="ilvl"/> of <paramref name="numId"/> renders
    /// with — an instance-level <c>w:lvlOverride/w:lvl</c> first, then the abstract
    /// definition's level. Null when the instance, definition, or level cannot be found, which
    /// includes definitions that only link a numbering style.
    /// </summary>
    internal static NumberFormat? ResolveNumberFormat(WordprocessingDocument doc, int numId, int ilvl)
    {
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        var num = root?.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId.ToString());
        if (root is null || num is null) return null;
        var level = ilvl.ToString();
        var overrideLevel = num.Elements(W + "lvlOverride")
            .FirstOrDefault(o => (string?)o.Attribute(W + "ilvl") == level)
            ?.Element(W + "lvl");
        var abstractId = (string?)num.Element(W + "abstractNumId")?.Attribute(W + "val");
        var abstractLevel = root.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Attribute(W + "abstractNumId") == abstractId)
            ?.Elements(W + "lvl")
            .FirstOrDefault(l => (string?)l.Attribute(W + "ilvl") == level);
        var token = (string?)(overrideLevel ?? abstractLevel)?.Element(W + "numFmt")?.Attribute(W + "val");
        return token is null ? null : NumberFormats.ParseOoxml(token);
    }

    /// <summary>
    /// Read the <c>w:startOverride</c> value at <paramref name="ilvl"/> on the <c>w:num</c>
    /// behind <paramref name="numId"/>, or null when the num, the <c>w:lvlOverride</c>, or the
    /// <c>w:startOverride</c> is absent.
    /// </summary>
    public static int? GetStartOverride(WordprocessingDocument doc, int numId, int ilvl)
    {
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        var num = root?.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId.ToString());
        var ovr = num?.Elements(W + "lvlOverride")
            .FirstOrDefault(o => (string?)o.Attribute(W + "ilvl") == ilvl.ToString());
        return int.TryParse((string?)ovr?.Element(W + "startOverride")?.Attribute(W + "val"), out var v)
            ? v : (int?)null;
    }

    /// <summary>
    /// Clone the <c>w:num</c> behind <paramref name="numId"/> into a NEW <c>w:num</c> (fresh
    /// numId, same abstractNumId, existing lvlOverrides copied verbatim) whose
    /// <c>w:lvlOverride[@w:ilvl]/w:startOverride</c> at <paramref name="ilvl"/> is set to
    /// <paramref name="value"/> — or removed, when <paramref name="value"/> is null. Returns the
    /// new numId, or null when <paramref name="numId"/> resolves to no <c>w:num</c>.
    /// </summary>
    /// <remarks>
    /// Additive-only ON PURPOSE: the source num may be shared by paragraphs outside the requested
    /// sequence, so the caller repoints only the affected paragraphs' <c>w:numPr</c> at a clone.
    /// Session snapshots restore both the paragraph references and the numbering definition.
    /// </remarks>
    public static int? CloneNumWithStartOverride(WordprocessingDocument doc, int numId, int ilvl, int? value)
    {
        var part = doc.MainDocumentPart?.NumberingDefinitionsPart;
        var root = part?.GetXDocument().Root;
        var num = root?.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId.ToString());
        if (part is null || root is null || num is null) return null;

        static int OvrIlvl(XElement o) =>
            int.TryParse((string?)o.Attribute(W + "ilvl"), out var v) ? v : -1;

        int newNumId = NextId(root, "num", "numId");
        var clone = new XElement(num);
        clone.SetAttributeValue(W + "numId", newNumId);

        var ovr = clone.Elements(W + "lvlOverride").FirstOrDefault(o => OvrIlvl(o) == ilvl);
        if (value is { } v)
        {
            var startOverride = new XElement(W + "startOverride", new XAttribute(W + "val", v));
            if (ovr is not null)
            {
                // CT_NumLvl sequence: startOverride, then lvl — replace at the front.
                ovr.Element(W + "startOverride")?.Remove();
                ovr.AddFirst(startOverride);
            }
            else
            {
                ovr = new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", ilvl), startOverride);
                // Keep lvlOverrides in ascending ilvl order (Word's shape); they are the last
                // children of CT_Num, so a plain Add appends correctly when none follows.
                var next = clone.Elements(W + "lvlOverride").FirstOrDefault(o => OvrIlvl(o) > ilvl);
                if (next is not null) next.AddBeforeSelf(ovr); else clone.Add(ovr);
            }
        }
        else if (ovr is not null)
        {
            ovr.Element(W + "startOverride")?.Remove();
            if (!ovr.Elements().Any()) ovr.Remove();
        }

        WordprocessingMLUtil.InsertNumberingChildInOrder(root, clone);
        part.PutXDocument();
        return newNumId;
    }

    /// <summary>
    /// Ensure the abstractNum behind <paramref name="numId"/> defines a <c>w:lvl</c> for every
    /// level up to <paramref name="targetIlvl"/>. Many real-world documents (notably python-docx's
    /// default "List Bullet"/"List Number") define ONLY level 0, so nesting — bumping <c>w:ilvl</c>
    /// past the defined levels — would point at an undefined level and render with no marker/indent
    /// change. This synthesizes the missing level definitions (bullet glyph cycle or decimal,
    /// matching the numbering's existing format) so nesting works on ANY list. Idempotent; mutates
    /// and flushes the numbering part only when a level is actually added. Returns true if it did.
    /// </summary>
    public static bool EnsureLevelDefined(WordprocessingDocument doc, int numId, int targetIlvl)
    {
        if (targetIlvl < 0 || targetIlvl > 8) return false;
        var part = doc.MainDocumentPart?.NumberingDefinitionsPart;
        if (part is null) return false;
        var root = part.GetXDocument().Root;
        if (root is null) return false;

        var num = root.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId.ToString());
        var absId = (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val");
        if (absId is null) return false;
        var abstractNum = root.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Attribute(W + "abstractNumId") == absId);
        if (abstractNum is null) return false;

        static int LvlOf(XElement e) =>
            int.TryParse((string?)e.Attribute(W + "ilvl"), out var v) ? v : -1;
        bool Defines(int l) => abstractNum.Elements(W + "lvl").Any(e => LvlOf(e) == l);
        if (Defines(targetIlvl)) return false;

        // Synthesize missing levels in the numbering's own format, read off the deepest
        // already-defined level (default: bullet). Parenthesized level text carries down too,
        // so nesting a "(a)" list yields "(a)" sub-levels rather than reverting to "a.".
        var deepest = abstractNum.Elements(W + "lvl")
            .Where(e => LvlOf(e) >= 0).OrderByDescending(LvlOf).FirstOrDefault();
        string numFmtToken = deepest is null
            ? "bullet"
            : (string?)deepest.Element(W + "numFmt")?.Attribute(W + "val") ?? "bullet";
        bool paren = numFmtToken != "bullet"
            && ((string?)deepest?.Element(W + "lvlText")?.Attribute(W + "val"))?.StartsWith("(", StringComparison.Ordinal) == true;

        bool mutated = false;
        for (int l = 0; l <= targetIlvl; l++)
        {
            if (Defines(l)) continue;
            var lvlEl = BuildLevel(numFmtToken, paren, l, SynthBulletGlyphs[l % 3], SynthBulletFonts[l % 3]);
            // w:lvl children must be in ilvl order; insert after the nearest lower level, or before
            // the nearest higher one, else append (lvl is the last child in CT_AbstractNum).
            var prevLvl = abstractNum.Elements(W + "lvl")
                .Where(e => LvlOf(e) >= 0 && LvlOf(e) < l).OrderByDescending(LvlOf).FirstOrDefault();
            if (prevLvl is not null) prevLvl.AddAfterSelf(lvlEl);
            else
            {
                var nextLvl = abstractNum.Elements(W + "lvl")
                    .Where(e => LvlOf(e) > l).OrderBy(LvlOf).FirstOrDefault();
                if (nextLvl is not null) nextLvl.AddBeforeSelf(lvlEl);
                else abstractNum.Add(lvlEl);
            }
            mutated = true;
        }

        if (mutated)
        {
            // A list that defined only level 0 is typically marked singleLevel. WmlToHtmlConverter
            // (ListItemRetriever) FORCES ilvl=0 for singleLevel numbering, so without this upgrade
            // the deeper levels we just added would never render (the nest would still show flat).
            var mlt = abstractNum.Element(W + "multiLevelType");
            if (mlt is null)
            {
                var mltEl = new XElement(W + "multiLevelType", new XAttribute(W + "val", "hybridMultilevel"));
                var nsid = abstractNum.Element(W + "nsid");
                if (nsid is not null) nsid.AddAfterSelf(mltEl); else abstractNum.AddFirst(mltEl);
            }
            else if ((string?)mlt.Attribute(W + "val") == "singleLevel")
            {
                mlt.SetAttributeValue(W + "val", "hybridMultilevel");
            }
            part.PutXDocument();
        }
        return mutated;
    }

    /// <summary>The number formats <see cref="ApplyLevelSpec"/> writes (<c>w:numFmt</c> tokens).</summary>
    internal static readonly string[] EditableLevelFormats =
    {
        "decimal", "decimalZero", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman",
        "bullet", "none", "ordinal", "cardinalText", "ordinalText",
    };

    private static int LevelOf(XElement e) =>
        int.TryParse((string?)e.Attribute(W + "ilvl"), out var v) ? v : -1;

    private static XElement? NumOf(XElement root, int numId) =>
        root.Elements(W + "num").FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId.ToString());

    private static XElement? AbstractOf(XElement root, string? abstractId) =>
        abstractId is null ? null
        : root.Elements(W + "abstractNum").FirstOrDefault(a => (string?)a.Attribute(W + "abstractNumId") == abstractId);

    /// <summary>
    /// The abstract definition that defines the levels of <paramref name="numId"/>'s list,
    /// following a <c>w:numStyleLink</c> to the list style's own definition when there is one.
    /// </summary>
    internal static XElement? DefiningAbstractNum(WordprocessingDocument doc, int numId)
    {
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        var num = root is null ? null : NumOf(root, numId);
        var abstractNum = root is null ? null : AbstractOf(root, (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val"));
        var styleLink = (string?)abstractNum?.Element(W + "numStyleLink")?.Attribute(W + "val");
        if (styleLink is null || root is null) return abstractNum;
        // A list that links to a list style: the definition is the one whose w:styleLink names it.
        return root.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Element(W + "styleLink")?.Attribute(W + "val") == styleLink) ?? abstractNum;
    }

    /// <summary>
    /// The nine levels of <paramref name="numId"/>'s list as Word shows them: each level of its
    /// definition, a level the list overrides whole (<c>w:lvlOverride/w:lvl</c>) as overridden.
    /// Levels the definition leaves out are skipped.
    /// </summary>
    internal static IReadOnlyList<ListLevelInfo> ReadLevels(WordprocessingDocument doc, int numId)
    {
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        var abstractNum = DefiningAbstractNum(doc, numId);
        if (root is null || abstractNum is null) return Array.Empty<ListLevelInfo>();
        var num = NumOf(root, numId);
        var levels = new List<ListLevelInfo>();
        for (int l = 0; l < 9; l++)
        {
            var lvl = num?.Elements(W + "lvlOverride").FirstOrDefault(o => LevelOf(o) == l)?.Element(W + "lvl")
                ?? abstractNum.Elements(W + "lvl").FirstOrDefault(e => LevelOf(e) == l);
            if (lvl is null) continue;
            var ind = lvl.Element(W + "pPr")?.Element(W + "ind");
            int text = WordprocessingMLUtil.AttributeToTwips(WordprocessingMLUtil.IndLeadingAttribute(ind)) ?? 0;
            int hanging = WordprocessingMLUtil.AttributeToTwips(ind?.Attribute(W + "hanging")) ?? 0;
            int firstLine = WordprocessingMLUtil.AttributeToTwips(ind?.Attribute(W + "firstLine")) ?? 0;
            var isLgl = lvl.Element(W + "isLgl");
            levels.Add(new ListLevelInfo
            {
                Level = l,
                Format = (string?)lvl.Element(W + "numFmt")?.Attribute(W + "val") ?? "decimal",
                Text = (string?)lvl.Element(W + "lvlText")?.Attribute(W + "val") ?? "",
                Start = int.TryParse((string?)lvl.Element(W + "start")?.Attribute(W + "val"), out var s) ? s : 1,
                NumberPositionTwips = hanging != 0 ? text - hanging : text + firstLine,
                TextPositionTwips = text,
                Legal = isLgl is not null && (string?)isLgl.Attribute(W + "val") is null or "1" or "true" or "on",
            });
        }
        return levels;
    }

    /// <summary>
    /// The abstract definition <paramref name="numId"/>'s list may change without changing any
    /// other list, made so if needed: one of Docxodus's own shared definitions (which every new
    /// list of that format reuses) is copied, under a new id and <c>w:nsid</c>, and the list's
    /// <c>w:num</c> pointed at the copy. A document's own definition is the list's, as Word treats
    /// it: changing it changes every part of that list, restarted parts too. Null when the list
    /// takes its levels from a list style (<c>w:numStyleLink</c>), which is edited as a style.
    /// </summary>
    internal static XElement? OwnAbstractNum(WordprocessingDocument doc, int numId)
    {
        var part = doc.MainDocumentPart?.NumberingDefinitionsPart;
        var root = part?.GetXDocument().Root;
        var num = root is null ? null : NumOf(root, numId);
        var abstractNum = root is null ? null : AbstractOf(root, (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val"));
        if (part is null || root is null || num is null || abstractNum is null) return null;
        if (abstractNum.Element(W + "numStyleLink") is not null) return null;
        if (!IsDocxodusDefinition(abstractNum)) return abstractNum;

        int absId = NextId(root, "abstractNum", "abstractNumId");
        var copy = new XElement(abstractNum);
        copy.SetAttributeValue(W + "abstractNumId", absId);
        // A fresh nsid (8 hex digits) no other definition carries, so the copy is never taken
        // for the shared definition it came from.
        var taken = root.Elements(W + "abstractNum")
            .Select(a => ((string?)a.Element(W + "nsid")?.Attribute(W + "val"))?.ToUpperInvariant())
            .ToHashSet();
        uint seed = 0x1D0C0000u + (uint)absId;
        while (taken.Contains(seed.ToString("X8"))) seed++;
        copy.Element(W + "nsid")?.SetAttributeValue(W + "val", seed.ToString("X8"));
        WordprocessingMLUtil.InsertNumberingChildInOrder(root, copy);
        num.Element(W + "abstractNumId")!.SetAttributeValue(W + "val", absId);
        part.PutXDocument();
        return copy;
    }

    /// <summary>True when <paramref name="numId"/>'s list takes its levels from a list style
    /// (its definition is a <c>w:numStyleLink</c>).</summary>
    internal static bool IsStyleLinked(WordprocessingDocument doc, int numId)
    {
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        var num = root is null ? null : NumOf(root, numId);
        var abstractNum = root is null ? null : AbstractOf(root, (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val"));
        return abstractNum?.Element(W + "numStyleLink") is not null;
    }

    /// <summary>The <c>w:num</c> of <paramref name="numId"/>, or null.</summary>
    internal static XElement? FindNum(WordprocessingDocument doc, int numId)
    {
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        return root is null ? null : NumOf(root, numId);
    }

    // CT_Lvl's child order, for writing a child into its place.
    private static readonly string[] LvlChildOrder =
    {
        "start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText", "lvlPicBulletId",
        "legacy", "lvlJc", "pPr", "rPr",
    };

    private static void SetLvlChild(XElement lvl, XElement child)
    {
        lvl.Elements(child.Name).Remove();
        int index = Array.IndexOf(LvlChildOrder, child.Name.LocalName);
        var after = lvl.Elements().LastOrDefault(e =>
            Array.IndexOf(LvlChildOrder, e.Name.LocalName) is var i && i >= 0 && i < index);
        if (after is null) lvl.AddFirst(child); else after.AddAfterSelf(child);
    }

    /// <summary>Link level <paramref name="level"/> of <paramref name="abstractNum"/> to the paragraph
    /// style that numbers through it (<c>w:lvl/w:pStyle</c>).</summary>
    internal static void LinkLevelToStyle(XElement abstractNum, int level, string styleId) =>
        SetLvlChild(abstractNum.Elements(W + "lvl").First(e => LevelOf(e) == level),
            new XElement(W + "pStyle", new XAttribute(W + "val", styleId)));

    /// <summary>
    /// Write <paramref name="spec"/> into level <c>spec.Level</c> of <paramref name="abstractNum"/>
    /// (which must define it), and drop what in <paramref name="num"/> would hide the change: a
    /// whole overriding level, and, when the start changes, a restart at the level.
    /// </summary>
    internal static void ApplyLevelSpec(XElement abstractNum, XElement num, ListLevelSpec spec)
    {
        var lvl = abstractNum.Elements(W + "lvl").First(e => LevelOf(e) == spec.Level);
        var ovr = num.Elements(W + "lvlOverride").FirstOrDefault(o => LevelOf(o) == spec.Level);
        ovr?.Element(W + "lvl")?.Remove();
        if (spec.Start is not null) ovr?.Element(W + "startOverride")?.Remove();
        if (ovr is not null && !ovr.Elements().Any()) ovr.Remove();

        string oldFormat = (string?)lvl.Element(W + "numFmt")?.Attribute(W + "val") ?? "decimal";
        string format = spec.Format ?? oldFormat;
        string? text = spec.Text;
        if (spec.Format is not null && (format == "bullet") != (oldFormat == "bullet"))
        {
            // Between a bullet and a number: the bullet's symbol font must not dress the number
            // (a number takes the paragraph's font), and the old text cannot serve.
            lvl.Element(W + "rPr")?.Element(W + "rFonts")?.Remove();
            if (lvl.Element(W + "rPr") is { } rPr && !rPr.HasElements) rPr.Remove();
            text ??= format == "bullet" ? "•" : $"%{spec.Level + 1}.";
        }

        if (spec.Start is { } start) SetLvlChild(lvl, new XElement(W + "start", new XAttribute(W + "val", start)));
        if (spec.Format is not null) SetLvlChild(lvl, new XElement(W + "numFmt", new XAttribute(W + "val", format)));
        if (spec.Legal is { } legal)
        {
            lvl.Element(W + "isLgl")?.Remove();
            if (legal) SetLvlChild(lvl, new XElement(W + "isLgl"));
        }
        if (text is not null) SetLvlChild(lvl, new XElement(W + "lvlText", new XAttribute(W + "val", text)));

        if (spec.NumberPositionTwips is not null || spec.TextPositionTwips is not null)
        {
            var pPr = lvl.Element(W + "pPr");
            if (pPr is null) { pPr = new XElement(W + "pPr"); SetLvlChild(lvl, pPr); }
            var ind = pPr.Element(W + "ind");
            if (ind is null) { ind = new XElement(W + "ind"); pPr.Add(ind); }
            var leading = WordprocessingMLUtil.IndLeadingAttribute(ind);
            int oldText = WordprocessingMLUtil.AttributeToTwips(leading) ?? 0;
            int oldHanging = WordprocessingMLUtil.AttributeToTwips(ind.Attribute(W + "hanging")) ?? 0;
            int oldFirst = WordprocessingMLUtil.AttributeToTwips(ind.Attribute(W + "firstLine")) ?? 0;
            int textAt = spec.TextPositionTwips ?? oldText;
            int numberAt = spec.NumberPositionTwips ?? (oldHanging != 0 ? oldText - oldHanging : oldText + oldFirst);
            ind.SetAttributeValue(leading?.Name ?? W + "left", textAt);
            ind.SetAttributeValue(W + "hanging", numberAt <= textAt ? textAt - numberAt : null);
            ind.SetAttributeValue(W + "firstLine", numberAt > textAt ? numberAt - textAt : null);
            // (indents in character units would win over these in Word)
            ind.SetAttributeValue(W + "leftChars", null);
            ind.SetAttributeValue(W + "startChars", null);
            ind.SetAttributeValue(W + "hangingChars", null);
            ind.SetAttributeValue(W + "firstLineChars", null);
        }
    }

    /// <summary>
    /// Return whether <see cref="EnsureLevelDefined"/> would mutate the live abstract
    /// numbering definition. Missing/invalid numbering references return false because
    /// <see cref="EnsureLevelDefined"/> would likewise make no package change.
    /// </summary>
    internal static bool WouldEnsureLevelDefinedMutate(
        WordprocessingDocument doc, int numId, int targetIlvl)
    {
        if (targetIlvl < 0 || targetIlvl > 8) return false;
        var root = doc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument().Root;
        var num = root?.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId.ToString());
        var abstractId = (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val");
        var abstractNum = abstractId is null ? null : root?.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Attribute(W + "abstractNumId") == abstractId);
        return abstractNum is not null && !abstractNum.Elements(W + "lvl").Any(level =>
            (string?)level.Attribute(W + "ilvl") == targetIlvl.ToString());
    }
}
