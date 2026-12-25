using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// The formatting a redline has no revision mark for: the document defaults, the theme and the table
/// styles. A redline can hold one copy of each, so it is the original's or the revised document's
/// (<see cref="DocxDiffSettings.UntrackedFormattingSource"/>).
/// </summary>
internal static class UntrackedFormatting
{
    /// <summary>
    /// <paramref name="original"/> with the revised document's document defaults, theme and shared table
    /// styles. Everything a redline does record (paragraph and character styles included) stays as it was.
    /// </summary>
    internal static WmlDocument TakeFrom(WmlDocument original, WmlDocument revised)
    {
        using var target = new OpenXmlMemoryStreamDocument(original);
        using (var source = new OpenXmlMemoryStreamDocument(revised))
        using (var to = target.GetMeasuredWordprocessingDocument())
        using (var from = source.GetMeasuredWordprocessingDocument())
        {
            if (to.MainDocumentPart is not { } main || from.MainDocumentPart is not { } revisedMain)
                return original;
            TakeStyles(main, revisedMain.StyleDefinitionsPart?.GetXDocument().Root);
            TakeTheme(main, revisedMain.ThemePart);
        }
        return target.GetModifiedWmlDocument();
    }

    private static void TakeStyles(MainDocumentPart main, XElement? revised)
    {
        var part = main.StyleDefinitionsPart;
        if (part is null)
        {
            part = main.AddDeterministicPart<StyleDefinitionsPart>("rIdStylesBackfill");
            part.GetXDocument().Add(new XElement(W.styles, new XAttribute(XNamespace.Xmlns + "w", W.w)));
        }
        if (part.GetXDocument().Root is not { } styles)
            return;

        styles.Elements(W.docDefaults).Remove();
        // An empty element reads like an absent one, and keeps the comparison from filling in Word's stock defaults.
        styles.AddFirst(new XElement(revised?.Element(W.docDefaults) ?? new XElement(W.docDefaults)));

        foreach (var style in styles.Elements(W.style).Where(s => StyleIdCollisions.TypeOf(s) == "table").ToList())
            // A list named in a style is numbered in its own document, so such a style stays.
            if ((string?)style.Attribute(W.styleId) is { } id && revised is not null &&
                StyleIdCollisions.FindStyle(revised, "table", id) is { } definition && !definition.Descendants(W.numPr).Any())
                style.ReplaceWith(new XElement(definition));
        part.PutXDocument();
    }

    private static void TakeTheme(MainDocumentPart main, ThemePart? revised)
    {
        if (revised is null)
            return;
        if (main.ThemePart is { } theme)
            main.DeletePart(theme);
        main.AddPart(revised, DeterministicPartIds.FreeRelationshipId(main, "rIdTheme"));
    }
}
