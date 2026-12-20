using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Docxodus.Internal;

namespace Docxodus.Ir.Diff;

/// <summary>A page reference in a contents entry, including one nested inside the opening TOC field.</summary>
internal sealed record IrPageReference(List<XElement> Runs, XElement? Link)
{
    private string Instruction => string.Concat(Runs.Elements(W.instrText).Select(e => e.Value));
    private string? Anchor => (string?)Link?.Attribute(W.anchor);

    private static IrPageReference? Read(XElement paragraph)
    {
        static XElement? Previous(XElement run)
        {
            var node = run.PreviousNode;
            while (node is XText text && string.IsNullOrWhiteSpace(text.Value))
                node = node.PreviousNode;
            return node as XElement;
        }

        // A writer can divide one instruction among several runs. Do not take
        // anything from a neighbour, a nested code, or a run with visible text.
        foreach (var separate in paragraph.Descendants(W.fldChar))
        {
            if ((string?)separate.Attribute(W.fldCharType) != "separate" || separate.Parent is not { } run)
                continue;
            var runs = new List<XElement>();
            // Word can leave an empty formatted run just before the separator.
            while (Previous(run) is XElement previous && previous.Name == W.r &&
                previous.Elements().All(e => e.Name == W.rPr || e.Name == W.instrText))
            {
                runs.Add(previous);
                run = previous;
            }
            if (runs.Count == 0 || Previous(run) is not XElement begin ||
                (string?)begin.Element(W.fldChar)?.Attribute(W.fldCharType) != "begin")
                continue;
            runs.Reverse();
            var link = run.Parent;
            if (link?.Name == W.hyperlink)
            {
                if (link.Parent != paragraph)
                    continue;
            }
            else if (link != paragraph)
                continue;
            var field = new IrPageReference(runs, link == paragraph ? null : link);
            if (field.Instruction.TrimStart().StartsWith("PAGEREF ", StringComparison.OrdinalIgnoreCase))
                return field;
        }
        return null;
    }

    internal static IrNodeList<IrFieldCodeChange>? Changes(XElement left, XElement right)
    {
        if (Read(left) is not { } old || left.Descendants().Attributes().Any(a =>
            PackageMerge.RelationshipAttributeNames.Contains(a.Name)))
            return null;
        var copy = new XElement(right);
        if (Read(copy) is not { } current)
            return null;

        var changes = new List<IrFieldCodeChange>();
        if (old.Anchor != current.Anchor)
        {
            if (old.LinkInstruction() is not { } before || current.LinkInstruction() is not { } after)
                return null;
            changes.Add(new(before, after));
            current.Link!.SetAttributeValue(W.anchor, old.Anchor);
        }
        if (old.Instruction != current.Instruction)
        {
            changes.Add(new(old.Instruction, current.Instruction));
            current.Runs[0].AddBeforeSelf(old.Runs);
            current.Runs.Remove();
        }
        if (changes.Count == 0)
            return null;

        // Putting back just the old instructions must recover the entire paragraph.
        var original = new XElement(left);
        foreach (var p in new[] { original, copy })
            p.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == PtOpenXml.pt ||
                a.Name == W14.paraId || a.Name == W14.textId || a.Name.Namespace == W.w &&
                a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).Remove();
        return IrHasher.SameMarkup(original, copy) ? IrNodeList.From(changes) : null;
    }

    // A hyperlink attribute cannot carry a tracked change. Word's field form
    // can, and keeps a single copy of the displayed heading and page number.
    private string? LinkInstruction() =>
        Anchor is { Length: > 0 } anchor && anchor.All(c => char.IsLetterOrDigit(c) || c == '_') &&
        Link!.Attributes().All(a => a.IsNamespaceDeclaration || a.Name.Namespace == PtOpenXml.pt ||
            a.Name == W.anchor || a.Name == W.history)
            ? $" HYPERLINK \\l \"{anchor}\" " : null;

    internal static bool Track(XElement left, XElement paragraph, IrNodeList<IrFieldCodeChange> changes,
        Func<object[]> attributes)
    {
        if (Read(left) is not { } original || Read(paragraph) is not { } page)
            return false;
        XElement Character(string type) => new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, type)));
        XElement Code(string instruction) => new(W.r, new XElement(W.instrText,
            new XAttribute(XNamespace.Xml + "space", "preserve"), instruction));
        XElement Revision(XName kind, object runs)
        {
            var revision = new XElement(kind, attributes(), new XAttribute(IrMarkupRenderer.FieldCodeChangeMark, "1"), runs);
            if (kind == W.del)
                foreach (var code in revision.Descendants(W.instrText).ToList())
                    code.Name = W.delInstrText;
            return revision;
        }

        // Update the nested page reference before replacing the enclosing link.
        foreach (var change in changes.Reverse())
        {
            if (change.LeftInstruction is not { } old || change.RightInstruction is not { } current)
                return false;
            if (old == original.LinkInstruction() && current == page.LinkInstruction() && page.Link is { } link)
                link.ReplaceWith(Character("begin"), Revision(W.del, Code(old)), Revision(W.ins, Code(current)),
                    Character("separate"), link.Elements(), Character("end"));
            else if (old == original.Instruction && current == page.Instruction)
            {
                page.Runs[0].AddBeforeSelf(Revision(W.del, original.Runs), Revision(W.ins, page.Runs));
                page.Runs.Remove();
            }
            else
                return false;
        }
        return true;
    }
}
