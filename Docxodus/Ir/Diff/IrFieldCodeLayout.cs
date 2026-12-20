using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Docxodus.Internal;

namespace Docxodus.Ir.Diff;

/// <summary>
/// The fields of two paired paragraphs read from their XML, for drawing a change to their code in place (issue #1971). The
/// edit builder decides with it whether a pair whose shown text is unchanged can be drawn that way, and the markup renderer
/// draws it with the same reading, so the redline, the revisions and the edit script agree.
/// </summary>
internal static class IrFieldCodeLayout
{
    /// <summary>A field in a paragraph's XML: the run holding its begin character (or its <c>w:fldSimple</c>), its
    /// instruction runs, the runs holding its separator and end, its nesting depth, the text offsets of its begin and its
    /// end, and whether a field is nested in it, in its code or in its result.</summary>
    internal sealed class XmlField
    {
        public required XElement Begin { get; init; }
        public List<XElement> Instruction { get; } = new();
        public XElement? Separate { get; set; }
        public XElement? End { get; set; }
        public int Depth { get; init; }
        public int Start { get; init; }
        public int Stop { get; set; }
        public bool HoldsField { get; set; }
        public bool CodeHoldsField { get; set; }
        public bool Simple => Begin.Name == W.fldSimple;
        public string InstructionText => Simple ? (string?)Begin.Attribute(W.instr) ?? "" : string.Concat(Instruction.Select(run => run.Value));

        /// <summary>A field standing alone around text: at depth 0, holding no field, showing some text, separated.</summary>
        public bool Alone => Depth == 0 && !HoldsField && Stop > Start && (Simple || Separate is not null && End is not null);
    }

    /// <summary>The fields of <paramref name="paragraph"/> in the order their begins come (<see cref="XmlField"/>), not
    /// counting a textbox's; null when a field character or instruction shares its run with other content (but for a
    /// separator followed by the start of the result, as Word writes it), when the characters do not nest, or when a field's
    /// code holds text. An end with no begin before it closes a field opened in an earlier paragraph and is left out, as is
    /// a begin a later paragraph closes.</summary>
    internal static List<XmlField>? Fields(XElement paragraph)
    {
        var fields = new List<XmlField>();
        var open = new Stack<XmlField>();
        int offset = 0;
        bool Walk(XElement element)
        {
            foreach (var child in element.Elements())
            {
                if (child.Name == W.pPr || child.Name == W.rPr || child.Name == W.txbxContent)
                    continue;
                if (child.Name == W.t)
                {
                    if (open.TryPeek(out var owner) && !owner.Simple && owner.Separate is null)
                        return false;
                    offset += child.Value.Length;
                    continue;
                }
                var content = child.Name == W.r ? child.Elements().Where(e => e.Name != W.rPr).ToList() : null;
                if (child.Name == W.fldSimple || content?.Any(e => e.Name == W.fldChar) == true)
                {
                    var type = child.Name == W.fldSimple ? "simple" : (string?)child.Element(W.fldChar)!.Attribute(W.fldCharType);
                    bool separatorWithResult = type == "separate" && content![0].Name == W.fldChar &&
                        content.Skip(1).All(e => e.Name != W.fldChar && e.Name != W.instrText && e.Name != W.delInstrText);
                    if (content is { Count: not 1 } && !separatorWithResult || open.TryPeek(out var top) && top.Simple)
                        return false;
                    if (type is "begin" or "simple")
                    {
                        foreach (var outer in open)
                            outer.HoldsField = true;
                        if (open.TryPeek(out var parent) && parent.Separate is null)
                            parent.CodeHoldsField = true;
                        var field = new XmlField { Begin = child, Depth = open.Count, Start = offset };
                        fields.Add(field);
                        open.Push(field);
                        if (type == "simple")
                        {
                            if (!Walk(child))
                                return false;
                            open.Pop().Stop = offset;
                        }
                    }
                    else if (type == "separate" && open.Count > 0)
                    {
                        if (open.Peek().Separate is not null)
                            return false;
                        open.Peek().Separate = child;
                        offset += child.Elements(W.t).Sum(t => t.Value.Length);
                    }
                    else if (type == "end" && open.Count > 0)
                    {
                        var field = open.Pop();
                        (field.End, field.Stop) = (child, offset);
                    }
                    continue;
                }
                if (content?.Any(e => e.Name == W.instrText || e.Name == W.delInstrText) == true)
                {
                    if (!content.All(e => e.Name == W.instrText || e.Name == W.delInstrText) || open.Count == 0 ||
                        open.Peek().Separate is not null)
                        return false;
                    open.Peek().Instruction.Add(child);
                    continue;
                }
                if (!Walk(child))
                    return false;
            }
            return true;
        }
        return Walk(paragraph) ? fields : null;
    }

    /// <summary>
    /// The fields of <paramref name="left"/> and <paramref name="right"/>, two paragraphs showing the same text, whose code
    /// differs, paired: a field on both sides with its instruction changed, or a field only the revision has. Null unless every
    /// field lines up and each change can be drawn in place. A field on both sides keeps its text span, depth, form, field
    /// characters and their state (<c>w:dirty</c>, <c>w:fldLock</c>, form data), and may change only its instruction; a
    /// field whose code holds another field is not drawn in place, since its instruction then runs around that field. A
    /// field only the revision has stands alone around text (<see cref="XmlField.Alone"/>); the paragraph is drawn from
    /// the revision, so its characters are tracked where they stand. A field only the original has is not drawn in place:
    /// its characters would have to be put back into the revision's paragraph at a text offset, which bookmark and comment
    /// marks, empty runs and symbols beside the field can make name more than one place.
    /// </summary>
    internal static List<(XmlField? Left, XmlField? Right)>? Changes(XElement left, XElement right)
    {
        if (Fields(left) is not { } original || Fields(right) is not { } revised)
            return null;
        var pairs = new List<(XmlField? Left, XmlField? Right)>();
        int i = 0, j = 0;
        while (i < original.Count || j < revised.Count)
        {
            var (l, r) = (i < original.Count ? original[i] : null, j < revised.Count ? revised[j] : null);
            if (l is not null && r is not null && (l.Start, l.Stop, l.Depth, l.Simple) == (r.Start, r.Stop, r.Depth, r.Simple) &&
                (l.Separate is null) == (r.Separate is null) && (l.End is null) == (r.End is null))
            {
                if (!SameState(l, r))
                    return null;
                if (l.InstructionText != r.InstructionText)
                {
                    if (l.CodeHoldsField || r.CodeHoldsField || (l.Simple || r.Simple) && (l.HoldsField || r.HoldsField))
                        return null;
                    pairs.Add((l, r));
                }
                (i, j) = (i + 1, j + 1);
            }
            else if (r is not null && r.Alone && (l is null || (r.Start, r.Stop).CompareTo((l.Start, l.Stop)) < 0))
                pairs.Add((null, revised[j++]));
            else
                return null;
        }
        return pairs.Count > 0 ? pairs : null;
    }

    /// <summary>Whether two paired fields have the same state apart from their instructions: their field characters'
    /// attributes and contents, or a simple field's attributes and data (<see cref="State"/>).</summary>
    internal static IrFieldCodeChange? FirstPageReference(XElement left, XElement right)
    {
        static bool OpensContents(XElement p) =>
            p.Descendants(W.instrText).FirstOrDefault()?.Value.TrimStart().StartsWith("TOC ", StringComparison.OrdinalIgnoreCase) == true;
        if (!OpensContents(left) || !OpensContents(right))
            return null;
        var copy = new XElement(right);
        if (Changes(left, copy) is not [{ Left: { Depth: 1, Simple: false } old, Right: { Depth: 1, Simple: false } current }] ||
            !old.InstructionText.TrimStart().StartsWith("PAGEREF ", StringComparison.OrdinalIgnoreCase) ||
            !current.InstructionText.TrimStart().StartsWith("PAGEREF ", StringComparison.OrdinalIgnoreCase))
            return null;
        current.Instruction[0].AddBeforeSelf(old.Instruction);
        current.Instruction.Remove();
        var original = new XElement(left);
        original.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == PtOpenXml.pt).Remove();
        copy.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == PtOpenXml.pt).Remove();
        return IrHasher.SameMarkup(original, copy) ? new(old.InstructionText, current.InstructionText) : null;
    }

    private static bool SameState(XmlField left, XmlField right)
    {
        static string Character(XElement? run) => run is null ? "" : run.Name == W.fldSimple
            ? State(new XElement(run.Name, run.Attributes().Where(a => a.Name != W.instr), run.Elements(W.fldData)))
            : State(run.Element(W.fldChar)!);
        return Character(left.Begin) == Character(right.Begin) && Character(left.Separate) == Character(right.Separate) &&
            Character(left.End) == Character(right.End);
    }

    /// <summary><paramref name="element"/> and everything in it as text, its attributes sorted, without namespace
    /// declarations or the engine's own <c>pt:</c> bookkeeping, which differs between two documents' copies of one thing
    /// (a <c>pt:Unid</c> follows the paragraph's element order).</summary>
    private static string State(XElement element) => "<" + element.Name.LocalName + string.Concat(element.Attributes()
            .Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace != PtOpenXml.pt).OrderBy(a => a.Name.ToString())
            .Select(a => $" {a.Name.LocalName}={a.Value}")) +
        ">" + string.Concat(element.Nodes().Select(n => n is XElement child ? State(child) : n is XText text ? text.Value : "")) + "</>";

    /// <summary>
    /// <paramref name="paragraph"/> as one of its views shows it (<paramref name="accept"/>: Accept All, else Reject All),
    /// as a sequence of what a view could get wrong: text, tabs, breaks, symbols and special hyphens, field characters with
    /// their state, instructions, the edges of links, content controls and other inline wrappers, and, with
    /// <paramref name="marks"/>, bookmark and comment marks. A simple field reads as the run-based field it stands for. The
    /// renderer checks a paragraph it drew in place against both documents with this, a safety net under
    /// <see cref="Changes"/>.
    /// </summary>
    internal static List<string> ViewShape(XElement paragraph, bool accept, bool marks)
    {
        var shape = new List<string>();
        var text = new System.Text.StringBuilder();
        void Add(string item)
        {
            if (text.Length > 0)
                shape.Add("\"" + text + "\"");
            text.Clear();
            if (item.Length > 0)
                shape.Add(item);
        }
        void Walk(XElement element)
        {
            foreach (var child in element.Elements())
            {
                if (child.Name == W.pPr || child.Name == W.rPr || child.Name == W.txbxContent || child.Name == W.fldData ||
                    child.Name == (accept ? W.del : W.ins))
                    continue;
                if (child.Name == W.t || child.Name == W.delText)
                    text.Append(child.Value);
                else if (child.Name == W.instrText || child.Name == W.delInstrText)
                    Add("[" + child.Value + "]");
                else if (child.Parent?.Name == W.r && (child.Name == W.tab || child.Name == W.br || child.Name == W.cr ||
                         child.Name == W.sym || child.Name == W.noBreakHyphen || child.Name == W.softHyphen))
                    Add(State(child));
                else if (child.Name == W.fldChar)
                    Add(State(child));
                else if (child.Name == W.fldSimple)
                {
                    // Written in run form, a simple field's dirty and lock flags and its data go on its begin character.
                    Add(State(new XElement(W.fldChar, new XAttribute(W.fldCharType, "begin"),
                        child.Attributes().Where(a => a.Name == W.dirty || a.Name == W.fldLock), child.Elements(W.fldData))));
                    Add("[" + (string?)child.Attribute(W.instr) + "]");
                    Add(State(new XElement(W.fldChar, new XAttribute(W.fldCharType, "separate"))));
                    Walk(child);
                    Add(State(new XElement(W.fldChar, new XAttribute(W.fldCharType, "end"))));
                }
                else if (child.Name == W.bookmarkStart || child.Name == W.bookmarkEnd || child.Name == W.commentRangeStart ||
                         child.Name == W.commentRangeEnd || child.Name == W.commentReference)
                {
                    if (marks)
                        Add(State(child));
                }
                else if (child.Name == W.hyperlink || child.Name == W.sdt || child.Name == W.smartTag || child.Name == W.customXml)
                {
                    // A link's own target is kept as its anchor; its relationship id names a part of one package or the other.
                    Add("<" + child.Name.LocalName + (string?)child.Attribute(W.anchor) + ">");
                    Walk(child);
                    Add("</" + child.Name.LocalName + ">");
                }
                else
                    Walk(child);
            }
        }
        Walk(paragraph);
        Add("");
        return shape;
    }
}
