#nullable enable

using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using Docxodus.Ir;

namespace Docxodus.Internal;

/// <summary>
/// Markup-native tracked-revision enumeration and selective per-revision resolution
/// (issue #318). Reads <c>w:ins</c>/<c>w:del</c>/<c>w:moveFrom</c>/<c>w:moveTo</c> and the
/// <c>*PrChange</c> format-change family directly off the live session XML — no
/// accept-all/reject-all re-diff — grouping physically contiguous markup of the same
/// kind and author into one revision per user-visible change, keyed by a stable id
/// derived from the markup's own <c>w:id</c> attributes. <see cref="Apply"/> resolves
/// exactly one group in place, mirroring <see cref="RevisionProcessor"/>'s per-element
/// semantics (unwrap vs. remove, <c>w:delText</c> restore, paragraph-mark coalescing
/// into the following paragraph, row removal, stored-property restore).
///
/// Scope: run-content ins/del (any story), paragraph-mark ins/del, table-row
/// ins/del (<c>w:trPr</c> markers absorb their row's content markup), table-cell
/// insertion/deletion/vertical-merge operations, structured-wrapper envelope ranges
/// (<c>w:sdt</c>/<c>w:customXml</c> insertion, deletion, and — inside a named move — both
/// sides of a move),
/// numbering-property insertion/numbering cache changes, named move pairs (both
/// sides resolve together), math control-character marks (<c>m:ctrlPr</c> revisions,
/// which track the existence of the owning math object), and the format-change family
/// (<c>rPrChange</c>/<c>pPrChange</c>/<c>sectPrChange</c>/<c>tblPrChange</c>/
/// <c>trPrChange</c>/<c>tcPrChange</c>/<c>tblGridChange</c>/<c>tblPrExChange</c>).
/// Unsupported or malformed native markup is enumerated explicitly and fails closed.
/// </summary>
internal static class RevisionOps
{
    private static readonly XName W16duDateUtc =
        XNamespace.Get("http://schemas.microsoft.com/office/word/2023/wordml/word16du")
        + "dateUtc";
    internal const string TypeInsert = "insert";
    internal const string TypeDelete = "delete";
    internal const string TypeMove = "move";
    internal const string TypeFormat = "format";
    internal const string TypeStructure = "structure";
    internal const string DuplicateRevisionIdCode = "duplicate_revision_id";

    internal enum UnitKind
    {
        Content,
        ParaMark,
        RowMark,
        PropsChange,
        CellMark,
        NumberingPropertiesInsert,
        NumberingChange,
        StructuredRange,
        MathControlMark,
        Unsupported,
    }

    /// <summary>One revision markup element, positioned in document order (a paragraph's
    /// mark unit is repositioned to the END of its paragraph — that is where the pilcrow
    /// lives semantically, and what makes multi-paragraph runs of markup group).</summary>
    internal sealed class RevisionUnit
    {
        required public XElement Element { get; init; }
        required public UnitKind Kind { get; init; }
        // Type, Family and MoveName settle once the whole part is walked: a move mark whose
        // move lacks a side becomes the plain insertion or deletion it then is (BuildGroups).
        required public string Type { get; set; }
        required public RevisionFamily Family { get; set; }
        required public string Author { get; init; }
        public string? Date { get; init; }
        /// <summary>Move-range name when the unit sits inside a named move range — such
        /// units group per name (both sides of the pair) rather than by adjacency.</summary>
        public string? MoveName { get; set; }
        public XElement? Paragraph { get; init; }
        /// <summary>For RowMark: the <c>w:tr</c> itself. For Content: the marked row the
        /// unit sits inside (so the row group absorbs it), else null.</summary>
        public XElement? MarkedRow { get; init; }
        public XElement? MarkedCell { get; init; }
        public XElement? Table { get; init; }
        public XElement? StructuredWrapper { get; init; }
        public long? Wid { get; init; }
        public string? NativeId { get; init; }
    }

    internal sealed class RevisionGroup
    {
        public string Id { get; set; } = "";
        required public string Type { get; init; }
        required public RevisionFamily Family { get; init; }
        required public string Author { get; init; }
        public string? Date { get; set; }
        public string? DateUtc { get; set; }
        required public int PartIndex { get; init; }
        public string PartUri { get; set; } = "";
        public string Scope { get; set; } = "body";
        public RevisionResolutionStatus ResolutionStatus { get; set; } = RevisionResolutionStatus.Supported;
        public RevisionDiagnostic? Diagnostic { get; set; }
        /// <summary>Set with an <see cref="RevisionResolutionStatus.Ambiguous"/> diagnostic that
        /// concerns only which revision an id names (a native id shared with another group, or a
        /// move name joining differently stamped moves), never whether the markup resolves.</summary>
        public bool AddressingOnly { get; set; }
        /// <summary>Whether this group's own markup resolves safely. An addressing-only defect
        /// refuses resolving the group alone; resolving every group needs no address and proceeds.</summary>
        public bool MarkupResolvable => ResolutionStatus == RevisionResolutionStatus.Supported
            || AddressingOnly;
        /// <summary>Range markers that revise nothing (a move name with a side missing, a wrapper
        /// range enclosing nothing): resolving the group removes them and touches nothing else, so
        /// no move or wrapper topology applies to them.</summary>
        public bool Inert { get; set; }
        public List<RevisionUnit> Units { get; } = new();
        /// <summary>Move-range marker elements (start/end, both sides) removed when the
        /// group resolves.</summary>
        public List<XElement> RangeMarkers { get; } = new();
    }

    /// <summary>
    /// The live XML boundaries a native comment can bracket for one revision group.
    /// <see cref="First"/>/<see cref="Last"/> are inclusive element boundaries;
    /// when a revision has no commentable inline content (for example, a paragraph-mark
    /// revision), <see cref="PointParagraph"/> supplies a legal collapsed anchor.
    /// </summary>
    internal sealed class RevisionCommentTarget
    {
        public XElement? First { get; init; }
        public XElement? Last { get; init; }
        public XElement? PointParagraph { get; init; }
    }

    internal static readonly XName[] RevWrapperNames = { W.ins, W.del, W.moveFrom, W.moveTo };

    /// <summary>
    /// Give the text a deletion owns its deleted spelling in place: <c>w:t</c> → <c>w:delText</c> and
    /// <c>w:instrText</c> → <c>w:delInstrText</c>, which is what Word writes and what a reject swaps back.
    /// The one owner of that rename for the comparison renderer and the session.
    /// </summary>
    /// <remarks>
    /// A deletion does not own everything under it. A text box (<c>w:txbxContent</c>, in either namespace
    /// Word has used) is a story of its own that the <c>w:del</c> around its anchoring run does not reach
    /// into, and Word leaves its text ordinary when it tracks the deletion of a text box; a revision nested
    /// in <paramref name="deleted"/> owns the text under it. Renaming either leaves <c>w:delText</c> with no
    /// deletion in its own story, which Word rejects as a corrupt file.
    /// </remarks>
    internal static void SpellTextAsDeleted(XElement deleted)
    {
        foreach (var text in deleted.DescendantsAndSelf())
            if ((text.Name == W.t || text.Name == W.instrText) && Owns(text))
                text.Name = text.Name == W.t ? W.delText : W.delInstrText;

        bool Owns(XElement text)
        {
            for (var ancestor = text; !ReferenceEquals(ancestor, deleted); ancestor = ancestor.Parent!)
                if (ancestor.Name.LocalName == "txbxContent" || Array.IndexOf(RevWrapperNames, ancestor.Name) >= 0)
                    return false;
            return true;
        }
    }

    /// <summary>
    /// Every element name whose <c>w:id</c> can end up in a group's constituent ids — the
    /// exact set the duplicate-id ambiguity check reads. A session minting new revision ids
    /// must not collide with any of them, so this is also the set
    /// <see cref="MaxRevisionId"/> scans.
    /// </summary>
    internal static readonly HashSet<XName> RevisionIdBearingNames = new()
    {
        W.ins, W.del, W.moveFrom, W.moveTo,
        W.cellIns, W.cellDel, W.cellMerge,
        W.numberingChange,
        W.rPrChange, W.pPrChange, W.sectPrChange, W.tblPrChange,
        W.trPrChange, W.tcPrChange, W.tblGridChange, W.tblPrExChange,
        W.moveFromRangeStart, W.moveFromRangeEnd, W.moveToRangeStart, W.moveToRangeEnd,
        W.customXmlInsRangeStart, W.customXmlInsRangeEnd,
        W.customXmlDelRangeStart, W.customXmlDelRangeEnd,
        W.customXmlMoveFromRangeStart, W.customXmlMoveFromRangeEnd,
        W.customXmlMoveToRangeStart, W.customXmlMoveToRangeEnd,
    };

    /// <summary>
    /// Give each of <paramref name="carriers"/> a fresh <c>w:id</c> from
    /// <paramref name="nextRevisionId"/>. Carriers that shared an old id (a range pair, or a legal
    /// role reuse inside one revision) share the new one; a carrier with no id gets its own.
    /// <paramref name="renumbered"/> sees each carrier with its old and new id.
    /// </summary>
    internal static void RenumberRevisionCarriers(IEnumerable<XElement> carriers,
        Func<int> nextRevisionId, Action<XElement, string?, string>? renumbered = null)
    {
        Dictionary<string, string>? fresh = null;
        foreach (var carrier in carriers)
        {
            var old = (string?)carrier.Attribute(W.id);
            fresh ??= new Dictionary<string, string>(StringComparer.Ordinal);
            if (old is null || !fresh.TryGetValue(old, out var assigned))
            {
                assigned = nextRevisionId().ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (old is not null) fresh[old] = assigned;
            }
            carrier.SetAttributeValue(W.id, assigned);
            renumbered?.Invoke(carrier, old, assigned);
        }
    }

    /// <summary>
    /// Renumber every revision marker in <paramref name="copy"/>, one of two live copies of run
    /// or paragraph markup that an edit leaves in the same part. Two markers sharing a
    /// <c>w:id</c> make each revision carrying it ambiguous, so neither could be accepted or
    /// rejected on its own (issue #1297). Comment and bookmark ids are a separate space and stay.
    /// </summary>
    internal static void RenumberCopiedRevisions(XElement copy, Func<int> nextRevisionId) =>
        RenumberRevisionCarriers(
            copy.DescendantsAndSelf().Where(element => RevisionIdBearingNames.Contains(element.Name)),
            nextRevisionId);

    /// <summary>The largest numeric <c>w:id</c> already used by revision markup under
    /// <paramref name="root"/>, or 0 when there is none. Non-numeric ids (which the registry
    /// reports as malformed) contribute nothing.</summary>
    internal static long MaxRevisionId(XElement root)
    {
        long max = 0;
        foreach (var element in root.DescendantsAndSelf())
        {
            if (!RevisionIdBearingNames.Contains(element.Name)
                && !UnsupportedConflictNames.Contains(element.Name))
                continue;
            if (long.TryParse((string?)element.Attribute(W.id), out var value) && value > max)
                max = value;
        }
        return max;
    }

    /// <summary>The range-marker family Word uses to track the existence of a structured
    /// wrapper (<c>w:sdt</c>, <c>w:customXml</c>): two ranges, one crossing the opening tag
    /// and one crossing the closing tag. The move flavours sit inside a named move range whose
    /// content marks identify the move.</summary>
    private static readonly HashSet<XName> StructuredRangeNames = new()
    {
        W.customXmlDelRangeStart, W.customXmlDelRangeEnd,
        W.customXmlInsRangeStart, W.customXmlInsRangeEnd,
        W.customXmlMoveFromRangeStart, W.customXmlMoveFromRangeEnd,
        W.customXmlMoveToRangeStart, W.customXmlMoveToRangeEnd,
    };

    private static readonly HashSet<XName> UnsupportedConflictNames = new()
    {
        W14.w14 + "conflictIns", W14.w14 + "conflictDel",
        W14.w14 + "customXmlConflictInsRangeStart",
        W14.w14 + "customXmlConflictInsRangeEnd",
        W14.w14 + "customXmlConflictDelRangeStart",
        W14.w14 + "customXmlConflictDelRangeEnd",
    };

    private static readonly HashSet<XName> MoveRangeNames = new()
    {
        W.moveFromRangeStart, W.moveFromRangeEnd,
        W.moveToRangeStart, W.moveToRangeEnd,
    };

    private static readonly HashSet<XName> PropsChangeNames = new()
    {
        W.rPrChange, W.pPrChange, W.sectPrChange, W.tblPrChange,
        W.trPrChange, W.tcPrChange, W.tblGridChange, W.tblPrExChange,
    };

    // Elements transparent to adjacency: two revision units with only these between
    // them belong to the same user-visible change.
    private static readonly HashSet<XName> IgnorableBetween = new()
    {
        W.proofErr, W.bookmarkStart, W.bookmarkEnd, W.commentRangeStart, W.commentRangeEnd,
        W.moveFromRangeStart, W.moveFromRangeEnd, W.moveToRangeStart, W.moveToRangeEnd, W.pPr,
    };

    // ─── Enumeration ────────────────────────────────────────────────────

    internal static List<RevisionGroup> Enumerate(
        IReadOnlyList<(string PartUri, string Scope, XElement Root)> parts)
    {
        var groups = new List<RevisionGroup>();
        for (int pi = 0; pi < parts.Count; pi++)
        {
            var ctx = new WalkCtx();
            var units = new List<RevisionUnit>();
            WalkChildren(parts[pi].Root.Elements(), ctx, null, null, null, units);
            BuildGroups(units, ctx, pi, groups);
            AddStructuredRangeGroups(parts[pi].Root, pi, groups);
            AddUnsupportedGroups(parts[pi].Root, pi, groups);

            foreach (var group in groups.Where(g => g.PartIndex == pi))
            {
                group.PartUri = parts[pi].PartUri;
                group.Scope = parts[pi].Scope;
            }

            CoalesceTablePropertyGroups(groups, pi);
            CoalesceTableStructureGroups(groups, pi);
            AbsorbTrackedStructuredPayload(groups, pi);
        }
        ValidateGroups(groups);
        AssignIds(groups);
        return groups;
    }

    private static void ValidateGroups(List<RevisionGroup> groups)
    {
        foreach (var group in groups.Where(g => g.ResolutionStatus == RevisionResolutionStatus.Supported))
        {
            if (group.Units.Any(u => string.IsNullOrEmpty(u.NativeId)))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "missing_revision_id",
                    "A live revision marker has no w:id and cannot be addressed stably.");
                continue;
            }

            if (group.Units.Any(u => !string.IsNullOrEmpty(u.NativeId) && u.Wid is null)
                || group.RangeMarkers.Any(marker =>
                    !TryParseCanonicalRevisionId((string?)marker.Attribute(W.id), out _)))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "invalid_revision_id",
                    "A live revision marker has a nonnumeric w:id and cannot be addressed safely.");
                continue;
            }

            var mathMarks = group.Units.Where(u => u.Kind == UnitKind.MathControlMark).ToList();
            if (mathMarks.Count > 0)
            {
                if (mathMarks.Any(unit => unit.StructuredWrapper is null))
                {
                    group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                    group.Diagnostic = new RevisionDiagnostic(
                        "orphan_math_control_revision",
                        "A math control-character mark is not carried by the m:ctrlPr of a math object's property set.");
                    continue;
                }

                // The mark holds the control character's own w:rPr and, at most, its later
                // deletion (MathControlMarks), which is a revision of its own.
                if (mathMarks.Any(unit => unit.Element.Elements()
                        .Any(child => child.Name != W.rPr && child.Name != W.del)))
                {
                    group.ResolutionStatus = RevisionResolutionStatus.Unsupported;
                    group.Diagnostic = new RevisionDiagnostic(
                        "unsupported_math_control_payload",
                        "A math control-character mark holds markup other than the control character's properties or its later deletion, and cannot be selectively resolved.");
                    continue;
                }
            }

            if (group.Family == RevisionFamily.Move && !group.Inert)
            {
                // One move may own several ranges per side: the name, not a single container,
                // links move source content to move destination content (ECMA-376 §17.13.5.24,
                // §17.13.5.28), and RevisionProcessor resolves such a split move (issue #1340).
                var (fromRanges, fromAmbiguous) = PairMoveRanges(
                    group.RangeMarkers, W.moveFromRangeStart, W.moveFromRangeEnd);
                var (toRanges, toAmbiguous) = PairMoveRanges(
                    group.RangeMarkers, W.moveToRangeStart, W.moveToRangeEnd);
                // Grouping made every move that is not inert complete (BuildGroups): both sides.
                bool duplicate = fromAmbiguous || toAmbiguous;
                bool pairedIds = fromRanges.Concat(toRanges).All(range => range.End is not null);
                bool distinctRangeIds = !fromRanges
                    .Select(range => (string?)range.Start.Attribute(W.id))
                    .Intersect(toRanges.Select(range => (string?)range.Start.Attribute(W.id)),
                        StringComparer.Ordinal)
                    .Any();
                if (duplicate || !pairedIds || !distinctRangeIds)
                {
                    group.ResolutionStatus = duplicate || !distinctRangeIds
                        ? RevisionResolutionStatus.Ambiguous
                        : RevisionResolutionStatus.Malformed;
                    group.Diagnostic = new RevisionDiagnostic(
                        duplicate ? "ambiguous_move_topology"
                        : !distinctRangeIds ? "ambiguous_move_range_id"
                        : "malformed_move_topology",
                        duplicate
                            ? "A native move name identifies source or destination ranges that reuse a w:id or overlap."
                            : !distinctRangeIds
                                ? "A native move reuses one w:id for distinct source and destination ranges."
                                : "A native move requires exactly paired source/destination ranges.");
                    continue;
                }

                var fromContent = group.Units
                    .Where(unit => unit.Kind == UnitKind.Content && unit.Element.Name == W.moveFrom)
                    .Select(unit => unit.Element).ToArray();
                var toContent = group.Units
                    .Where(unit => unit.Kind == UnitKind.Content && unit.Element.Name == W.moveTo)
                    .Select(unit => unit.Element).ToArray();
                bool fromOrdered = EachInSomeRange(fromRanges, fromContent);
                bool toOrdered = EachInSomeRange(toRanges, toContent);
                // The sides' ranges may touch or interleave at their boundaries; only moved content
                // that also lies in a range of the other side has two readings.
                bool disjoint = !fromContent.Any(element => EachInSomeRange(toRanges, new[] { element }))
                    && !toContent.Any(element => EachInSomeRange(fromRanges, new[] { element }));
                if (!fromOrdered || !toOrdered || !disjoint)
                {
                    group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                    group.Diagnostic = new RevisionDiagnostic(
                        "overlapping_move_topology",
                        "A native move requires its source and destination content each inside its own side's ranges only.");
                    continue;
                }

                // One name over differently stamped carriers may join separate moves under one id.
                // Files reported to be saved by Word stamp w16du:dateUtc on a move's content marks
                // but not on its range starts, so only the values present are compared.
                var carriers = MetadataCarriers(group);
                if (carriers.Select(AuthorOf).Distinct(StringComparer.Ordinal).Count() > 1
                    || carriers.Select(element => (string?)element.Attribute(W.date))
                        .Distinct(StringComparer.Ordinal).Count() > 1
                    || carriers.Select(DateUtcOf).OfType<string>()
                        .Distinct(StringComparer.Ordinal).Count() > 1)
                {
                    group.ResolutionStatus = RevisionResolutionStatus.Ambiguous;
                    group.AddressingOnly = true;
                    group.Diagnostic = new RevisionDiagnostic(
                        "incoherent_move_metadata",
                        "A native move name links markup with different author/date stamps, so it may join separate moves; it cannot be resolved on its own.");
                    continue;
                }
            }

            if (group.Units.Any(unit => unit.Kind == UnitKind.PropsChange
                    && !IsValidPropsChange(unit.Element)))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "malformed_properties_change",
                    "A property revision must contain exactly one matching stored-property shell (paragraph and run changes may omit it) under its live property parent.");
                continue;
            }

            if (group.Family == RevisionFamily.CellInsert
                || group.Family == RevisionFamily.CellDelete
                || group.Family == RevisionFamily.CellMerge)
            {
                var cells = group.Units.Where(u => u.Kind == UnitKind.CellMark).ToList();
                if (cells.Count == 0 || cells.Any(u => u.MarkedCell is null || u.Table is null))
                {
                    group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                    group.Diagnostic = new RevisionDiagnostic(
                        "orphan_cell_revision",
                        "A cell structural marker is not a direct property of a table cell.");
                    continue;
                }

                if (group.Family == RevisionFamily.CellMerge && cells.Any(u =>
                    (string?)u.Element.Attribute(W.vMerge) is not ("rest" or "cont")
                    || (string?)u.Element.Attribute(W.vMergeOrig) is { } original
                        && original is not ("rest" or "cont")))
                {
                    group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                    group.Diagnostic = new RevisionDiagnostic(
                        "invalid_cell_merge_state",
                        "w:cellMerge must use only 'rest' or 'cont' for w:vMerge and w:vMergeOrig.");
                }
            }

            if (group.Family == RevisionFamily.NumberingPropertiesInsert
                && group.Units.Any(u => u.Element.Parent?.Name != W.numPr
                    || u.Paragraph is null))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "orphan_numbering_revision",
                    "A numbering revision marker is not a direct child of paragraph w:numPr.");
            }

            if (group.Family == RevisionFamily.NumberingChange
                && group.Units.Any(u => (u.Element.Parent?.Name != W.numPr
                        && u.Element.Parent?.Name != W.fldChar)
                    || u.Paragraph is null))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "orphan_numbering_revision",
                    "w:numberingChange is not attached to paragraph numbering properties or a LISTNUM field.");
            }

            // Last, so a metadata defect never masks a check above: the markup is resolvable.
            if (group.ResolutionStatus == RevisionResolutionStatus.Supported)
                group.Diagnostic ??= MetadataDiagnostic(group);
        }

        ValidateGlobalMoveRangeTopology(groups);

        // Reusing one QName-qualified native carrier identity for independent groups is
        // ambiguous. Numeric w:id values alone are not global: distinct carrier roles may
        // legally reuse them, which is why the public contract exposes ConstituentKeys.
        foreach (var collision in groups.SelectMany(g => ConstituentKeys(g)
                .Select(key => (Group: g, Key: key)))
            .GroupBy(x => (x.Group.PartUri, x.Key))
            .Where(g => g.Select(x => x.Group).Distinct().Count() > 1))
        {
            foreach (var group in collision.Select(x => x.Group).Distinct()
                .Where(g => g.ResolutionStatus == RevisionResolutionStatus.Supported))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Ambiguous;
                group.AddressingOnly = true;
                group.Diagnostic = new RevisionDiagnostic(
                    DuplicateRevisionIdCode,
                    $"Native carrier '{collision.Key.Key}' identifies multiple live revisions in {collision.Key.PartUri}.");
            }
        }
    }

    private static XElement[] MetadataCarriers(RevisionGroup group) =>
        group.Units.Select(unit => unit.Element)
            .Concat(group.RangeMarkers.Where(IsRevisionRangeStart)).Distinct().ToArray();

    /// <summary>
    /// An advisory defect in a resolvable group's review metadata. Author and date name who made
    /// a change and when; no step of accepting or rejecting it reads them, so the group stays
    /// <see cref="RevisionResolutionStatus.Supported"/> and the diagnostic only reports the defect.
    /// </summary>
    private static RevisionDiagnostic? MetadataDiagnostic(RevisionGroup group)
    {
        var carriers = MetadataCarriers(group);
        if (carriers.Any(element => element.Name != W.tblGridChange
                && string.IsNullOrEmpty(AuthorOf(element))))
            return new RevisionDiagnostic(
                "missing_revision_author",
                "A live revision marker has no w:author, so the revision's owner is unknown.");
        if (carriers.Any(element => (string?)element.Attribute(W.date) is { } date
                && !IsValidRevisionDate(date)))
            return new RevisionDiagnostic(
                "invalid_revision_date",
                "A live revision marker has a noncanonical XML Schema date-time value.");
        if (carriers.Any(element => DateUtcOf(element) is { } dateUtc
                && !IsValidRevisionDateUtc(dateUtc)))
            return new RevisionDiagnostic(
                "invalid_revision_date_utc",
                "A live revision marker has an invalid w16du:dateUtc value.");
        return null;
    }

    private static void ValidateGlobalMoveRangeTopology(List<RevisionGroup> groups)
    {
        foreach (var partGroups in groups.Where(group => group.Family == RevisionFamily.Move && !group.Inert)
            .GroupBy(group => group.PartIndex))
        {
            ValidateMoveRangeSide(
                partGroups, W.moveFromRangeStart, W.moveFromRangeEnd);
            ValidateMoveRangeSide(
                partGroups, W.moveToRangeStart, W.moveToRangeEnd);
        }
    }

    private static void ValidateMoveRangeSide(
        IEnumerable<RevisionGroup> groups, XName startName, XName endName)
    {
        var ownerByMarker = groups.SelectMany(group => group.RangeMarkers
                .Where(marker => marker.Name == startName || marker.Name == endName)
                .Select(marker => (Marker: marker, Group: group)))
            .ToDictionary(item => item.Marker, item => item.Group);
        var ordered = ownerByMarker.Keys.OrderBy(marker => marker,
            XNode.DocumentOrderComparer).ToArray();
        var stack = new List<RevisionGroup>();
        foreach (var marker in ordered)
        {
            var owner = ownerByMarker[marker];
            if (marker.Name == startName)
            {
                stack.Add(owner);
                continue;
            }

            if (stack.Count > 0 && ReferenceEquals(stack[^1], owner))
            {
                stack.RemoveAt(stack.Count - 1);
                continue;
            }

            foreach (var group in stack.Append(owner).Distinct().Where(group =>
                         group.ResolutionStatus == RevisionResolutionStatus.Supported))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Ambiguous;
                group.Diagnostic = new RevisionDiagnostic(
                    "crossed_move_range_topology",
                    "Native move ranges with different names cross or close out of stack order.");
            }

            var index = stack.FindLastIndex(group => ReferenceEquals(group, owner));
            if (index >= 0)
                stack.RemoveAt(index);
        }
    }

    private static bool IsRevisionRangeStart(XElement element) =>
        element.Name == W.moveFromRangeStart || element.Name == W.moveToRangeStart
        || element.Name == W.customXmlInsRangeStart
        || element.Name == W.customXmlDelRangeStart
        || element.Name == W.customXmlMoveFromRangeStart
        || element.Name == W.customXmlMoveToRangeStart;

    internal static bool IsValidRevisionDate(string value)
    {
        if (!System.Text.RegularExpressions.Regex.IsMatch(
                value,
                @"^-?\d{4,}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant))
            return false;
        try
        {
            _ = System.Xml.XmlConvert.ToDateTime(
                value, System.Xml.XmlDateTimeSerializationMode.RoundtripKind);
            return true;
        }
        catch (FormatException)
        {
            return false;
        }
    }

    private static bool IsValidRevisionDateUtc(string value) =>
        value.EndsWith("Z", StringComparison.Ordinal)
        && IsValidRevisionDate(value);

    /// <summary>
    /// Pair each move range start of one side with its same-<c>w:id</c> end, in document order.
    /// The side is ambiguous when two of its ranges reuse a <c>w:id</c> or overlap: the spec settles
    /// text surrounded by several containers by "the last valid container", which a selective
    /// resolver cannot apply safely. A start with no end keeps a null <c>End</c>.
    /// </summary>
    private static (List<(XElement Start, XElement? End)> Ranges, bool Ambiguous) PairMoveRanges(
        IEnumerable<XElement> markers, XName startName, XName endName)
    {
        var sideMarkers = markers.Where(marker => marker.Name == startName || marker.Name == endName)
            .OrderBy(marker => marker, XNode.DocumentOrderComparer).ToArray();
        var ranges = sideMarkers.Where(marker => marker.Name == startName)
            .Select(start => (Start: start, End: sideMarkers.FirstOrDefault(end =>
                end.Name == endName && IsBefore(start, end)
                && string.Equals((string?)end.Attribute(W.id), (string?)start.Attribute(W.id),
                    StringComparison.Ordinal))))
            .ToList();
        bool reusedId = ranges.GroupBy(range => (string?)range.Start.Attribute(W.id),
            StringComparer.Ordinal).Any(byId => byId.Count() > 1);
        bool overlapping = ranges.Zip(ranges.Skip(1)).Any(pair =>
            pair.First.End is { } end && !IsBefore(end, pair.Second.Start));
        return (ranges, reusedId || overlapping);
    }

    private static bool EachInSomeRange(
        IReadOnlyList<(XElement Start, XElement? End)> ranges, IEnumerable<XElement> contents) =>
        contents.All(element => ranges.Any(range =>
            IsBefore(range.Start, element) && IsBefore(element, range.End!)));

    private static bool IsBefore(XElement left, XElement right) =>
        ReferenceEquals(left.Document, right.Document)
        && XNode.DocumentOrderComparer.Compare(left, right) < 0;

    private static bool IsValidPropsChange(XElement change)
    {
        var expectedProperty = change.Name == W.rPrChange ? W.rPr
            : change.Name == W.pPrChange ? W.pPr
            : change.Name == W.sectPrChange ? W.sectPr
            : change.Name == W.tblPrChange ? W.tblPr
            : change.Name == W.trPrChange ? W.trPr
            : change.Name == W.tcPrChange ? W.tcPr
            : change.Name == W.tblGridChange ? W.tblGrid
            : change.Name == W.tblPrExChange ? W.tblPrEx
            : null;
        return expectedProperty is not null
            && change.Parent?.Name == expectedProperty
            && change.Parent.Elements().Count(element =>
                PropsChangeNames.Contains(element.Name)) == 1
            && !change.Ancestors().Skip(1).Any(ancestor => PropsChangeNames.Contains(ancestor.Name))
            && !change.Descendants().Any(descendant =>
                PropsChangeNames.Contains(descendant.Name))
            // A paragraph or run change with no stored shell recorded an empty property set, as an
            // explicit empty shell does. Table and section changes need theirs: an empty baseline
            // there would un-merge cells and drop grids, page sizes and header rows on reject.
            && (change.Elements().Count() == 1
                || (!change.HasElements && (change.Name == W.pPrChange || change.Name == W.rPrChange)))
            && change.Elements().All(stored => stored.Name == expectedProperty);
    }

    /// <summary>
    /// Resolve the exact live extent a Word comment should bracket for a revision. Content
    /// revisions bracket their outer revision wrappers, which keeps the comment markers outside
    /// markup that accept/reject may unwrap or remove. Run-format revisions bracket the affected
    /// runs. A move targets its destination (the proposed location); rejecting it therefore
    /// collapses the range at that location while accepting it leaves the moved text selected.
    /// Structural/paragraph-mark revisions fall back to the affected paragraph as a point target.
    /// </summary>
    internal static RevisionCommentTarget? CommentTarget(RevisionGroup group)
    {
        var content = group.Units
            .Where(u => u.Kind == UnitKind.Content
                && (group.Type != TypeMove || u.Element.Name == W.moveTo))
            .Select(u => u.Element)
            .Where(e => !group.Units.Any(u => u.Kind == UnitKind.Content
                && u.Element != e && e.Ancestors().Contains(u.Element)
                && (group.Type != TypeMove || u.Element.Name == W.moveTo)))
            .ToList();
        if (content.Count > 0)
            return new RevisionCommentTarget { First = content[0], Last = content[^1] };

        var formatRuns = group.Units
            .Where(u => u.Kind == UnitKind.PropsChange && u.Element.Name == W.rPrChange)
            .Select(u => u.Element.Parent?.Parent)
            .Where(r => r is not null && r.Name == W.r)
            .Select(r => r!)
            .Distinct()
            .ToList();
        if (formatRuns.Count > 0)
            return new RevisionCommentTarget { First = formatRuns[0], Last = formatRuns[^1] };

        // Non-run property changes affect their containing paragraph as a whole.
        var propertyParagraphs = group.Units
            .Where(u => u.Kind == UnitKind.PropsChange)
            .Select(AffectedParagraph)
            .Where(p => p is not null)
            .Select(p => p!)
            .Distinct()
            .ToList();
        if (propertyParagraphs.Count > 0)
        {
            var firstInline = propertyParagraphs[0].Elements().FirstOrDefault(e => e.Name != W.pPr);
            var lastInline = propertyParagraphs[^1].Elements().LastOrDefault(e => e.Name != W.pPr);
            if (firstInline is not null && lastInline is not null)
                return new RevisionCommentTarget { First = firstInline, Last = lastInline };
            return new RevisionCommentTarget { PointParagraph = propertyParagraphs[0] };
        }

        // Paragraph/row marks have no textual extent. Anchor them as a point in the affected
        // paragraph; if resolution removes that paragraph, the existing merge path carries the
        // point into the surviving paragraph.
        var pointParagraph = group.Units
            .Select(AffectedParagraph)
            .FirstOrDefault(p => p is not null);
        return pointParagraph is null
            ? null
            : new RevisionCommentTarget { PointParagraph = pointParagraph };
    }

    private static XElement? AffectedParagraph(RevisionUnit unit)
    {
        if (unit.Paragraph is not null) return unit.Paragraph;
        if (unit.MarkedRow?.Descendants(W.p).FirstOrDefault() is { } rowParagraph)
            return rowParagraph;
        if (unit.Element.Ancestors(W.p).FirstOrDefault() is { } ancestorParagraph)
            return ancestorParagraph;

        // Table/cell property changes live above their text-bearing paragraphs. A comment
        // reference still needs a paragraph host, so use the first paragraph in that owner.
        var tableOwner = unit.Element.Ancestors()
            .FirstOrDefault(e => e.Name == W.tc || e.Name == W.tr || e.Name == W.tbl);
        if (tableOwner?.Descendants(W.p).FirstOrDefault() is { } tableParagraph)
            return tableParagraph;

        // A final body-level sectPr has no paragraph ancestor. Its nearest legal review anchor
        // is the preceding body paragraph (an in-paragraph section break was handled above).
        return unit.Element.Ancestors(W.body).FirstOrDefault()?.Elements(W.p).LastOrDefault();
    }

    private sealed class WalkCtx
    {
        public readonly List<(string? Id, string Name)> MoveFromStack = new();
        public readonly List<(string? Id, string Name)> MoveToStack = new();
        public readonly Dictionary<string, List<XElement>> RangeMarkers = new(StringComparer.Ordinal);

        public List<XElement> MarkersFor(string name)
        {
            if (!RangeMarkers.TryGetValue(name, out var list))
                RangeMarkers[name] = list = new List<XElement>();
            return list;
        }
    }

    private static void WalkChildren(IEnumerable<XElement> children, WalkCtx ctx,
        XElement? paragraph, XElement? markedRow, string? markedRowType, List<RevisionUnit> sink)
    {
        foreach (var child in children)
        {
            var n = child.Name;
            // Content-control envelope ranges are paired and validated in a dedicated
            // pass. Treating their starts as ordinary adjacent units loses the two-pair
            // topology that identifies the wrapper whose existence is revised.
            if (StructuredRangeNames.Contains(n))
                continue;
            if (n == W.moveFromRangeStart || n == W.moveToRangeStart)
            {
                var name = (string?)child.Attribute(W.name);
                if (name is not null)
                {
                    var stack = n == W.moveFromRangeStart ? ctx.MoveFromStack : ctx.MoveToStack;
                    stack.Add(((string?)child.Attribute(W.id), name));
                    ctx.MarkersFor(name).Add(child);
                }
                continue;
            }
            if (n == W.moveFromRangeEnd || n == W.moveToRangeEnd)
            {
                var stack = n == W.moveFromRangeEnd ? ctx.MoveFromStack : ctx.MoveToStack;
                var id = (string?)child.Attribute(W.id);
                int idx = stack.FindLastIndex(e => e.Id == id);
                if (idx >= 0)
                {
                    ctx.MarkersFor(stack[idx].Name).Add(child);
                    stack.RemoveAt(idx);
                }
                continue;
            }
            if (n == W.p) { WalkParagraph(child, ctx, markedRow, markedRowType, sink); continue; }
            if (n == W.tr) { WalkRow(child, ctx, sink); continue; }
            if ((n == W.cellIns || n == W.cellDel || n == W.cellMerge)
                && child.Parent?.Name == W.tcPr)
            {
                var cell = child.Ancestors(W.tc).FirstOrDefault();
                var table = child.Ancestors(W.tbl).FirstOrDefault();
                var family = n == W.cellIns ? RevisionFamily.CellInsert
                    : n == W.cellDel ? RevisionFamily.CellDelete
                    : RevisionFamily.CellMerge;
                sink.Add(new RevisionUnit
                {
                    Element = child,
                    Kind = UnitKind.CellMark,
                    Type = n == W.cellIns ? TypeInsert : n == W.cellDel ? TypeDelete : TypeStructure,
                    Family = family,
                    Author = AuthorOf(child),
                    Date = (string?)child.Attribute(W.date),
                    MarkedCell = cell,
                    MarkedRow = RowOf(cell),
                    Table = table,
                    Wid = WidOf(child),
                    NativeId = (string?)child.Attribute(W.id),
                });
                continue;
            }
            if (n == W.ins && child.Parent?.Name == W.numPr)
            {
                sink.Add(new RevisionUnit
                {
                    Element = child,
                    Kind = UnitKind.NumberingPropertiesInsert,
                    Type = TypeInsert,
                    Family = RevisionFamily.NumberingPropertiesInsert,
                    Author = AuthorOf(child),
                    Date = (string?)child.Attribute(W.date),
                    Paragraph = child.Ancestors(W.p).FirstOrDefault(),
                    Wid = WidOf(child),
                    NativeId = (string?)child.Attribute(W.id),
                });
                continue;
            }
            if (n == W.numberingChange)
            {
                sink.Add(new RevisionUnit
                {
                    Element = child,
                    Kind = UnitKind.NumberingChange,
                    Type = TypeFormat,
                    Family = RevisionFamily.NumberingChange,
                    Author = AuthorOf(child),
                    Date = (string?)child.Attribute(W.date),
                    Paragraph = child.Ancestors(W.p).FirstOrDefault(),
                    Wid = WidOf(child),
                    NativeId = (string?)child.Attribute(W.id),
                });
                continue;
            }
            if ((n == W.ins || n == W.del) && child.Parent?.Name == M.ctrlPr)
            {
                // The mark's payload is the control character's own w:rPr — never document
                // content — so it is not walked.
                foreach (var mark in MathControlMarks(child))
                    sink.Add(MakeMathControlUnit(mark, paragraph, markedRow, markedRowType));
                continue;
            }
            if ((n == W.ins || n == W.del || n == W.moveFrom || n == W.moveTo) && IsContentWrapper(child))
            {
                sink.Add(MakeUnit(child, UnitKind.Content, paragraph, markedRow, markedRowType, ctx));
                WalkChildren(child.Elements(), ctx, paragraph, markedRow, markedRowType, sink);
                continue;
            }
            if (PropsChangeNames.Contains(n))
            {
                sink.Add(MakePropsUnit(child, paragraph));
                continue;
            }
            // pPr/trPr are handled by WalkParagraph/WalkRow; everything else (runs,
            // hyperlinks, sdt, tbl, tc, rPr, tblPr, tblGrid, sectPr, …) recurses so
            // nested wrappers and *PrChange elements are found wherever they live.
            if ((n == W.pPr && paragraph is not null)
                || (n == W.trPr && markedRow is not null))
                continue;
            if (child.HasElements)
                WalkChildren(child.Elements(), ctx, paragraph, markedRow, markedRowType, sink);
        }
    }

    private static void WalkParagraph(XElement p, WalkCtx ctx,
        XElement? markedRow, string? markedRowType, List<RevisionUnit> sink)
    {
        var pPr = p.Element(W.pPr);
        if (pPr is not null)
        {
            foreach (var pc in pPr.Descendants().Where(d => PropsChangeNames.Contains(d.Name)))
                sink.Add(MakePropsUnit(pc, p));

            // pPr is otherwise handled specially so paragraph-mark revisions can be
            // emitted at the semantic pilcrow position. Inventory the numbering-only
            // families explicitly, while excluding archived *PrChange payloads.
            foreach (var numPr in pPr.DescendantsAndSelf(W.numPr)
                .Where(np => !np.Ancestors().Any(a => PropsChangeNames.Contains(a.Name))))
            {
                foreach (var marker in numPr.Elements(W.ins))
                {
                    sink.Add(new RevisionUnit
                    {
                        Element = marker,
                        Kind = UnitKind.NumberingPropertiesInsert,
                        Type = TypeInsert,
                        Family = RevisionFamily.NumberingPropertiesInsert,
                        Author = AuthorOf(marker),
                        Date = (string?)marker.Attribute(W.date),
                        Paragraph = p,
                        Table = p.Ancestors(W.tbl).FirstOrDefault(),
                        Wid = WidOf(marker),
                        NativeId = (string?)marker.Attribute(W.id),
                    });
                }
                foreach (var marker in numPr.Elements(W.numberingChange))
                {
                    sink.Add(new RevisionUnit
                    {
                        Element = marker,
                        Kind = UnitKind.NumberingChange,
                        Type = TypeFormat,
                        Family = RevisionFamily.NumberingChange,
                        Author = AuthorOf(marker),
                        Date = (string?)marker.Attribute(W.date),
                        Paragraph = p,
                        Table = p.Ancestors(W.tbl).FirstOrDefault(),
                        Wid = WidOf(marker),
                        NativeId = (string?)marker.Attribute(W.id),
                    });
                }
            }
        }

        WalkChildren(p.Elements().Where(e => e.Name != W.pPr), ctx, p, markedRow, markedRowType, sink);

        // The paragraph-mark revisions are emitted LAST: the pilcrow sits at the end of the
        // paragraph, which is what lets a fully inserted/deleted paragraph — runs plus
        // mark plus the next paragraph's runs — group into one revision. CT_ParaRPr admits
        // one mark of each kind, and Word does stack them: a pilcrow inserted by one author
        // and later deleted by another carries both, each its own revision.
        if (pPr?.Element(W.rPr) is { } markRPr)
            foreach (var mark in markRPr.Elements().Where(e => RevWrapperNames.Contains(e.Name)))
                sink.Add(MakeUnit(mark, UnitKind.ParaMark, p, markedRow, markedRowType, ctx));
    }

    private static void WalkRow(XElement tr, WalkCtx ctx, List<RevisionUnit> sink)
    {
        var trPr = tr.Element(W.trPr);
        string? rowType = null;
        if (trPr is not null)
        {
            foreach (var pc in trPr.Descendants().Where(d => PropsChangeNames.Contains(d.Name)))
                sink.Add(MakePropsUnit(pc, null));
            // An inserted row can subsequently be deleted. Both existence revisions
            // remain independently reviewable, just like stacked paragraph marks.
            foreach (var mark in trPr.Elements().Where(e => e.Name == W.ins || e.Name == W.del))
            {
                rowType = mark.Name == W.ins ? TypeInsert : TypeDelete;
                sink.Add(new RevisionUnit
                {
                    Element = mark,
                    Kind = UnitKind.RowMark,
                    Type = rowType,
                    Family = rowType == TypeInsert ? RevisionFamily.RowInsert : RevisionFamily.RowDelete,
                    Author = AuthorOf(mark),
                    Date = (string?)mark.Attribute(W.date),
                    MarkedRow = tr,
                    Table = tr.Ancestors(W.tbl).FirstOrDefault(),
                    Wid = WidOf(mark),
                    NativeId = (string?)mark.Attribute(W.id),
                });
            }
        }
        WalkChildren(tr.Elements().Where(e => e.Name != W.trPr), ctx,
            null, rowType is not null ? tr : null, rowType, sink);
    }

    /// <summary>A revision wrapper is CONTENT when its parent isn't a property container —
    /// <c>w:rPr</c> holds paragraph-mark revisions, <c>w:trPr</c> row marks,
    /// <c>w:numPr</c> numbering-property insertions, <c>m:ctrlPr</c> math control-character
    /// marks; each is inventoried by its own branch.</summary>
    private static bool IsContentWrapper(XElement el)
    {
        var pn = el.Parent?.Name;
        return pn != W.rPr && pn != W.trPr && pn != W.numPr && pn != M.ctrlPr;
    }

    /// <summary>
    /// A mark under <c>m:ctrlPr</c> revises the control character of the math object whose
    /// property set holds it — the fraction bar, radical sign, delimiters — which is how Word
    /// tracks the insertion or deletion of the object itself (the runs inside carry their own
    /// marks). The unit carries that object as its wrapper; a <c>m:ctrlPr</c> that is not the
    /// property set of a math object yields none and is reported as orphaned. Word resolves
    /// the object by this mark alone, whatever marks the text inside carries: carrying out a
    /// deletion removes unmarked text with the object, and keeping the object keeps it.
    /// </summary>
    private static RevisionUnit MakeMathControlUnit(
        XElement mark, XElement? paragraph, XElement? markedRow, string? markedRowType)
    {
        string type = mark.Name == W.ins ? TypeInsert : TypeDelete;
        return new RevisionUnit
        {
            Element = mark,
            Kind = UnitKind.MathControlMark,
            Type = type,
            Family = type == TypeInsert
                ? RevisionFamily.ContentInsert
                : RevisionFamily.ContentDelete,
            Author = AuthorOf(mark),
            Date = (string?)mark.Attribute(W.date),
            Paragraph = paragraph,
            MarkedRow = markedRowType == type ? markedRow : null,
            Table = mark.Ancestors(W.tbl).FirstOrDefault(),
            StructuredWrapper = MathObjectOf(mark),
            Wid = WidOf(mark),
            NativeId = (string?)mark.Attribute(W.id),
        };
    }

    /// <summary>
    /// The control-character revisions a mark directly under <c>m:ctrlPr</c> stands for: itself
    /// and, nested in it, the later deletion of the control character it inserted
    /// (<c>m:ctrlPr > w:ins > w:del</c>, CT_MathCtrlIns). Each is a revision of the same
    /// object, as in Word (issue #1189). The deletion comes first so that the insertion stays
    /// next to the object's inserted content, which is one revision with it.
    /// </summary>
    internal static IEnumerable<XElement> MathControlMarks(XElement mark) =>
        mark.Elements(W.del).Append(mark);

    /// <summary>The math object owning a <c>m:ctrlPr</c> mark: <c>m:ctrlPr</c> sits in the
    /// object's <c>m:*Pr</c> property set, never anywhere else in a conformant document.</summary>
    private static XElement? MathObjectOf(XElement mark)
    {
        var properties = mark.Ancestors(M.ctrlPr).FirstOrDefault()?.Parent;
        var owner = properties?.Parent;
        return properties is not null && owner is not null
            && properties.Name.Namespace == M.m
            && properties.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)
            && owner.Name.Namespace == M.m
            && owner.Name != M.oMath && owner.Name != M.oMathPara
            ? owner
            : null;
    }

    private static bool IsInlineContentUnit(RevisionUnit unit) =>
        unit.Kind is UnitKind.Content or UnitKind.MathControlMark;

    private static RevisionUnit MakeUnit(XElement el, UnitKind kind, XElement? paragraph,
        XElement? markedRow, string? markedRowType, WalkCtx ctx)
    {
        var n = el.Name;
        string type = n == W.ins ? TypeInsert : n == W.del ? TypeDelete : TypeMove;
        string? moveName = null;
        if (n == W.moveFrom && ctx.MoveFromStack.Count > 0) moveName = ctx.MoveFromStack[^1].Name;
        else if (n == W.moveTo && ctx.MoveToStack.Count > 0) moveName = ctx.MoveToStack[^1].Name;
        else if (kind == UnitKind.ParaMark && paragraph is not null &&
                 (n == W.moveFrom || n == W.moveTo))
        {
            // Whole-paragraph moves revise the paragraph mark in pPr/rPr. The named
            // range lives in the paragraph body and its stack has closed by the time
            // WalkParagraph emits this final pilcrow unit, so recover the name from
            // the sibling range start and keep the whole move one selectable revision.
            var startName = n == W.moveFrom ? W.moveFromRangeStart : W.moveToRangeStart;
            moveName = (string?)paragraph.Elements(startName).FirstOrDefault()?.Attribute(W.name);
        }
        return new RevisionUnit
        {
            Element = el,
            Kind = kind,
            Type = type,
            Family = kind == UnitKind.ParaMark
                ? RevisionFamily.ParagraphMark
                : type == TypeInsert ? RevisionFamily.ContentInsert
                : type == TypeDelete ? RevisionFamily.ContentDelete
                : RevisionFamily.Move,
            Author = AuthorOf(el),
            Date = (string?)el.Attribute(W.date),
            MoveName = moveName,
            Paragraph = paragraph,
            MarkedRow = markedRowType == type ? markedRow : null,
            Table = el.Ancestors(W.tbl).FirstOrDefault(),
            Wid = WidOf(el),
            NativeId = (string?)el.Attribute(W.id),
        };
    }

    private static RevisionUnit MakePropsUnit(XElement el, XElement? paragraph) =>
        new()
        {
            Element = el,
            Kind = UnitKind.PropsChange,
            Type = TypeFormat,
            Family = RevisionFamily.PropertiesChange,
            Author = AuthorOf(el),
            Date = (string?)el.Attribute(W.date),
            Paragraph = paragraph,
            MarkedCell = el.Ancestors(W.tc).FirstOrDefault(),
            MarkedRow = el.Ancestors(W.tr).FirstOrDefault(),
            Table = el.Ancestors(W.tbl).FirstOrDefault(),
            Wid = WidOf(el),
            NativeId = (string?)el.Attribute(W.id),
        };

    private static string AuthorOf(XElement el) => (string?)el.Attribute(W.author) ?? string.Empty;

    private static string? DateUtcOf(XElement element) =>
        (string?)element.Attribute(W16duDateUtc);

    private static long? WidOf(XElement el) =>
        TryParseCanonicalRevisionId((string?)el.Attribute(W.id), out var value) ? value : null;

    internal static bool HasCanonicalRevisionId(XElement element) =>
        TryParseCanonicalRevisionId((string?)element.Attribute(W.id), out _);

    private static bool TryParseCanonicalRevisionId(string? value, out long parsed)
    {
        if (!long.TryParse(value, System.Globalization.NumberStyles.AllowLeadingSign,
                System.Globalization.CultureInfo.InvariantCulture, out parsed))
            return false;
        return string.Equals(value, parsed.ToString(
            System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal);
    }

    // ─── Grouping ───────────────────────────────────────────────────────

    private static void BuildGroups(List<RevisionUnit> units, WalkCtx ctx, int partIndex,
        List<RevisionGroup> groups)
    {
        // A move exists only when both of its named sides are present: the name links source
        // content to destination content (ECMA-376 §17.13.5.24, §17.13.5.28). A move mark with
        // no range, or whose name has no partner side, is its plain part — a source a deletion,
        // a destination an insertion — the conversion files reported to be Word resaves show. Range
        // markers whose name then identifies no move are inert: their own entry removes them.
        var moves = units.Where(u => u.MoveName is not null)
            .GroupBy(u => u.MoveName!, StringComparer.Ordinal)
            .Where(name => name.Any(u => u.Element.Name == W.moveFrom)
                && name.Any(u => u.Element.Name == W.moveTo))
            .Select(name => name.Key).ToHashSet(StringComparer.Ordinal);
        foreach (var u in units.Where(u => (u.Element.Name == W.moveFrom || u.Element.Name == W.moveTo)
            && (u.MoveName is null || !moves.Contains(u.MoveName))))
        {
            u.Type = u.Element.Name == W.moveFrom ? TypeDelete : TypeInsert;
            if (u.Family == RevisionFamily.Move)
                u.Family = u.Type == TypeDelete ? RevisionFamily.ContentDelete : RevisionFamily.ContentInsert;
            u.MoveName = null;
        }
        foreach (var (name, markers) in ctx.RangeMarkers.Where(entry => !moves.Contains(entry.Key)))
        {
            var start = markers.First(IsRevisionRangeStart);
            var inert = new RevisionGroup
            {
                Type = TypeMove,
                Family = RevisionFamily.Move,
                Author = AuthorOf(start),
                Date = (string?)start.Attribute(W.date),
                DateUtc = DateUtcOf(start),
                PartIndex = partIndex,
                Inert = true,
                Diagnostic = new RevisionDiagnostic(
                    "inert_move_range",
                    $"Move range '{name}' has no content on one of its sides, so it names no move; "
                    + "resolving this entry removes only its range markers."),
            };
            inert.RangeMarkers.AddRange(markers);
            groups.Add(inert);
        }

        var moveGroups = new Dictionary<string, RevisionGroup>(StringComparer.Ordinal);
        var rowGroupByTr = new Dictionary<XElement, RevisionGroup>();
        var cellGroups = new List<RevisionGroup>();
        RevisionGroup? cur = null;
        RevisionGroup? lastRowGroup = null;

        foreach (var u in units)
        {
            if (u.MoveName is not null)
            {
                if (!moveGroups.TryGetValue(u.MoveName, out var mg))
                {
                    mg = new RevisionGroup
                    {
                        Type = TypeMove,
                        Family = RevisionFamily.Move,
                        Author = u.Author,
                        Date = u.Date,
                        DateUtc = DateUtcOf(u.Element),
                        PartIndex = partIndex,
                    };
                    if (ctx.RangeMarkers.TryGetValue(u.MoveName, out var markers))
                        mg.RangeMarkers.AddRange(markers);
                    moveGroups[u.MoveName] = mg;
                    groups.Add(mg);
                }
                mg.Units.Add(u);
                continue;
            }

            if (u.Kind == UnitKind.CellMark)
            {
                // One Word cell operation forms a connected row/column region. Timestamp alone
                // is insufficient: two distant edits can legitimately share it.
                var cellGroup = cellGroups.FirstOrDefault(group =>
                    group.Family == u.Family && group.Author == u.Author
                    && group.Date == u.Date && group.DateUtc == DateUtcOf(u.Element)
                    && ReferenceEquals(group.Units[0].Table, u.Table)
                    && group.Units.Any(existing => CellsStructurallyAdjacent(existing, u)));
                if (cellGroup is null)
                {
                    cellGroup = NewGroup(u, partIndex);
                    cellGroups.Add(cellGroup);
                    groups.Add(cellGroup);
                }
                else
                {
                    cellGroup.Units.Add(u);
                }
                cur = null;
                continue;
            }

            if (u.Kind == UnitKind.NumberingPropertiesInsert || u.Kind == UnitKind.NumberingChange)
            {
                groups.Add(NewGroup(u, partIndex));
                cur = null;
                continue;
            }

            if (u.Kind == UnitKind.RowMark)
            {
                if (lastRowGroup is not null && lastRowGroup.Type == u.Type && lastRowGroup.Author == u.Author
                    && lastRowGroup.Date == u.Date
                    && lastRowGroup.DateUtc == DateUtcOf(u.Element)
                    && lastRowGroup.Units[^1].MarkedRow is { } prevTr && u.MarkedRow is { } tr2
                    && prevTr.Parent == tr2.Parent && OnlyIgnorableBetween(prevTr, tr2))
                {
                    lastRowGroup.Units.Add(u);
                }
                else
                {
                    lastRowGroup = NewGroup(u, partIndex);
                    groups.Add(lastRowGroup);
                }
                rowGroupByTr[u.MarkedRow!] = lastRowGroup;
                cur = null;
                continue;
            }

            if ((IsInlineContentUnit(u) || u.Kind == UnitKind.ParaMark) && u.MarkedRow is not null
                && rowGroupByTr.TryGetValue(u.MarkedRow, out var hostRow) && hostRow.Type == u.Type
                && hostRow.Author == u.Author && hostRow.Date == u.Date
                && hostRow.DateUtc == DateUtcOf(u.Element))
            {
                hostRow.Units.Add(u);
                continue;
            }

            if (u.Kind == UnitKind.ParaMark && ClosingTableGroup(u, rowGroupByTr) is { } closedTable)
            {
                closedTable.Units.Add(u);
                cur = null;
                continue;
            }

            if (u.Kind == UnitKind.PropsChange)
            {
                if (cur is not null && cur.Type == TypeFormat && cur.Author == u.Author
                    && cur.Date == u.Date
                    && cur.DateUtc == DateUtcOf(u.Element)
                    && cur.Units[^1].Element.Name == W.rPrChange && u.Element.Name == W.rPrChange
                    && AdjacentFormatRuns(cur.Units[^1].Element, u.Element))
                {
                    cur.Units.Add(u);
                }
                else
                {
                    var change = NewGroup(u, partIndex);
                    groups.Add(change);
                    // A paragraph's own format change is stored between the mark before the paragraph and its
                    // text, but nothing in the text is between them: the mark's group goes on (Contiguous).
                    if (cur?.Units[^1].Kind != UnitKind.ParaMark || !IsParagraphFormatChange(u.Element))
                        cur = change;
                }
                continue;
            }

            // Content / paragraph-mark insert, delete, or unranged move — adjacency grouping.
            if (cur is not null && cur.Type == u.Type && cur.Author == u.Author
                && cur.Date == u.Date
                && cur.DateUtc == DateUtcOf(u.Element)
                && cur.Units[^1].Element.Name == u.Element.Name
                && Contiguous(cur.Units[^1], u))
            {
                cur.Units.Add(u);
            }
            else
            {
                cur = NewGroup(u, partIndex);
                groups.Add(cur);
            }
        }

        // The paragraph a tracked InsertTable puts between its table and the table before it
        // (issue #1649) comes ahead of the rows it belongs with, so it joins them only now.
        foreach (var lone in groups.Where(g => g.Units.Count == 1 && g.Units[0].Kind == UnitKind.ParaMark).ToList())
        {
            if ((ClosingTableGroup(lone.Units[0], rowGroupByTr, tableAfter: true)
                ?? MoveLeavingParagraph(lone.Units[0], moveGroups.Values)) is not { } owner) continue;
            owner.Units.Add(lone.Units[0]);
            groups.Remove(lone);
        }
    }

    /// <summary>The move that left <paramref name="mark"/>'s empty inserted paragraph in place of the
    /// paragraph it moves away, to keep two tables apart (issue #1861): right after its source and
    /// inserted by the same edit, which its stamp shows (<see cref="IsEditStamp"/>) whatever has changed
    /// around it since. A paragraph with a section break is a change of its own.</summary>
    private static RevisionGroup? MoveLeavingParagraph(RevisionUnit mark, IEnumerable<RevisionGroup> moves)
    {
        var paragraph = mark.Paragraph;
        if (paragraph is null || mark.Type != TypeInsert || paragraph.Elements().Any(e => !IsIgnorableBetween(e))
            || paragraph.Element(W.pPr)?.Element(W.sectPr) is not null || !IsEditStamp(mark.Date)
            || SiblingBlock(paragraph, forward: false) is not { } source)
            return null;
        return moves.FirstOrDefault(move => move.Author == mark.Author && move.Date == mark.Date
            && move.DateUtc == DateUtcOf(mark.Element)
            && move.Units.Any(u => u.Kind == UnitKind.ParaMark && u.Element.Name == W.moveFrom && u.Paragraph == source));
    }

    /// <summary>
    /// The row revision of the table that <paramref name="mark"/>'s empty paragraph closes (see
    /// <see cref="ClosesTable"/>), when that one revision inserts (or deletes) every row of the
    /// table and the mark is revised the same way by the same edit. Word and a tracked
    /// InsertTable insert that paragraph with the table (issue #1626); it exists only for the
    /// table, so it is part of the table's revision. A paragraph that ends a section is never
    /// absorbed: its section break is a change of its own. The paragraph belongs to the table
    /// before it, or with <paramref name="tableAfter"/> to the table it keeps apart from that one.
    /// </summary>
    private static RevisionGroup? ClosingTableGroup(
        RevisionUnit mark, Dictionary<XElement, RevisionGroup> rowGroupByTr, bool tableAfter = false)
    {
        var paragraph = mark.Paragraph;
        // Word's paragraph after a table is the table's while the table needs it; Docxodus's is the table's edit
        // by its stamp also where only resolving another change would leave the tables touching, but never
        // where no resolution would.
        if (paragraph is null || paragraph.Elements().Any(e => !IsIgnorableBetween(e))
            || paragraph.Element(W.pPr)?.Element(W.sectPr) is not null
            || !(ClosesTableBesideIt(paragraph) || (IsEditStamp(mark.Date) && DocxSession.TablesCanMeet(paragraph, mark.Date)))
            || SiblingBlock(paragraph, forward: tableAfter) is not { } table || table.Name != W.tbl)
            return null;
        var rows = WordprocessingMLUtil.TableRows(table).ToList();
        return rows.Count > 0 && rowGroupByTr.TryGetValue(rows[0], out var group)
            && rows.All(row => rowGroupByTr.TryGetValue(row, out var rowGroup) && ReferenceEquals(rowGroup, group))
            // The same type; or, where the same edit inserted it, the deleted rows a tracked table move left it after.
            && (group.Type == mark.Type || (!tableAfter && mark.Type == TypeInsert && group.Type == TypeDelete && IsEditStamp(mark.Date)))
            && group.Author == mark.Author && group.Date == mark.Date
            && group.DateUtc == DateUtcOf(mark.Element)
                ? group
                : null;
    }

    /// <summary>
    /// Whether <paramref name="paragraph"/> is the paragraph a table needs after it: a table comes
    /// before it, and only the end of the cell or body, the section properties or another table
    /// after it, looking past range markers and the edges of content controls and custom XML
    /// elements as a move does (<see cref="DocxSession.TablesMeet"/>). Without it the table would end
    /// a cell or the body, or touch the next table and be read as one table with it, so resolving a
    /// revision never removes it while the table stands.
    /// </summary>
    internal static bool ClosesTable(XElement paragraph) => DocxSession.TablesMeet(paragraph, accepted: null);

    /// <summary>Whether <paramref name="paragraph"/> closes the table right before it among its own siblings: a table, the
    /// section properties or nothing right after it. Grouping takes only this, not <see cref="ClosesTable"/>'s view into
    /// the next content control, as proof without an edit stamp that the table's edit made the paragraph.</summary>
    private static bool ClosesTableBesideIt(XElement paragraph)
    {
        // Past bookmark, comment and move range markers only: a permission range between blocks is no proof.
        static XElement? Beside(XElement element, bool forward)
        {
            var node = forward ? element.NextNode : element.PreviousNode;
            while (node is not null && (node is not XElement sibling || IsIgnorableBetween(sibling)))
                node = forward ? node.NextNode : node.PreviousNode;
            return node as XElement;
        }
        if (Beside(paragraph, forward: false)?.Name != W.tbl) return false;
        // The end of a content control is not the end of what holds it.
        XElement? next = null;
        for (XElement? e = paragraph; e is not null && next is null; e = BlockWrapperOf(e)) next = Beside(e, forward: true);
        return next is null || next.Name == W.sectPr || next.Name == W.tbl;
    }

    /// <summary>Whether <paramref name="date"/> is a tracked edit's own stamp: Docxodus dates every tracked edit to
    /// the tenth of a microsecond, one later than the last, so two marks with it came from the same edit. Word and
    /// most producers write whole seconds, which many changes can share.</summary>
    private static bool IsEditStamp(string? date) =>
        date is { Length: 28 } && date[19] == '.' && date[^1] == 'Z' && date.AsSpan(20, 7).IndexOfAnyExceptInRange('0', '9') < 0;

    /// <summary>The block content control or custom XML element <paramref name="block"/> is directly in, or null.</summary>
    internal static XElement? BlockWrapperOf(XElement block) =>
        block.Parent is { } parent && parent.Name == W.sdtContent ? parent.Parent
        : block.Parent?.Name == W.customXml ? block.Parent : null;

    /// <summary>The nearest sibling element before or after <paramref name="element"/> that is not
    /// a range marker (<see cref="IsIgnorableBetween"/>, and permission and custom XML revision ranges
    /// too), walking only as far as it has to.</summary>
    internal static XElement? SiblingBlock(XElement element, bool forward)
    {
        var node = forward ? element.NextNode : element.PreviousNode;
        while (node is not null && (node is not XElement sibling || IsIgnorableBetween(sibling) || DocxSession.IsBlockLevelMarker(sibling)))
            node = forward ? node.NextNode : node.PreviousNode;
        return node as XElement;
    }

    /// <summary>The row a cell belongs to. A cell may sit in content-control or custom-XML
    /// wrappers inside its row (<c>w:tr/w:sdt/w:sdtContent/w:tc</c>), so its parent is not always
    /// the row; every row-geometry question goes through this and <see cref="RowCells"/>.</summary>
    private static XElement? RowOf(XElement? cell) => cell?.Ancestors(W.tr).FirstOrDefault();

    private static IEnumerable<XElement> RowCells(XElement? row) =>
        row is null ? Enumerable.Empty<XElement>() : WordprocessingMLUtil.RowCells(row);

    private static bool CellsStructurallyAdjacent(RevisionUnit left, RevisionUnit right)
    {
        var leftCell = left.MarkedCell;
        var rightCell = right.MarkedCell;
        var leftRow = RowOf(leftCell);
        var rightRow = RowOf(rightCell);
        if (leftCell is null || rightCell is null || leftRow is null
            || rightRow is null || left.Table != right.Table)
            return false;

        int leftColumn = RowCells(leftRow).TakeWhile(cell => cell != leftCell).Count();
        int rightColumn = RowCells(rightRow).TakeWhile(cell => cell != rightCell).Count();
        if (leftRow == rightRow) return Math.Abs(leftColumn - rightColumn) == 1;
        return leftColumn == rightColumn
            && (OnlyIgnorableBetween(leftRow, rightRow)
                || OnlyIgnorableBetween(rightRow, leftRow));
    }

    private static RevisionGroup NewGroup(RevisionUnit u, int partIndex)
    {
        var g = new RevisionGroup
        {
            Type = u.Type,
            Family = u.Family,
            Author = u.Author,
            Date = u.Date,
            DateUtc = DateUtcOf(u.Element),
            PartIndex = partIndex,
        };
        g.Units.Add(u);
        return g;
    }

    /// <summary>
    /// Recognize the two-range topology Word uses to revise the existence of a structured
    /// wrapper: range A crosses the opening tag (starts before the wrapper, ends as the first
    /// thing inside its content), range B crosses the closing tag (starts as the last thing
    /// inside, ends after the wrapper). Insert/delete envelopes become their own entry; a move
    /// envelope joins the named move whose content marks live inside the wrapper, so source
    /// and destination wrappers resolve with the move. Anything else — an unpaired, duplicated,
    /// or misplaced marker — stays visible as a malformed/ambiguous entry that names the
    /// exact defect instead of being silently ignored.
    /// </summary>
    private static void AddStructuredRangeGroups(
        XElement root, int partIndex, List<RevisionGroup> groups)
    {
        var allMarkers = root.Descendants()
            .Where(e => StructuredRangeNames.Contains(e.Name))
            .ToList();
        // A range id used by more than one start or more than one end cannot pair reliably;
        // it must not be claimed by an envelope either, or the surplus marker would masquerade
        // as an unpaired one.
        var duplicateIds = allMarkers
            .GroupBy(m => (Family: RangeFamily(m.Name), Id: (string?)m.Attribute(W.id),
                Start: IsRangeStart(m)))
            .Where(g => g.Count() > 1)
            .Select(g => (g.Key.Family, g.Key.Id))
            .ToHashSet();
        var used = new HashSet<XElement>();
        var unownedMoveEnvelopes = new HashSet<XElement>();

        foreach (var wrapper in root.Descendants()
            .Where(e => e.Name == W.sdt || e.Name == W.customXml))
        {
            var content = WrapperContentContainer(wrapper);
            if (content is null) continue;

            var before = EnvelopeNeighbor(wrapper.ElementsBeforeSelf().Reverse());
            var after = EnvelopeNeighbor(wrapper.ElementsAfterSelf());
            var firstInside = EnvelopeNeighbor(content.Elements());
            var lastInside = EnvelopeNeighbor(content.Elements().Reverse());
            if (before is null || after is null || firstInside is null || lastInside is null)
                continue;
            if (!IsRangeStart(before) || !StructuredRangeNames.Contains(before.Name)) continue;

            var startName = before.Name;
            var endName = RangeEndName(startName);
            var family = RangeFamily(startName);
            var firstId = (string?)before.Attribute(W.id);
            var secondId = (string?)lastInside.Attribute(W.id);
            if (firstInside.Name != endName || lastInside.Name != startName || after.Name != endName
                || string.IsNullOrEmpty(firstId) || string.IsNullOrEmpty(secondId)
                || string.Equals(firstId, secondId, StringComparison.Ordinal)
                || (string?)firstInside.Attribute(W.id) != firstId
                || (string?)after.Attribute(W.id) != secondId
                || duplicateIds.Contains((family, firstId))
                || duplicateIds.Contains((family, secondId)))
            {
                continue;
            }

            // Both starts describe one wrapper revision and must carry a coherent stamp.
            var author = AuthorOf(before);
            var date = (string?)before.Attribute(W.date);
            var dateUtc = DateUtcOf(before);
            if (AuthorOf(lastInside) != author
                || (string?)lastInside.Attribute(W.date) != date
                || DateUtcOf(lastInside) != dateUtc)
                continue;

            var markers = new[] { before, firstInside, lastInside, after };
            var unit = new RevisionUnit
            {
                Element = before,
                Kind = UnitKind.StructuredRange,
                Type = family == RevisionFamily.ContentControlInsert ? TypeInsert
                    : family == RevisionFamily.ContentControlDelete ? TypeDelete
                    : TypeMove,
                Family = family,
                Author = author,
                Date = date,
                Paragraph = wrapper.AncestorsAndSelf(W.p).FirstOrDefault(),
                MarkedCell = wrapper.Ancestors(W.tc).FirstOrDefault(),
                MarkedRow = wrapper.Ancestors(W.tr).FirstOrDefault(),
                Table = wrapper.Ancestors(W.tbl).FirstOrDefault(),
                StructuredWrapper = wrapper,
                Wid = WidOf(before),
                NativeId = firstId,
            };

            if (family == RevisionFamily.Move)
            {
                // The wrapper belongs to whichever named move revises its content on this side.
                var side = startName == W.customXmlMoveFromRangeStart ? W.moveFrom : W.moveTo;
                var owner = groups.FirstOrDefault(g => g.PartIndex == partIndex
                    && g.Family == RevisionFamily.Move
                    && g.Units.Any(u => u.Element.Name == side
                        && u.Element.Ancestors().Contains(wrapper)));
                if (owner is null)
                {
                    unownedMoveEnvelopes.UnionWith(markers);
                    continue;
                }
                owner.Units.Add(unit);
                owner.RangeMarkers.AddRange(markers);
                used.UnionWith(markers);
                continue;
            }

            var group = NewGroup(unit, partIndex);
            group.RangeMarkers.AddRange(markers);
            groups.Add(group);
            used.UnionWith(markers);
        }

        foreach (var markerGroup in allMarkers.Where(m => !used.Contains(m))
            .GroupBy(m => (Family: RangeFamily(m.Name), Id: (string?)m.Attribute(W.id))))
        {
            var markers = markerGroup.ToList();
            var starts = markers.Where(IsRangeStart).ToList();
            var ends = markers.Where(m => !IsRangeStart(m)).ToList();
            var family = markerGroup.Key.Family;
            var exemplar = starts.FirstOrDefault() ?? markers[0];
            var unit = new RevisionUnit
            {
                Element = exemplar,
                Kind = UnitKind.StructuredRange,
                Type = family == RevisionFamily.ContentControlInsert ? TypeInsert
                    : family == RevisionFamily.ContentControlDelete ? TypeDelete
                    : TypeMove,
                Family = family,
                Author = AuthorOf(exemplar),
                Date = (string?)exemplar.Attribute(W.date),
                Paragraph = exemplar.Ancestors(W.p).FirstOrDefault(),
                MarkedCell = exemplar.Ancestors(W.tc).FirstOrDefault(),
                MarkedRow = exemplar.Ancestors(W.tr).FirstOrDefault(),
                Table = exemplar.Ancestors(W.tbl).FirstOrDefault(),
                Wid = WidOf(exemplar),
                NativeId = (string?)exemplar.Attribute(W.id),
            };
            var group = NewGroup(unit, partIndex);
            group.RangeMarkers.AddRange(markers);
            var label = PrefixedName(exemplar.Name)
                .Replace("RangeStart", "Range", StringComparison.Ordinal)
                .Replace("RangeEnd", "Range", StringComparison.Ordinal)
                + " w:id=" + (markerGroup.Key.Id ?? "(none)");
            if (starts.Count > 1 || ends.Count > 1)
            {
                group.ResolutionStatus = RevisionResolutionStatus.Ambiguous;
                group.Diagnostic = new RevisionDiagnostic(
                    "duplicate_range_id",
                    $"{label} has {starts.Count} start and {ends.Count} end markers in its owning part; a range id must pair exactly one of each.");
            }
            else if (starts.Count == 0 || ends.Count == 0)
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "unpaired_range_marker",
                    starts.Count == 0
                        ? $"{label} has a RangeEnd but no RangeStart in its owning part."
                        : $"{label} has a RangeStart but no RangeEnd in its owning part.");
            }
            else if (ReferenceEquals(EnvelopeNeighbor(starts[0].ElementsAfterSelf()), ends[0]))
            {
                // Nothing between the two markers but transparent boundaries: there is no wrapper
                // whose existence the pair could revise, so resolution only removes it.
                group.Inert = true;
                group.Diagnostic = new RevisionDiagnostic(
                    "empty_wrapper_range",
                    $"{label} encloses nothing, so it revises no wrapper; resolving it removes the marker pair and nothing else.");
            }
            else if (markers.All(unownedMoveEnvelopes.Contains))
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "orphan_custom_xml_move_range",
                    $"{label} envelopes a wrapper whose content carries no {(family == RevisionFamily.Move && exemplar.Name == W.customXmlMoveFromRangeStart ? "w:moveFrom" : "w:moveTo")} mark, so no named move owns it.");
            }
            else
            {
                group.ResolutionStatus = RevisionResolutionStatus.Malformed;
                group.Diagnostic = new RevisionDiagnostic(
                    "malformed_range_topology",
                    $"{label} is paired but is not one half of a complete two-range envelope around a w:sdt or w:customXml wrapper; the other half is missing, duplicated, or misplaced.");
            }
            groups.Add(group);
        }
    }

    private static RevisionFamily RangeFamily(XName name) =>
        name == W.customXmlInsRangeStart || name == W.customXmlInsRangeEnd
            ? RevisionFamily.ContentControlInsert
        : name == W.customXmlDelRangeStart || name == W.customXmlDelRangeEnd
            ? RevisionFamily.ContentControlDelete
        : RevisionFamily.Move;

    private static bool IsRangeStart(XElement marker) =>
        marker.Name.LocalName.EndsWith("RangeStart", StringComparison.Ordinal);

    private static XName RangeEndName(XName startName) =>
        startName.Namespace + startName.LocalName.Replace(
            "RangeStart", "RangeEnd", StringComparison.Ordinal);

    /// <summary>The element whose children are the wrapper's payload: <c>w:sdtContent</c> for
    /// a content control, the element itself for a <c>w:customXml</c> block or run (its
    /// <c>w:customXmlPr</c> child is properties, not payload).</summary>
    private static XElement? WrapperContentContainer(XElement wrapper) =>
        wrapper.Name == W.sdt ? wrapper.Element(W.sdtContent)
        : wrapper.Name == W.customXml ? wrapper
        : null;

    private static bool IsWrapperProperties(XElement element) => element.Name == W.customXmlPr;

    /// <summary>Elements that may sit between an envelope marker and the wrapper it revises
    /// without breaking the envelope: bookmark and comment boundaries (Word stamps the ones it
    /// pushed aside with <c>w:displacedByCustomXml</c>), proofing marks, permission boundaries,
    /// and the named move range markers Word places just inside a moved wrapper's envelope.</summary>
    private static bool IsEnvelopeTransparent(XElement element) =>
        (IgnorableBetween.Contains(element.Name) && element.Name != W.pPr)
        || element.Name == W.permStart || element.Name == W.permEnd;

    private static XElement? EnvelopeNeighbor(IEnumerable<XElement> candidates) =>
        candidates.FirstOrDefault(e => !IsEnvelopeTransparent(e) && !IsWrapperProperties(e));

    private static void AddUnsupportedGroups(XElement root, int partIndex, List<RevisionGroup> groups)
    {
        // Inventory every other recognized revision marker that the selective resolver did
        // not claim. This is deliberately a final pass: silently omitting a live family makes
        // accept-all report success while leaving tracked markup behind. Archived markers in
        // the old-value payload of a *PrChange are not live revisions and stay excluded.
        var represented = groups.Where(group => group.PartIndex == partIndex)
            .SelectMany(group => group.Units.Select(unit => unit.Element)
                .Concat(group.RangeMarkers))
            .ToHashSet();
        foreach (var marker in root.Descendants()
            .Where(IsRecognizedRevisionMarker)
            .Where(marker => !represented.Contains(marker))
            // w:delText/w:delInstrText are payload, not independent revisions, when
            // they sit beneath a deletion wrapper already claimed by the registry.
            // Orphan instances still need an explicit fail-closed entry.
            .Where(marker => !IsClaimedDeletionPayload(marker, represented))
            .Where(marker => !marker.Ancestors().Any(ancestor => PropsChangeNames.Contains(ancestor.Name)))
            // Markup nested under a claimed mark the walker deliberately did not enter (the
            // CT_MathCtrlIns payload) belongs to that entry, whose diagnostic already names it.
            .Where(marker => !marker.Ancestors().Any(represented.Contains)))
        {
            var type = marker.Name == W.ins ? TypeInsert
                : marker.Name == W.del || marker.Name == W.delText
                    || marker.Name == W.delInstrText ? TypeDelete
                : marker.Name == W.moveFrom || marker.Name == W.moveTo
                    || MoveRangeNames.Contains(marker.Name) ? TypeMove
                : PropsChangeNames.Contains(marker.Name) || marker.Name == W.numberingChange
                    ? TypeFormat
                : TypeStructure;
            var unit = new RevisionUnit
            {
                Element = marker,
                Kind = UnitKind.Unsupported,
                Type = type,
                Family = RevisionFamily.Unsupported,
                Author = AuthorOf(marker),
                Date = (string?)marker.Attribute(W.date),
                Paragraph = marker.Ancestors(W.p).FirstOrDefault(),
                MarkedCell = marker.Ancestors(W.tc).FirstOrDefault(),
                MarkedRow = marker.Ancestors(W.tr).FirstOrDefault(),
                Table = marker.Ancestors(W.tbl).FirstOrDefault(),
                Wid = WidOf(marker),
                NativeId = (string?)marker.Attribute(W.id),
            };
            var group = NewGroup(unit, partIndex);
            (group.ResolutionStatus, group.Diagnostic) = ClassifyUnclaimedMarker(marker);
            groups.Add(group);
            represented.Add(marker);
        }
    }

    /// <summary>
    /// A recognized marker the selective resolver did not claim is either a live family this
    /// resolver has no semantics for (<see cref="RevisionResolutionStatus.Unsupported"/>) or
    /// markup the schema never allows in that position
    /// (<see cref="RevisionResolutionStatus.Malformed"/>). The distinction matters to a
    /// caller: an unsupported family is a resolver gap, an illegal carrier is a producer bug
    /// whose legal spelling the diagnostic names. Both fail closed.
    /// </summary>
    private static (RevisionResolutionStatus Status, RevisionDiagnostic Diagnostic)
        ClassifyUnclaimedMarker(XElement marker)
    {
        var parent = marker.Parent?.Name;
        var name = PrefixedName(marker.Name);
        if (RevWrapperNames.Contains(marker.Name))
        {
            // CT_RPr — a run's, style's, or control's property set — carries no revision
            // marks; only CT_ParaRPr, the w:rPr under w:pPr, does. A revised run is wrapped
            // by the mark, never annotated by it.
            if (parent == W.rPr && marker.Parent!.Parent?.Name != W.pPr)
                return (RevisionResolutionStatus.Malformed, new RevisionDiagnostic(
                    "invalid_revision_carrier",
                    $"{name} is not a legal child of a run's w:rPr; a revised run is wrapped by {name} outside the w:r."));

            // CT_NumPr admits w:ins and w:numberingChange only. Removed numbering is
            // archived by w:pPrChange, so a deletion or move mark here has no defined meaning.
            if (parent == W.numPr && marker.Name != W.ins)
                return (RevisionResolutionStatus.Malformed, new RevisionDiagnostic(
                    "invalid_revision_carrier",
                    $"{name} is not a legal child of w:numPr; removed numbering is archived in w:pPrChange."));
        }

        return (RevisionResolutionStatus.Unsupported, new RevisionDiagnostic(
            "unsupported_revision_family",
            $"{name} is recognized tracked-change markup but cannot be selectively resolved."));
    }

    internal static string PrefixedName(XName name) =>
        name.Namespace == W.w ? "w:" + name.LocalName
        : name.Namespace == M.m ? "m:" + name.LocalName
        : name.Namespace == W14.w14 ? "w14:" + name.LocalName
        : name.ToString();

    /// <summary>True for every live tracked-change carrier the native revision registry
    /// inventories, including malformed/orphan payload markers. Structural clone operations
    /// use this shared vocabulary so copied markup cannot manufacture duplicate live ids.</summary>
    internal static bool IsRecognizedRevisionMarker(XElement element)
    {
        var name = element.Name;
        return RevWrapperNames.Contains(name)
            || MoveRangeNames.Contains(name)
            || StructuredRangeNames.Contains(name)
            || UnsupportedConflictNames.Contains(name)
            || PropsChangeNames.Contains(name)
            || name == W.cellIns || name == W.cellDel || name == W.cellMerge
            || name == W.numberingChange || name == W.delText || name == W.delInstrText;
    }

    /// <summary>
    /// Count physical live carriers before registry allocation. Deletion payload text counts only
    /// when orphaned; inside a claimed wrapper it is data, not a second revision operation.
    /// </summary>
    internal static bool IsNativeRevisionCarrierForInventory(XElement element) =>
        RevisionIdBearingNames.Contains(element.Name)
        || UnsupportedConflictNames.Contains(element.Name)
        || ((element.Name == W.delText || element.Name == W.delInstrText)
            && !element.Ancestors().Any(ancestor =>
                ancestor.Name == W.del || ancestor.Name == W.moveFrom));

    private static bool IsClaimedDeletionPayload(
        XElement marker, IReadOnlySet<XElement> represented) =>
        (marker.Name == W.delText || marker.Name == W.delInstrText)
        && (marker.Ancestors(W.del).Any(represented.Contains)
            || marker.Ancestors(W.moveFrom).Any(represented.Contains));

    /// <summary>Whether the properties a <c>*PrChange</c> sits in differ from its stored baseline
    /// only in <paramref name="names"/>.</summary>
    private static bool ChangesOnly(XElement change, params XName[] names)
    {
        XElement Rest(XElement? properties)
        {
            var rest = new XElement(change.Name, properties?.Elements()
                .Where(child => !names.Contains(child.Name) && !PropsChangeNames.Contains(child.Name)));
            foreach (var element in rest.DescendantsAndSelf())
                element.Attributes().Where(a => a.Name.Namespace == PtOpenXml.pt).Remove();
            return rest;
        }
        var live = change.Parent;
        return live is not null && XNode.DeepEquals(Rest(live), Rest(change.Element(live.Name)));
    }

    private static bool ColumnWidthCellsAccountForGridChange(
        XElement table, HashSet<XElement> changedCells, XElement gridChange)
    {
        var cells = table.Elements(W.tr).SelectMany(TableGridModel.RowGrid).ToList();
        if (cells.Count == 0 || changedCells.Count == 0) return false;
        if (cells.All(cell => changedCells.Contains(cell.Tc))) return true;

        static int? Width(XElement column) =>
            int.TryParse((string?)column.Attribute(W._w), out var width) && width >= 0 ? width : null;
        var oldWidths = gridChange.Element(W.tblGrid)?.Elements(W.gridCol).Select(Width).ToArray();
        var widths = table.Element(W.tblGrid)?.Elements(W.gridCol).Select(Width).ToArray();
        if (oldWidths is null || widths is null || oldWidths.Length != widths.Length
            || widths.Any(width => width is null) || oldWidths.Any(width => width is null)
            || oldWidths.SequenceEqual(widths))
            return false;

        // Cells without a property revision must span the same total width in both grids.
        // Otherwise a different stamp's cell edit would be missing from this operation.
        return cells.Where(cell => !changedCells.Contains(cell.Tc)).All(cell =>
            cell.Start >= 0 && cell.End >= cell.Start && cell.End <= widths.Length
            && oldWidths.Skip(cell.Start).Take(cell.Span).Sum(width => (long)width!.Value)
                == widths.Skip(cell.Start).Take(cell.Span).Sum(width => (long)width!.Value));
    }

    /// <summary>
    /// Coalesce only property revisions that have a concrete table-operation topology. This
    /// preserves one-operation/one-entry semantics for row shading and column-width edits without
    /// folding unrelated run or paragraph formatting merely because Word reused a timestamp.
    /// </summary>
    private static void CoalesceTablePropertyGroups(List<RevisionGroup> groups, int partIndex)
    {
        var propertyGroups = groups.Where(group => group.PartIndex == partIndex
                && group.Family == RevisionFamily.PropertiesChange
                && group.Units.Count > 0
                && group.Units.All(unit => unit.Kind == UnitKind.PropsChange)
                && group.Units[0].Table is not null)
            .ToList();

        foreach (var byStamp in propertyGroups.GroupBy(group => new
        {
            Table = group.Units[0].Table,
            group.Author,
            group.Date,
            group.DateUtc,
        }))
        {
            var remaining = byStamp.Where(groups.Contains).ToList();
            // A schema-valid grid change has no stamp. Consider the table's single bare grid
            // only for the complete column-width topology below; unrelated property edits must
            // never acquire it just because they sit in the same table.
            var bareGrids = propertyGroups.Where(group => groups.Contains(group)
                && ReferenceEquals(group.Units[0].Table, byStamp.Key.Table)
                && string.IsNullOrEmpty(group.Author) && group.Date is null && group.DateUtc is null
                && group.Units.All(unit => unit.Element.Name == W.tblGridChange)).ToList();
            var widthGroups = bareGrids.Count == 1 ? remaining.Union(bareGrids).ToList() : remaining;
            var tableLevel = widthGroups.Where(group => group.Units.All(unit =>
                    unit.Element.Name == W.tblGridChange
                    || unit.Element.Name == W.tblPrChange
                    || unit.Element.Name == W.tblPrExChange))
                .ToList();
            var changedCells = remaining.SelectMany(group => group.Units)
                .Where(unit => unit.Element.Name == W.tcPrChange)
                .Select(unit => unit.MarkedCell)
                .Where(cell => cell is not null)
                .Select(cell => cell!)
                .ToHashSet();
            // A column-width edit changes the grid and the affected cells' widths and nothing else
            // of the cells; the table's own properties change only when its total width or layout did,
            // so they may be absent. Anything more under the same stamp (Word dates have minute
            // resolution) is a separate edit, such as shading the whole table.
            var stampUnits = widthGroups.SelectMany(group => group.Units).ToList();
            var gridChanges = tableLevel.SelectMany(group => group.Units)
                .Where(unit => unit.Element.Name == W.tblGridChange).ToList();
            bool completeColumnWidthTopology = gridChanges.Count == 1
                && ColumnWidthCellsAccountForGridChange(byStamp.Key.Table!, changedCells, gridChanges[0].Element)
                && stampUnits.Where(unit => unit.Element.Name == W.tcPrChange)
                    .All(unit => ChangesOnly(unit.Element, W.tcW))
                && stampUnits.Where(unit => unit.Element.Name == W.tblPrChange)
                    .All(unit => ChangesOnly(unit.Element, W.tblW, W.tblLayout));
            if (completeColumnWidthTopology)
            {
                var structural = widthGroups.Where(group => group.Units.All(unit =>
                        unit.Element.Name == W.tblGridChange
                        || unit.Element.Name == W.tblPrChange
                        || unit.Element.Name == W.tblPrExChange
                        || unit.Element.Name == W.tcPrChange))
                    .ToList();
                MergeGroups(structural, groups);
                remaining = remaining.Except(structural).ToList();
            }

            foreach (var sameKind in remaining.GroupBy(group => group.Units[0].Element.Name))
            {
                var candidates = sameKind.Where(group =>
                        group.Units.All(unit => unit.MarkedCell is not null))
                    .ToList();
                while (candidates.Count > 0)
                {
                    var component = new List<RevisionGroup> { candidates[0] };
                    candidates.RemoveAt(0);
                    bool changed;
                    do
                    {
                        changed = false;
                        for (int index = candidates.Count - 1; index >= 0; index--)
                        {
                            if (!component.SelectMany(group => group.Units).Any(left =>
                                    candidates[index].Units.Any(right =>
                                        CellsStructurallyAdjacent(left, right))))
                                continue;
                            component.Add(candidates[index]);
                            candidates.RemoveAt(index);
                            changed = true;
                        }
                    }
                    while (changed);
                    MergeGroups(component, groups);
                }
            }
        }
    }

    private static void MergeGroups(
        IReadOnlyList<RevisionGroup> source, List<RevisionGroup> allGroups)
    {
        if (source.Count < 2) return;
        var target = source[0];
        foreach (var group in source.Skip(1))
        {
            target.Units.AddRange(group.Units);
            target.RangeMarkers.AddRange(group.RangeMarkers);
            allGroups.Remove(group);
        }
    }

    /// <summary>A one-column insertion can cross rows that grow an omission or a merged cell
    /// instead of gaining a physical cell. Join those separated cell marks only when every row
    /// and the saved grid describe that same column insertion.</summary>
    private static RevisionGroup? CoalesceInsertedColumnGroups(
        List<RevisionGroup> groups, IReadOnlyList<RevisionGroup> tableGroups, XElement table, int partIndex)
    {
        var grids = groups.Where(group => group.PartIndex == partIndex
            && group.Units.Count == 1 && group.Units[0].Element.Name == W.tblGridChange
            && ReferenceEquals(group.Units[0].Table, table)
            && string.IsNullOrEmpty(group.Author) && group.Date is null && group.DateUtc is null).ToList();
        if (grids.Count != 1) return null;
        var gridGroup = grids[0];
        var gridChange = gridGroup.Units[0].Element;
        var columns = table.Element(W.tblGrid)?.Elements(W.gridCol).ToList();
        var oldColumns = gridChange.Element(W.tblGrid)?.Elements(W.gridCol).ToList();
        if (columns is null || oldColumns is null || columns.Count != oldColumns.Count + 1) return null;
        static XElement Value(XElement element) => new(element.Name,
            element.Attributes().Where(attribute => attribute.Name.Namespace != PtOpenXml.pt));
        static int Property(XElement? properties, XName name, int fallback = 0) =>
            (int?)properties?.Element(name)?.Attribute(W.val) ?? fallback;

        var plans = new List<List<RevisionGroup>>();
        foreach (var byStamp in tableGroups.Where(group => group.Family == RevisionFamily.CellInsert)
            .GroupBy(group => new { group.Author, group.Date, group.DateUtc }))
        {
            var cluster = byStamp.ToList();
            var inserted = cluster.SelectMany(group => group.Units).Where(unit => unit.Kind == UnitKind.CellMark)
                .Select(unit => unit.MarkedCell).Where(cell => cell is not null).Select(cell => cell!).ToHashSet();
            var shapes = WordprocessingMLUtil.TableRows(table).SelectMany(TableGridModel.RowGrid)
                .Where(cell => inserted.Contains(cell.Tc)).ToList();
            if (shapes.Count != inserted.Count || shapes.Count == 0 || shapes.Any(cell => cell.Span != 1)) continue;
            int column = shapes[0].Start;
            if (column < 0 || column >= columns.Count || shapes.Any(cell => cell.Start != column)
                || !columns.Where((_, index) => index != column).Select(Value)
                    .Zip(oldColumns.Select(Value), XNode.DeepEquals).All(equal => equal))
                continue;

            var changes = new HashSet<XElement> { gridChange };
            bool covered = true;
            foreach (var row in WordprocessingMLUtil.TableRows(table))
            {
                var cells = TableGridModel.RowGrid(row);
                int before = TableGridModel.GridBefore(row), after = TableGridModel.GridAfter(row);
                if (cells.Count == 0 || cells[^1].End + after != columns.Count) { covered = false; break; }
                XName? omission = column < before ? W.gridBefore : column >= cells[^1].End ? W.gridAfter : null;
                if (omission is not null)
                {
                    var properties = row.Element(W.trPr);
                    var change = properties?.Element(W.trPrChange);
                    if (change is null || !ChangesOnly(change, omission)
                        || Property(properties, omission) != Property(change.Element(W.trPr), omission) + 1)
                    { covered = false; break; }
                    changes.Add(change);
                    continue;
                }
                var cell = TableGridModel.CellCovering(cells, column)!.Value;
                if (inserted.Contains(cell.Tc)) continue;
                var cellProperties = cell.Tc.Element(W.tcPr);
                var cellChange = cellProperties?.Element(W.tcPrChange);
                var previous = cellChange?.Element(W.tcPr);
                if (cellChange is null || cell.Span != Math.Max(1, Property(previous, W.gridSpan, 1)) + 1
                    || !ChangesOnly(cellChange, W.gridSpan, W.tcW))
                { covered = false; break; }
                var width = cellProperties?.Element(W.tcW);
                var oldWidth = previous?.Element(W.tcW);
                bool widthMatches = (string?)oldWidth?.Attribute(W.type) == "dxa"
                    ? (string?)width?.Attribute(W.type) == "dxa"
                        && (long?)width?.Attribute(W._w) == Math.Max(0L,
                            ((long?)oldWidth.Attribute(W._w) ?? 0) + ((long?)columns[column].Attribute(W._w) ?? 0))
                    : width is null ? oldWidth is null : oldWidth is not null && XNode.DeepEquals(Value(width), Value(oldWidth));
                if (!widthMatches) { covered = false; break; }
                changes.Add(cellChange);
            }
            if (!covered) continue;
            var propertiesToJoin = groups.Where(group => group.PartIndex == partIndex
                && group.Units.Count > 0 && group.Units.All(unit => changes.Contains(unit.Element))
                && (ReferenceEquals(group, gridGroup)
                    || (group.Author == byStamp.Key.Author && group.Date == byStamp.Key.Date
                        && group.DateUtc == byStamp.Key.DateUtc))).ToList();
            if (!changes.SetEquals(propertiesToJoin.SelectMany(group => group.Units).Select(unit => unit.Element))) continue;
            plans.Add(cluster.Concat(propertiesToJoin).ToList());
        }
        // A bare grid has no author or time. Geometry must identify one complete operation,
        // never whichever of several plausible columns happened to be enumerated first.
        if (plans.Count != 1) return null;
        MergeGroups(plans[0], groups);
        return plans[0][0];
    }

    /// <summary>
    /// Word records one cell-structure action as live cell marks plus associated table,
    /// cell, paragraph-property, and content revisions. Fold that coherent stamp into
    /// one atomic registry entry. Archived markers inside *PrChange payloads were never
    /// walked, so they cannot be mistaken for live operations.
    /// </summary>
    private static void CoalesceTableStructureGroups(List<RevisionGroup> groups, int partIndex)
    {
        var cellGroups = groups.Where(g => g.PartIndex == partIndex
            && (g.Family == RevisionFamily.CellInsert
                || g.Family == RevisionFamily.CellDelete
                || g.Family == RevisionFamily.CellMerge))
            .ToList();

        foreach (var byTable in cellGroups.GroupBy(g => g.Units[0].Table))
        {
            if (byTable.Key is null) continue;
            var insertedColumn = CoalesceInsertedColumnGroups(groups, byTable.ToList(), byTable.Key, partIndex);
            var tableCellGroups = byTable.Where(groups.Contains).ToList();
            var markedCells = tableCellGroups.SelectMany(group => group.Units)
                .Select(unit => unit.MarkedCell)
                .Where(cell => cell is not null)
                .Select(cell => cell!)
                .ToHashSet();
            var candidates = groups.Where(g => g.PartIndex == partIndex
                && !tableCellGroups.Contains(g)
                && g.Units.Count > 0
                && g.Units.All(u => ReferenceEquals(u.Table, byTable.Key))
                && g.Units.All(unit => unit.Element.Name == W.tblGridChange
                    || unit.Element.Name == W.tblPrChange
                    || unit.Element.Name == W.tblPrExChange
                    || unit.Element.Name == W.tcPrChange
                    || unit.Element.AncestorsAndSelf(W.tc).Any(markedCells.Contains)))
                .ToList();

            foreach (var candidate in candidates)
            {
                var candidateCells = candidate.Units
                    .SelectMany(unit => unit.Element.AncestorsAndSelf(W.tc))
                    .ToHashSet();
                var matches = tableCellGroups.Where(c =>
                    c.Author == candidate.Author && c.Date == candidate.Date
                    && c.DateUtc == candidate.DateUtc
                    // The proven column already owns every geometry property it needs. Other
                    // property revisions remain separate even if they share its stamp.
                    && (!ReferenceEquals(c, insertedColumn) || candidate.Units.All(unit => unit.Kind != UnitKind.PropsChange))
                    && (candidate.Units.All(unit => unit.Element.Name == W.tblGridChange)
                        || candidate.Units.All(unit => unit.Element.Name == W.tblPrChange
                            || unit.Element.Name == W.tblPrExChange)
                        || (candidateCells.Count > 0 && c.Units.Any(unit =>
                            unit.MarkedCell is not null
                            && candidateCells.Contains(unit.MarkedCell))))).ToList();
                if (matches.Count == 0 && candidate.Units.All(u => u.Element.Name == W.tblGridChange)
                    && string.IsNullOrEmpty(candidate.Author) && candidate.Date is null
                    && candidate.DateUtc is null)
                {
                    matches = tableCellGroups;
                }

                if (matches.Count == 1)
                {
                    matches[0].Units.AddRange(candidate.Units);
                    matches[0].RangeMarkers.AddRange(candidate.RangeMarkers);
                    groups.Remove(candidate);
                }
                else if (matches.Count > 1)
                {
                    candidate.ResolutionStatus = RevisionResolutionStatus.Ambiguous;
                    candidate.Diagnostic = new RevisionDiagnostic(
                        "ambiguous_table_structure_cluster",
                        "An unattributed table property revision matches multiple live cell operations.");
                    foreach (var match in matches)
                    {
                        match.ResolutionStatus = RevisionResolutionStatus.Ambiguous;
                        match.Diagnostic = candidate.Diagnostic;
                    }
                }
            }
        }
    }

    private static void AbsorbTrackedStructuredPayload(List<RevisionGroup> groups, int partIndex)
    {
        foreach (var structured in groups.Where(g => g.PartIndex == partIndex
            && (g.Family == RevisionFamily.ContentControlInsert
                || g.Family == RevisionFamily.ContentControlDelete)
            && g.ResolutionStatus == RevisionResolutionStatus.Supported).ToList())
        {
            var wrapper = structured.Units[0].StructuredWrapper;
            if (wrapper is null) continue;
            var candidates = groups.Where(g => g != structured && g.PartIndex == partIndex
                && g.Type == structured.Type && g.Author == structured.Author
                && g.Date == structured.Date && g.DateUtc == structured.DateUtc
                && g.Units.Count > 0
                && g.Units.All(u => u.Element.AncestorsAndSelf().Contains(wrapper)))
                .ToList();
            foreach (var candidate in candidates)
            {
                structured.Units.AddRange(candidate.Units);
                structured.RangeMarkers.AddRange(candidate.RangeMarkers);
                groups.Remove(candidate);
            }
        }
    }

    private static bool AdjacentFormatRuns(XElement prevChange, XElement curChange)
    {
        var runA = prevChange.Parent?.Parent;
        var runB = curChange.Parent?.Parent;
        return runA is not null && runB is not null
            && runA.Name == W.r && runB.Name == W.r
            && runA.Parent == runB.Parent && OnlyIgnorableBetween(runA, runB);
    }

    /// <summary>A paragraph's <c>w:pPrChange</c>, or the <c>w:rPrChange</c> of its mark.</summary>
    private static bool IsParagraphFormatChange(XElement change) =>
        change.Name == W.pPrChange || change.Name == W.rPrChange && change.Parent?.Parent?.Name == W.pPr;

    private static bool Contiguous(RevisionUnit prev, RevisionUnit cur)
    {
        if (IsInlineContentUnit(prev) && IsInlineContentUnit(cur))
        {
            if (prev.Paragraph is null || cur.Paragraph is null)
                return prev.Element.Parent == cur.Element.Parent
                    && OnlyIgnorableBetween(prev.Element, cur.Element);
            if (prev.Paragraph != cur.Paragraph) return false;
            var a = TopLevelWithin(cur.Paragraph, prev.Element);
            var b = TopLevelWithin(cur.Paragraph, cur.Element);
            if (a is null || b is null) return false;
            if (a == b) return true; // both nested inside the same container (e.g. one hyperlink)
            return OnlyIgnorableBetween(a, b);
        }
        if (IsInlineContentUnit(prev) && cur.Kind == UnitKind.ParaMark)
        {
            if (prev.Paragraph != cur.Paragraph || cur.Paragraph is null) return false;
            var a = TopLevelWithin(cur.Paragraph, prev.Element);
            return a is not null && a.ElementsAfterSelf().All(IsIgnorableBetween);
        }
        if (prev.Kind == UnitKind.ParaMark && IsInlineContentUnit(cur))
        {
            if (prev.Paragraph is null || cur.Paragraph is null) return false;
            if (!IsNextParagraph(prev.Paragraph, cur.Paragraph)) return false;
            var b = TopLevelWithin(cur.Paragraph, cur.Element);
            return b is not null && b.ElementsBeforeSelf().All(IsIgnorableBetween);
        }
        if (prev.Kind == UnitKind.ParaMark && cur.Kind == UnitKind.ParaMark)
        {
            if (prev.Paragraph is null || cur.Paragraph is null) return false;
            if (!IsNextParagraph(prev.Paragraph, cur.Paragraph)) return false;
            // An empty paragraph whose only substance is its (revised) mark.
            return cur.Paragraph.Elements().All(IsIgnorableBetween);
        }
        return false;
    }

    private static XElement? TopLevelWithin(XElement container, XElement el) =>
        el.AncestorsAndSelf().FirstOrDefault(x => x.Parent == container);

    private static bool IsNextParagraph(XElement p, XElement q)
    {
        foreach (var e in p.ElementsAfterSelf())
        {
            if (e == q) return true;
            if (!IsIgnorableBetween(e)) return false;
        }
        return false;
    }

    private static bool OnlyIgnorableBetween(XElement a, XElement b)
    {
        foreach (var e in a.ElementsAfterSelf())
        {
            if (e == b) return true;
            if (!IsIgnorableBetween(e)) return false;
        }
        return false;
    }

    internal static bool IsIgnorableBetween(XElement element) =>
        IgnorableBetween.Contains(element.Name)
        || (element.Name == W.r && element.Descendants(W.commentReference).Any()
            && !element.Descendants(W.t).Any() && !element.Descendants(W.delText).Any());

    private static void AssignIds(List<RevisionGroup> groups)
    {
        groups.Sort((a, b) =>
        {
            int part = a.PartIndex.CompareTo(b.PartIndex);
            if (part != 0) return part;
            var ae = a.Units.FirstOrDefault()?.Element ?? a.RangeMarkers.FirstOrDefault();
            var be = b.Units.FirstOrDefault()?.Element ?? b.RangeMarkers.FirstOrDefault();
            if (ae is null || be is null) return ae is null ? (be is null ? 0 : 1) : -1;
            return XNode.DocumentOrderComparer.Compare(ae, be);
        });

        var identityMaterial = groups.ToDictionary(g => g, g =>
        {
            var constituents = ConstituentKeys(g);
            return g.PartUri + "\n" + g.Family + "\n" + string.Join("\n", constituents);
        });

        foreach (var candidate in groups.GroupBy(g => StableId(identityMaterial[g])))
        {
            if (candidate.Count() == 1)
            {
                candidate.First().Id = candidate.Key;
                continue;
            }

            // Invalid documents can reuse one native id for independent live operations.
            // They remain fail-closed/ambiguous, but list ids must still be unique so a
            // transport cannot silently overwrite one entry in an id-keyed map. The
            // collision ordinal is stable under resolution of unrelated revisions.
            int ordinal = 0;
            foreach (var group in candidate)
                group.Id = StableId(identityMaterial[group] + "\ncollision:" + ordinal++);
        }
    }

    private static string StableId(string material)
    {
        var digest = SHA256.HashData(Encoding.UTF8.GetBytes(material));
        // Opaque, part-qualified, deterministic identity. Twenty hex characters
        // provide 80 bits while keeping transport payloads compact.
        return "rev2-" + Convert.ToHexStringLower(digest.AsSpan(0, 10));
    }

    internal static IReadOnlyList<string> ConstituentIds(RevisionGroup group) =>
        group.Units.Select(u => u.NativeId)
            .Concat(group.RangeMarkers.Select(m => (string?)m.Attribute(W.id)))
            .Where(id => !string.IsNullOrEmpty(id))
            .Select(id => id!)
            .Distinct(StringComparer.Ordinal)
            .OrderBy(id => long.TryParse(id, out var n) ? n : long.MaxValue)
            .ThenBy(id => id, StringComparer.Ordinal)
            .ToList();

    internal static string? LegacyId(RevisionGroup group)
    {
        var ids = ConstituentIds(group);
        var numeric = ids.Select(id => long.TryParse(id, out var value) ? value : (long?)null)
            .Where(value => value.HasValue)
            .Select(value => value!.Value)
            .DefaultIfEmpty()
            .Min();
        return ids.Any(id => long.TryParse(id, out _))
            ? "rev" + numeric.ToString(System.Globalization.CultureInfo.InvariantCulture)
            : null;
    }

    internal static IReadOnlyList<string> ConstituentKeys(RevisionGroup group)
    {
        var keys = group.Units.Select(u =>
                "kind=" + u.Kind + ":" + u.Element.Name.NamespaceName + ":"
                + u.Element.Name.LocalName + ":"
                + (u.NativeId ?? ElementPath(u.Element))
                + (u.MoveName is null ? "" : ":name=" + u.MoveName))
            .Concat(group.RangeMarkers.Select(m =>
                m.Name.NamespaceName + ":" + m.Name.LocalName + ":"
                + ((string?)m.Attribute(W.id) ?? ElementPath(m))
                + ((string?)m.Attribute(W.name) is { } name ? ":name=" + name : "")))
            .Distinct(StringComparer.Ordinal)
            .OrderBy(k => k, StringComparer.Ordinal)
            .ToList();
        return keys.Count > 0 ? keys : new[] { "empty" };
    }

    internal static string ElementPath(XElement element)
    {
        var segments = new Stack<string>();
        for (var current = element; current is not null; current = current.Parent)
        {
            int index = current.ElementsBeforeSelf(current.Name).Count();
            segments.Push(current.Name.LocalName + "[" + index + "]");
        }
        return string.Join("/", segments);
    }

    // ─── Listing text ───────────────────────────────────────────────────

    internal static string GroupText(RevisionGroup g) =>
        GroupText(g, int.MaxValue, out _);

    internal static string GroupText(
        RevisionGroup g, long maximumCharacters, out bool complete)
    {
        var sb = new StringBuilder();
        int maximum = (int)Math.Min(int.MaxValue, Math.Max(0, maximumCharacters));
        complete = true;
        // A move pair carries the same text on both sides; render the source side only.
        bool moveFromOnly = g.Type == TypeMove
            && g.Units.Any(u => u.Element.Name == W.moveFrom);
        // A math object's text is rendered once, by its outermost revised control mark; the
        // run and nested-object units inside it are its payload, not further text.
        var mathOwners = g.Units.Where(u => u.Kind == UnitKind.MathControlMark)
            .Select(u => u.StructuredWrapper).Where(owner => owner is not null)
            .Select(owner => owner!).ToHashSet();
        foreach (var u in g.Units)
        {
            if (moveFromOnly && u.Element.Name != W.moveFrom) continue;
            if (u.Element.Ancestors().Any(ancestor => mathOwners.Contains(ancestor)
                    && !ReferenceEquals(ancestor, u.StructuredWrapper)))
                continue;
            switch (u.Kind)
            {
                case UnitKind.MathControlMark:
                    if (u.StructuredWrapper is { } mathObject)
                        complete &= AppendVisibleText(
                            mathObject,
                            u.Element.Name == W.del ? W.delText : W.t,
                            sb,
                            maximum,
                            includeDeleted: u.Element.Name == W.moveFrom);
                    break;
                case UnitKind.Content:
                    // A move source can contain w:t or legacy w:delText; an insertion's text
                    // stays its text after another author deletes it inside the envelope
                    // (w:ins > w:del > w:delText, Word's own shape). Read both spellings there.
                    if (!AppendVisibleText(
                            u.Element,
                            u.Element.Name == W.del ? W.delText : W.t,
                            sb,
                            maximum,
                            includeDeleted: u.Element.Name != W.del))
                        complete = false;
                    break;
                case UnitKind.ParaMark:
                    if (sb.Length >= maximum) complete = false;
                    else sb.Append('¶');
                    break;
                case UnitKind.PropsChange:
                    if (u.Element.Name == W.rPrChange
                        && u.Element.Parent?.Parent is { } run && run.Name == W.r)
                        complete &= AppendVisibleText(run, W.t, sb, maximum);
                    else if (u.Element.Name == W.pPrChange
                        && u.Element.Parent?.Parent is { } para && para.Name == W.p)
                        complete &= AppendVisibleText(para, W.t, sb, maximum);
                    break;
                case UnitKind.CellMark:
                    if (u.MarkedCell is { } cell)
                        complete &= AppendVisibleText(
                            cell,
                            u.Family == RevisionFamily.CellDelete ? W.delText : W.t,
                            sb,
                            maximum);
                    break;
                case UnitKind.NumberingPropertiesInsert:
                case UnitKind.NumberingChange:
                    if (u.Paragraph is { } numberedParagraph)
                        complete &= AppendVisibleText(numberedParagraph, W.t, sb, maximum);
                    break;
                case UnitKind.StructuredRange:
                    if (u.StructuredWrapper is { } wrapper)
                        complete &= AppendVisibleText(wrapper, W.t, sb, maximum);
                    break;
            }
            if (!complete) break;
        }
        return sb.ToString();
    }

    private static bool AppendVisibleText(
        XElement el, XName textName, StringBuilder sb, int maximumCharacters, bool includeDeleted = false,
        XElement? textOwner = null)
    {
        textOwner ??= el;
        foreach (var child in el.Elements())
        {
            var n = child.Name;
            if (n == W.pPr || n == W.rPr || n == W.trPr || n == W.tcPr || n == W.tblPr) continue;
            // Math and textbox text can keep their ordinary spelling inside a deletion.
            if (n == textName || n == M.t || (includeDeleted && n == W.delText) ||
                (textName == W.delText && n == W.t && child.Ancestors(W.txbxContent).Any() &&
                 ReferenceEquals(child.Ancestors().FirstOrDefault(a => a.Name == W.ins || a.Name == W.del ||
                     a.Name == W.moveFrom || a.Name == W.moveTo), textOwner)))
            {
                var value = child.Value;
                if (sb.Length > maximumCharacters - value.Length) return false;
                sb.Append(value);
                continue;
            }
            if (n == W.tab || n == W.br || n == W.cr)
            {
                if (sb.Length >= maximumCharacters) return false;
                sb.Append(n == W.tab ? '\t' : '\n');
                continue;
            }
            if (child.HasElements
                && !AppendVisibleText(child, textName, sb, maximumCharacters, includeDeleted, textOwner))
                return false;
        }
        return true;
    }

    // ─── Resolution ─────────────────────────────────────────────────────

    /// <summary>
    /// Resolve one revision group in place on the live tree. <paramref name="accept"/> keeps
    /// the change (insertions survive, deletions are carried out); reject restores the
    /// original (insertions are removed, deletions un-deleted). Returns the block-level
    /// elements (<c>w:p</c>/<c>w:tr</c>/<c>w:tbl</c>) the resolution detached, so the caller
    /// can report their anchors as removed.
    /// </summary>
    internal static List<XElement> Apply(
        RevisionGroup g,
        bool accept,
        bool preserveUnrelatedMarkup = false,
        IReadOnlyCollection<string>? protectedEmptyContainerKeys = null)
    {
        if (!g.MarkupResolvable)
            throw new InvalidOperationException(g.Diagnostic?.Message
                ?? "revision cannot be resolved safely");

        var removedBlocks = new List<XElement>();
        var touchedParagraphs = new HashSet<XElement>();

        var removedRows = g.Units
            .Where(u => u.Kind == UnitKind.RowMark
                && (u.Type == TypeInsert ? !accept : accept))
            .Select(u => u.MarkedRow!)
            .Distinct()
            .ToList();
        var movedRows = accept ? [] : RowsTheMoveBrought(g).ToList();
        CollapseCommentsFromRemovedRows([.. removedRows, .. movedRows]);
        foreach (var row in movedRows) RemoveRow(row, removedBlocks);

        foreach (var u in g.Units.Where(u => u.Kind == UnitKind.PropsChange))
        {
            if (Detached(u.Element)) continue;
            if (accept) AcceptProps(u.Element, g.PartUri, protectedEmptyContainerKeys);
            else RejectProps(u.Element, g.PartUri, protectedEmptyContainerKeys);
        }

        foreach (var u in g.Units.Where(IsInlineContentUnit))
        {
            if (Detached(u.Element)) continue;
            if (u.Paragraph is not null) touchedParagraphs.Add(u.Paragraph);
            if (u.Kind == UnitKind.MathControlMark)
            {
                // The object's existence follows its control character, and its content goes
                // or stays with it.
                if (ContentSurvives(u.Element.Name, accept))
                    UnwrapWrapper(u.Element, restoreDeleted: false);
                else
                    u.StructuredWrapper!.Remove();
                continue;
            }
            if (ContentSurvives(u.Element.Name, accept))
                // A surviving w:del OR w:moveFrom un-deletes its payload. Older producers
                // can put delText in a move source; leaving it would strand orphaned text.
                UnwrapWrapper(u.Element, restoreDeleted:
                    u.Element.Name == W.del || u.Element.Name == W.moveFrom);
            else
                RemoveContentWrapper(u.Element);
        }

        foreach (var u in g.Units.Where(u => u.Kind == UnitKind.RowMark))
        {
            if (Detached(u.Element)) continue;
            bool rowSurvives = u.Type == TypeInsert ? accept : !accept;
            if (rowSurvives) StripRowMark(
                u.Element, g.PartUri, protectedEmptyContainerKeys);
            else RemoveRow(u.MarkedRow!, removedBlocks);
        }

        foreach (var u in g.Units.Where(u => u.Kind == UnitKind.NumberingPropertiesInsert))
        {
            if (Detached(u.Element)) continue;
            var numPr = u.Element.Parent;
            if (accept)
                u.Element.Remove();
            else if (numPr?.Name == W.numPr)
            {
                var propertyParent = numPr.Parent;
                numPr.Remove();
                RemoveEmptyPropertyAncestors(
                    propertyParent, g.PartUri, protectedEmptyContainerKeys);
            }
        }

        foreach (var u in g.Units.Where(u => u.Kind == UnitKind.NumberingChange))
            if (!Detached(u.Element)) u.Element.Remove();

        ResolveCellStructure(
            g, accept, removedBlocks, protectedEmptyContainerKeys);

        // If resolving this revision removes an SDT envelope, expose its paragraphs before
        // resolving their pilcrows. A last paragraph inside w:sdtContent can then coalesce with
        // the following body paragraph instead of being mistaken for the end of its container
        // and surviving as an empty husk. Range markers are transparent revision scaffolding and
        // must likewise be gone before paragraph adjacency is evaluated.
        ResolveStructuredWrapper(g, accept, removedBlocks);
        foreach (var marker in g.RangeMarkers)
            if (!Detached(marker)) marker.Remove();

        // Paragraph marks last, in reverse document order, so multi-paragraph coalescing
        // cascades into the single surviving paragraph exactly as RevisionProcessor's
        // grouped transform does.
        foreach (var u in g.Units.Where(u => u.Kind == UnitKind.ParaMark).Reverse())
        {
            if (Detached(u.Element) || u.Paragraph is null || Detached(u.Paragraph)) continue;
            touchedParagraphs.Add(u.Paragraph);
            if (ContentSurvives(u.Element.Name, accept))
            {
                var markerParent = u.Element.Parent;
                u.Element.Remove();
                RemoveEmptyPropertyAncestors(
                    markerParent, g.PartUri, protectedEmptyContainerKeys);
            }
            else
            {
                var removedP = MergeParagraphWithNext(u.Paragraph, keepFormatChanges: accept);
                if (removedP is not null)
                {
                    removedBlocks.Add(removedP);
                    touchedParagraphs.Remove(removedP);
                }
                else
                {
                    // A wholly inserted/deleted final paragraph has no successor whose mark can
                    // survive. Once its revised content is gone, remove the empty block itself;
                    // a paragraph with unrelated surviving content keeps its unavoidable mark.
                    // Never the LAST block-level child of its container, though: a w:tc, note,
                    // comment, header/footer or body left with no w:p/w:tbl violates the content
                    // model and sends Word into repair. Nor the paragraph a surviving table needs
                    // after it (ClosesTable). There the mark is stripped instead.
                    // Nor one holding a comment's reference, which only a paragraph can hold: the comment would lose it.
                    if (!u.Paragraph.Elements().Any(element => element.Name != W.pPr
                        && !IsIgnorableBetween(element))
                        && !u.Paragraph.Descendants(W.commentReference).Any()
                        && HasSurvivingBlockSibling(u.Paragraph) && !ClosesTable(u.Paragraph))
                    {
                        var paragraph = u.Paragraph;
                        // Its bookmark, comment and move range markers stay where it was, between the blocks,
                        // so a range that starts or ends in it keeps its other end.
                        var markers = paragraph.Elements().Where(e => e.Name != W.pPr && e.Name != W.proofErr && e.Name != W.r).ToList();
                        foreach (var marker in markers) marker.Remove();
                        paragraph.AddBeforeSelf(markers);
                        paragraph.Remove();
                        removedBlocks.Add(paragraph);
                        touchedParagraphs.Remove(paragraph);
                    }
                    else
                    {
                        u.Element.Remove();
                    }
                }
            }
        }

        if (!preserveUnrelatedMarkup)
            foreach (var p in touchedParagraphs)
            {
                if (Detached(p)) continue;
                CleanParagraphHusks(p);
            }

        return removedBlocks;
    }

    private static void ResolveCellStructure(
        RevisionGroup group,
        bool accept,
        List<XElement> removedElements,
        IReadOnlyCollection<string>? protectedEmptyContainerKeys)
    {
        var cellUnits = group.Units.Where(u => u.Kind == UnitKind.CellMark).ToList();
        if (cellUnits.Count == 0) return;

        if (group.Family != RevisionFamily.CellMerge)
        {
            // A rejected insertion and an accepted deletion are one operation: the cells leave.
            // In the other two directions only the marks go.
            if ((group.Family == RevisionFamily.CellInsert) != accept)
                RemoveMarkedCells(cellUnits, group.Family == RevisionFamily.CellInsert, removedElements);
            else
                foreach (var unit in cellUnits)
                    if (!Detached(unit.Element))
                    {
                        var markerParent = unit.Element.Parent;
                        unit.Element.Remove();
                        RemoveEmptyPropertyAncestors(
                            markerParent, group.PartUri, protectedEmptyContainerKeys);
                    }
        }
        else
        {
            foreach (var unit in cellUnits)
            {
                if (Detached(unit.Element)) continue;
                if (accept)
                {
                    var revised = (string?)unit.Element.Attribute(W.vMerge);
                    if (revised == "rest")
                        unit.Element.ReplaceWith(new XElement(W.vMerge,
                            new XAttribute(W.val, "restart")));
                    else if (revised == "cont")
                        unit.Element.ReplaceWith(new XElement(W.vMerge,
                            new XAttribute(W.val, "continue")));
                    else
                        unit.Element.Remove();
                }
                else
                {
                    var original = (string?)unit.Element.Attribute(W.vMergeOrig);
                    if (original == "rest")
                        unit.Element.ReplaceWith(new XElement(W.vMerge,
                            new XAttribute(W.val, "restart")));
                    else if (original == "cont")
                        unit.Element.ReplaceWith(new XElement(W.vMerge,
                            new XAttribute(W.val, "continue")));
                    else
                        unit.Element.Remove();
                }
            }
        }

        // Rejecting associated tcPrChange revisions can expose archived structural
        // marks from the old property shell. They belong to the same operation but are
        // not live revisions; remove only marks carrying this exact operation stamp.
        if (!accept)
        {
            var structuralName = group.Family == RevisionFamily.CellInsert ? W.cellIns
                : group.Family == RevisionFamily.CellDelete ? W.cellDel
                : W.cellMerge;
            foreach (var cell in cellUnits.Select(u => u.MarkedCell).Where(c => c is not null)
                .Select(c => c!).Distinct())
            {
                var directMarkers = cell.Element(W.tcPr)?.Elements(structuralName)
                    .Where(e => AuthorOf(e) == group.Author
                        && (string?)e.Attribute(W.date) == group.Date
                        && DateUtcOf(e) == group.DateUtc).ToList();
                if (directMarkers is null) continue;
                foreach (var marker in directMarkers)
                    marker.Remove();
            }
        }
    }

    /// <summary>The marked cells leave their rows (<see cref="TableGridModel.RemoveCells"/>); a
    /// row that keeps no cell goes whole, as a tracked row deletion does, and takes a table left
    /// without rows with it.</summary>
    private static void RemoveMarkedCells(
        IReadOnlyList<RevisionUnit> units, bool inserted, List<XElement> removedElements)
    {
        var leaving = units.Select(u => u.MarkedCell).OfType<XElement>().Where(c => !Detached(c)).ToHashSet();
        foreach (var row in leaving.Select(RowOf).OfType<XElement>().Distinct().ToList())
        {
            var gone = RowCells(row).Where(leaving.Contains).ToList();
            if (TableGridModel.RemoveCells(row, leaving, inserted))
            {
                // The cells are what is reported removed: callers find the part through them.
                removedElements.AddRange(gone);
                continue;
            }
            CollapseCommentsFromRemovedRows(new[] { row });
            RemoveRow(row, removedElements);
        }
    }

    private static void ResolveStructuredWrapper(
        RevisionGroup group, bool accept, List<XElement> removedElements)
    {
        foreach (var unit in group.Units.Where(u => u.Kind == UnitKind.StructuredRange))
        {
            var wrapper = unit.StructuredWrapper;
            if (wrapper is null || Detached(wrapper)) continue;

            // An envelope tracks the wrapper's existence with the same matrix as content: an
            // inserted wrapper or a move destination survives accept, a deleted wrapper or a
            // move source survives reject.
            bool insertLike = unit.Element.Name == W.customXmlInsRangeStart
                || unit.Element.Name == W.customXmlMoveToRangeStart;
            if (insertLike ? accept : !accept) continue;

            // Preserve every payload node, including independently owned nested range
            // revisions; only the wrapper and its own properties go. The caller removes this
            // group's exact marker objects after unwrapping.
            var container = WrapperContentContainer(wrapper);
            var nodes = container?.Nodes()
                .Where(node => node is not XElement element || !IsWrapperProperties(element))
                .ToList() ?? new List<XNode>();
            foreach (var node in nodes) node.Remove();
            wrapper.ReplaceWith(nodes);
            removedElements.Add(wrapper);
        }
    }

    /// <summary>
    /// A comment wholly contained by a row would otherwise lose its range/reference when
    /// selective resolution removes that row. Move complete marker triples to the nearest
    /// surviving paragraph as collapsed points before detaching the rows. This also protects
    /// comments authored in Word, not only comments created through the revision-target API.
    /// A comment only partly in the rows keeps its other end where it is.
    /// </summary>
    private static void CollapseCommentsFromRemovedRows(IReadOnlyCollection<XElement> removedRows)
    {
        if (removedRows.Count == 0) return;

        var removedSet = removedRows.ToHashSet();
        var root = removedRows.First().Document?.Root;
        if (root is null) return;

        var pivot = removedRows.First();
        var candidates = root.Descendants(W.p)
            .Where(p => !p.Ancestors(W.tr).Any(removedSet.Contains))
            .ToList();
        var host = candidates.FirstOrDefault(p => XNode.DocumentOrderComparer.Compare(p, pivot) > 0)
            ?? candidates.LastOrDefault(p => XNode.DocumentOrderComparer.Compare(p, pivot) < 0);
        if (host is null) return;

        // Distinct: a row and a row of a table inside it can both go.
        List<XElement> Removed(XName name) => removedRows.SelectMany(r => r.Descendants(name)).Distinct().ToList();
        var starts = Removed(W.commentRangeStart);
        var ends = Removed(W.commentRangeEnd);
        var referenceRuns = Removed(W.r).Where(r => r.Descendants(W.commentReference).Any()).ToList();

        foreach (var id in starts.Concat(ends).Select(marker => (string?)marker.Attribute(W.id)).OfType<string>().Distinct().ToList())
        {
            bool IsOfComment(XElement e) => (string?)e.Attribute(W.id) == id;
            var start = starts.FirstOrDefault(IsOfComment);
            var end = ends.FirstOrDefault(IsOfComment);
            var parts = referenceRuns.Where(r => r.Descendants(W.commentReference).Any(IsOfComment)).ToList();
            if (start is not null && end is not null)
            {
                if (parts.Count == 0) continue;
                parts.InsertRange(0, [start, end]);
                foreach (var part in parts) part.Remove();
                host.Add(parts);
                continue;
            }

            // The other end is outside the rows. This one goes to where they were, so the comment keeps its reference
            // and what is left of its range: before the next paragraph's text, or before the end when that comes first.
            var other = root.Descendants(start is null ? W.commentRangeStart : W.commentRangeEnd).FirstOrDefault(IsOfComment);
            if (other is null) continue;
            var inside = (start ?? end)!;
            var after = candidates.FirstOrDefault(p => IsBefore(inside, p));
            parts.Insert(0, inside);
            foreach (var part in parts) part.Remove();
            if (start is not null && (after is null || IsBefore(other, after))) other.AddBeforeSelf(parts);
            else if (after is null) host.Add(parts);
            else if (after.Element(W.pPr) is { } pPr) pPr.AddAfterSelf(parts);
            else after.AddFirst(parts);
        }

        // A reply has a reference and no range of its own.
        foreach (var reference in referenceRuns.Where(r => r.Ancestors().Any(removedSet.Contains)))
        {
            reference.Remove();
            host.Add(reference);
        }
    }

    /// <summary>Whether the markup's payload survives resolution: an insertion survives
    /// accept, a deletion survives reject; move-source content is delete-like,
    /// move-destination content insert-like. The same matrix answers whether a revised
    /// paragraph mark keeps its paragraph alive.</summary>
    private static bool ContentSurvives(XName wrapperName, bool accept) =>
        wrapperName == W.ins || wrapperName == W.moveTo ? accept : !accept;

    private static bool Detached(XElement e) => e.Document is null;

    /// <summary>Whether <paramref name="paragraph"/>'s container would still hold a
    /// block-level child after removing it. Every OOXML
    /// paragraph container requires at least one, so the check is deliberately
    /// container-agnostic rather than a list of parent names: removing the last block-level
    /// child is a content-model violation wherever it happens.</summary>
    private static bool HasSurvivingBlockSibling(XElement paragraph) =>
        paragraph.Parent is { } container
        && (container.Name == W.body
            || container.Elements().Any(sibling => !ReferenceEquals(sibling, paragraph)
                && (sibling.Name == W.p || sibling.Name == W.tbl || sibling.Name == W.sdt
                    || sibling.Name == W.customXml || sibling.Name == W.altChunk)));

    private static void UnwrapWrapper(XElement wrapper, bool restoreDeleted)
    {
        if (restoreDeleted)
        {
            foreach (var dt in wrapper.Descendants(W.delText)
                .Where(text => ReferenceEquals(
                    text.Ancestors().FirstOrDefault(ancestor =>
                        RevWrapperNames.Contains(ancestor.Name)),
                    wrapper))
                .ToList())
                dt.ReplaceWith(new XElement(W.t, dt.Attributes(), dt.Nodes()));
            foreach (var di in wrapper.Descendants(W.delInstrText)
                .Where(text => ReferenceEquals(
                    text.Ancestors().FirstOrDefault(ancestor =>
                        RevWrapperNames.Contains(ancestor.Name)),
                    wrapper))
                .ToList())
                di.ReplaceWith(new XElement(W.instrText, di.Attributes(), di.Nodes()));
        }
        // Detach the children before re-adding so they are MOVED, not cloned — a nested
        // revision element (a w:del inside an accepted w:ins) must stay the same live
        // node so a later resolution of ITS group still finds it attached.
        var nodes = wrapper.Nodes().ToList();
        wrapper.RemoveNodes();
        wrapper.ReplaceWith(nodes);
    }

    private static void RemoveContentWrapper(XElement wrapper)
    {
        var parent = wrapper.Parent;
        wrapper.Remove();
        // Collapse a hyperlink, simple field, bidirectional container, or earlier
        // insertion/move destination emptied by this removal: accepting the deletion of
        // inserted text ends the insertion too. Preserve range markers and reference-only
        // runs at the container's former position.
        while (parent is not null && (parent.Name == W.hyperlink || parent.Name == W.fldSimple
                || parent.Name == W.dir || parent.Name == W.bdo
                || parent.Name == W.ins || parent.Name == W.moveTo)
            && parent.Elements().All(IsIgnorableBetween))
        {
            var grandParent = parent.Parent;
            var survivingNodes = parent.Nodes().ToList();
            foreach (var node in survivingNodes) node.Remove();
            parent.ReplaceWith(survivingNodes);
            parent = grandParent;
        }
    }

    private static void StripRowMark(
        XElement mark,
        string partUri,
        IReadOnlyCollection<string>? protectedEmptyContainerKeys)
    {
        var trPr = mark.Parent;
        mark.Remove();
        RemoveEmptyPropertyAncestors(trPr, partUri, protectedEmptyContainerKeys);
    }

    /// <summary>The rows that are here only because <paramref name="move"/> brought them, so rejecting it removes them.
    /// Word marks a moved row <c>w:ins</c>, a revision of its own that needs no help, but only <c>w:del</c> once the
    /// moved copy is deleted. The range around the rows is then the one record that they came with the move. A range that
    /// starts or ends in a cell of the table moved text into rows that were there. A row also stays for any text in it
    /// that neither this move nor an insertion brought: another move's text is still to be decided.</summary>
    private static IEnumerable<XElement> RowsTheMoveBrought(RevisionGroup move)
    {
        var ranges = PairMoveRanges(move.RangeMarkers, W.moveToRangeStart, W.moveToRangeEnd).Ranges;
        var brought = move.Units.Select(u => u.Element).Where(e => e.Name == W.moveTo).ToHashSet();
        foreach (var table in brought.Ancestors(W.tbl).Distinct())
        {
            var rows = WordprocessingMLUtil.TableRows(table).ToList();
            var around = ranges.Where(range => range.End is { } end
                && !range.Start.Ancestors().Concat(end.Ancestors()).Intersect(rows).Any()).ToList();
            foreach (var row in rows)
                if (row.Element(W.trPr)?.Element(W.ins) is null && EachInSomeRange(around, [row])
                    && row.Descendants().Where(e => e.Name == W.r || e.Name == M.r || e.Name == W.altChunk).All(e =>
                        IsIgnorableBetween(e) || e.Ancestors().Any(a => a.Name == W.ins || brought.Contains(a))))
                    yield return row;
        }
    }

    private static void RemoveRow(XElement tr, List<XElement> removedBlocks)
    {
        var tbl = tr.Ancestors(W.tbl).FirstOrDefault();
        tr.Remove();
        removedBlocks.Add(tr);
        // A table needs at least one row; resolving away the last one removes the table.
        if (tbl is not null && !WordprocessingMLUtil.TableRows(tbl).Any())
        {
            tbl.Remove();
            removedBlocks.Add(tbl);
        }
    }

    /// <summary>Coalesce a paragraph whose mark is going away into the following paragraph
    /// (which keeps its own properties — the surviving-pilcrow rule RevisionProcessor and
    /// Word both follow). Returns the removed paragraph, or null when there is no
    /// following paragraph to merge into. <paramref name="keepFormatChanges"/> is for a deleted mark: an
    /// inserted one that is rejected was never there, so nothing about its formatting is left to decide.</summary>
    private static XElement? MergeParagraphWithNext(XElement p, bool keepFormatChanges)
    {
        XElement? next = null;
        var boundaryNodes = new List<XElement>();
        foreach (var e in p.ElementsAfterSelf())
        {
            if (e.Name == W.p)
            {
                next = e;
                break;
            }
            if (!IsIgnorableBetween(e)) break;
            boundaryNodes.Add(e);
        }
        if (next is null) return null;
        if (keepFormatChanges) KeepFormatChanges(p, next);

        var prefix = p.Nodes()
            .Where(node => node is not XElement element || element.Name != W.pPr)
            .Concat(boundaryNodes.Cast<XNode>())
            .ToList();
        foreach (var node in prefix) node.Remove();
        var nextPPr = next.Element(W.pPr);
        if (nextPPr is not null) nextPPr.AddAfterSelf(prefix);
        else next.AddFirst(prefix);
        p.Remove();
        return p;
    }

    /// <summary>
    /// Move the pending format changes of <paramref name="p"/> (its <c>w:pPrChange</c> and its mark's
    /// <c>w:rPrChange</c>) to <paramref name="next"/>, the paragraph it is about to join, so they can still be
    /// decided. The joined paragraph has <paramref name="next"/>'s properties, so a change moves only when
    /// <paramref name="p"/> has the same ones: otherwise it would record a change nobody made. A change of
    /// <paramref name="next"/>'s own stays, unless only <paramref name="p"/>'s text is left. A mark that is also
    /// inserted has no formatting to go back to. See
    /// <c>docs/ooxml_corner_cases.md</c>, "Accepting a deleted paragraph mark: pending format changes".
    /// </summary>
    private static void KeepFormatChanges(XElement p, XElement next)
    {
        if (p.Element(W.pPr) is not { } pPr || p.Elements().All(IsIgnorableBetween)
            || pPr.Elements(W.rPr).Elements().Any(mark => mark.Name == W.ins || mark.Name == W.moveTo)) return;
        bool nextHasText = !next.Elements().All(IsIgnorableBetween);
        Keep(pPr.Element(W.rPr), next.Element(W.pPr)?.Element(W.rPr),
            () => DocxSession.GetOrCreatePPrChild(NextPPr(), W.rPr), W.rPrChange, RevWrapperNames);
        Keep(pPr, next.Element(W.pPr), NextPPr, W.pPrChange, W.rPr, W.sectPr);

        XElement NextPPr()
        {
            if (next.Element(W.pPr) is null) next.AddFirst(new XElement(W.pPr));
            return next.Element(W.pPr)!;
        }

        void Keep(XElement? from, XElement? to, Func<XElement> createTo, XName changeName, params XName[] excluded)
        {
            if (from?.Element(changeName) is not { } change || nextHasText && to?.Element(changeName) is not null
                || !IrHasher.SameMarkup(Current(from), Current(to)))
                return;
            to ??= createTo();
            to.Elements(changeName).Remove();
            change.Remove();
            to.Add(change);

            XElement Current(XElement? properties)
            {
                var current = DocxSession.PropertySnapshot(properties, from.Name, changeName, excluded);
                current.Elements(W.numPr).Elements().Where(e => e.Name == W.ins || e.Name == W.numberingChange).Remove();
                return current;
            }
        }
    }

    private static void CleanParagraphHusks(XElement p)
    {
        var pPr = p.Element(W.pPr);
        if (pPr is null) return;
        var rPr = pPr.Element(W.rPr);
        if (rPr is not null && !rPr.HasElements && HasNoSemanticNodes(rPr)
            && HasNoSemanticAttributes(rPr)) rPr.Remove();
        if (!pPr.HasElements && HasNoSemanticNodes(pPr)
            && HasNoSemanticAttributes(pPr)) pPr.Remove();
    }

    private static bool HasNoSemanticAttributes(XElement element) =>
        element.Attributes().All(a => a.IsNamespaceDeclaration || a.Name == PtOpenXml.Unid);

    private static bool HasNoSemanticNodes(XElement element) =>
        element.Nodes().All(node => node is XText text && string.IsNullOrWhiteSpace(text.Value));

    // ─── Format-change resolution ───────────────────────────────────────

    /// <summary>Property containers an empty husk may be REMOVED from, mirroring what Word
    /// writes. Every name here is <c>minOccurs="0"</c> in its parent's complex type.
    /// <c>w:tblPr</c> and <c>w:tblGrid</c> are deliberately absent: both are REQUIRED children
    /// of <c>CT_Tbl</c>, so an empty one must stay (a table missing either sends Word into
    /// repair). An empty <c>&lt;w:tblPr/&gt;</c> is itself valid.</summary>
    private static readonly HashSet<XName> RemovableEmptyPropertyContainers = new()
    {
        W.rPr, W.pPr, W.trPr, W.tcPr, W.tblPrEx,
    };

    internal static bool IsRemovableEmptyPropertyContainer(XName name) =>
        RemovableEmptyPropertyContainers.Contains(name);

    internal static bool IsEmptyRemovablePropertyContainer(XElement element) =>
        RemovableEmptyPropertyContainers.Contains(element.Name)
        && !element.HasElements
        && HasNoSemanticNodes(element)
        && HasNoSemanticAttributes(element);

    internal static IReadOnlyList<string> EmptyPropertyContainerKeys(
        string partUri, XElement element)
    {
        var prefix = partUri + "|" + element.Name.NamespaceName + ":"
            + element.Name.LocalName + "|";
        var anchorOwner = element.AncestorsAndSelf()
            .FirstOrDefault(candidate => candidate.Attribute(PtOpenXml.Unid) is not null)
            ?? element.Parent?.DescendantsAndSelf()
                .FirstOrDefault(candidate => candidate.Attribute(PtOpenXml.Unid) is not null);
        var keys = new List<string> { prefix + "path=" + ElementPath(element) };
        if ((string?)anchorOwner?.Attribute(PtOpenXml.Unid) is { } unid)
            keys.Add(prefix + "anchor=" + unid);
        return keys;
    }

    private static void AcceptProps(
        XElement change,
        string partUri,
        IReadOnlyCollection<string>? protectedEmptyContainerKeys)
    {
        var parent = change.Parent;
        change.Remove();
        RemoveEmptyPropertyAncestors(parent, partUri, protectedEmptyContainerKeys);
    }

    private static void RemoveEmptyPropertyAncestors(
        XElement? element,
        string partUri,
        IReadOnlyCollection<string>? protectedEmptyContainerKeys)
    {
        while (element is not null && IsEmptyRemovablePropertyContainer(element)
            && !EmptyPropertyContainerKeys(partUri, element).Any(key =>
                protectedEmptyContainerKeys?.Contains(key) == true))
        {
            var parent = element.Parent;
            element.Remove();
            element = parent;
        }
    }

    /// <summary>Restore the properties stored inside the <c>*PrChange</c> element, keeping
    /// the children the change's CT_*Base inner schema excludes (revision marks on a
    /// paragraph-mark rPr, header/footer references on sectPr, rPr/sectPr on pPr, row
    /// marks on trPr, cell revision marks on tcPr) in their schema position.</summary>
    private static void RejectProps(
        XElement change,
        string partUri,
        IReadOnlyCollection<string>? protectedEmptyContainerKeys)
    {
        var parent = change.Parent;
        if (parent is null) { change.Remove(); return; }
        var stored = change.Elements().FirstOrDefault();
        var storedNodes = stored?.Nodes().Select(CloneNode).ToList()
            ?? new List<XNode>();
        var storedAttributes = stored?.Attributes()
            .Where(attribute => !attribute.IsNamespaceDeclaration
                && attribute.Name != PtOpenXml.Unid)
            .Select(attribute => new XAttribute(attribute))
            .ToList() ?? new List<XAttribute>();
        change.Remove();

        // The archived property shell is the complete before-image, including attributes such
        // as sectPr rsid values. Keep only projection metadata on the live shell, then restore
        // every semantic attribute from the stored state.
        parent.Attributes()
            .Where(attribute => !attribute.IsNamespaceDeclaration
                && attribute.Name != PtOpenXml.Unid)
            .Remove();
        parent.Add(storedAttributes);

        var pn = parent.Name;
        if (pn == W.rPr)
        {
            // CT_ParaRPr: ins/del/moveFrom/moveTo precede the property set.
            var marks = DetachAll(parent.Elements().Where(e => RevWrapperNames.Contains(e.Name)));
            parent.ReplaceNodes(marks, storedNodes);
        }
        else if (pn == W.pPr)
        {
            // CT_PPr: base props, then rPr, then sectPr (pPrChange's stored pPr is CT_PPrBase).
            var rPr = DetachAll(parent.Elements(W.rPr));
            var sectPr = DetachAll(parent.Elements(W.sectPr));
            parent.ReplaceNodes(storedNodes, rPr, sectPr);
        }
        else if (pn == W.sectPr)
        {
            // CT_SectPr: header/footer references come first (excluded from CT_SectPrBase).
            var refs = DetachAll(parent.Elements()
                .Where(e => e.Name == W.headerReference || e.Name == W.footerReference));
            parent.ReplaceNodes(refs, storedNodes);
        }
        else if (pn == W.trPr)
        {
            // CT_TrPr: base props, then ins/del row marks.
            var marks = DetachAll(parent.Elements().Where(e => e.Name == W.ins || e.Name == W.del));
            parent.ReplaceNodes(storedNodes, marks);
        }
        else if (pn == W.tcPr)
        {
            // CT_TcPr: base props, then cellIns/cellDel/cellMerge.
            var cellRevs = DetachAll(parent.Elements()
                .Where(e => e.Name == W.cellIns || e.Name == W.cellDel || e.Name == W.cellMerge));
            parent.ReplaceNodes(storedNodes, cellRevs);
        }
        else
        {
            // tblPr, tblGrid, tblPrEx — the stored element is the whole property set.
            parent.ReplaceNodes(storedNodes);
        }

        // A change whose stored old property set was empty leaves an empty husk —
        // remove it (Word writes no empty rPr/pPr), mirroring AcceptProps. tblPr/tblGrid
        // are excluded: see RemovableEmptyPropertyContainers.
        RemoveEmptyPropertyAncestors(parent, partUri, protectedEmptyContainerKeys);
    }

    private static List<XElement> DetachAll(IEnumerable<XElement> elements)
    {
        var list = elements.ToList();
        foreach (var e in list) e.Remove();
        return list;
    }

    private static XNode CloneNode(XNode node) => node switch
    {
        XElement element => new XElement(element),
        XText text => new XText(text.Value),
        XComment comment => new XComment(comment.Value),
        XProcessingInstruction instruction =>
            new XProcessingInstruction(instruction.Target, instruction.Data),
        XDocumentType documentType => new XDocumentType(
            documentType.Name,
            documentType.PublicId,
            documentType.SystemId,
            documentType.InternalSubset),
        _ => throw new InvalidOperationException(
            $"Unsupported XML node in revision before-image: {node.NodeType}."),
    };
}
