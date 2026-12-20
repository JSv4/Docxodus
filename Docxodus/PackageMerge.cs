// Package-merge plumbing extracted verbatim from the removed WmlComparer (v11.0.0). These helpers
// copy styles, numbering definitions and related package parts BETWEEN two packages; none of them
// compare anything. DocxDiff's markup renderers have always called them, so they outlive the
// comparison engine they happened to live inside.

using System;
using System.Diagnostics.CodeAnalysis;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Security.Cryptography;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;

namespace Docxodus;

/// <summary>
/// Cross-package merge helpers: import a document's missing styles and numbering definitions into
/// another package, and move the package parts a cloned element depends on along with it.
/// </summary>
internal static class PackageMerge
{
    /// <summary>
    /// Attribute names that carry a relationship id. A cloned element bearing any of these depends on a
    /// package part that must travel with it, and <see cref="Ir.IrDrawingGraphHasher"/> hashes the same
    /// edges, so a change it detects is one the renderer can carry. Each name is listed in the transitional
    /// and the ISO 29500 Strict relationships namespace: only a package whose main part is Strict is
    /// normalized on read, and Word also opens a transitional package holding a Strict-namespace part
    /// (issue #1702).
    /// </summary>
    internal static readonly HashSet<XName> RelationshipAttributeNames =
        new[] { R.r, XNamespace.Get(Verification.OpenXmlRelationshipVocabulary.StrictOfficeNamespace) }
            .SelectMany(ns => new[] { R.embed, R.link, R.id, R.cs, R.dm, R.lo, R.qs, R.href, R.pict }
                .Select(name => ns + name.LocalName))
            .ToHashSet();

        /// <summary>Copies the styles of <paramref name="wDocFrom"/> that <paramref name="wDocTo"/> lacks into it.
        /// A style whose id <paramref name="wDocTo"/> already uses for a style of another type is left out unless
        /// <paramref name="wDocFrom"/>'s stories, or its styles and numbering that enter the output, use it; a used
        /// one is copied under a fresh id and the references to it in <paramref name="wDocTo"/>'s stories and in the
        /// copied styles are rewritten (issue #1184). <paramref name="styleIdRemap"/> collects those fresh ids across
        /// sources, so the caller can rewrite what it merges from <paramref name="wDocFrom"/> afterwards (numbering,
        /// comments).</summary>
        internal static void CopyMissingStylesFromOneDocToAnother(
            WordprocessingDocument wDocFrom, WordprocessingDocument wDocTo, StyleIdRemap styleIdRemap)
        {
            var toMain = wDocTo.MainDocumentPart!;
            var fromMain = wDocFrom.MainDocumentPart!;
            var toRoot = toMain.StyleDefinitionsPart!.GetXDocument().Root!;
            var fromRoot = fromMain.StyleDefinitionsPart!.GetXDocument().Root!;
            // The destination's stories hold every source's content by now, so a use there cannot say which
            // source's style it means; the source's own stories can.
            var usedCrossType = StyleIdCollisions.UsedCollidingStyles(toRoot, fromRoot,
                fromMain.NumberingDefinitionsPart?.GetXDocument().Root, StyleIdCollisions.StoryRoots(fromMain));
            var copied = new List<XElement>();
            foreach (var style in fromRoot.Elements(W.style))
            {
                var type = StyleIdCollisions.TypeOf(style);
                var styleId = (string?)style.Attribute(W.styleId);
                if (StyleIdCollisions.FindStyle(toRoot, type, styleId) != null)
                    continue;
                var cloned = new XElement(style);
                cloned.Attribute(W._default)?.Remove();
                if (StyleIdCollisions.IdHeldByAnotherType(toRoot, type, styleId))
                {
                    // Unused, or an earlier source's style of this type and id was already copied under a fresh
                    // id and the content naming it follows that copy (first source wins, as for a same-type id).
                    if (!usedCrossType.Contains(style) || styleIdRemap.Contains(type, styleId!))
                        continue;
                    var freshId = StyleIdCollisions.FreshId(styleId!, new[] { toRoot, fromRoot }, styleIdRemap.FreshIds);
                    cloned.SetAttributeValue(W.styleId, freshId);
                    styleIdRemap.Add(type, styleId!, freshId);
                }
                toRoot.Add(cloned);
                copied.Add(cloned);
            }
            // The whole remap, earlier sources' fresh ids included, over this source's copied styles only: the
            // destination's own styles keep their references.
            foreach (var style in copied)
                styleIdRemap.Apply(style);
            toMain.StyleDefinitionsPart!.PutXDocument();
            styleIdRemap.Apply(StyleIdCollisions.StoryParts(toMain));
        }

        /// <summary>
        /// Copies numbering definitions from one document to another, handling ID conflicts.
        /// This ensures that when comparing documents with different numbering styles (e.g., legal numbering),
        /// the numbering definitions from the revised document are preserved in the comparison result.
        /// Fixes GitHub issue: https://github.com/dotnet/Open-XML-SDK/issues/1634
        /// </summary>
        // internal (was private): reused by Docxodus.Ir.Diff.IrMarkupRenderer for numbering continuity
        // (esp. legal-numbering preservation, GitHub #1634) when right-only content carries numbering the
        // LEFT package lacks.
        /// <summary>Copies numbering definitions missing from <paramref name="wDocTo"/> out of
        /// <paramref name="wDocFrom"/>. Returns the numId translation table for source definitions
        /// that had to be RENUMBERED around an id collision (source numId → destination numId);
        /// references to those ids in content cloned from the source document must be rebound by
        /// the caller — the ids they carry resolve to the destination's (different) definition.
        /// <para>When <paramref name="alignedNumIdPairs"/> is non-null the copy switches to the
        /// alignment-aware Word-parity rule (see <see cref="CopyNumberingPreservingListIdentity"/>):
        /// a USED imported source list instance gets its own FRESH cloned <c>w:abstractNum</c> unless
        /// the evidence proves it is the SAME list as a destination instance;
        /// <paramref name="usedFromNumIds"/> (null ⇒ treat every instance as used) says which source
        /// numIds surviving output content actually references — unreferenced definitions keep the
        /// legacy content-dedup treatment, so they are not needlessly duplicated. Null
        /// <paramref name="alignedNumIdPairs"/> keeps the legacy content-dedup behavior for the
        /// WmlComparer and Consolidate call sites.</para>
        /// <para>Consolidate reserves the base's and every reviewer's ids in <paramref name="reservedNumIds"/> so a
        /// restart never takes the id of a list another source adds, even at the integer limit (issue #1949).</para>
        /// <para><paramref name="ownFromNumIds"/> are source lists no other document has, such as a list a reviewer adds:
        /// each is copied onto a definition of its own, never onto a destination definition alike, whose count it would
        /// share, and under a fresh id when another list holds its own, as the alignment-aware copy imports a list
        /// (issue #1955). One that shares its definition with another of the source's lists, a new instance of that list,
        /// shares the definition that list resolves to here, and so goes on with its count. The returned map then covers
        /// them too.</para></summary>
        /// <remarks><paramref name="fromPackage"/> and <paramref name="toPackage"/> are the two documents' own
        /// packages (their <see cref="OpenXmlMemoryStreamDocument"/>s'), which the picture bullets' images are
        /// copied through.</remarks>
        internal static Dictionary<int, int> CopyMissingNumberingFromOneDocToAnother(WordprocessingDocument wDocFrom, WordprocessingDocument wDocTo,
            Package fromPackage, Package toPackage,
            IReadOnlyCollection<(int FromNumId, int ToNumId)>? alignedNumIdPairs = null,
            IReadOnlySet<int>? usedFromNumIds = null, IReadOnlySet<int>? reservedNumIds = null, IReadOnlySet<int>? ownFromNumIds = null,
            Ir.IrDocument? source = null, Ir.IrDocument? destination = null)
        {
            var numIdMap = new Dictionary<int, int>();
            var fromNumberingPart = wDocFrom.MainDocumentPart!.NumberingDefinitionsPart;
            if (fromNumberingPart == null)
                return numIdMap;

            var toNumberingPart = wDocTo.MainDocumentPart!.NumberingDefinitionsPart;
            XDocument toNumberingXDoc;

            if (toNumberingPart == null)
            {
                // Create a new NumberingDefinitionsPart if one doesn't exist
                toNumberingPart =
                    wDocTo.MainDocumentPart.AddDeterministicPart<NumberingDefinitionsPart>("rIdNumbering");
                toNumberingXDoc = new XDocument(
                    new XDeclaration("1.0", "UTF-8", "yes"),
                    new XElement(W.numbering,
                        new XAttribute(XNamespace.Xmlns + "w", W.w),
                        new XAttribute(XNamespace.Xmlns + "r", R.r)));
                toNumberingPart.PutXDocument(toNumberingXDoc);
            }
            else
            {
                toNumberingXDoc = toNumberingPart.GetXDocument();
            }

            var fromNumberingXDoc = fromNumberingPart.GetXDocument();
            var import = new NumberingChildImport(fromNumberingPart, toNumberingPart, fromPackage, toPackage);

            var normalized = AbstractNumComparisonForms(fromNumberingXDoc, source, destination);
            if (alignedNumIdPairs != null)
            {
                var identityNumIdMap = CopyNumberingPreservingListIdentity(
                    fromNumberingXDoc, toNumberingXDoc, import, alignedNumIdPairs, usedFromNumIds, normalized);
                toNumberingPart.PutXDocument(toNumberingXDoc);
                return identityNumIdMap;
            }

            var nextAbstractId = AllocateIds(fromNumberingXDoc, toNumberingXDoc, W.abstractNum, W.abstractNumId);
            var nextNumId = AllocateIds(fromNumberingXDoc, toNumberingXDoc, W.num, W.numId, reservedNumIds);

            // Dictionary to track abstractNumId remapping (source ID -> destination ID)
            var abstractNumIdMap = new Dictionary<int, int>();

            // The definitions only the source's own lists use are copied with those lists, below.
            bool IsOwn(XElement num) => ownFromNumIds?.Contains(GetIntAttribute(num, W.numId) ?? -1) == true;
            var sharedDefinitions = fromNumberingXDoc.Root!.Elements(W.num).Where(num => !IsOwn(num))
                .Select(num => GetIntAttribute(num.Element(W.abstractNumId), W.val)).ToHashSet();
            var ownDefinitions = fromNumberingXDoc.Root!.Elements(W.num).Where(IsOwn)
                .Select(num => GetIntAttribute(num.Element(W.abstractNumId), W.val)).Where(id => !sharedDefinitions.Contains(id)).ToHashSet();
            var ownDefinitionIds = new Dictionary<int, int>();
            var importedDefinitions = new HashSet<int>();

            // A copy of a source definition of its own, one for each source definition however many lists use it, as
            // the source shares it; null for a definition the source does not have.
            int? CopyOfDefinition(int fromAbstractId)
            {
                if (ownDefinitionIds.TryGetValue(fromAbstractId, out var copyId))
                    return copyId;
                var sourceDefinition = fromNumberingXDoc.Root!.Elements(W.abstractNum)
                    .FirstOrDefault(e => GetIntAttribute(e, W.abstractNumId) == fromAbstractId);
                if (sourceDefinition is null)
                    return null;
                copyId = nextAbstractId();
                var definitionCopy = new XElement(sourceDefinition);
                definitionCopy.SetAttributeValue(W.abstractNumId, copyId);
                import.Add(definitionCopy);
                return ownDefinitionIds[fromAbstractId] = copyId;
            }

            // Copy abstractNum elements, reusing existing definitions with matching content
            foreach (var abstractNum in fromNumberingXDoc.Root!.Elements(W.abstractNum))
            {
                var fromAbstractNumId = GetIntAttribute(abstractNum, W.abstractNumId);
                if (fromAbstractNumId == null || ownDefinitions.Contains(fromAbstractNumId))
                    continue; // Skip malformed elements, and the definitions of the source's own lists

                var normalizedFrom = normalized(abstractNum);

                // First, check if ANY existing abstractNum has matching content (regardless of ID)
                var matchingByContent = toNumberingXDoc.Root!
                    .Elements(W.abstractNum)
                    .FirstOrDefault(e => XNode.DeepEquals(normalized(e), normalizedFrom));

                if (matchingByContent != null)
                {
                    // Reuse existing abstractNum with matching content
                    var existingId = GetIntAttribute(matchingByContent, W.abstractNumId);
                    if (existingId != null)
                    {
                        abstractNumIdMap[fromAbstractNumId.Value] = existingId.Value;
                        continue;
                    }
                }

                // No matching content found - check if the ID is already taken
                var existingWithSameId = toNumberingXDoc.Root!
                    .Elements(W.abstractNum)
                    .FirstOrDefault(e => GetIntAttribute(e, W.abstractNumId) == fromAbstractNumId);

                int targetId = existingWithSameId == null ? fromAbstractNumId.Value : nextAbstractId();

                var cloned = new XElement(abstractNum);
                cloned.SetAttributeValue(W.abstractNumId, targetId);
                abstractNumIdMap[fromAbstractNumId.Value] = targetId;
                importedDefinitions.Add(targetId);

                import.Add(cloned);
            }

            // Copy num elements that don't exist in destination. The source's own lists come last: one that shares a
            // definition with another of the source's lists takes the definition that list resolves to here.
            var resolvedDefinitions = new Dictionary<int, int>();
            foreach (var num in fromNumberingXDoc.Root!.Elements(W.num).OrderBy(IsOwn))
            {
                var fromNumId = GetIntAttribute(num, W.numId);
                var fromAbstractNumIdRef = GetIntAttribute(num.Element(W.abstractNumId), W.val);
                if (fromNumId == null || fromAbstractNumIdRef == null)
                    continue; // Skip malformed elements

                // Determine the mapped abstractNumId for this num
                int mappedAbstractNumId = abstractNumIdMap.TryGetValue(fromAbstractNumIdRef.Value, out var mapped)
                    ? mapped
                    : fromAbstractNumIdRef.Value;

                var existingNum = toNumberingXDoc.Root!
                    .Elements(W.num)
                    .FirstOrDefault(e => GetIntAttribute(e, W.numId) == fromNumId);

                if (IsOwn(num))
                {
                    // A definition only the source's own lists use is copied for them. One the source shares with
                    // another of its lists, as Word numbers two instances of one definition, keeps sharing it here:
                    // the items of the new instance go on counting from that list's (issue #1955).
                    int? ownDefinition = resolvedDefinitions.TryGetValue(fromAbstractNumIdRef.Value, out var shared)
                        ? shared : CopyOfDefinition(fromAbstractNumIdRef.Value);
                    if (ownDefinition is not { } ownDefinitionId)
                        continue; // A dangling reference: nothing to copy.
                    var ownNumId = existingNum == null ? fromNumId.Value : nextNumId();
                    var ownCopy = new XElement(num);
                    ownCopy.SetAttributeValue(W.numId, ownNumId);
                    ownCopy.Element(W.abstractNumId)!.SetAttributeValue(W.val, ownDefinitionId);
                    import.Add(ownCopy);
                    if (ownNumId != fromNumId.Value)
                        numIdMap[fromNumId.Value] = ownNumId;
                    continue;
                }

                if (existingNum != null)
                {
                    // The same instance: the same definition, by content (two definitions can be alike, and the
                    // source's then maps to the first of them), and the same level overrides, such as a restart at 5,
                    // as the alignment-aware copy compares them (issue #1949).
                    var existingAbstractNumIdRef = GetIntAttribute(existingNum.Element(W.abstractNumId), W.val);
                    var existingDefinition = toNumberingXDoc.Root!.Elements(W.abstractNum)
                        .FirstOrDefault(e => GetIntAttribute(e, W.abstractNumId) == existingAbstractNumIdRef);
                    var sourceDefinition = fromNumberingXDoc.Root!.Elements(W.abstractNum)
                        .FirstOrDefault(e => GetIntAttribute(e, W.abstractNumId) == fromAbstractNumIdRef);
                    bool sameDefinition = existingAbstractNumIdRef == mappedAbstractNumId ||
                        existingDefinition is not null && sourceDefinition is not null &&
                        XNode.DeepEquals(normalized(existingDefinition), normalized(sourceDefinition));
                    if (sameDefinition &&
                        XNode.DeepEquals(NormalizeNumOverridesForComparison(existingNum), NormalizeNumOverridesForComparison(num)))
                    {
                        if (existingAbstractNumIdRef is { } same)
                            resolvedDefinitions.TryAdd(fromAbstractNumIdRef.Value, same);
                        continue;
                    }
                    // Another definition or other overrides - need a new numId. Other overrides on the same definition
                    // are a restart of the list, which goes on the list's own definition, as Word writes one. Another
                    // definition gets one of its own unless the copy has just added it: one alike a definition already
                    // here would share that list's count (issue #1955).
                    int? definition = sameDefinition ? existingAbstractNumIdRef
                        : importedDefinitions.Contains(mappedAbstractNumId) ? mappedAbstractNumId
                        : CopyOfDefinition(fromAbstractNumIdRef.Value);
                    if (definition is null)
                        continue; // A dangling reference: nothing to copy.
                    var newNumId = nextNumId();
                    resolvedDefinitions.TryAdd(fromAbstractNumIdRef.Value, definition.Value);
                    var cloned = new XElement(num);
                    cloned.SetAttributeValue(W.numId, newNumId);
                    var abstractNumIdElement = cloned.Element(W.abstractNumId);
                    if (abstractNumIdElement != null)
                        abstractNumIdElement.SetAttributeValue(W.val, definition.Value);
                    import.Add(cloned);
                    numIdMap[fromNumId.Value] = newNumId;
                }
                else
                {
                    // No existing num with this ID, copy with remapped abstractNumId
                    // An unused instance matched by content does not make a new list a continuation.
                    if (importedDefinitions.Contains(mappedAbstractNumId))
                        resolvedDefinitions.TryAdd(fromAbstractNumIdRef.Value, mappedAbstractNumId);
                    var cloned = new XElement(num);
                    if (mappedAbstractNumId != fromAbstractNumIdRef.Value)
                    {
                        var abstractNumIdElement = cloned.Element(W.abstractNumId);
                        if (abstractNumIdElement != null)
                            abstractNumIdElement.SetAttributeValue(W.val, mappedAbstractNumId);
                    }
                    import.Add(cloned);
                }
            }

            toNumberingPart.PutXDocument(toNumberingXDoc);
            return numIdMap;
        }

        /// <summary>
        /// Alignment-aware numbering import (the IR diff renderer's variant of
        /// <see cref="CopyMissingNumberingFromOneDocToAnother"/>). Word's compare output gives every
        /// imported foreign list instance its own FRESH cloned <c>w:abstractNum</c>; it never
        /// deduplicates an imported definition onto a content-equal destination abstractNum. That
        /// matters because LibreOffice keys list COUNTERS by abstractNumId — mapping two different
        /// list instances (one destination-native, one imported) onto one shared abstractNum makes it
        /// CONTINUE numbering across them where Word's output RESTARTS each list. The one exception
        /// is a source list that is genuinely the SAME list as a surviving destination list:
        /// <paramref name="alignedNumIdPairs"/> carries (source numId, destination numId) pairs
        /// harvested from paragraph pairs the diff aligned as present on BOTH sides; when such a
        /// pair exists and the two definitions agree, the destination definition is reused so the
        /// counter continues across an inserted item joining that list (recording a numId rebind
        /// when the two ids differ). Imported instances preserve the SOURCE document's own
        /// num→abstractNum topology (source nums sharing one abstract share its clone), so the
        /// accepted output renders like the source document.
        /// <para>The fresh-clone rule applies only to instances surviving output content actually
        /// REFERENCES (<paramref name="usedFromNumIds"/>; null ⇒ all). An unreferenced source
        /// definition cannot exhibit the counter defect, so it keeps the legacy content-dedup
        /// treatment — forking it would only duplicate definitions (and any schema noise they
        /// carry) to no rendering effect.</para>
        /// </summary>
        private static Dictionary<int, int> CopyNumberingPreservingListIdentity(
            XDocument fromNumberingXDoc, XDocument toNumberingXDoc, NumberingChildImport import,
            IReadOnlyCollection<(int FromNumId, int ToNumId)> alignedNumIdPairs,
            IReadOnlySet<int>? usedFromNumIds, Func<XElement, XElement> normalized)
        {
            var numIdMap = new Dictionary<int, int>();

            var nextAbstractId = AllocateIds(fromNumberingXDoc, toNumberingXDoc, W.abstractNum, W.abstractNumId);
            var nextNumId = AllocateIds(fromNumberingXDoc, toNumberingXDoc, W.num, W.numId);

            static XElement? FindAbstract(XDocument numberingXDoc, int id) => numberingXDoc.Root!
                .Elements(W.abstractNum)
                .FirstOrDefault(e => GetIntAttribute(e, W.abstractNumId) == id);

            static XElement? FindNum(XDocument numberingXDoc, int id) => numberingXDoc.Root!
                .Elements(W.num)
                .FirstOrDefault(e => GetIntAttribute(e, W.numId) == id);

            // One clone per SOURCE abstractNum, not per instance: source nums that shared an
            // abstract keep sharing its clone, preserving the source's own counter topology.
            // Forked (used) and deduped (unused) resolutions are cached separately — a used
            // instance must never land on a content-matched destination abstract.
            var forkedAbstractIds = new Dictionary<int, int>();
            var dedupedAbstractIds = new Dictionary<int, int>();

            int ResolveTargetAbstractId(XElement fromAbstract, int fromAbstractId, bool allowContentDedup)
            {
                var cache = allowContentDedup ? dedupedAbstractIds : forkedAbstractIds;
                if (cache.TryGetValue(fromAbstractId, out var cached))
                    return cached;

                if (allowContentDedup)
                {
                    var normalizedFrom = normalized(fromAbstract);
                    var matchingByContent = toNumberingXDoc.Root!
                        .Elements(W.abstractNum)
                        .FirstOrDefault(e => XNode.DeepEquals(normalized(e), normalizedFrom));
                    var matchingId = matchingByContent == null
                        ? null
                        : GetIntAttribute(matchingByContent, W.abstractNumId);
                    if (matchingId != null)
                    {
                        cache[fromAbstractId] = matchingId.Value;
                        return matchingId.Value;
                    }
                }

                var targetId = FindAbstract(toNumberingXDoc, fromAbstractId) == null
                    ? fromAbstractId
                    : nextAbstractId();
                var clonedAbstract = new XElement(fromAbstract);
                clonedAbstract.SetAttributeValue(W.abstractNumId, targetId);
                import.Add(clonedAbstract);
                cache[fromAbstractId] = targetId;
                return targetId;
            }

            // A second instance of an aligned definition continues the same count, in either XML order.
            var continued = new Dictionary<int, int>();
            foreach (var (source, target) in alignedNumIdPairs.OrderBy(pair => pair.FromNumId != pair.ToNumId))
            {
                if (GetIntAttribute(FindNum(fromNumberingXDoc, source)?.Element(W.abstractNumId), W.val) is int sourceId &&
                    GetIntAttribute(FindNum(toNumberingXDoc, target)?.Element(W.abstractNumId), W.val) is int targetId &&
                    NumberAlike(fromNumberingXDoc, source, toNumberingXDoc, target, normalized))
                    continued.TryAdd(sourceId, targetId);
            }

            foreach (var num in fromNumberingXDoc.Root!.Elements(W.num).ToList())
            {
                var fromNumId = GetIntAttribute(num, W.numId);
                var fromAbstractRef = GetIntAttribute(num.Element(W.abstractNumId), W.val);
                if (fromNumId == null || fromAbstractRef == null)
                    continue; // Skip malformed elements

                var fromAbstract = FindAbstract(fromNumberingXDoc, fromAbstractRef.Value);
                if (fromAbstract == null)
                    continue; // Dangling source reference — nothing to import (the caller's repair pass owns refs)

                var normalizedFrom = normalized(fromAbstract);
                var normalizedOverrides = NormalizeNumOverridesForComparison(num);

                // Identity test: this source instance is "the same list" as a destination instance
                // when the diff aligned at least one surviving paragraph pair carrying both numIds
                // AND the definitions agree, with the instances' own level overrides (a list
                // restarted at 5). Prefer the same-id pairing (no rebind needed), then the smallest
                // destination id, for determinism.
                int? sameListNumId = null;
                foreach (var candidateId in alignedNumIdPairs
                             .Where(p => p.FromNumId == fromNumId.Value)
                             .Select(p => p.ToNumId)
                             .Distinct()
                             .OrderBy(id => id == fromNumId.Value ? 0 : 1)
                             .ThenBy(id => id))
                {
                    var candidateNum = FindNum(toNumberingXDoc, candidateId);
                    if (candidateNum == null)
                        continue;
                    var candidateAbstractRef = GetIntAttribute(candidateNum.Element(W.abstractNumId), W.val);
                    if (candidateAbstractRef == null)
                        continue;
                    var candidateAbstract = FindAbstract(toNumberingXDoc, candidateAbstractRef.Value);
                    if (candidateAbstract != null &&
                        XNode.DeepEquals(normalized(candidateAbstract), normalizedFrom) &&
                        XNode.DeepEquals(NormalizeNumOverridesForComparison(candidateNum), normalizedOverrides))
                    {
                        sameListNumId = candidateId;
                        break;
                    }
                }

                if (sameListNumId != null)
                {
                    // Same list: keep the destination definition so the counter continues.
                    if (sameListNumId.Value != fromNumId.Value)
                        numIdMap[fromNumId.Value] = sameListNumId.Value;
                    continue;
                }

                var isUsed = usedFromNumIds == null || usedFromNumIds.Contains(fromNumId.Value);
                var targetAbstractId = isUsed && !num.Elements(W.lvlOverride).Any() &&
                    continued.TryGetValue(fromAbstractRef.Value, out var shared)
                    ? shared
                    : ResolveTargetAbstractId(fromAbstract, fromAbstractRef.Value, allowContentDedup: !isUsed);

                int targetNumId;
                var existingNum = FindNum(toNumberingXDoc, fromNumId.Value);
                if (existingNum == null)
                {
                    targetNumId = fromNumId.Value;
                }
                else
                {
                    // The destination already carries this exact instance: the same definition and the same restarts.
                    // A list only a paragraph style numbers counts as unused, as no paragraph names it, so its restart
                    // reaches here with the destination's own definition (issue #1955).
                    if (GetIntAttribute(existingNum.Element(W.abstractNumId), W.val) == targetAbstractId &&
                        XNode.DeepEquals(NormalizeNumOverridesForComparison(existingNum), normalizedOverrides))
                        continue;
                    targetNumId = nextNumId();
                    numIdMap[fromNumId.Value] = targetNumId;
                }

                var clonedNum = new XElement(num);
                clonedNum.SetAttributeValue(W.numId, targetNumId);
                var abstractNumIdElement = clonedNum.Element(W.abstractNumId);
                if (abstractNumIdElement != null)
                    abstractNumIdElement.SetAttributeValue(W.val, targetAbstractId);
                import.Add(clonedNum);
            }

            return numIdMap;
        }

        /// <summary>
        /// Adds cloned <c>w:abstractNum</c> and <c>w:num</c> definitions to the destination numbering part, each
        /// with the picture bullets its levels name. A level points at its bullet by id
        /// (<c>w:lvlPicBulletId</c> → <c>w:numPicBullet</c>), and the bullet points at its image through a
        /// relationship of the numbering part, so a definition copied alone names a bullet the destination
        /// does not have and Word refuses the package (issue #1700). One source bullet is copied once however
        /// many levels use it.
        /// </summary>
        private sealed class NumberingChildImport(
            NumberingDefinitionsPart fromNumberingPart, NumberingDefinitionsPart toNumberingPart,
            Package fromPackage, Package toPackage)
        {
            private readonly XElement _from = fromNumberingPart.GetXDocument().Root!;
            private readonly XElement _to = toNumberingPart.GetXDocument().Root!;
            private readonly Dictionary<string, string> _pictureBulletIds = new(StringComparer.Ordinal);

            /// <summary>Adds <paramref name="clone"/>, a copy of a source definition already carrying its
            /// destination id.</summary>
            public void Add(XElement clone)
            {
                foreach (var reference in clone.Descendants(W.lvlPicBulletId).ToList())
                {
                    // The source has no such bullet: the level keeps its w:lvlText marker instead.
                    if (ImportPictureBullet((string?)reference.Attribute(W.val)) is { } id)
                        reference.SetAttributeValue(W.val, id);
                    else
                        reference.Remove();
                }
                WordprocessingMLUtil.InsertNumberingChildInOrder(_to, clone);
            }

            private string? ImportPictureBullet(string? fromId)
            {
                if (fromId == null)
                    return null;
                if (_pictureBulletIds.TryGetValue(fromId, out var imported))
                    return imported;
                var fromBullet = _from.Elements(W.numPicBullet)
                    .FirstOrDefault(b => (string?)b.Attribute(W.numPicBulletId) == fromId);
                if (fromBullet == null)
                    return null;

                // The destination's own bullet under this id may be another picture, so the copy takes the
                // next free id rather than sharing it.
                var taken = _to.Elements(W.numPicBullet).ToList();
                var id = taken.Any(b => (string?)b.Attribute(W.numPicBulletId) == fromId)
                    ? (taken.Max(b => GetIntAttribute(b, W.numPicBulletId) ?? 0) + 1)
                        .ToString(CultureInfo.InvariantCulture)
                    : fromId;
                var bullet = new XElement(fromBullet);
                bullet.SetAttributeValue(W.numPicBulletId, id);
                MoveRelatedPartsToDestination(
                    fromPackage.GetPart(fromNumberingPart.Uri), toPackage.GetPart(toNumberingPart.Uri), bullet,
                    skipDanglingRelationships: true);
                WordprocessingMLUtil.InsertNumberingChildInOrder(_to, bullet);
                // Word names the first picture bullet's shape _x0000_i1025 in every document.
                DrawingIds.RenumberVmlIds(_to);
                return _pictureBulletIds[fromId] = id;
            }
        }

        /// <summary>Allocate fresh ids above both documents' ids when possible. If a writer already used the
        /// highest id, fill positive gaps instead. Reserve even source ids we have not copied yet, including those
        /// of later reviewers. Never wrap to a negative id or silently drop a list (issues #1949, #1955).</summary>
        private static Func<int> AllocateIds(XDocument from, XDocument to, XName element, XName attribute,
            IReadOnlySet<int>? reserved = null)
        {
            var taken = from.Root!.Elements(element).Concat(to.Root!.Elements(element))
                .Select(e => GetIntAttribute(e, attribute)).OfType<int>().ToHashSet();
            if (reserved is not null)
                taken.UnionWith(reserved);
            long next = Math.Max(0, taken.DefaultIfEmpty().Max()) + 1L;
            return () =>
            {
                if (next > int.MaxValue)
                    next = 1;
                while (next <= int.MaxValue && !taken.Add((int)next))
                    next++;
                if (next > int.MaxValue)
                    throw new InvalidOperationException($"No positive {attribute.LocalName} remains for a numbering import.");
                return (int)next++;
            };
        }

        /// <summary>
        /// Safely extracts an integer value from an XAttribute.
        /// </summary>
        private static int? GetIntAttribute(XElement? element, XName attributeName)
        {
            if (element == null)
                return null;
            var attr = element.Attribute(attributeName);
            if (attr == null)
                return null;
            if (int.TryParse(attr.Value, out var result))
                return result;
            return null;
        }

        /// <summary>
        /// Normalizes an abstractNum element for comparison by removing ID-based attributes
        /// that don't affect the functional behavior of the numbering definition, and how its XML
        /// is written, so a re-indented or re-serialized numbering part defines the same lists
        /// (issues #1939, #1941).
        /// </summary>
        private static XElement NormalizeAbstractNumForComparison(XElement abstractNum, Ir.IrDocument? document = null)
        {
            var normalized = new XElement(abstractNum);
            Ir.IrHasher.NormalizeForComparison(normalized);
            // Remove attributes/elements that shouldn't affect functional comparison
            normalized.Attribute(W.abstractNumId)?.Remove();
            // nsid is a unique identifier that may differ between documents
            normalized.Element(W.nsid)?.Remove();
            // tmpl is auto-generated and may differ
            normalized.Element(W.tmpl)?.Remove();
            // Word 2013 and later write w15:restartNumberingAfterBreak="0" on every definition they save. Switched off
            // it means what its absence means; switched on (numbering restarts in each section, [MS-DOCX] 2.5.2.1) it is
            // one setting however it is written (issue #1955).
            if (normalized.Attribute(W15.w15 + "restartNumberingAfterBreak") is { } restartAfterBreak)
            {
                if (WordprocessingMLUtil.OnOffValue(restartAfterBreak.Value) == false)
                    restartAfterBreak.Remove();
                else if (WordprocessingMLUtil.OnOffValue(restartAfterBreak.Value) == true)
                    restartAfterBreak.Value = "1";
            }
            // Markup that changes no numbers, which writers add or drop on re-save (issue #1955): the list type, which
            // numbers differently only when single-level (every item then takes the first level, as Docxodus's list
            // numbering reads it, after Word); and, on each level, w:tentative (a level saved but not yet used) and
            // w:tplc (where an application's user interface shows the level), both of which ECMA-376 Part 1, 17.9.6,
            // keeps out of the document's content, an alignment of left or start, which is what none means, and a tab
            // after the number, which is what no w:suff means.
            if ((string?)normalized.Element(W.multiLevelType)?.Attribute(W.val) != "singleLevel")
                normalized.Element(W.multiLevelType)?.Remove();
            foreach (var level in normalized.Elements(W.lvl))
            {
                var properties = level.Element(W.pPr);
                if (properties?.Element(W.bidi) is null && properties?.Element(W.ind) is { } indent &&
                    indent.Attribute(W.start) is { } start && indent.Attribute(W.left) is null)
                {
                    indent.SetAttributeValue(W.left, start.Value);
                    start.Remove();
                    Ir.IrHasher.NormalizeForComparison(indent);
                }
                NormalizeNumberFont(document, abstractNum, level);
                level.Attribute(W.tentative)?.Remove();
                level.Attribute(W.tplc)?.Remove();
                if ((string?)level.Element(W.lvlJc)?.Attribute(W.val) is "left" or "start")
                    level.Element(W.lvlJc)!.Remove();
                if ((string?)level.Element(W.suff)?.Attribute(W.val) == "tab")
                    level.Element(W.suff)!.Remove();
            }
            return normalized;
        }

        // Compare Latin number labels by the face they use. A level with mixed inherited
        // fonts must stay distinct from one that forces the same face on every item.
        private static void NormalizeNumberFont(Ir.IrDocument? document, XElement definition, XElement level)
        {
            if (document is null || GetIntAttribute(definition, W.abstractNumId) is not int id ||
                GetIntAttribute(level, W.ilvl) is not int depth ||
                (string?)level.Element(W.numFmt)?.Attribute(W.val) is not ("decimal" or "lowerLetter" or "upperLetter" or "lowerRoman" or "upperRoman") ||
                (string?)level.Element(W.lvlText)?.Attribute(W.val) is not { } label || label.Any(c => c > 127))
                return;

            var run = level.Element(W.rPr);
            var fonts = run?.Element(W.rFonts);
            if (fonts?.HasAttributes == true)
            {
                if (fonts.Attribute(W.ascii) is { } face && fonts.Attribute(W.hAnsi)?.Value == face.Value)
                    fonts.Attribute(W.hAnsi)!.Remove();
                return;
            }
            var inherited = NumberFonts.GetValue(document, InheritedNumberFonts).GetValueOrDefault((id, depth));
            if (inherited is null)
                return;
            if (run is null)
                level.Add(run = new XElement(W.rPr));
            if (fonts is null)
                run.AddFirst(fonts = new XElement(W.rFonts));
            fonts.SetAttributeValue(W.ascii, inherited);
        }

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Ir.IrDocument,
            Dictionary<(int Id, int Depth), string?>> NumberFonts = new();

        private static Dictionary<(int Id, int Depth), string?> InheritedNumberFonts(Ir.IrDocument document)
        {
            var formats = new Ir.IrEffectiveFormats(document);
            var faces = new Dictionary<(int, int), string?>();
            foreach (var block in document.AnchorIndex.Values)
            {
                if (block is not Ir.IrParagraph { List: { AbstractNumId: { } id } list } item)
                    continue;
                var key = (id, list.Ilvl);
                var mark = item.Source.Element?.Element(W.pPr)?.Element(W.rPr);
                var face = formats.ResolveRun(item, Ir.IrReader.MapRunFormat(mark)).FontAscii;
                faces[key] = faces.TryGetValue(key, out var other) && face != other ? null : face;
            }
            return faces;
        }

        /// <summary>
        /// <see cref="NormalizeAbstractNumForComparison"/> remembered for each definition it is asked for, so one copy
        /// compares every source definition with every destination one without normalizing any of them twice. A copy
        /// adds definitions but never changes one already in place, so a remembered form stays right.
        /// </summary>
        internal static Func<XElement, XElement> AbstractNumComparisonForms(
            XDocument from, Ir.IrDocument? source, Ir.IrDocument? destination)
        {
            var forms = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
            return abstractNum => forms.TryGetValue(abstractNum, out var form)
                ? form
                : forms[abstractNum] = NormalizeAbstractNumForComparison(abstractNum, abstractNum.Document == from ? source : destination);
        }

        /// <summary>The list definition and level overrides used when comparing reviewer changes.</summary>
        internal static string? ListKey(Ir.IrDocument document, int numId, int abstractId)
        {
            var numbering = document.Numbering.Source!;
            var num = numbering.Root?.Elements(W.num).FirstOrDefault(n => GetIntAttribute(n, W.numId) == numId);
            var definition = numbering.Root?.Elements(W.abstractNum).FirstOrDefault(n => GetIntAttribute(n, W.abstractNumId) == abstractId);
            if (num is null || definition is null)
                return null;
            return Ir.IrHasher.CanonicalHash(new XElement(W.numbering,
                NormalizeAbstractNumForComparison(definition, document), NormalizeNumOverridesForComparison(num))).ToString();
        }

        internal static bool NumberAlike(XDocument numbering, int numId, int otherNumId) =>
            NumberAlike(numbering, numId, numbering, otherNumId);

        /// <summary>Whether the instance <paramref name="numId"/> of the numbering part <paramref name="numbering"/> and
        /// the instance <paramref name="otherNumId"/> of <paramref name="otherNumbering"/> number alike: definitions
        /// alike and the same level overrides, as a list of one document reads in another (issue #1955).</summary>
        internal static bool NumberAlike(XDocument numbering, int numId, XDocument otherNumbering, int otherNumId,
            Func<XElement, XElement>? normalized = null)
        {
            normalized ??= definition => NormalizeAbstractNumForComparison(definition);
            static XElement? Num(XDocument part, int id) => part.Root?.Elements(W.num).FirstOrDefault(e => GetIntAttribute(e, W.numId) == id);
            static XElement? Definition(XDocument part, XElement num) => part.Root!.Elements(W.abstractNum).FirstOrDefault(e =>
                GetIntAttribute(e, W.abstractNumId) == GetIntAttribute(num.Element(W.abstractNumId), W.val));
            return Num(numbering, numId) is { } a && Num(otherNumbering, otherNumId) is { } b &&
                Definition(numbering, a) is { } definitionA && Definition(otherNumbering, b) is { } definitionB &&
                XNode.DeepEquals(normalized(definitionA), normalized(definitionB)) &&
                XNode.DeepEquals(NormalizeNumOverridesForComparison(a), NormalizeNumOverridesForComparison(b));
        }

        /// <summary>
        /// The level overrides (<c>w:lvlOverride</c>) a list instance adds to its definition, such as a
        /// restart at 5, for comparison: two instances of one definition are the same list only when
        /// these agree too. How the XML is written is ignored, as for the definitions.
        /// </summary>
        private static XElement NormalizeNumOverridesForComparison(XElement num)
        {
            var normalized = new XElement(W.num, num.Elements(W.lvlOverride));
            Ir.IrHasher.NormalizeForComparison(normalized);
            return normalized;
        }

        internal static XElement MoveRelatedPartsToDestination(PackagePart partOfDeletedContent, PackagePart partInNewDocument,
            XElement contentElement, bool skipDanglingRelationships = false, bool skipHeaderFooterReferences = false)
        {
            var state = new RelatedPartImportState(partOfDeletedContent, partInNewDocument);
            return MoveRelatedPartsToDestination(
                partOfDeletedContent, partInNewDocument, contentElement, state,
                skipDanglingRelationships, skipHeaderFooterReferences);
        }

        /// <summary>
        /// Per-root import state. Reusing one copied destination part for a repeated source target preserves
        /// relationship graphs (including a corrupt cyclic graph) without unbounded recursive cloning.
        /// </summary>
        private sealed class RelatedPartImportState
        {
            // Most package parts are globally identified by their source URI, so copying the same target once
            // correctly preserves sharing and cycles. DiagramDataPart is the exception: its
            // dsp:dataModelExt/@relId is resolved against the *owner that linked the data part*. A shared data
            // part can therefore carry distinct owner-local prebuilt drawing edges. Keep a separate cloned data
            // part for each such source owner instead of letting the first import rewrite the shared copy for all
            // subsequent owners.
            private readonly Dictionary<RelatedPartKey, PackagePart> _destinationsBySourceKey = new();

            private readonly record struct RelatedPartKey(
                Uri SourcePartUri,
                Uri? DiagramDataRelationshipOwnerUri);

            public RelatedPartImportState(PackagePart sourceRoot, PackagePart destinationRoot)
            {
                _destinationsBySourceKey.Add(new RelatedPartKey(sourceRoot.Uri, null), destinationRoot);
            }

            public bool TryGetDestination(
                PackagePart sourcePart, PackagePart sourceOwner, PackageRelationship sourceRelationship,
                [NotNullWhen(true)] out PackagePart? destinationPart) =>
                _destinationsBySourceKey.TryGetValue(
                    GetKey(sourcePart, sourceOwner, sourceRelationship), out destinationPart);

            public void Remember(
                PackagePart sourcePart, PackagePart sourceOwner, PackageRelationship sourceRelationship,
                PackagePart destinationPart) =>
                _destinationsBySourceKey.Add(
                    GetKey(sourcePart, sourceOwner, sourceRelationship), destinationPart);

            private static RelatedPartKey GetKey(
                PackagePart sourcePart, PackagePart sourceOwner, PackageRelationship sourceRelationship) =>
                new(
                    sourcePart.Uri,
                    sourceRelationship.RelationshipType.EndsWith("/diagramData", StringComparison.Ordinal)
                        ? sourceOwner.Uri
                        : null);
        }

        private static XElement MoveRelatedPartsToDestination(
            PackagePart partOfDeletedContent, PackagePart partInNewDocument, XElement contentElement,
            RelatedPartImportState state, bool skipDanglingRelationships, bool skipHeaderFooterReferences)
        {
            var elementsToUpdate = contentElement
                // Recursive graph import can receive an XML-part ROOT (not just a cloned paragraph/drawing).
                // Include that root so a relationship attribute located directly on it is copied/remapped too.
                .DescendantsAndSelf()
                .Where(d => d.Attributes().Any(a => RelationshipAttributeNames.Contains(a.Name)))
                // c:externalData is INCLUDED: skipping it (a leftover from the legacy DetachExternalData
                // flow, which the IR path never runs) left a copied chart part without its own rels —
                // the embedded workbook never came across and the chart's rId dangled, so LibreOffice
                // rendered the chart as a black box. A genuinely dangling externalData rel is skipped
                // (not thrown) below, preserving the legacy callers' tolerance.
                // The IR renderer clones whole blocks (paragraphs), which can carry a w:sectPr with
                // w:headerReference/w:footerReference. Header/footer scopes are NOT diffed, so the LEFT
                // package's parts (already present, same r:ids — both sides derive from one base) are
                // authoritative; importing the RIGHT's would duplicate them as P<guid> parts. The legacy
                // WmlComparer callers only ever pass a w:drawing, so they never opt in (default false).
                .Where(d => !skipHeaderFooterReferences
                            || (d.Name != W.headerReference && d.Name != W.footerReference))
                .ToList();
            foreach (var element in elementsToUpdate)
            {
                var attributesToUpdate = element
                    .Attributes()
                    .Where(a => RelationshipAttributeNames.Contains(a.Name))
                    .ToList();
                foreach (var att in attributesToUpdate)
                {
                    var rId = (string)att;

                    // A DANGLING rId — one that names no relationship at all in this source part — is the trigger.
                    // (Hyperlink/external rels are recreated by the caller BEFORE this runs, so a surviving
                    // unresolvable rId here is genuinely dangling, NOT an external-hyperlink rel.) The old engine
                    // treats that as a corrupt document and fails loudly; only the IR caller, which tolerates a
                    // dangling reference on unchanged-text content, opts into skipping it.
                    if (!partOfDeletedContent.RelationshipExists(rId))
                    {
                        if (skipDanglingRelationships || element.Name == C.externalData)
                            continue;
                        throw new FileFormatException(
                            $"Content references relationship id '{rId}' that does not exist in the source part.");
                    }

                    var relationshipForDeletedPart = partOfDeletedContent.GetRelationship(rId);
                    if (relationshipForDeletedPart == null)
                        throw new FileFormatException("Invalid document");

                    // External and hyperlink relationships have no package part. The old path attempted
                    // Package.GetPart on them, which made a nested chart c:externalData/@r:id detectable
                    // by the IR but impossible to render. Recreate them on the copied XML owner and remap.
                    if (relationshipForDeletedPart.TargetMode == TargetMode.External)
                    {
                        att.Value = ImportExternalRelationship(partInNewDocument, relationshipForDeletedPart);
                        continue;
                    }

                    if (!TryGetInternalTargetPart(partOfDeletedContent, relationshipForDeletedPart, out var relatedPackagePart))
                    {
                        if (skipDanglingRelationships || element.Name == C.externalData)
                            continue;
                        throw new FileFormatException(
                            $"Content relationship '{rId}' does not resolve to a package part.");
                    }

                    att.Value = ImportInternalRelationship(
                        partOfDeletedContent, partInNewDocument, relatedPackagePart, relationshipForDeletedPart,
                        state, skipDanglingRelationships, skipHeaderFooterReferences);
                }
            }
            return contentElement;
        }

        private static string ImportExternalRelationship(
            PackagePart destinationOwner, PackageRelationship sourceRelationship)
        {
            var newRid = NewRelationshipId(destinationOwner);
            destinationOwner.CreateRelationship(
                sourceRelationship.TargetUri, TargetMode.External, sourceRelationship.RelationshipType, newRid);
            return newRid;
        }

        private static string ImportInternalRelationship(
            PackagePart sourceOwner, PackagePart destinationOwner, PackagePart sourceTarget,
            PackageRelationship sourceRelationship, RelatedPartImportState state,
            bool skipDanglingRelationships, bool skipHeaderFooterReferences)
        {
            if (!state.TryGetDestination(sourceTarget, sourceOwner, sourceRelationship, out var destinationTarget))
            {
                destinationTarget = destinationOwner.Package.CreatePart(
                    NewRelatedPartUri(sourceTarget, destinationOwner.Package), sourceTarget.ContentType);
                state.Remember(sourceTarget, sourceOwner, sourceRelationship, destinationTarget);
                using (var oldPartStream = sourceTarget.GetStream())
                using (var newPartStream = destinationTarget.GetStream())
                    FileUtils.CopyStream(oldPartStream, newPartStream);

                FixupCopiedXmlPart(
                    sourceOwner, destinationOwner, sourceTarget, destinationTarget, sourceRelationship, state,
                    skipDanglingRelationships, skipHeaderFooterReferences);
            }

            var newRid = NewRelationshipId(destinationOwner);
            destinationOwner.CreateRelationship(
                destinationTarget.Uri, TargetMode.Internal, sourceRelationship.RelationshipType, newRid);
            return newRid;
        }

        private static void FixupCopiedXmlPart(
            PackagePart sourceOwner, PackagePart destinationOwner, PackagePart sourcePart, PackagePart copiedPart,
            PackageRelationship sourceRelationship, RelatedPartImportState state,
            bool skipDanglingRelationships, bool skipHeaderFooterReferences)
        {
            if (!copiedPart.ContentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase))
                return;

            XDocument copiedXDoc;
            try
            {
                using var stream = copiedPart.GetStream();
                copiedXDoc = XDocument.Load(stream);
            }
            catch (Exception e) when (e is System.Xml.XmlException or ArgumentException)
            {
                // A readable malformed XML part receives a raw-byte identity in IrDrawingGraphHasher. It was
                // already copied intact; skipping recursive fixup keeps Compare total and lets Accept/Reject
                // retain its exact source bytes instead of turning a detected change into an import failure.
                return;
            }

            if (copiedXDoc.Root is null)
                return;

            MoveRelatedPartsToDestination(
                sourcePart, copiedPart, copiedXDoc.Root, state,
                skipDanglingRelationships, skipHeaderFooterReferences);
            // FileMode.Create TRUNCATES. The plain GetStream() overload opens OpenOrCreate, so a rewrite
            // shorter than the bytes just copied in leaves the tail of the original behind and the part stops
            // parsing. Remapping only ever GREW a part while relationship ids were "R" + a 32-character Guid;
            // with the deterministic ids (see NewRelationshipId) a fixed-up part is routinely shorter.
            using (var stream = copiedPart.GetStream(FileMode.Create, FileAccess.Write))
                copiedXDoc.SaveLf(stream);

            // SmartArt's PREBUILT drawing rides an extension inside the DATA part (dsp:dataModelExt/@relId)
            // whose relationship lives on the owner that linked the data part, not the data part itself.
            if (sourceRelationship.RelationshipType.EndsWith("/diagramData", StringComparison.Ordinal))
            {
                ChaseDiagramDataModelExt(
                    sourceOwner, destinationOwner, copiedPart, state,
                    skipDanglingRelationships, skipHeaderFooterReferences);
            }
        }

        private static bool TryGetInternalTargetPart(
            PackagePart sourceOwner, PackageRelationship relationship, [NotNullWhen(true)] out PackagePart? targetPart)
        {
            try
            {
                var targetUri = PackUriHelper.ResolvePartUri(
                    new Uri(sourceOwner.Uri.ToString(), UriKind.RelativeOrAbsolute),
                    new Uri(relationship.TargetUri.ToString(), UriKind.RelativeOrAbsolute));
                if (sourceOwner.Package.PartExists(targetUri))
                {
                    targetPart = sourceOwner.Package.GetPart(targetUri);
                    return true;
                }
            }
            catch (ArgumentException)
            {
                // Treat a malformed internal target like the other dangling relationship forms above.
            }

            targetPart = null;
            return false;
        }

        /// <summary>
        /// Deterministic destination name for an imported part, keeping the historic "P" + 32 lowercase hex
        /// shape. A fresh <c>Guid</c> here used to churn the name of every imported media/diagram part on
        /// every run, and that churn propagated into <c>document.xml</c>, the <c>_rels</c> and the
        /// <c>[Content_Types].xml</c> overrides — so a redline that imported media was never byte-reproducible,
        /// contrary to what <see cref="Ir.Diff.IrDiffSettings.Deterministic"/> promises.
        ///
        /// The address is taken over the SOURCE part's bytes, not the copy's: an XML part is fixed up AFTER
        /// it is copied, and that fixup embeds the names of the parts below it, so the copy's own bytes are
        /// not yet known when the name has to be chosen. Identical source bytes therefore land on one name,
        /// and the lowest free "-N" suffix separates copies that must stay distinct anyway — a second import
        /// of the same source part (each cloned block imports under its own <see cref="RelatedPartImportState"/>)
        /// or the per-owner diagram-data rule that state documents. The suffix is stable because the import
        /// walk is document-ordered.
        /// </summary>
        private static Uri NewRelatedPartUri(PackagePart sourcePart, Package destinationPackage)
        {
            var uriSplit = sourcePart.Uri.ToString().Split('/');
            var last = uriSplit[uriSplit.Length - 1].Split('.');
            var stem = uriSplit.PtSkipLast(1).Select(p => p + "/").StringConcatenate() +
                "P" + ContentAddress(sourcePart);
            var extension = last.Length == 2 ? "." + last[1] : string.Empty;
            var kind = sourcePart.Uri.IsAbsoluteUri ? UriKind.Absolute : UriKind.Relative;

            var candidate = new Uri(stem + extension, kind);
            for (var n = 1; destinationPackage.PartExists(candidate); n++)
                candidate = new Uri(
                    stem + "-" + n.ToString(CultureInfo.InvariantCulture) + extension, kind);
            return candidate;
        }

        /// <summary>Lowercase hex SHA-256 of a part's bytes, truncated to the 32 characters the
        /// replaced <c>Guid</c> occupied. Collision only costs a "-N" suffix, never correctness.</summary>
        private static string ContentAddress(PackagePart part)
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            return Convert.ToHexStringLower(SHA256.HashData(stream)).Substring(0, 32);
        }

        /// <summary>
        /// Deterministic relationship id: the lowest free "R"+ordinal on the owner that will carry the
        /// relationship. Relationship ids are part-scoped, so clearing the ids already on this one owner is
        /// enough for validity, and the result is reproducible where the replaced <c>Guid</c> was not.
        /// Same probe shape as <c>IrMarkupRenderer.FreshRelationshipId</c>.
        /// </summary>
        private static string NewRelationshipId(PackagePart destinationOwner)
        {
            var n = 1;
            string candidate;
            do
            {
                candidate = "R" + n++.ToString(CultureInfo.InvariantCulture);
            }
            while (destinationOwner.RelationshipExists(candidate));
            return candidate;
        }

        /// <summary>See the call site: copy the MS-2007 prebuilt diagram drawing referenced by the
        /// copied data part's <c>dsp:dataModelExt/@relId</c> (resolved against the top-level source
        /// part) and rewire the attribute. A dangling or absent extension is skipped gracefully.</summary>
        private static void ChaseDiagramDataModelExt(
            PackagePart topLevelSourcePart, PackagePart partInNewDocument, PackagePart copiedDataPart,
            RelatedPartImportState state, bool skipDanglingRelationships, bool skipHeaderFooterReferences)
        {
            XNamespace dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
            XDocument dataXDoc;
            try
            {
                using var s = copiedDataPart.GetStream();
                dataXDoc = XDocument.Load(s);
            }
            catch (Exception e) when (e is System.Xml.XmlException or ArgumentException)
            {
                return;
            }

            bool changed = false;
            foreach (var ext in dataXDoc.Descendants(dsp + "dataModelExt").ToList())
            {
                var relId = (string?)ext.Attribute("relId");
                if (string.IsNullOrEmpty(relId) || !topLevelSourcePart.RelationshipExists(relId))
                    continue;
                var rel = topLevelSourcePart.GetRelationship(relId);
                if (rel is null)
                    continue;

                if (rel.TargetMode == TargetMode.External)
                {
                    ext.SetAttributeValue("relId", ImportExternalRelationship(partInNewDocument, rel));
                    changed = true;
                    continue;
                }

                if (!TryGetInternalTargetPart(topLevelSourcePart, rel, out var srcPart))
                    continue;
                ext.SetAttributeValue(
                    "relId",
                    ImportInternalRelationship(
                        topLevelSourcePart, partInNewDocument, srcPart, rel, state,
                        skipDanglingRelationships, skipHeaderFooterReferences));
                changed = true;
            }

            if (changed)
                using (var s = copiedDataPart.GetStream(FileMode.Create, FileAccess.Write))
                    dataXDoc.SaveLf(s);
        }

}
