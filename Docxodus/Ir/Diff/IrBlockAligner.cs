#nullable enable

using System;
using System.Collections.Generic;
using System.Linq;
using Docxodus.Ir;

namespace Docxodus.Ir.Diff;

/// <summary>
/// M2.1 block-level alignment engine. Aligns two documents' BODY block lists into a typed
/// <see cref="IrBlockAlignment"/> using unique-hash anchoring (histogram-diff style) plus a
/// longest-increasing-subsequence spine, with moves falling out of the anchoring by construction.
/// </summary>
/// <remarks>
/// <para><b>Granularity.</b> Tables, section breaks, block-level content controls, and opaque blocks align as
/// WHOLE units — keyed on their <c>ContentHash</c>/<c>FormatFingerprint</c> like any other block. Row/cell-level
/// table alignment is M2.2+; block content controls deliberately remain atomic so their OOXML envelope is never
/// reconstructed from independently aligned descendants.</para>
/// <para><b>Settings.</b> <see cref="IrDiffSettings"/> is accepted for surface stability /
/// future-proofing; M2.1 alignment keys purely on the reader-computed hashes and does not consult
/// the settings. (The token diff that M2.2 runs inside <see cref="IrAlignmentKind.Modified"/> gaps
/// is where the settings start to matter.)</para>
/// <para><b>Determinism.</b> All sorts are stable / total-ordered by integer index; no dictionary
/// iteration order is observed (dictionaries are used only for O(1) lookup, never enumerated for
/// output). Two <see cref="Align"/> calls on the same inputs produce sequence-equal entries.</para>
/// </remarks>
internal static class IrBlockAligner
{
    /// <summary>
    /// Align the body block lists of <paramref name="left"/> and <paramref name="right"/>.
    /// </summary>
    /// <param name="similarity">The scorer to use, for a caller that wants to read its
    /// <see cref="IrBlockSimilarity.ScoreCalls"/> afterwards; a fresh one when omitted.</param>
    public static IrBlockAlignment Align(
        IrDocument left, IrDocument right, IrDiffSettings settings, IrBlockSimilarity? similarity = null)
        => AlignBlocks(left.Body.Blocks, right.Body.Blocks, settings, markBodyFullRewriteGaps: true, similarity);

    /// <summary>
    /// Align two raw block lists (M2.2 Task 4 generalization). The public <see cref="Align"/> calls this
    /// with the bodies; <see cref="IrTableDiffer"/> calls it on a table CELL's block list to recurse the
    /// same machinery into cell contents. Identical semantics — anchoring, LIS spine, gap fill, fuzzy
    /// moves — just over an arbitrary block list rather than a document body.
    /// </summary>
    public static IrBlockAlignment AlignBlocks(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks, IrDiffSettings settings)
        => AlignBlocks(leftBlocks, rightBlocks, settings, markBodyFullRewriteGaps: false);

    /// <summary>
    /// Shared block-list implementation. Only the document-body entry point enables
    /// <paramref name="markBodyFullRewriteGaps"/>: a full lexical 1×1 rewrite in a cell, textbox,
    /// note, header, or footer keeps the normal Word-shaped seam.
    /// </summary>
    private static IrBlockAlignment AlignBlocks(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks, IrDiffSettings settings,
        bool markBodyFullRewriteGaps, IrBlockSimilarity? similarity = null)
    {
        // M2.2 Task 3: settings now drive similarity-based in-gap pairing + cross-gap fuzzy moves.
        // One per-call similarity scorer carries the tokenization cache (each block tokenized at most
        // once across all the candidate-pair scorings below).
        similarity ??= new IrBlockSimilarity(settings);

        int nLeft = leftBlocks.Count;
        int nRight = rightBlocks.Count;

        // leftKind[i] / rightKind[j] hold the kind once a block is consumed (anchor or gap fill);
        // null means "still free". leftMatch[i] = the right index it paired with (or -1).
        var leftKind = new IrAlignmentKind?[nLeft];
        var rightKind = new IrAlignmentKind?[nRight];
        var leftMatch = new int[nLeft];
        var rightMatch = new int[nRight];
        Array.Fill(leftMatch, -1);
        Array.Fill(rightMatch, -1);

        // --- Anchor pass A: key (ContentHash, FormatFingerprint), unique-each-side → candidate Unchanged.
        // --- Anchor pass B: key ContentHash alone (over A-unpaired), unique-each-side → Unchanged or
        //     FormatOnly decided by FormatEqual (boundary-normalized modeled-only under ModeledOnly; the
        //     stored fingerprint under Full). M2.2 Task 4: this is where unmodeled-rPr noise that flipped
        //     the stored fingerprint (lang/bCs/iCs/…) is reclassified Unchanged instead of FormatOnly.
        var candidates = new List<Candidate>();
        var shortExactPairs = settings.MinimumAnchorWordCount > 0 ? new List<(int Left, int Right)>() : null;
        CollectAnchors(leftBlocks, rightBlocks, KeyAB, IrAlignmentKind.Unchanged,
            leftMatch, rightMatch, candidates, settings, similarity, shortExactPairs);
        CollectAnchors(leftBlocks, rightBlocks, KeyContentOnly, IrAlignmentKind.FormatOnly,
            leftMatch, rightMatch, candidates, settings, similarity, shortExactPairs);

        // --- Spine: longest increasing subsequence over candidates (sorted by left index) by right
        // index. On-spine candidates keep their anchor kind (Unchanged/FormatOnly); off-spine become a
        // plain move when format-equal, or a move-and-modify when the content-equal pair has a format delta.
        candidates.Sort((a, b) => a.LeftIndex.CompareTo(b.LeftIndex));
        var onSpine = LongestIncreasingSubsequence(candidates);

        // A reorder can have SEVERAL longest spines (e.g. [A, table, B] → [A, B, table]: keeping {A, table}
        // or {A, B} both cost one relocation). When the arbitrary patience-sort pick relocates a heavy,
        // STRUCTURAL block (a table / section break / opaque block) that an equal-length spine could instead
        // anchor, re-pick the spine that keeps the most structural blocks anchored — so the lighter PARAGRAPH
        // is the one relocated. Beyond producing cleaner 2-way markup, this is what lets a paragraph move that
        // crosses a table boundary compose in the N-way consolidate (a spuriously-moved table contests the
        // whole block, blocking per-cell composition of another reviewer's disjoint table edit — issue #229).
        // The guard keeps the common path byte-identical: it fires ONLY when a structural block is off-spine.
        if (AnyOffSpineStructuralBlock(candidates, onSpine, leftBlocks))
            onSpine = LongestIncreasingSubsequencePreferringStructuralAnchors(candidates, leftBlocks, nRight);

        for (int c = 0; c < candidates.Count; c++)
        {
            var cand = candidates[c];
            if (onSpine.Contains(c))
            {
                leftKind[cand.LeftIndex] = cand.AnchorKind;
                rightKind[cand.RightIndex] = cand.AnchorKind;
            }
            else if (leftBlocks[cand.LeftIndex] is IrSdtBlock || rightBlocks[cand.RightIndex] is IrSdtBlock)
            {
                // A block-level content control that relocated must lower to a delete+insert pair, rather
                // than native move markup. Its envelope owns non-run metadata and can only round-trip when
                // rendered as one whole control at each side.  Release the exact-content candidate so the
                // ordinary gap logic emits the two structural operations in their proper locations.
                leftMatch[cand.LeftIndex] = -1;
                rightMatch[cand.RightIndex] = -1;
            }
            else
            {
                // Off-spine content anchor = relocated. A content-equal PARAGRAPH pair can nevertheless carry
                // a modeled format delta (for example, a paragraph moved and made bold). It needs the same
                // in-move token projection as a lexical move-and-edit so the destination can retain the right
                // formatting while rPrChange restores the left formatting on reject. Structural blocks remain
                // plain moves until they have an equivalent reversible format projection.
                var kind = cand.AnchorKind == IrAlignmentKind.FormatOnly &&
                    leftBlocks[cand.LeftIndex] is IrParagraph && rightBlocks[cand.RightIndex] is IrParagraph
                    ? IrAlignmentKind.MovedModified
                    : IrAlignmentKind.Moved;
                leftKind[cand.LeftIndex] = kind;
                rightKind[cand.RightIndex] = kind;
            }
        }

        // A blank spacer never anchors on its own evidence (see ReleaseUnsupportedBlankPairs): a
        // unique blank that the spine pinned between unrelated content is released back to the free
        // pool NOW, so the gap fill sees the single replace region Word processes rather than two
        // halves split at a pilcrow. It may re-pair in the gap fill and is re-judged after it.
        ReleaseUnsupportedBlankPairs(leftBlocks, rightBlocks, similarity, leftKind, rightKind, leftMatch, rightMatch,
            toFreePool: true);

        // --- Gap fill: between consecutive spine pairs (and the head/tail gaps), pair the remaining
        // (non-Moved, non-anchored) left and right blocks. Blocks already consumed as Moved or anchored
        // do NOT participate — they are skipped when walking the gaps.
        //
        // Build the ordered list of spine pairs (left index, right index), both ascending in lockstep.
        // A spine candidate the blank release above returned to the free pool is no longer a pair.
        var spinePairs = onSpine
            .Select(c => (Left: candidates[c].LeftIndex, Right: candidates[c].RightIndex))
            .Where(p => leftMatch[p.Left] == p.Right)
            .OrderBy(p => p.Left)
            .ToList();

        // M2.6: the gap fill records every fired split (one left → N right) and merge (N left → one
        // right) group here; EmitEntries consumes them to emit the single Split/Merge entry per group.
        var splitGroups = new List<(int SingularIndex, List<int> PluralIndexes)>();
        var mergeGroups = new List<(int SingularIndex, List<int> PluralIndexes)>();

        // Body rewrite provenance: an id marks standalone Delete/Insert entries of a 1×1
        // lexical rewrite, or a short positional Modified pair that must render whole.
        // Nested callers use the same engine with marking disabled, so their normal seam behavior is
        // byte-for-byte unchanged — and do not allocate these per-block arrays.
        int?[]? leftBodyFullRewriteGroups = markBodyFullRewriteGaps ? new int?[nLeft] : null;
        int?[]? rightBodyFullRewriteGroups = markBodyFullRewriteGaps ? new int?[nRight] : null;
        int nextBodyFullRewriteGroupId = 1;

        // The blocks of pairs released as rewrites (issue #1739), so that no token stream re-matches them.
        var leftRewrites = new bool[nLeft];
        var rightRewrites = new bool[nRight];

        FillGaps(leftBlocks, rightBlocks, spinePairs, leftKind, rightKind, leftMatch, rightMatch,
            similarity, settings, splitGroups, mergeGroups,
            leftBodyFullRewriteGroups, rightBodyFullRewriteGroups, markBodyFullRewriteGaps,
            ref nextBodyFullRewriteGroupId, leftRewrites, rightRewrites);

        // A renderer emits paired in-place blocks in RIGHT order, so every in-place pairing — one-to-one
        // pairs and split/merge groups alike — must be monotone: crossed pairs accept to the right sequence,
        // but reject leaves their LEFT content in that same right order. SimilarityPair pairs by content
        // rather than position, so this keeps the heaviest order-preserving set in place and lowers the rest
        // to Delete+Insert (issues #288, #1714). It runs BEFORE move detection on purpose: a released pairing
        // that is genuinely a relocation is then re-formed as a Moved/MovedModified by the pass below, which
        // reproduces left order by construction (the source op is emitted at the left position).
        EnforceInPlaceOrderMonotonicity(leftBlocks, rightBlocks, similarity, settings, leftKind,
            rightKind, leftMatch, rightMatch, splitGroups, mergeGroups);

        // Under an anchor minimum, a renumbered label is placed by the content around it (issue #1892): a part of a gap,
        // between two in-place pairs, that holds a label the fill left deleted and one it left inserted that differ only
        // in their numbers is filled again as a gap of its own, where the label meets only the label across from it. The
        // fill of the whole gap had paired them, or left them, before the gap's content pairs, formed afterwards or kept
        // by the crossing cut, divided it. A heading moved or renamed has no such partner, so it keeps its move, or its
        // deletion and insertion. The refill pairs only inside its parts, so a crossing it makes is its own.
        if (settings.MinimumAnchorWordCount > 0 && RefillShortLeftovers(leftBlocks, rightBlocks, leftKind, rightKind,
                leftMatch, rightMatch, similarity, settings, splitGroups, mergeGroups, leftBodyFullRewriteGroups,
                rightBodyFullRewriteGroups, markBodyFullRewriteGaps, ref nextBodyFullRewriteGroupId, leftRewrites, rightRewrites))
            EnforceInPlaceOrderMonotonicity(leftBlocks, rightBlocks, similarity, settings, leftKind, rightKind,
                leftMatch, rightMatch, splitGroups, mergeGroups);

        // The two halves of the blank-support rule, now that every content pairing is known AND
        // monotone (a blank's support must come from pairs that survive the crossing normalization
        // above — a same-identity blank pair that crossed a table pair is no support at all). First
        // the constructive half: a free blank whose preceding diagonal neighbour pair is in place pairs
        // with the free blank across from it, format-equal or not (Word retains a format-differing
        // blank beside matched content with a pPrChange — the gap passes deliberately leave such
        // blanks alone so they cannot claim slots ahead of content). Then the judgement: a blank
        // retains only inside a run of matched content; an unsupported one lowers to Deleted+Inserted
        // so the surrounding insert/delete groups arrange as ONE replace region. Both only add or
        // remove diagonal pairs beside in-place pairs, so monotonicity is preserved.
        PairSupportedBlanks(leftBlocks, rightBlocks, similarity, settings, leftKind, rightKind, leftMatch, rightMatch);
        ReleaseUnsupportedBlankPairs(leftBlocks, rightBlocks, similarity, leftKind, rightKind, leftMatch, rightMatch,
            toFreePool: false);

        // A unique exact paragraph that the anchor minimum kept off the spine is still the same
        // paragraph: when the gap fill left it deleted on one side and inserted on the other, it moved,
        // as it would have as an off-spine anchor (#1817).
        if (shortExactPairs is not null)
        {
            foreach (var (li, rj) in shortExactPairs)
            {
                if (leftKind[li] != IrAlignmentKind.Deleted || rightKind[rj] != IrAlignmentKind.Inserted)
                    continue;
                leftKind[li] = rightKind[rj] = IrAlignmentKind.Moved;
                leftMatch[li] = rj;
                rightMatch[rj] = li;
            }
        }

        // --- Cross-gap fuzzy moves: over the GLOBAL leftover Deleted × Inserted sets (after all gap
        // fill), re-pair similar blocks as Moved / MovedModified. Runs AFTER gap fill so it sees the
        // final Deleted/Inserted leftovers, never blocks already consumed in-place.
        DetectCrossGapMoves(leftBlocks, rightBlocks, leftKind, rightKind, leftMatch, rightMatch, similarity, settings);

        // --- Emit in right order with left-anchored deletion interleave.
        var entries = EmitEntries(leftBlocks, rightBlocks, leftKind, rightKind, leftMatch, rightMatch,
            splitGroups, mergeGroups, leftBodyFullRewriteGroups, rightBodyFullRewriteGroups, leftRewrites, rightRewrites);
        return new IrBlockAlignment(IrNodeList.From(entries));
    }

    // ------------------------------------------------------------------ anchoring

    private readonly record struct Candidate(int LeftIndex, int RightIndex, IrAlignmentKind AnchorKind);

    private static (IrHash, IrHash) KeyAB(IrBlock b) => (b.ContentHash, b.FormatFingerprint);

    // ContentHash-only key, widened to the same tuple shape with a zero second component so the two
    // passes can share CollectAnchors' generic dictionary type without boxing.
    private static (IrHash, IrHash) KeyContentOnly(IrBlock b) => (b.ContentHash, default);

    /// <summary>
    /// Find blocks whose key occurs exactly once on each side (among blocks not already paired),
    /// pairing them up. Pass A (<paramref name="anchorKind"/> = Unchanged, key includes the fingerprint)
    /// only ever pairs exact content+format matches. Pass B (<paramref name="anchorKind"/> = FormatOnly,
    /// ContentHash-only key) pairs content-equal blocks and then DECIDES the kind via
    /// <see cref="FormatEqual"/>: format-equal (boundary-normalized modeled-only under ModeledOnly, the
    /// stored fingerprint under Full) → Unchanged, else FormatOnly. This is what makes unmodeled-rPr
    /// noise that flips the stored fingerprint reclassify as Unchanged under the default policy.
    /// </summary>
    private static void CollectAnchors(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        Func<IrBlock, (IrHash, IrHash)> key, IrAlignmentKind anchorKind,
        int[] leftMatch, int[] rightMatch, List<Candidate> candidates, IrDiffSettings settings,
        IrBlockSimilarity similarity, List<(int Left, int Right)>? shortExactPairs)
    {
        var leftByKey = BuildUniqueIndex(leftBlocks, leftMatch, key);
        var rightByKey = BuildUniqueIndex(rightBlocks, rightMatch, key);

        // Iterate the LEFT blocks in index order (not the dictionary) so output is order-deterministic.
        for (int i = 0; i < leftBlocks.Count; i++)
        {
            if (leftMatch[i] != -1)
                continue;
            var k = key(leftBlocks[i]);
            if (!leftByKey.TryGetValue(k, out int li) || li != i)
                continue; // not the unique left occurrence of this key
            if (!rightByKey.TryGetValue(k, out int rj))
                continue; // no unique right counterpart
            if (rightMatch[rj] != -1)
                continue;

            // Position labels can repeat the same number on different entries after a renumbering.
            // Leave short paragraphs for local pairing when the caller opts into a minimum, but remember
            // an exact non-blank pair so a relocation can still be reported as a move.
            if (settings.MinimumAnchorWordCount > 0 && leftBlocks[i] is IrParagraph lp && rightBlocks[rj] is IrParagraph rp &&
                (!similarity.HasAnchorWords(lp, settings.MinimumAnchorWordCount) ||
                 !similarity.HasAnchorWords(rp, settings.MinimumAnchorWordCount)))
            {
                if ((anchorKind == IrAlignmentKind.Unchanged || FormatEqual(lp, rp, settings)) && !similarity.IsBlankSpacer(lp))
                    shortExactPairs?.Add((i, rj));
                continue;
            }

            // Pass B refines its content-equal pair into Unchanged (format-equal) or FormatOnly.
            var resolvedKind = anchorKind == IrAlignmentKind.FormatOnly
                ? (FormatEqual(leftBlocks[i], rightBlocks[rj], settings)
                    ? IrAlignmentKind.Unchanged : IrAlignmentKind.FormatOnly)
                : anchorKind;

            // A format-DIFFERING blank-spacer pair never anchors (decoded from Word's compare
            // output): a blank's only identity IS its formatting, so a format-differing blank is a
            // different blank — spine-anchoring one across unrelated content splits what Word
            // processes as a single replace region. (Content-equal ⇒ both sides blank, so testing
            // one side suffices. Format-EQUAL blanks still anchor as Unchanged.)
            if (resolvedKind == IrAlignmentKind.FormatOnly && similarity.IsBlankSpacer(leftBlocks[i]))
                continue;

            leftMatch[i] = rj;
            rightMatch[rj] = i;
            candidates.Add(new Candidate(i, rj, resolvedKind));
        }
    }

    /// <summary>
    /// Diff-time format equality of two content-equal blocks under the settings' format-comparison
    /// policy. Under <see cref="IrFormatComparison.Full"/> (and for any non-paragraph pair) it is the
    /// stored block <c>FormatFingerprint</c>. Under <see cref="IrFormatComparison.ModeledOnly"/> for a
    /// paragraph pair it is the BOUNDARY-NORMALIZED modeled-only block signature — the per-token
    /// (MatchKey, modeled-format) sequence — which is invariant to the run-resegmentation churn that
    /// flips the stored fingerprint (the M2.1 finding), so unmodeled rPr noise no longer reads as a
    /// format change.
    /// </summary>
    internal static bool FormatEqual(IrBlock left, IrBlock right, IrDiffSettings settings)
    {
        if (settings.FormatComparison == IrFormatComparison.ModeledOnly
            && left is IrParagraph lp && right is IrParagraph rp)
            return IrModeledFormat.BlockSignature(lp, settings) == IrModeledFormat.BlockSignature(rp, settings);

        return left.FormatFingerprint.Equals(right.FormatFingerprint);
    }

    /// <summary>
    /// Build key → index for keys occurring exactly ONCE among the still-unpaired blocks; keys with
    /// 0 or ≥2 unpaired occurrences are absent (so non-unique boilerplate never anchors globally).
    /// </summary>
    private static Dictionary<(IrHash, IrHash), int> BuildUniqueIndex(
        IrNodeList<IrBlock> blocks, int[] matched, Func<IrBlock, (IrHash, IrHash)> key)
    {
        var counts = new Dictionary<(IrHash, IrHash), int>();
        var firstIndex = new Dictionary<(IrHash, IrHash), int>();
        for (int i = 0; i < blocks.Count; i++)
        {
            if (matched[i] != -1)
                continue;
            var k = key(blocks[i]);
            counts[k] = counts.TryGetValue(k, out int c) ? c + 1 : 1;
            if (!firstIndex.ContainsKey(k))
                firstIndex[k] = i;
        }

        var unique = new Dictionary<(IrHash, IrHash), int>();
        foreach (var kv in firstIndex)
            if (counts[kv.Key] == 1)
                unique[kv.Key] = kv.Value;
        return unique;
    }

    // ------------------------------------------------------------------ LIS spine

    /// <summary>
    /// Standard O(k log k) longest increasing subsequence by <see cref="Candidate.RightIndex"/> over
    /// <paramref name="candidates"/> (already sorted ascending by left index). Returns the set of
    /// candidate-list indices that lie on one chosen longest increasing subsequence. Ties are broken
    /// deterministically by the patience-sort tail discipline (strictly increasing right index).
    /// </summary>
    private static HashSet<int> LongestIncreasingSubsequence(List<Candidate> candidates)
    {
        int n = candidates.Count;
        var result = new HashSet<int>();
        if (n == 0)
            return result;

        // tails[len-1] = candidate-index whose right value ends an increasing subsequence of length len.
        var tails = new List<int>();
        var prev = new int[n];
        for (int i = 0; i < n; i++)
        {
            prev[i] = -1;
            int right = candidates[i].RightIndex;

            // Binary search for the first tail whose right value is >= this right (strictly increasing).
            int lo = 0, hi = tails.Count;
            while (lo < hi)
            {
                int mid = (lo + hi) >> 1;
                if (candidates[tails[mid]].RightIndex < right)
                    lo = mid + 1;
                else
                    hi = mid;
            }

            if (lo > 0)
                prev[i] = tails[lo - 1];
            if (lo == tails.Count)
                tails.Add(i);
            else
                tails[lo] = i;
        }

        // Reconstruct from the last tail back through prev.
        for (int i = tails[tails.Count - 1]; i != -1; i = prev[i])
            result.Add(i);
        return result;
    }

    /// <summary>True iff any OFF-spine candidate anchors a non-paragraph (structural) block — a table,
    /// section break or opaque block — that the arbitrary longest-spine pick chose to relocate. This is the
    /// cheap guard that keeps the structural-anchor rebalance off the common path: it walks the candidate list
    /// once and only reports true for the rare reorder where a heavy block was picked as the mover.</summary>
    private static bool AnyOffSpineStructuralBlock(
        List<Candidate> candidates, HashSet<int> onSpine, IrNodeList<IrBlock> leftBlocks)
    {
        for (int c = 0; c < candidates.Count; c++)
            if (!onSpine.Contains(c) && leftBlocks[candidates[c].LeftIndex] is not IrParagraph)
                return true;
        return false;
    }

    /// <summary>
    /// Re-pick the spine as a maximum-WEIGHT strictly-increasing subsequence (by <see cref="Candidate.RightIndex"/>)
    /// where each candidate weighs <c>BIG + (structural ? 1 : 0)</c> and <c>BIG = candidates.Count + 1</c>
    /// dominates any achievable structural-bonus total. Because BIG dominates, the result is still a LONGEST
    /// increasing subsequence — the number of relocated blocks is unchanged — and the bonus is a pure tie-break
    /// that, among all longest spines, keeps the MOST structural (non-paragraph) blocks anchored. So an
    /// ambiguous reorder relocates a light paragraph rather than a heavy table / section break.
    /// </summary>
    /// <remarks>
    /// <para>Runs only when <see cref="AnyOffSpineStructuralBlock"/> flags a relocated structural block, so the
    /// paragraph-only common case never pays for it. O(k log k) via a Fenwick prefix-max over the right-index
    /// domain (right indices are a permutation — each used once). Deterministic: <c>&gt;</c> comparisons keep
    /// the earliest-processed (smallest left index) candidate on every tie, in both the tree updates and the
    /// endpoint pick, so two <see cref="Align"/> calls on the same inputs return sequence-equal spines.</para>
    /// </remarks>
    private static HashSet<int> LongestIncreasingSubsequencePreferringStructuralAnchors(
        List<Candidate> candidates, IrNodeList<IrBlock> leftBlocks, int nRight)
    {
        int n = candidates.Count;
        var result = new HashSet<int>();
        if (n == 0)
            return result;

        long big = n + 1; // > any structural-bonus total (at most n), so cardinality stays the primary key.

        // Fenwick prefix-MAX over right-index positions 1..nRight (right value r → position r+1). Each cell
        // holds the best (weight, endingCandidateIndex) of any subsequence ending at a right value ≤ its range.
        var treeWeight = new long[nRight + 1];
        var treeIndex = new int[nRight + 1];
        Array.Fill(treeIndex, -1);

        void Update(int pos, long weight, int candIndex)
        {
            for (; pos <= nRight; pos += pos & -pos)
                if (weight > treeWeight[pos]) // strict → keep the earliest-processed candidate on ties
                {
                    treeWeight[pos] = weight;
                    treeIndex[pos] = candIndex;
                }
        }

        (long Weight, int Index) Query(int pos)
        {
            long bestWeight = 0;
            int bestIndex = -1;
            for (; pos > 0; pos -= pos & -pos)
                if (treeWeight[pos] > bestWeight) // strict → keep the earliest-processed candidate on ties
                {
                    bestWeight = treeWeight[pos];
                    bestIndex = treeIndex[pos];
                }
            return (bestWeight, bestIndex);
        }

        var dp = new long[n];
        var parent = new int[n];

        // Candidates are already sorted ascending by left index (strictly increasing), so a left-order walk
        // with a "right value strictly smaller" predecessor query yields strictly-increasing subsequences.
        for (int c = 0; c < n; c++)
        {
            int r = candidates[c].RightIndex; // 0-based
            long weight = big + (leftBlocks[candidates[c].LeftIndex] is IrParagraph ? 0 : 1);
            var (predWeight, predIndex) = Query(r); // positions 1..r cover right values 0..r-1 (strictly smaller)
            dp[c] = weight + predWeight;
            parent[c] = predIndex;
            Update(r + 1, dp[c], c);
        }

        long globalBest = long.MinValue;
        int globalEnd = -1;
        for (int c = 0; c < n; c++)
            if (dp[c] > globalBest) // strict → smallest candidate index on ties
            {
                globalBest = dp[c];
                globalEnd = c;
            }

        for (int c = globalEnd; c != -1; c = parent[c])
            result.Add(c);
        return result;
    }

    // ------------------------------------------------------------------ gap fill

    /// <summary>
    /// Walk each gap delimited by consecutive spine pairs (plus the head gap before the first and the
    /// tail gap after the last). A gap is the contiguous spans of left indices and right indices that
    /// lie strictly between the two delimiting spine pairs. Within a gap, only blocks STILL FREE
    /// (not anchored, not Moved) participate.
    /// </summary>
    private static void FillGaps(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        List<(int Left, int Right)> spinePairs,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity, IrDiffSettings settings,
        List<(int SingularIndex, List<int> PluralIndexes)> splitGroups,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups,
        int?[]? leftBodyFullRewriteGroups, int?[]? rightBodyFullRewriteGroups,
        bool markBodyFullRewriteGaps, ref int nextBodyFullRewriteGroupId, bool[] leftRewrites, bool[] rightRewrites)
    {
        int prevLeft = -1, prevRight = -1;
        foreach (var (sl, sr) in spinePairs)
        {
            FillOneGap(leftBlocks, rightBlocks, prevLeft + 1, sl, prevRight + 1, sr,
                leftKind, rightKind, leftMatch, rightMatch, similarity, settings, splitGroups, mergeGroups,
                leftBodyFullRewriteGroups, rightBodyFullRewriteGroups, markBodyFullRewriteGaps,
                ref nextBodyFullRewriteGroupId, leftRewrites, rightRewrites);
            prevLeft = sl;
            prevRight = sr;
        }
        // Tail gap (after the last spine pair, or the whole document if there were no spine pairs).
        FillOneGap(leftBlocks, rightBlocks, prevLeft + 1, leftBlocks.Count, prevRight + 1, rightBlocks.Count,
            leftKind, rightKind, leftMatch, rightMatch, similarity, settings, splitGroups, mergeGroups,
            leftBodyFullRewriteGroups, rightBodyFullRewriteGroups, markBodyFullRewriteGaps,
            ref nextBodyFullRewriteGroupId, leftRewrites, rightRewrites);
    }

    /// <summary>
    /// Fill one gap: free left indices in [leftFrom, leftTo) and free right indices in
    /// [rightFrom, rightTo). Refinement first (cheap, deterministic, still linear): in-order pair
    /// equal (ContentHash,FormatFingerprint) keys as Unchanged then equal ContentHash as FormatOnly —
    /// this resolves "N identical boilerplate paragraphs, one deleted" to N-1 Unchanged + 1 Deleted
    /// with zero Moved/Modified. Then SIMILARITY-pair the remaining free blocks as Modified (M2.2
    /// Task 3, replacing the M2.1 blind positional pairing); surplus left → Deleted, surplus right →
    /// Inserted. The similarity pairing is what lets a cross-positioned in-gap edit land as Modified
    /// instead of falling out as Delete+Insert when the gap's free blocks are not aligned positionally.
    /// </summary>
    private static void FillOneGap(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        int leftFrom, int leftTo, int rightFrom, int rightTo,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity, IrDiffSettings settings,
        List<(int SingularIndex, List<int> PluralIndexes)> splitGroups,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups,
        int?[]? leftBodyFullRewriteGroups, int?[]? rightBodyFullRewriteGroups,
        bool markBodyFullRewriteGaps, ref int nextBodyFullRewriteGroupId, bool[] leftRewrites, bool[] rightRewrites)
    {
        var freeLeft = new List<int>();
        for (int i = leftFrom; i < leftTo; i++)
            if (leftMatch[i] == -1)
                freeLeft.Add(i);
        var freeRight = new List<int>();
        for (int j = rightFrom; j < rightTo; j++)
            if (rightMatch[j] == -1)
                freeRight.Add(j);

        // Refinement pass 1: in-order content-equal + format-equal pairing → Unchanged.
        InOrderRefine(leftBlocks, rightBlocks, freeLeft, freeRight, leftKind, rightKind, leftMatch, rightMatch,
            requireFormatEqual: true, kind: IrAlignmentKind.Unchanged, settings: settings, similarity: similarity);
        // Refinement pass 2: in-order content-equal + format-DIFFERING pairing → FormatOnly.
        // Blank-spacer paragraphs are excluded from THIS pass (decoded from Word's compare
        // output): a blank's only identity IS its formatting, so a format-DIFFERING blank is a
        // different blank, not "the same paragraph, reformatted". Pairing such blanks manufactures
        // mid-gap anchors between unrelated regions and FRAGMENTS what Word processes as ONE
        // replace region (the deletions scatter between the false anchors instead of forming
        // Word's single trailing delete block). Format-EQUAL blanks still anchor in pass 1.
        InOrderRefine(leftBlocks, rightBlocks, freeLeft, freeRight, leftKind, rightKind, leftMatch, rightMatch,
            requireFormatEqual: false, kind: IrAlignmentKind.FormatOnly, settings: settings, similarity: similarity);

        // Drop the now-consumed entries, preserving order.
        freeLeft.RemoveAll(i => leftMatch[i] != -1);
        freeRight.RemoveAll(j => rightMatch[j] != -1);

        // Same-slot positional pre-pairing (decoded from Word's compare output): Word's replace-gap
        // matcher is POSITIONAL-FIRST — it pairs the k-th free base paragraph with the k-th free
        // next paragraph whenever they share at least one non-function content word, even at
        // word-Jaccard levels far below any similarity floor (e.g. 0.09), and only then folds the
        // genuinely surplus paragraphs into adjacent pairs. Running this BEFORE the content-greedy
        // similarity pass keeps that pass (and the later split/merge scan) from consuming a
        // paragraph Word would have paired with its same-slot counterpart — without it, a
        // greedy tail pair or an added-text merge eats the k-th base paragraph and every later
        // pairing lands one slot displaced from Word's assignment.
        SameSlotPair(leftBlocks, rightBlocks, leftFrom, leftTo,
            freeLeft, freeRight, leftKind, rightKind, leftMatch, rightMatch, similarity);

        // Similarity pairing of the remainder → Modified; leftovers → Deleted / Inserted.
        //
        // Greedy best-score: repeatedly take the highest-scoring free left×right pair whose score is
        // ≥ BlockSimilarityThreshold; consume both; repeat. Ties break by smallest left index, then
        // smallest right index (so the choice is a deterministic function of the gap's block order).
        // Cost: each round scans the (≤ |freeLeft|·|freeRight|) candidate grid once; with at most
        // min(|freeLeft|,|freeRight|) rounds, that is gap-bounded G²·(tokenization) — the same G²/2-class
        // bound the in-order refinement documents — and the per-call tokenization cache means every block
        // in the gap is tokenized at most once regardless of how many candidate pairs reference it.
        SimilarityPair(leftBlocks, rightBlocks, freeLeft, freeRight, leftKind, rightKind,
            leftMatch, rightMatch, similarity, settings.BlockSimilarityThreshold);

        // Collect what the similarity pass left unpaired (still in ascending index order).
        var leftoverLeft = new List<int>();
        foreach (int li in freeLeft)
            if (leftMatch[li] == -1)
                leftoverLeft.Add(li);
        var leftoverRight = new List<int>();
        foreach (int rj in freeRight)
            if (rightMatch[rj] == -1)
                leftoverRight.Add(rj);

        // Unambiguous table residue → Modified regardless of score (M2.4b Workstream C). A table can only
        // sensibly pair with a table — a table-vs-paragraph similarity is 0 — so when exactly ONE free-left
        // table and ONE free-right table survive the threshold in this gap, they are the same table edited,
        // even when their cell-content Jaccard is below the generic BlockSimilarityThreshold (a heavily-edited
        // table is still ONE edited table, not a delete+insert). Pairing them as Modified feeds IrTableDiffer's
        // row/cell diff, matching WmlComparer's per-cell endnote-table revisions (WC-1750/1760). This is the
        // table analogue of the 1×1 residue below; it fires only when the table pairing is UNAMBIGUOUS (one on
        // each side), so it never competes with a better-scoring candidate (those were taken by SimilarityPair).
        var tableLeft = new List<int>();
        foreach (int li in leftoverLeft)
            if (leftBlocks[li] is IrTable)
                tableLeft.Add(li);
        var tableRight = new List<int>();
        foreach (int rj in leftoverRight)
            if (rightBlocks[rj] is IrTable)
                tableRight.Add(rj);
        // Positional extension (Word-parity): Word merges the k-th old table into the k-th new table
        // of a replace gap with per-cell del+ins interleave even when the counts differ — surplus
        // tables on either side insert/delete whole. Zip the leftover tables in document order; each
        // zipped pair is "the same table edited" and feeds IrTableDiffer's row/cell diff.
        int tablePairs = Math.Min(tableLeft.Count, tableRight.Count);
        for (int t = 0; t < tablePairs; t++)
        {
            int li = tableLeft[t];
            int rj = tableRight[t];
            leftKind[li] = IrAlignmentKind.Modified;
            rightKind[rj] = IrAlignmentKind.Modified;
            leftMatch[li] = rj;
            rightMatch[rj] = li;
            leftoverLeft.Remove(li);
            leftoverRight.Remove(rj);
        }

        // Block wrappers get a residue rule like the tables' document-order zip (issue #1143): a leftover
        // wrapper pairs with the next leftover wrapper on the other side, in document order, when both have the
        // same own markup, so a heavily edited wrapper is still diffed inside one copy of itself. A wrapper
        // whose own markup changed has no such partner and is replaced whole.
        if (AnyWrapper(leftoverLeft, leftBlocks) && AnyWrapper(leftoverRight, rightBlocks))
            PairLeftoverWrappers(leftBlocks, rightBlocks, leftKind, rightKind, leftMatch, rightMatch,
                leftoverLeft, leftoverRight);

        // M2.6 1:N split / N:1 merge containment scan (gated by IrDiffSettings.DetectSplitMerge — ON by default).
        //
        // PLACEMENT RATIONALE. The scan runs AFTER SimilarityPair (and the table residue) so that a
        // better 1:1 pairing always wins first — a clean Modified pair is never torn into a
        // speculative split; the scan only PROMOTES an existing this-gap Modified pairing when the
        // run-containment evidence says the partner is one segment of a multi-paragraph split. It
        // runs BEFORE the 1×1-residue rule and the surplus classification because without it a 1:N
        // split's members fall through to surplus Inserted/Deleted — exactly the WC-1450/WC-1830
        // corpus deviation this pass exists to fix — and the residue must still be re-classifiable
        // when the scan sees it.
        //
        // The split scan runs BEFORE the merge scan; every block a split group consumes gets its
        // match slot stamped, so the merge scan can never reuse it (F2.2 overlap ceiling — no block
        // is ever a member of two groups).
        if (settings.DetectSplitMerge)
        {
            DetectOneToManyInGap(leftBlocks, rightBlocks, leftFrom, leftTo, rightFrom, rightTo,
                leftKind, rightKind, leftMatch, rightMatch, leftoverLeft, leftoverRight,
                IrAlignmentKind.Split, splitGroups, settings, similarity);
            DetectOneToManyInGap(rightBlocks, leftBlocks, rightFrom, rightTo, leftFrom, leftTo,
                rightKind, leftKind, rightMatch, leftMatch, leftoverRight, leftoverLeft,
                IrAlignmentKind.Merge, mergeGroups, settings, similarity);
        }

        // Word-matcher junction pairing (calibrated against Word's compare output). Word's
        // replace-gap arrangement pairs old/new paragraphs by ITS OWN matcher first and only then
        // merges each pair into a single mixed ins+del paragraph; unpaired paragraphs stay separate.
        // The similarity pass above (Jaccard ≥ BlockSimilarityThreshold + locality) reproduces the
        // strong pairs; this pass reproduces the WEAK ones Word still forms — e.g. the corpus-decoded
        // "Subtitle Style Demo" ↔ "Superscript Demo" (one shared word, Jaccard 0.25) and
        // "Title Style Centered Demo" ↔ "Times New Roman Font Demo" (Jaccard 0.125) — via an
        // order-preserving LCS over the remaining free paragraphs with a word-overlap predicate.
        // Word does NOT pair on zero shared words ("Support Tickets" ↔ "Test 1 – Fixed Width Table")
        // nor on stopword-grade overlap (header_no_rels: "…with just an empty p…" vs "…with extra
        // bold emphasis." stayed separate), which the word-Jaccard floor encodes.
        JunctionPair(leftBlocks, rightBlocks, leftFrom, leftTo, rightFrom, rightTo,
            leftoverLeft, leftoverRight, leftKind, rightKind, leftMatch, rightMatch, similarity);

        // Story-tail surplus absorption (decoded from Word's compare output): when a replace gap
        // reaches the END of its story and exactly one surplus paragraph is left over directly
        // after the gap's LAST formed pair, Word folds it into that pair rather than emitting a
        // separate marked paragraph — the surplus side's pilcrow joins the pair (deleted pilcrow
        // for a base surplus, inserted for a next surplus) and the token diff SPANS the joined
        // text, retaining whatever words the surplus shares with the pair's counterpart. Rendering
        // that shape is exactly the split/merge group machinery, so the surplus is absorbed as a
        // synthesized 2-member group; the containment evidence the mid-document scan demands is
        // deliberately not required here — at the story tail the pilcrow arithmetic leaves Word no
        // separate-paragraph alternative. Mid-document surpluses stay separate (decoded: a deleted
        // paragraph after a pair mid-story keeps its own deleted pilcrow).
        if (settings.DetectSplitMerge)
        {
            AbsorbStoryTailSurplus(leftBlocks, rightBlocks, leftFrom, leftTo, rightFrom, rightTo,
                leftKind, rightKind, leftMatch, rightMatch, leftoverLeft, leftoverRight,
                splitGroups, mergeGroups, settings);
        }

        // The passes above pair on shared words; a pair whose in-place diff would keep less than an eighth of
        // its text is nonetheless a rewrite, drawn as a deleted and an inserted paragraph (issue #1739).
        ReleaseRewrites(leftBlocks, rightBlocks, leftFrom, leftTo, leftKind, rightKind, leftMatch, rightMatch,
            leftoverLeft, leftoverRight, similarity, leftRewrites, rightRewrites);

        // Short complete body rewrites have positional review value even without lexical evidence
        // (#1556). Keep each replacement whole; streaming shared articles would split sentences.
        // This is an explicit review policy: at most 12 words per paragraph and 64 per side,
        // equal paragraph counts, and no established correspondence anywhere in the body.
        // Longer or partially matched rewrites retain the evidence-based alignment and
        // coherent-block arrangement.
        if (leftBodyFullRewriteGroups is { } shortLeftGroups &&
            rightBodyFullRewriteGroups is { } shortRightGroups &&
            leftFrom == 0 && rightFrom == 0 &&
            leftBlocks.Skip(leftTo).All(block => block is IrSectionBreak) &&
            rightBlocks.Skip(rightTo).All(block => block is IrSectionBreak) &&
            leftoverLeft.Count >= 2 && leftoverLeft.Count == leftoverRight.Count &&
            leftoverLeft.Count == leftTo - leftFrom && leftoverRight.Count == rightTo - rightFrom &&
            IsShortRewrite(leftBlocks, leftoverLeft) && IsShortRewrite(rightBlocks, leftoverRight) &&
            !ContentWords(leftBlocks, leftoverLeft).Intersect(ContentWords(rightBlocks, leftoverRight)).Any())
        {
            for (int k = 0; k < leftoverLeft.Count; k++)
            {
                int li = leftoverLeft[k], rj = leftoverRight[k];
                leftKind[li] = rightKind[rj] = IrAlignmentKind.Modified;
                leftMatch[li] = rj;
                rightMatch[rj] = li;
                shortLeftGroups[li] = shortRightGroups[rj] = nextBodyFullRewriteGroupId++;
            }
            return;
        }

        IEnumerable<string> ContentWords(IrNodeList<IrBlock> blocks, List<int> indices) => indices
            .SelectMany(index => similarity.PairingWordKeys((IrParagraph)blocks[index]).Keys)
            .Where(key => !IsFunctionWordKey(key));

        bool IsShortRewrite(IrNodeList<IrBlock> blocks, List<int> indices)
        {
            int words = 0;
            foreach (int index in indices)
            {
                if (blocks[index] is not IrParagraph paragraph || paragraph.List is not null ||
                    !similarity.HasOnlyTextTokens(paragraph))
                    return false;
                int count = similarity.WordCount(paragraph);
                if (count is < 1 or > 12) return false;
                words += count;
                if (words > 64) return false;
            }
            return true;
        }

        // Unambiguous 1×1 residue → Modified. When exactly ONE free left and ONE free right survive
        // the threshold, there is no competing candidate to disambiguate: classifying the lone pair
        // as "the same block, edited" is the natural reading (and is what M2.1's positional pairing
        // did for an isolated edit). A genuine cross-gap relocation never reaches here as a 1×1 gap
        // residue (it occupies DIFFERENT gaps, handled by DetectCrossGapMoves), so this does not
        // manufacture false in-place edits out of moves.
        //
        // CONDITION (Word-matcher calibration): a PARAGRAPH residue pair that is a full LEXICAL
        // rewrite stays separate — the Word oracle keeps those as an ins-marked + a del-marked
        // paragraph ("24" ↔ "1.5 Line Spacing Demo"; forcing them into one Modified paragraph
        // token-interleaves two unrelated texts — the corpus scored it strictly worse). The
        // evidence test (IrBlockSimilarity.ResidueForcePair) is punctuation-trimmed + case-folded
        // raw-word overlap, and an atomic-only/empty paragraph (textboxes, images — no words at
        // all) always force-pairs: there is no lexical evidence to demand, and demoting it would
        // lose the nested textbox/image diff (WC013/WC019 round-trip regressions proved it).
        // Non-paragraph (or mixed) residues keep the unconditional behavior.
        if (leftoverLeft.Count == 1 && leftoverRight.Count == 1)
        {
            int li = leftoverLeft[0];
            int rj = leftoverRight[0];
            // An SDT envelope may pair atomically only with another envelope of the same wrapper kind (content
            // control or custom XML). Pairing it with a paragraph/table merely because it is the lone residue
            // would hand the renderer two incompatible ownership topologies and lose the wrapper on one
            // accept/reject path.
            bool sdtTopologyMismatch =
                (leftBlocks[li] as IrSdtBlock)?.IsCustomXml != (rightBlocks[rj] as IrSdtBlock)?.IsCustomXml;
            bool forcePair = !sdtTopologyMismatch &&
                (leftBlocks[li] is not IrParagraph lp || rightBlocks[rj] is not IrParagraph rp ||
                 similarity.ResidueForcePair(lp, rp));
            if (forcePair)
            {
                leftKind[li] = IrAlignmentKind.Modified;
                rightKind[rj] = IrAlignmentKind.Modified;
                leftMatch[li] = rj;
                rightMatch[rj] = li;
                return;
            }

            // A body-only full lexical 1×1 rewrite is deliberately still Delete+Insert at the
            // alignment layer. Word's paragraph-mark arrangement depends on the FIRST following
            // in-place pair: when that pair is a real body block it keeps separate marked paragraphs
            // (the interior blue-underline→bold-italic rewrite and the head title before the
            // incompatible 3→4-column table); when the only follower is the trailing section-break
            // sentinel it emits one mixed paragraph. This is explicit adjacent alignment evidence,
            // not a renderer guess based on cardinality or text.
            bool HasFollowingBodyPair()
            {
                int nextLeft = li + 1, nextRight = rj + 1;
                return nextLeft < leftBlocks.Count && nextRight < rightBlocks.Count &&
                    leftMatch[nextLeft] == nextRight && rightMatch[nextRight] == nextLeft &&
                    leftKind[nextLeft] is not (IrAlignmentKind.Moved or IrAlignmentKind.MovedModified) &&
                    rightKind[nextRight] is not (IrAlignmentKind.Moved or IrAlignmentKind.MovedModified) &&
                    leftBlocks[nextLeft] is not IrSectionBreak && rightBlocks[nextRight] is not IrSectionBreak;
            }
            if (markBodyFullRewriteGaps &&
                leftBodyFullRewriteGroups is { } leftGroups &&
                rightBodyFullRewriteGroups is { } rightGroups &&
                HasFollowingBodyPair() &&
                leftBlocks[li] is IrParagraph && rightBlocks[rj] is IrParagraph)
            {
                int groupId = nextBodyFullRewriteGroupId++;
                leftGroups[li] = groupId;
                rightGroups[rj] = groupId;
            }
        }

        // Otherwise the leftovers fall out as Deleted / Inserted (a surplus on one side, or a multi-block
        // residue where below-threshold pairs are deliberately split rather than positionally guessed).
        foreach (int li in leftoverLeft)
            leftKind[li] = IrAlignmentKind.Deleted;
        foreach (int rj in leftoverRight)
            rightKind[rj] = IrAlignmentKind.Inserted;
    }

    /// <summary>Return this gap's one-to-one paragraph pairs that are rewrites (<see cref="IrBlockSimilarity.IsRewrite"/>)
    /// to the gap's leftovers, in index order, and flag their blocks.</summary>
    private static void ReleaseRewrites(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks, int leftFrom, int leftTo,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind, int[] leftMatch, int[] rightMatch,
        List<int> leftoverLeft, List<int> leftoverRight, IrBlockSimilarity similarity,
        bool[] leftRewrites, bool[] rightRewrites)
    {
        for (int li = leftFrom; li < leftTo; li++)
        {
            int rj = leftMatch[li];
            if (rj < 0 || leftKind[li] != IrAlignmentKind.Modified || !similarity.IsRewrite(leftBlocks[li], rightBlocks[rj]))
                continue;
            leftKind[li] = rightKind[rj] = null;
            leftMatch[li] = rightMatch[rj] = -1;
            leftRewrites[li] = rightRewrites[rj] = true;
            leftoverLeft.Insert(~leftoverLeft.BinarySearch(li), li);
            leftoverRight.Insert(~leftoverRight.BinarySearch(rj), rj);
        }
    }

    /// <summary>
    /// Greedy best-score one-to-one pairing of <paramref name="freeLeft"/> × <paramref name="freeRight"/>
    /// as <see cref="IrAlignmentKind.Modified"/>: repeatedly pick the highest-scoring still-free pair with
    /// score ≥ <paramref name="threshold"/> (ties: smallest left index, then smallest right index),
    /// consume both, repeat until no qualifying pair remains. Leaves the unpaired blocks for the caller to
    /// classify Deleted/Inserted. Deterministic: the pick is a pure function of the score grid + index
    /// tie-break (<see cref="BestFreePairs"/>).
    /// <para>A fuzzy paragraph pair needs a shared non-function content word. Articles and
    /// punctuation alone must not scatter complete replacement blocks across unrelated text.</para>
    /// </summary>
    private static void SimilarityPair(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        List<int> freeLeft, List<int> freeRight,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity, double threshold)
    {
        // Locality prior (calibrated against Word's compare output): Word's stream diff
        // anchors an insertion next to its matched neighbors and deletes distant old content
        // WHOLESALE — it never pairs a paragraph with a weakly-similar counterpart at the far end of
        // a large gap (the result renders as interleaved "word salad" inside an unrelated
        // paragraph). Eligibility therefore scales with the pair's relative displacement inside the
        // gap: sim ≥ threshold + λ·|relPosLeft − relPosRight|. High-similarity pairs still match
        // across the whole gap (a swapped-and-edited paragraph at displacement 1 needs
        // threshold + λ — e.g. 0.65 — which a genuine edit clears); weak pairs only form near their
        // own position. Ranking subtracts the same penalty so near pairs beat far pairs on ties.
        var positions = GapRelativePositions(freeLeft, leftMatch, freeRight, rightMatch);

        // Scores, eligibility and the locality positions are all fixed for the pass, so every eligible pair is
        // scored once here and BestFreePairs does the picking.
        var candidates = new List<(double Effective, int Left, int Right)>();
        var rights = freeRight.Where(rj => rightMatch[rj] == -1).ToList();
        var rightScores = similarity.ScoresAgainst(rights.ConvertAll(rj => rightBlocks[rj]));
        foreach (int li in freeLeft)
        {
            if (leftMatch[li] != -1)
                continue;
            var scores = rightScores.Of(leftBlocks[li]);
            for (int k = 0; k < rights.Count; k++)
            {
                int rj = rights[k];
                double score = scores[k];
                double displacement = Math.Abs(positions.Left[li] - positions.Right[rj]);
                if (score < threshold + PairLocalityPenalty * displacement)
                    continue;
                // Empty-vs-empty paragraphs score a vacuous 1.0 ("identical content") that
                // defeats the locality prior at any displacement — an empty freed elsewhere in
                // the gap would relocate here as a Modified pair. Word never fuzzy-pairs
                // empties; they belong to the in-order passes (which pair them monotonically)
                // or fall out as plain delete/insert.
                if (leftBlocks[li] is IrParagraph leftParagraph && rightBlocks[rj] is IrParagraph rightParagraph)
                {
                    if (similarity.WordCount(leftParagraph) == 0 && similarity.WordCount(rightParagraph) == 0)
                        continue;

                    // The general score includes spaces and punctuation because it deliberately
                    // shares the downstream token model.  At the lowered similarity threshold,
                    // two unrelated prose paragraphs can therefore clear the score merely by
                    // having the same separator skeleton (especially numbered lists).  Weak
                    // in-gap pairing needs actual lexical evidence; the dedicated 1×1 residue
                    // rule below still handles unambiguous labels and atomic-only paragraphs.
                    // MatchKey evidence honors culture; raw text also admits capitalization edits.
                    if (!rightScores.SharesContentWord(k))
                        continue;
                }
                candidates.Add((score - PairLocalityPenalty * displacement, li, rj));
            }
        }

        foreach (var (_, bestLeft, bestRight) in BestFreePairs(candidates, leftMatch, rightMatch))
        {
            leftKind[bestLeft] = IrAlignmentKind.Modified;
            rightKind[bestRight] = IrAlignmentKind.Modified;
            leftMatch[bestLeft] = bestRight;
            rightMatch[bestRight] = bestLeft;
        }
    }

    /// <summary>
    /// The greedy one-to-one pick both similarity passes share: "repeatedly take the highest-scoring pair
    /// whose two blocks are both still free (ties: smallest left index, then smallest right index)", over
    /// <paramref name="candidates"/> that were each scored once and listed in ascending (left, right) order.
    /// A pair's score never depends on which other pairs have formed; only which blocks are still free
    /// changes. So one stable sort by score replaces rescanning the whole grid for every pair formed, which
    /// cost pairs × grid: minutes for two long unrelated documents (issue #863) and for several hundred
    /// relocated-and-edited paragraphs (issue #1703).
    /// </summary>
    /// <remarks>Lazy on purpose: the caller records each yielded pair in <paramref name="leftMatch"/> /
    /// <paramref name="rightMatch"/> before asking for the next, and that is what retires the pair's two
    /// blocks from the candidates still to come.</remarks>
    private static IEnumerable<(double Score, int Left, int Right)> BestFreePairs(
        List<(double Score, int Left, int Right)> candidates, int[] leftMatch, int[] rightMatch)
    {
        // OrderByDescending is stable, so equal scores keep their listed order: the first listed wins a tie,
        // exactly as a strictly-greater argmax over the grid does.
        foreach (var candidate in candidates.OrderByDescending(c => c.Score))
            if (leftMatch[candidate.Left] == -1 && rightMatch[candidate.Right] == -1)
                yield return candidate;
    }

    private static bool AnyWrapper(List<int> indexes, IReadOnlyList<IrBlock> blocks)
    {
        foreach (int i in indexes)
            if (blocks[i] is IrSdtBlock)
                return true;
        return false;
    }

    /// <summary>Pair leftover block wrappers with equal shells in document order (see the call site).</summary>
    private static void PairLeftoverWrappers(
        IReadOnlyList<IrBlock> leftBlocks, IReadOnlyList<IrBlock> rightBlocks,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind, int[] leftMatch, int[] rightMatch,
        List<int> leftoverLeft, List<int> leftoverRight)
    {
        int nextRight = 0;
        foreach (int li in leftoverLeft.ToList())
        {
            if (leftBlocks[li] is not IrSdtBlock left)
                continue;
            for (int k = nextRight; k < leftoverRight.Count; k++)
            {
                int rj = leftoverRight[k];
                if (rightBlocks[rj] is not IrSdtBlock right || !IrSdtBlock.SameShell(left, right))
                    continue;
                leftKind[li] = IrAlignmentKind.Modified;
                rightKind[rj] = IrAlignmentKind.Modified;
                leftMatch[li] = rj;
                rightMatch[rj] = li;
                leftoverLeft.Remove(li);
                leftoverRight.RemoveAt(k);
                nextRight = k;
                break;
            }
        }
    }

    /// <summary>λ of the similarity-pair locality prior — see the comment in
    /// <see cref="SimilarityPair"/>. At 0.3 with the 0.35 base floor, a full-gap displacement demands
    /// 0.65 similarity (a genuine swapped edit clears it; corpus word-salad pairs do not).</summary>
    private const double PairLocalityPenalty = 0.3;

    /// <summary>Relative position (0..1) of each still-free index within its side's free list — the
    /// coordinate system of the locality prior. Single-element sides sit at 0 so a lone insertion
    /// measures its displacement against the gap HEAD (where Word anchors it), not the middle.</summary>
    private static (double[] Left, double[] Right) GapRelativePositions(
        List<int> freeLeft, int[] leftMatch, List<int> freeRight, int[] rightMatch)
    {
        var left = new double[leftMatch.Length];
        var right = new double[rightMatch.Length];
        var ls = freeLeft.Where(li => leftMatch[li] == -1).ToList();
        var rs = freeRight.Where(rj => rightMatch[rj] == -1).ToList();
        for (int i = 0; i < ls.Count; i++)
            left[ls[i]] = ls.Count == 1 ? 0 : (double)i / (ls.Count - 1);
        for (int j = 0; j < rs.Count; j++)
            right[rs[j]] = rs.Count == 1 ? 0 : (double)j / (rs.Count - 1);
        return (left, right);
    }

    // ------------------------------------------------------------------ same-slot positional pairing (Word matcher parity)

    /// <summary>
    /// Positional-first pairing of a replace gap's leftover paragraphs (decoded from Word's compare
    /// output). Word pairs the k-th unmatched base paragraph with the k-th unmatched next paragraph
    /// of the gap whenever the two share lexical evidence — at similarity levels far below the
    /// fuzzy-pairing floor — so the slot correspondence, not content greed, decides the assignment.
    /// Eligibility per slot k (each slot judged independently; a failed slot leaves both paragraphs
    /// for the later passes):
    /// <list type="bullet">
    /// <item>≥ 1 shared content word that is not an English closed-class function word (the same
    /// evidence bar the junction pass uses — punctuation, ordinals and stopword-grade overlap never
    /// pair, and empty paragraphs can never qualify);</item>
    /// <item>word-count size parity within <see cref="JunctionGrowRatio"/> on LONE shared-word
    /// evidence only — with ≥2 distinct shared content words the pair stands regardless of bulk
    /// (decoded from Word's compare output; the long side's tail overflow is the cross-paragraph
    /// token stream's job, not a reason to refuse the slot pair);</item>
    /// <item>the pair must not cross any already-formed non-Moved pair of this gap (same
    /// order-preserving discipline every in-gap pass enforces).</item>
    /// </list>
    /// Accepted pairs become <see cref="IrAlignmentKind.Modified"/>; slots are counted over each
    /// side's still-free paragraphs in document order, so the accepted pairs are mutually
    /// non-crossing by construction.
    /// </summary>
    private static void SameSlotPair(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        int leftFrom, int leftTo,
        List<int> leftoverLeft, List<int> leftoverRight,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity)
    {
        var ls = new List<int>();
        foreach (int li in leftoverLeft)
            if (leftBlocks[li] is IrParagraph)
                ls.Add(li);
        var rs = new List<int>();
        foreach (int rj in leftoverRight)
            if (rightBlocks[rj] is IrParagraph)
                rs.Add(rj);
        int slots = Math.Min(ls.Count, rs.Count);
        if (slots == 0)
            return;

        // Count-parity guard (decoded from Word's compare output): the slot correspondence is only
        // meaningful when the gap is a REWRITE — comparable paragraph counts on both sides. When one
        // side dwarfs the other (a short document replaced by a long one), Word's matcher places the
        // few base paragraphs wherever their words genuinely match inside the large insertion and
        // deletes wholesale; k-th↔k-th carries no signal there, and pairing on it fragments the
        // insert region around false anchors.
        if (Math.Min(ls.Count, rs.Count) < JunctionGrowRatio * Math.Max(ls.Count, rs.Count))
            return;

        // Non-crossing bounds versus pairs already formed inside this gap (SimilarityPair pairs,
        // table zips; Moved/MovedModified exempt) — same sweep as the junction pass. Computed once:
        // same-slot picks ascend on both sides, so accepted pairs never cross each other.
        var maxBelow = new int[ls.Count];
        var minAbove = new int[ls.Count];
        {
            int running = int.MinValue, k = 0;
            for (int i = leftFrom; i < leftTo && k < ls.Count; i++)
            {
                if (i == ls[k]) { maxBelow[k] = running; k++; continue; }
                if (leftMatch[i] != -1 &&
                    leftKind[i] != IrAlignmentKind.Moved && leftKind[i] != IrAlignmentKind.MovedModified)
                    running = Math.Max(running, leftMatch[i]);
            }
            running = int.MaxValue; k = ls.Count - 1;
            for (int i = leftTo - 1; i >= leftFrom && k >= 0; i--)
            {
                if (i == ls[k]) { minAbove[k] = running; k--; continue; }
                if (leftMatch[i] != -1 &&
                    leftKind[i] != IrAlignmentKind.Moved && leftKind[i] != IrAlignmentKind.MovedModified)
                    running = Math.Min(running, leftMatch[i]);
            }
        }

        var leftIndex = new ContentWordIndex(leftBlocks, ls, similarity);
        var rightIndex = new ContentWordIndex(rightBlocks, rs, similarity);
        var leftBelow = new int[rs.Count];
        var leftAbove = new int[rs.Count];
        int rightFrom = rs[0], rightTo = rs[^1];
        for (int i = leftFrom; i < leftTo; i++)
            if (leftMatch[i] != -1 && leftKind[i] != IrAlignmentKind.Moved && leftKind[i] != IrAlignmentKind.MovedModified)
            {
                rightFrom = Math.Min(rightFrom, leftMatch[i]);
                rightTo = Math.Max(rightTo, leftMatch[i]);
            }
        int below = int.MinValue, rightSlot = 0;
        for (int j = rightFrom; j <= rightTo && rightSlot < rs.Count; j++)
        {
            if (j == rs[rightSlot]) { leftBelow[rightSlot++] = below; continue; }
            if (rightMatch[j] != -1 && rightKind[j] != IrAlignmentKind.Moved && rightKind[j] != IrAlignmentKind.MovedModified)
                below = Math.Max(below, rightMatch[j]);
        }
        int above = int.MaxValue;
        rightSlot = rs.Count - 1;
        for (int j = rightTo; j >= rightFrom && rightSlot >= 0; j--)
        {
            if (j == rs[rightSlot]) { leftAbove[rightSlot--] = above; continue; }
            if (rightMatch[j] != -1 && rightKind[j] != IrAlignmentKind.Moved && rightKind[j] != IrAlignmentKind.MovedModified)
                above = Math.Min(above, rightMatch[j]);
        }
        int lastPairedLeft = int.MinValue, lastPairedRight = int.MinValue;
        var pairedLeft = new HashSet<int>();
        var pairedRight = new HashSet<int>();
        for (int k = 0; k < slots; k++)
        {
            int li = ls[k], rj = rs[k];
            if (rj <= maxBelow[k] || rj >= minAbove[k])
                continue;
            var lp = (IrParagraph)leftBlocks[li];
            var rp = (IrParagraph)rightBlocks[rj];
            int evidence = SharedContentWordCount(lp, rp, similarity);
            if (evidence < 1)
                continue;
            // Size parity on RAW word counts: the guard's subject is bulk disparity, and the
            // lexical-only PairingWordCount understates short numeric-bearing lines ("… large 24pt
            // font size." loses its token), pushing genuine rewrites past the ratio. The guard is
            // WAIVED on ≥2 distinct shared content words (decoded from Word's compare output): the
            // 31-word justified body DOES pair with the 7-word "This document demonstrates large
            // 24pt font size." — Word pairs on the shared leading phrase and lets the long side's
            // tail overflow into the following paragraph (the cross-paragraph token stream's job),
            // so only a LONE shared word + bulk disparity still reads as engulf risk.
            if (evidence < 2)
            {
                int wl = similarity.WordCount(lp), wr = similarity.WordCount(rp);
                if (Math.Min(wl, wr) < JunctionGrowRatio * Math.Max(wl, wr))
                    continue;
            }

            // Competitor-evidence guard (decoded from Word's compare output): when a leading
            // insertion or deletion SHIFTS the true correspondence off the slot diagonal, the k-th
            // pair still shares boilerplate vocabulary (every list item shares "item") while the
            // shifted counterpart shares strictly more. Word's matcher follows the stronger content
            // diagonal in that case; the slot pair only claims its partners when NO still-free
            // paragraph on either side offers strictly more shared content words. With equal shared
            // counts, a smaller content vocabulary has stronger normalized overlap: an inserted
            // heading that borrows a body's leading phrase must not steal that body's close edit.
            // Equal normalized evidence still retains the positional preference.
            if (leftIndex.Outbids(rp, li, evidence, leftMatch, similarity) ||
                rightIndex.Outbids(lp, rj, evidence, rightMatch, similarity) ||
                leftIndex.OutbidsOnNormalizedTie(rp, li, evidence, leftMatch, similarity,
                    Math.Max(leftBelow[k], lastPairedLeft), leftAbove[k]) ||
                rightIndex.OutbidsOnNormalizedTie(lp, rj, evidence, rightMatch, similarity,
                    Math.Max(maxBelow[k], lastPairedRight), minAbove[k]))
                continue;

            leftKind[li] = IrAlignmentKind.Modified;
            rightKind[rj] = IrAlignmentKind.Modified;
            leftMatch[li] = rj;
            rightMatch[rj] = li;
            pairedLeft.Add(li);
            pairedRight.Add(rj);
            lastPairedLeft = li;
            lastPairedRight = rj;
        }

        // Removed once at the end: removing each pair as it formed scanned the leftover list per pair.
        leftoverLeft.RemoveAll(pairedLeft.Contains);
        leftoverRight.RemoveAll(pairedRight.Contains);
    }

    /// <summary>
    /// One side's same-slot candidates indexed by content word, so the competitor-evidence guard visits only
    /// paragraphs that could outbid a slot pair (issue #937). Scanning every still-free paragraph for every
    /// slot made a gap of K leftover paragraphs cost K² word-set intersections.
    ///
    /// The bound is exact. A competitor outbids a slot pair that shares <c>evidence</c> content words with
    /// the target only by sharing at least <c>evidence + 1</c> of the target's n content words. Leaving out
    /// any <c>n - evidence</c> of those words leaves only <c>evidence</c>, so every such competitor holds one
    /// of the words left out. Probing the <c>n - evidence</c> rarest of the target's words therefore reaches
    /// every possible competitor, and a pair sharing all of the target's content words has none.
    /// </summary>
    internal sealed class ContentWordIndex
    {
        private readonly IrNodeList<IrBlock> _blocks;
        private readonly Dictionary<string, List<int>> _postings = new();
        private readonly Dictionary<int, int> _contentWordCounts = new();
        private readonly int _minimumWords;

        public ContentWordIndex(IrNodeList<IrBlock> blocks, List<int> candidates, IrBlockSimilarity similarity)
        {
            _blocks = blocks;
            int minimumWords = int.MaxValue, maximumWords = 0;
            foreach (int index in candidates)
            {
                int count = 0;
                foreach (var key in similarity.PairingWordKeys((IrParagraph)blocks[index]).Keys)
                {
                    if (IsFunctionWordKey(key))
                        continue;
                    count++;
                    if (!_postings.TryGetValue(key, out var list))
                        _postings[key] = list = new List<int>();
                    list.Add(index);
                }
                _contentWordCounts[index] = count;
                minimumWords = Math.Min(minimumWords, count);
                maximumWords = Math.Max(maximumWords, count);
            }
            _minimumWords = minimumWords;
            // Smaller vocabularies are the only candidates that can win a normalized tie. Sorting
            // lets each probe stop before the same-sized boilerplate paragraphs, retaining the
            // index's bounded work instead of comparing every tied paragraph with every slot.
            if (maximumWords > minimumWords)
                foreach (var list in _postings.Values)
                    list.Sort((a, b) => _contentWordCounts[a] != _contentWordCounts[b]
                        ? _contentWordCounts[a].CompareTo(_contentWordCounts[b]) : a.CompareTo(b));
        }

        /// <summary>Whether a still-free paragraph of this side other than <paramref name="slotPartner"/>
        /// shares more than <paramref name="evidence"/> content words with <paramref name="target"/>.</summary>
        public bool Outbids(IrParagraph target, int slotPartner, int evidence, int[] match, IrBlockSimilarity similarity)
        {
            int words = 0;
            var postings = new List<List<int>>();
            foreach (var key in similarity.PairingWordKeys(target).Keys)
            {
                if (IsFunctionWordKey(key))
                    continue;
                words++;
                if (_postings.TryGetValue(key, out var list))
                    postings.Add(list);
            }

            // The target's words no paragraph here holds are the rarest of all: they fill the probed prefix
            // first and reach no one.
            int probe = words - evidence - (words - postings.Count);
            if (probe <= 0)
                return false;
            postings.Sort((a, b) => a.Count.CompareTo(b.Count));
            var seen = new HashSet<int>();
            for (int p = 0; p < probe; p++)
                foreach (int candidate in postings[p])
                {
                    if (candidate == slotPartner || match[candidate] != -1 || !seen.Add(candidate))
                        continue;
                    competitorChecksOnThisThread++;
                    if (SharedContentWordCount((IrParagraph)_blocks[candidate], target, similarity) > evidence)
                        return true;
                }
            return false;
        }

        /// <summary>With the target and shared count fixed, content-word Jaccard rises exactly when
        /// the candidate has fewer distinct content words. Probe one more rare word than the strict
        /// count guard: n - evidence + 1 words reach every candidate sharing at least evidence words.
        /// Candidates must remain free and lie within the current pairing's non-crossing bounds.</summary>
        public bool OutbidsOnNormalizedTie(IrParagraph target, int slotPartner, int evidence, int[] match,
            IrBlockSimilarity similarity, int lowerBound, int upperBound)
        {
            int slotWords = _contentWordCounts[slotPartner];
            if (slotWords <= evidence || _minimumWords >= slotWords)
                return false;
            var postings = new List<List<int>>();
            foreach (var key in similarity.PairingWordKeys(target).Keys)
                if (!IsFunctionWordKey(key) && _postings.TryGetValue(key, out var list))
                    postings.Add(list);
            int probe = postings.Count - evidence + 1;
            if (probe <= 0)
                return false;
            postings.Sort((a, b) => a.Count.CompareTo(b.Count));
            var seen = new HashSet<int>();
            for (int p = 0; p < probe; p++)
                foreach (int candidate in postings[p])
                {
                    if (_contentWordCounts[candidate] >= slotWords)
                        break;
                    if (candidate == slotPartner || candidate <= lowerBound || candidate >= upperBound ||
                        match[candidate] != -1 || !seen.Add(candidate))
                        continue;
                    competitorChecksOnThisThread++;
                    if (SharedContentWordCount((IrParagraph)_blocks[candidate], target, similarity) == evidence)
                        return true;
                }
            return false;
        }
    }

    /// <summary>Number of word-set comparisons <see cref="SameSlotPair"/>'s competitor-evidence guard made on the
    /// current thread — lets tests check that the guard's cost stays linear in a gap's size (issue #937).</summary>
    [ThreadStatic]
    private static int competitorChecksOnThisThread;

    internal static int CompetitorChecksOnThisThread => competitorChecksOnThisThread;

    /// <summary>Number of distinct shared word keys that are not English closed-class function
    /// words — the lexical-evidence measure of the same-slot pass (shared "with" or "this" is
    /// positional scaffolding, not evidence of correspondence).</summary>
    internal static int SharedContentWordCount(IrParagraph lp, IrParagraph rp, IrBlockSimilarity similarity)
    {
        var a = similarity.PairingWordKeys(lp);
        var b = similarity.PairingWordKeys(rp);
        var (small, large) = a.Count <= b.Count ? (a, b) : (b, a);
        int shared = 0;
        foreach (var kv in small)
            if (large.ContainsKey(kv.Key) && !IsFunctionWordKey(kv.Key))
                shared++;
        return shared;
    }

    /// <summary>
    /// Story-tail surplus absorption — see the call-site comment in <c>FillOneGap</c>. Fires only
    /// when the gap reaches the end of its story (nothing but trailing section-break sentinels
    /// after it on both sides), exactly ONE surplus paragraph is left over, it is the story's last
    /// paragraph on its side, and the block directly before it is one member of a Modified
    /// PARAGRAPH pair whose partner is the other side's last paragraph. The surplus then joins
    /// that pair as a synthesized 2-member split/merge group (the split/merge renderer produces
    /// Word's joined-pilcrow shape with the token diff spanning the joined text). Everything else
    /// falls through unchanged.
    /// </summary>
    private static void AbsorbStoryTailSurplus(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        int leftFrom, int leftTo, int rightFrom, int rightTo,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        List<int> leftoverLeft, List<int> leftoverRight,
        List<(int SingularIndex, List<int> PluralIndexes)> splitGroups,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups,
        IrDiffSettings settings)
    {
        static bool OnlySectionBreaksFrom(IrNodeList<IrBlock> blocks, int from)
        {
            for (int i = from; i < blocks.Count; i++)
                if (blocks[i] is not IrSectionBreak)
                    return false;
            return true;
        }
        if (!OnlySectionBreaksFrom(leftBlocks, leftTo) || !OnlySectionBreaksFrom(rightBlocks, rightTo))
            return;

        // Base-side surplus → absorbed as an N:1 merge (the surplus paragraph's text stays deleted,
        // the pair paragraph's pilcrow carries the deletion mark, the story-final pilcrow lives).
        // Leftovers ELSEWHERE in the gap (a separately-inserted head paragraph, say) do not affect
        // the tail shape — the conditions are purely positional: the surplus is the story's last
        // paragraph and its predecessor pairs with the other side's last paragraph.
        if (leftoverLeft.Count > 0)
        {
            int li = leftoverLeft[^1];
            int pairLeft = li - 1;
            if (li == leftTo - 1 && pairLeft >= leftFrom &&
                leftKind[pairLeft] == IrAlignmentKind.Modified &&
                leftMatch[pairLeft] == rightTo - 1 && rightTo - 1 >= rightFrom &&
                leftBlocks[li] is IrParagraph && leftBlocks[pairLeft] is IrParagraph &&
                rightBlocks[rightTo - 1] is IrParagraph)
            {
                // MERGE-SLOT law (decoded 2026-07-27): before absorbing the surplus at the LAST
                // pair, scan the consecutive Modified chain ending at the surplus for the FIRST
                // pair whose next-side TAIL residue (unmatched words after the pair's last matched
                // word) shares an unmatched content word with the FOLLOWING base paragraph — the
                // reference compare output forms the 2:1 merge THERE (the next paragraph's tail
                // keeps consuming forward into the following base paragraph), and every displaced
                // pair re-slots one base paragraph forward, the last one consuming the surplus.
                // Without such evidence the surplus keeps its decoded default: the last pair.
                if (TryReslotBaseSurplusByTailEvidence(
                        leftBlocks, rightBlocks, leftFrom, li,
                        leftKind, rightKind, leftMatch, rightMatch,
                        leftoverLeft, mergeGroups, settings))
                    return;

                int rj = rightTo - 1;
                rightKind[rj] = IrAlignmentKind.Merge;
                leftKind[pairLeft] = IrAlignmentKind.Merge;
                leftKind[li] = IrAlignmentKind.Merge;
                rightMatch[rj] = pairLeft;
                leftMatch[pairLeft] = rj;
                leftMatch[li] = rj;
                mergeGroups.Add((rj, new List<int> { pairLeft, li }));
                leftoverLeft.Remove(li);
                return;
            }
        }

        // Next-side surplus → absorbed as a 1:N split (the surplus paragraph's text stays inserted,
        // the pair paragraph's pilcrow carries the insertion mark, the story-final pilcrow lives).
        if (leftoverRight.Count > 0)
        {
            int rj = leftoverRight[^1];
            int pairRight = rj - 1;
            if (rj == rightTo - 1 && pairRight >= rightFrom &&
                rightKind[pairRight] == IrAlignmentKind.Modified &&
                rightMatch[pairRight] == leftTo - 1 && leftTo - 1 >= leftFrom &&
                rightBlocks[rj] is IrParagraph && rightBlocks[pairRight] is IrParagraph &&
                leftBlocks[leftTo - 1] is IrParagraph)
            {
                int li = leftTo - 1;
                leftKind[li] = IrAlignmentKind.Split;
                rightKind[pairRight] = IrAlignmentKind.Split;
                rightKind[rj] = IrAlignmentKind.Split;
                leftMatch[li] = pairRight;
                rightMatch[pairRight] = li;
                rightMatch[rj] = li;
                splitGroups.Add((li, new List<int> { pairRight, rj }));
                leftoverRight.Remove(rj);
            }
        }
    }

    /// <summary>
    /// The MERGE-SLOT law's scan (2026-07-27). Preconditions (checked by the caller): the story-tail
    /// base surplus <paramref name="li"/> is the story's last base paragraph and its predecessor
    /// pairs with the story's last next paragraph. Walks the CONSECUTIVE Modified paragraph chain
    /// ending at li−1 (partners consecutive on the next side), and at the FIRST (earliest) pair
    /// (b_k ↔ n_j) whose next-side tail residue shares an unmatched non-function word with base
    /// paragraph b_k+1, restructures: merge (b_k, b_k+1 → n_j), then every following next paragraph
    /// re-pairs one base paragraph forward (n_j+1 ↔ b_k+2, …), the last consuming the surplus.
    /// Returns false untouched when no pair carries evidence (the caller's last-pair absorb then
    /// applies).
    /// </summary>
    private static bool TryReslotBaseSurplusByTailEvidence(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        int leftFrom, int li,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        List<int> leftoverLeft,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups,
        IrDiffSettings settings)
    {
        int pairLeft = li - 1;
        int chainStart = pairLeft;
        while (chainStart - 1 >= leftFrom &&
               leftKind[chainStart - 1] == IrAlignmentKind.Modified &&
               leftBlocks[chainStart - 1] is IrParagraph &&
               leftMatch[chainStart - 1] == leftMatch[chainStart] - 1 &&
               rightBlocks[leftMatch[chainStart - 1]] is IrParagraph)
            chainStart--;

        for (int k = chainStart; k < pairLeft; k++)
        {
            int nj = leftMatch[k];
            if (!NextTailResidueSharesWordWith(
                    (IrParagraph)leftBlocks[k], (IrParagraph)rightBlocks[nj],
                    (IrParagraph)leftBlocks[k + 1], (IrParagraph)rightBlocks[nj + 1], settings))
                continue;

            rightKind[nj] = IrAlignmentKind.Merge;
            leftKind[k] = IrAlignmentKind.Merge;
            leftKind[k + 1] = IrAlignmentKind.Merge;
            rightMatch[nj] = k;
            leftMatch[k] = nj;
            leftMatch[k + 1] = nj;
            mergeGroups.Add((nj, new List<int> { k, k + 1 }));
            for (int t = k + 2; t <= li; t++)
            {
                int nr = nj + (t - k - 1);
                leftKind[t] = IrAlignmentKind.Modified;
                rightKind[nr] = IrAlignmentKind.Modified;
                leftMatch[t] = nr;
                rightMatch[nr] = t;
            }
            leftoverLeft.Remove(li);
            return true;
        }
        return false;
    }

    /// <summary>Evidence test of the merge-slot law: char-weighted word LCS of (b_k, n_j) finds
    /// n_j's last matched word; any UNMATCHED n_j word AFTER it that also appears among b_k+1's
    /// words left unmatched by the (b_k+1, n_j+1) LCS — function words excluded — is evidence the
    /// next paragraph's tail consumes forward into b_k+1.</summary>
    private static bool NextTailResidueSharesWordWith(
        IrParagraph bk, IrParagraph nj, IrParagraph bk1, IrParagraph nj1, IrDiffSettings settings)
    {
        var bkWords = ParagraphWordKeys(bk, settings);
        var njWords = ParagraphWordKeys(nj, settings);
        var bk1Words = ParagraphWordKeys(bk1, settings);
        var nj1Words = ParagraphWordKeys(nj1, settings);
        if (njWords.Count == 0 || bk1Words.Count == 0)
            return false;

        var (_, njMatched) = WordLcsFlags(bkWords, njWords);
        int wlast = -1;
        for (int i = 0; i < njMatched.Length; i++)
            if (njMatched[i])
                wlast = i;

        var (bk1Matched, _) = WordLcsFlags(bk1Words, nj1Words);
        var bk1Free = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < bk1Words.Count; i++)
            if (!bk1Matched[i])
                bk1Free.Add(bk1Words[i].Key);

        for (int i = wlast + 1; i < njWords.Count; i++)
        {
            if (njMatched[i])
                continue;
            string key = njWords[i].Key;
            if (!IsFunctionWordKey(key) && bk1Free.Contains(key))
                return true;
        }
        return false;
    }

    /// <summary>The paragraph's WORD tokens as (match key, visible char count), in order.</summary>
    private static List<(string Key, int Chars)> ParagraphWordKeys(IrParagraph p, IrDiffSettings settings)
    {
        var words = new List<(string, int)>();
        foreach (var t in IrDiffTokenizer.Tokenize(p, settings))
            if (t.Kind == IrDiffTokenKind.Word)
                words.Add((t.MatchKey, t.Text.Length));
        return words;
    }

    /// <summary>Char-weighted LCS over word-key sequences; returns per-index matched flags for both
    /// sides. Degenerate or oversized inputs return all-false (no evidence, never a wrong claim).</summary>
    private static (bool[] MatchedA, bool[] MatchedB) WordLcsFlags(
        List<(string Key, int Chars)> a, List<(string Key, int Chars)> b)
    {
        var matchedA = new bool[a.Count];
        var matchedB = new bool[b.Count];
        if (a.Count == 0 || b.Count == 0 || (long)a.Count * b.Count > 250_000)
            return (matchedA, matchedB);
        var dp = new int[a.Count + 1, b.Count + 1];
        for (int i = a.Count - 1; i >= 0; i--)
            for (int j = b.Count - 1; j >= 0; j--)
            {
                int best = Math.Max(dp[i + 1, j], dp[i, j + 1]);
                if (a[i].Key == b[j].Key)
                    best = Math.Max(best, dp[i + 1, j + 1] + Math.Max(1, Math.Min(a[i].Chars, b[j].Chars)));
                dp[i, j] = best;
            }
        for (int i = 0, j = 0; i < a.Count && j < b.Count;)
        {
            if (a[i].Key == b[j].Key &&
                dp[i, j] == dp[i + 1, j + 1] + Math.Max(1, Math.Min(a[i].Chars, b[j].Chars)))
            {
                matchedA[i] = true;
                matchedB[j] = true;
                i++;
                j++;
            }
            else if (dp[i + 1, j] >= dp[i, j + 1])
            {
                i++;
            }
            else
            {
                j++;
            }
        }
        return (matchedA, matchedB);
    }

    // ------------------------------------------------------------------ junction pairing (Word matcher parity)

    // Calibrated constants (empirically fitted against Word's compare output, 2026-07;
    // per-variant subset means and the decoded oracle data points are recorded in the commit
    // message / CHANGELOG). Candidate predicates measured: ≥1 shared word (mean +5.13, 3 docs
    // regressed >2pts), ≥2 shared words (−0.68), shared word + hard displacement cap (+4.61,
    // 3 regressed), word-Jaccard floors 0.10/0.15/0.20 (+4.06/+3.40/+1.74), Jaccard+λ·displacement
    // (+4.34), + diagonal growth (+5.65), + conditional 1×1 (+5.71), + growth size-parity (+6.00,
    // ZERO docs regressed >2pts — the shipped configuration).

    /// <summary>A regular junction pair must share at least this many lexical WORD tokens —
    /// zero-shared paragraphs never pair (oracle: "Support Tickets" ↔ "Test 1 – Fixed Width Table"
    /// stayed separate). The labeled calendar-date bridge is a separately bounded LCS fallback.</summary>
    private const int JunctionMinSharedWords = 1;

    /// <summary>Word-token Jaccard floor of the junction LCS. 0.10 splits the decoded oracle
    /// boundary: "Title Style Centered Demo" ↔ "Times New Roman Font Demo" (0.125, Word PAIRS) vs
    /// header_no_rels's stopword-grade overlap ("…with just an empty p…" ↔ "…with bold creates the
    /// strongest…", 0.091, Word keeps separate).</summary>
    private const double JunctionMinWordJaccard = 0.10;

    /// <summary>λ of the junction locality term: the Jaccard floor grows by λ·|relative
    /// displacement|, so weak pairs only form near their own position (same discipline as
    /// <see cref="PairLocalityPenalty"/> — Word deletes distant old content wholesale rather than
    /// pairing it with a weakly-similar counterpart across the gap).</summary>
    private const double JunctionDispLambda = 0.3;

    /// <summary>Growth size-parity guard: on shared-word-only evidence a paragraph does not pair
    /// with one more than ~3× its word count. Refined decode (2026-07-27): the boundary is LONE
    /// shared-word evidence — with ≥2 distinct shared content words Word pairs regardless of bulk
    /// (the 31-word justified body pairs with the 7-word "This document demonstrates large 24pt
    /// font size." on the shared leading phrase, the tail overflowing into the next paragraph), so
    /// <see cref="SameSlotPair"/> waives this ratio at evidence ≥2 and keeps it for evidence 1.</summary>
    private const double JunctionGrowRatio = 1.0 / 3;

    /// <summary>
    /// LCS bound: the pass is skipped when the free-paragraph grid exceeds this product, keeping the
    /// aligner inside its documented G²-class gap budget (the adversarial scale guard).
    /// </summary>
    private const int JunctionPairScaleCeiling = 10000;

    /// <summary>
    /// Order-preserving junction pairing over a gap's remaining free PARAGRAPHS (Word-matcher
    /// parity — see the call-site comment in <see cref="FillOneGap"/>). Computes the maximum
    /// weighted longest-common-subsequence over the (still-ordered) leftover paragraph lists where a
    /// pair is admissible iff it (a) does not cross an already-formed non-Moved pair of this gap,
    /// (b) shares at least <see cref="JunctionMinSharedWords"/> lexical WORD tokens
    /// (punctuation/whitespace/numeric-ordinal overlap is no evidence — Word never pairs on it), or
    /// is the bounded labeled calendar-date bridge, and (c) clears the displacement-scaled
    /// word-Jaccard floor <see cref="JunctionMinWordJaccard"/> + <see cref="JunctionDispLambda"/>·disp.
    /// Chosen pairs become <see cref="IrAlignmentKind.Modified"/> (rendered as Word's single mixed
    /// ins+del paragraph); the rest fall through to Deleted/Inserted exactly as before. LCS
    /// maximizes pair COUNT first, then total word-Jaccard (deterministic index-order tie-break),
    /// and is non-crossing among its own picks by construction. A diagonal growth phase then
    /// extends pairings outward from every in-gap pair (see the inline comment).
    /// </summary>
    private static void JunctionPair(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        int leftFrom, int leftTo, int rightFrom, int rightTo,
        List<int> leftoverLeft, List<int> leftoverRight,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity)
    {
        var ls = new List<int>();
        foreach (int li in leftoverLeft)
            if (leftBlocks[li] is IrParagraph)
                ls.Add(li);
        var rs = new List<int>();
        foreach (int rj in leftoverRight)
            if (rightBlocks[rj] is IrParagraph)
                rs.Add(rj);
        int m = ls.Count, n = rs.Count;
        if (m == 0 || n == 0 || (long)m * n > JunctionPairScaleCeiling)
            return;

        // Non-crossing bounds versus pairs already formed INSIDE this gap (SimilarityPair Modified
        // pairs, table zips, split/merge groups; Moved/MovedModified are exempt — long-range
        // correspondence belongs to the move detector). All in-gap partners lie inside the gap, so a
        // single ascending/descending sweep over [leftFrom, leftTo) yields, for each candidate left,
        // the window of right indexes that keeps document order reconstructible on reject.
        var maxBelow = new int[m];
        var minAbove = new int[m];
        {
            int running = int.MinValue, k = 0;
            for (int i = leftFrom; i < leftTo && k < m; i++)
            {
                if (i == ls[k]) { maxBelow[k] = running; k++; continue; }
                if (leftMatch[i] != -1 &&
                    leftKind[i] != IrAlignmentKind.Moved && leftKind[i] != IrAlignmentKind.MovedModified)
                    running = Math.Max(running, leftMatch[i]);
            }
            running = int.MaxValue; k = m - 1;
            for (int i = leftTo - 1; i >= leftFrom && k >= 0; i--)
            {
                if (i == ls[k]) { minAbove[k] = running; k--; continue; }
                if (leftMatch[i] != -1 &&
                    leftKind[i] != IrAlignmentKind.Moved && leftKind[i] != IrAlignmentKind.MovedModified)
                    running = Math.Min(running, leftMatch[i]);
            }
        }

        // PAIRING-EVIDENCE discipline (both corpus-decoded): qualifying shared lexical content is either
        // (a) at least one shared word that is not an English closed-class function word — Word
        // never pairs replace-gap paragraphs on stopword-grade overlap alone ('2.2 Numbered (with
        // nested)' does NOT merge into 'Q1: Launch v2.0 with new dashboard' on the shared "with",
        // 34pts worse when it did; 'This text will be indented.' does NOT merge into 'This
        // document contains a hyperlink to a website.' on the sentence-initial "This", 19pts
        // worse — while shared CONTENT words pair even when repeated across the gap: 'Title',
        // 'Demo', 'Q1'); or (b) CONTAINMENT — the shared words cover at least HALF of the smaller
        // side's words, in which case even function-word overlap pairs (Word merges the paragraph
        // 'a' into "A) ST_OnOff values for <w:b> on a run:", 21pts better when we do too: a
        // mostly-contained paragraph is an extension, not a replacement).
        bool HasPairingEvidence(IrParagraph lp, IrParagraph rp, int sharedWords)
        {
            int minWords = Math.Min(similarity.PairingWordCount(lp), similarity.PairingWordCount(rp));
            if (minWords > 0 && sharedWords * 2 >= minWords)
                return true;
            var a = similarity.PairingWordKeys(lp);
            var b = similarity.PairingWordKeys(rp);
            var (small, large) = a.Count <= b.Count ? (a, b) : (b, a);
            foreach (var kv in small)
                if (large.ContainsKey(kv.Key) && !IsFunctionWordKey(kv.Key))
                    return true;
            return false;
        }

        // Pair weight: 0 = inadmissible; otherwise the word-Jaccard (used only as the LCS
        // secondary objective). Computed once per candidate cell; bags are cached per Align call.
        double Weight(int i, int j)
        {
            int li = ls[i], rj = rs[j];
            if (rj <= maxBelow[i] || rj >= minAbove[i])
                return 0;
            var lp = (IrParagraph)leftBlocks[li];
            var rp = (IrParagraph)rightBlocks[rj];
            var (shared, jaccard) = similarity.PairingWordOverlap(lp, rp);
            double posL = m == 1 ? 0 : (double)i / (m - 1);
            double posR = n == 1 ? 0 : (double)j / (n - 1);
            double disp = Math.Abs(posL - posR);
            double floor = JunctionMinWordJaccard + JunctionDispLambda * disp;
            if (shared >= JunctionMinSharedWords)
            {
                if (jaccard < floor || !HasPairingEvidence(lp, rp, shared))
                    return 0;
                return jaccard;
            }

            // Word's product-roadmap oracle has a single semantic exception: a short title ending
            // in a year pairs with a labeled Date: Month day, year paragraph. Do not promote a
            // generic year into weak evidence or diagonal-growth fuel.
            if (!similarity.IsLabeledCalendarDateBridge(lp, rp))
                return 0;
            var (bridgeShared, bridgeJaccard) = similarity.JunctionWordOverlap(lp, rp);
            return bridgeShared >= JunctionMinSharedWords && bridgeJaccard >= floor ? bridgeJaccard : 0;
        }

        var weight = new double[m, n];
        for (int i = 0; i < m; i++)
            for (int j = 0; j < n; j++)
                weight[i, j] = Weight(i, j);

        // Weighted LCS DP: maximize (pair count, total weight) lexicographically. dp[i, j] covers
        // ls[0..i) × rs[0..j). Deterministic: pure function of the weight grid + fixed preference
        // order (take > skip-left > skip-right) applied identically in DP and backtrack.
        var count = new int[m + 1, n + 1];
        var total = new double[m + 1, n + 1];
        for (int i = 1; i <= m; i++)
            for (int j = 1; j <= n; j++)
            {
                int bc = count[i - 1, j];
                double bt = total[i - 1, j];
                if (count[i, j - 1] > bc || (count[i, j - 1] == bc && total[i, j - 1] > bt))
                {
                    bc = count[i, j - 1];
                    bt = total[i, j - 1];
                }
                double w = weight[i - 1, j - 1];
                if (w > 0)
                {
                    int tc = count[i - 1, j - 1] + 1;
                    double tt = total[i - 1, j - 1] + w;
                    if (tc > bc || (tc == bc && tt > bt))
                    {
                        bc = tc;
                        bt = tt;
                    }
                }
                count[i, j] = bc;
                total[i, j] = bt;
            }

        // Backtrack (mirrors the DP's preference order).
        var pairs = new List<(int Li, int Rj)>();
        {
            int i = m, j = n;
            while (i > 0 && j > 0)
            {
                double w = weight[i - 1, j - 1];
                if (w > 0 && count[i, j] == count[i - 1, j - 1] + 1 &&
                    total[i, j] == total[i - 1, j - 1] + w)
                {
                    pairs.Add((ls[i - 1], rs[j - 1]));
                    i--; j--;
                }
                else if (count[i, j] == count[i - 1, j] && total[i, j] == total[i - 1, j])
                    i--;
                else
                    j--;
            }
        }

        foreach (var (li, rj) in pairs)
        {
            leftKind[li] = IrAlignmentKind.Modified;
            rightKind[rj] = IrAlignmentKind.Modified;
            leftMatch[li] = rj;
            rightMatch[rj] = li;
            leftoverLeft.Remove(li);
            leftoverRight.Remove(rj);
        }

        // Diagonal GROWTH (patience-style anchor extension): a free paragraph DIAGONALLY ADJACENT to
        // an already-formed pair of this gap pairs on ≥1 shared word alone — the neighbor pair is the
        // positional evidence the Jaccard floor otherwise demands. This reproduces Word pairing e.g.
        // "Demonstrating Heading 3 paragraph style." ↔ "Heading 4 style with right alignment and
        // italic formatting." (word-Jaccard 0.077 — below any defensible floor, but sitting right
        // under the paired demo titles). Unsupported stopword-grade pairs (header_no_rels) still
        // never form: growth only steps ±1 from a real pair, and each step needs a shared word.
        // Same scale ceiling as the LCS, measured on the FULL gap (growth scans it for seeds).
        if ((long)(leftTo - leftFrom) * (rightTo - rightFrom) <= JunctionPairScaleCeiling)
        {
            bool CrossesAny(int nl, int nr)
            {
                for (int i = leftFrom; i < leftTo; i++)
                {
                    if (leftMatch[i] == -1 ||
                        leftKind[i] == IrAlignmentKind.Moved || leftKind[i] == IrAlignmentKind.MovedModified)
                        continue;
                    if ((i < nl && leftMatch[i] > nr) || (i > nl && leftMatch[i] < nr))
                        return true;
                }
                return false;
            }

            var queue = new Queue<(int L, int R)>();
            for (int i = leftFrom; i < leftTo; i++)
                if (leftMatch[i] != -1 &&
                    leftKind[i] != IrAlignmentKind.Moved && leftKind[i] != IrAlignmentKind.MovedModified)
                    queue.Enqueue((i, leftMatch[i]));

            while (queue.Count > 0)
            {
                var (l, r) = queue.Dequeue();
                for (int d = -1; d <= 1; d += 2)
                {
                    int nl = l + d, nr = r + d;
                    if (nl < leftFrom || nl >= leftTo || nr < rightFrom || nr >= rightTo)
                        continue;
                    if (leftMatch[nl] != -1 || rightMatch[nr] != -1)
                        continue;
                    if (leftBlocks[nl] is not IrParagraph lp || rightBlocks[nr] is not IrParagraph rp)
                        continue;
                    var (shared, _) = similarity.PairingWordOverlap(lp, rp);
                    if (shared < JunctionMinSharedWords)
                        continue;
                    // Size-parity guard: on shared-word-only evidence a paragraph does not pair
                    // with one several times its word count (see JunctionGrowRatio).
                    int wl = similarity.PairingWordCount(lp), wr = similarity.PairingWordCount(rp);
                    if (Math.Min(wl, wr) < JunctionGrowRatio * Math.Max(wl, wr))
                        continue;
                    // Pairing-evidence discipline (same as the LCS): adjacency to a pair plus
                    // a shared function word is still no evidence — see HasPairingEvidence.
                    if (!HasPairingEvidence(lp, rp, shared))
                        continue;
                    if (CrossesAny(nl, nr))
                        continue;
                    leftKind[nl] = IrAlignmentKind.Modified;
                    rightKind[nr] = IrAlignmentKind.Modified;
                    leftMatch[nl] = nr;
                    rightMatch[nr] = nl;
                    leftoverLeft.Remove(nl);
                    leftoverRight.Remove(nr);
                    queue.Enqueue((nl, nr));
                }
            }
        }
    }

    /// <summary>
    /// English closed-class function words (case-insensitive) — words that carry no pairing
    /// evidence for the junction discipline (see <c>HasContentSharedWord</c> in
    /// <see cref="JunctionPair"/>). Non-English text simply finds no members here, so the
    /// discipline degrades to "any shared word" for such corpora (documented scope).
    /// </summary>
    /// <summary>Closed-class function-word test shared with the cross-paragraph segmenter's
    /// count-equal construct gate (a lone same-ordinal function-word match never forms one).</summary>
    internal static bool IsFunctionWordKey(string key)
    {
        // Link/interruption metadata is sentinel-framed and is not part of the visible word.
        int suffix = key.IndexOf('\u0001');
        return FunctionWords.Contains(suffix < 0 ? key : key[..suffix]);
    }

    private static readonly HashSet<string> FunctionWords = new(StringComparer.OrdinalIgnoreCase)
    {
        "a", "an", "the", "and", "or", "but", "nor", "so", "yet",
        "of", "in", "on", "at", "by", "for", "with", "to", "from", "as",
        "into", "over", "under", "up", "down", "out", "off", "about", "after",
        "before", "between", "during", "through", "per", "via",
        "is", "are", "was", "were", "be", "been", "being", "am",
        "do", "does", "did", "have", "has", "had",
        "will", "would", "can", "could", "shall", "should", "may", "might", "must",
        "this", "that", "these", "those", "it", "its",
        "he", "she", "they", "them", "his", "her", "their",
        "we", "us", "our", "you", "your", "i", "me", "my",
        "not", "no", "if", "then", "than", "there", "here",
        "when", "where", "which", "who", "whom", "what", "why", "how",
        "all", "each", "both", "some", "any", "such", "same", "other", "another",
        "more", "most", "only", "just", "also", "too", "very", "own",
    };

    // ------------------------------------------------------------------ split/merge detection (M2.6)

    /// <summary>
    /// One-directional 1:N containment scan over a gap, side-parameterized so the SAME worker serves
    /// both directions: for a SPLIT, singular = left / plural = right (one left paragraph whose
    /// content migrated across N adjacent right paragraphs); for a MERGE the call mirrors the sides
    /// (singular = right / plural = left) and stamps <see cref="IrAlignmentKind.Merge"/>.
    /// </summary>
    /// <remarks>
    /// <para><b>Candidates (F4.2).</b> A singular-side gap block qualifies only if it is an
    /// <see cref="IrParagraph"/> that is either still FREE or was Modified-paired BY THIS GAP'S
    /// SimilarityPair to a plural-side paragraph inside this gap. Unchanged/FormatOnly/Moved blocks
    /// are NEVER candidates: an identity-reserved (WC022) or content-anchored pair is
    /// ContentHash-equal, so its singular side has ZERO unmatched tail — promoting it could only
    /// manufacture a false split out of a genuinely-new neighbor (review finding F4.2; regression
    /// test <c>Detection_never_promotes_an_identity_reserved_unchanged_pair</c>).</para>
    /// <para><b>Consumption (F2.2).</b> Scan order is ascending singular index; the first qualifying
    /// window per candidate wins; fired members get their match slots stamped immediately, and a
    /// candidate window never admits an already-consumed (non-free, non-partner) index by
    /// construction — so no block can belong to two groups.</para>
    /// <para><b>Determinism.</b> Pure index-ascending scans; no dictionary enumeration feeds output.</para>
    /// </remarks>
    private static void DetectOneToManyInGap(
        IrNodeList<IrBlock> singularBlocks, IrNodeList<IrBlock> pluralBlocks,
        int singularFrom, int singularTo, int pluralFrom, int pluralTo,
        IrAlignmentKind?[] singularKind, IrAlignmentKind?[] pluralKind,
        int[] singularMatch, int[] pluralMatch,
        List<int> leftoverSingular, List<int> leftoverPlural,
        IrAlignmentKind kind,
        List<(int SingularIndex, List<int> PluralIndexes)> groups,
        IrDiffSettings settings, IrBlockSimilarity similarity)
    {
        // O(1)-prefilter content-token counts, computed lazily once per gap (-1 = not yet counted).
        // The thresholds imply HARD length bounds a window must satisfy before any LCS scoring is
        // worth running: matched ≤ min(singularContent, windowContent), so coverage ≥ T needs
        // windowContent ≥ T·singularContent, and slack ≤ S needs windowContent ≤ singularContent/(1−S)
        // (unmatched ≥ windowContent − singularContent). Without this, a fully-rewritten G×G gap pays
        // G²·LCS for windows that cannot possibly qualify (the adversarial 200×200 scale fixture).
        var pluralContent = new int[pluralTo - pluralFrom];
        Array.Fill(pluralContent, -1);
        int PluralContent(int pj)
        {
            int idx = pj - pluralFrom;
            if (pluralContent[idx] < 0)
                pluralContent[idx] = pluralBlocks[pj] is IrParagraph p ? similarity.ContentTokenCount(p) : 0;
            return pluralContent[idx];
        }

        for (int si = singularFrom; si < singularTo; si++)
        {
            if (singularBlocks[si] is not IrParagraph singularPara)
                continue;

            int partner = -1;
            if (singularMatch[si] != -1)
            {
                // F4.2: only a this-gap Modified pairing may be promoted (see remarks).
                if (singularKind[si] != IrAlignmentKind.Modified)
                    continue;
                partner = singularMatch[si];
                if (partner < pluralFrom || partner >= pluralTo)
                    continue;
            }

            var run = FindQualifyingRun(singularPara, partner, pluralBlocks, pluralFrom, pluralTo,
                pluralMatch, settings, PluralContent, similarity);
            if (run is null)
                continue;

            // A split/merge GROUP needs ≥ 2 members by definition — a 1-member "run" is just an
            // ordinary 1:1 pairing wearing a costume, and admitting it here would bypass the
            // similarity-pair bar entirely (the edge-trimmed containment gates are far laxer than
            // the Jaccard-with-locality bar; the corpus word-salad pairs slipped through exactly
            // this way). A true 1:1 edit either cleared SimilarityPair already or should lower to
            // Delete+Insert.
            if (run.Count < 2)
                continue;

            // The gate guarantees a paired candidate's partner is inside the run, so the partner's
            // prior Modified stamp is overwritten as a member in the loop below — no dissolve step.
            singularKind[si] = kind;
            singularMatch[si] = run[0];
            foreach (int pj in run)
            {
                pluralKind[pj] = kind;
                pluralMatch[pj] = si;
            }

            groups.Add((si, run));

            // Remove the consumed indices so the 1×1-residue rule and the surplus classification
            // only see what genuinely remains in the gap.
            leftoverSingular.Remove(si);
            foreach (int pj in run)
                leftoverPlural.Remove(pj);
        }
    }

    /// <summary>
    /// Enumerate candidate windows of ADJACENT eligible plural-side indices (free paragraphs, or the
    /// candidate's own Modified partner) and return the first — smallest (start, end), both scanned
    /// ascending — that passes ALL gates after edge trimming, or null. Window length is capped at
    /// <see cref="IrDiffSettings.SplitMaxRunLength"/>. Shortest-qualifying-first is deliberate:
    /// the smallest window that already clears the coverage bar absorbs the least foreign content,
    /// so the group claims no more blocks than the evidence supports (a longer window can only add
    /// slack, never coverage the smaller one lacked at the same start).
    /// </summary>
    /// <summary>Minimum LCS-matched Word tokens a member must carry to count as a phrase fragment
    /// (see <see cref="TrimAndGate"/> Gate 1) — a split/merge needs ≥2 such members, not isolated
    /// retained tokens. Also floors the added-text prefilter so a strongly-retained smaller run is
    /// still scored.</summary>
    private const int MinMatchedWordsPerSplitFragment = 2;

    private static List<int>? FindQualifyingRun(
        IrParagraph singular, int partner,
        IrNodeList<IrBlock> pluralBlocks, int pluralFrom, int pluralTo,
        int[] pluralMatch, IrDiffSettings settings, Func<int, int> pluralContent,
        IrBlockSimilarity similarity)
    {
        bool Eligible(int pj) =>
            pluralBlocks[pj] is IrParagraph && (pluralMatch[pj] == -1 || pj == partner);

        // Shared-word prefilter (exact necessary condition, pure performance): TrimAndGate's Gate 1
        // needs ≥2 members each carrying ≥ MinMatchedWordsPerSplitFragment LCS-matched Word tokens,
        // and a member's matched tokens can never exceed its Word-key multiset overlap with the
        // singular. So a singular with fewer than 2·Min words can never split/merge, and a window
        // with fewer than two members overlapping it by ≥ Min words cannot qualify — neither pays
        // for an LCS. Without this, one long whole-rewrite region (a 50×1100 gap of a template
        // against a 120-page document) ran the LCS scorer on hundreds of thousands of windows.
        var singularKeys = similarity.WordKeys(singular);
        int singularWords = 0;
        foreach (var kv in singularKeys)
            singularWords += kv.Value;
        if (singularWords < 2 * MinMatchedWordsPerSplitFragment)
            return null;
        var sharedWords = new int[pluralTo - pluralFrom];
        Array.Fill(sharedWords, -1);
        bool PhraseCandidate(int pj)
        {
            int idx = pj - pluralFrom;
            if (sharedWords[idx] < 0)
            {
                int shared = 0;
                if (pluralBlocks[pj] is IrParagraph pp)
                {
                    var keys = similarity.WordKeys(pp);
                    var (small, large) = keys.Count <= singularKeys.Count ? (keys, singularKeys) : (singularKeys, keys);
                    foreach (var kv in small)
                        if (large.TryGetValue(kv.Key, out int other))
                            shared += Math.Min(kv.Value, other);
                }
                sharedWords[idx] = shared;
            }
            return sharedWords[idx] >= MinMatchedWordsPerSplitFragment;
        }

        // O(1) length prefilter bounds (see DetectOneToManyInGap): a window whose content-token total
        // falls outside [coverage·singular, singular/(1−slack)] cannot clear the thresholds, so the
        // LCS scorer never runs on it. The lower bound uses the UNTRIMMED window (trimming only
        // removes zero-match members, which cannot raise coverage); the upper bound is checked after
        // a hypothetical best-case trim is unknowable cheaply, so it is applied to the raw window —
        // a window that only passes POST-trim is re-admitted because the trimmed window is itself
        // enumerated as a smaller (a,b) candidate by the ascending scan.
        int singularContent = similarity.ContentTokenCount(singular);

        // The added-text path admits messier merges/splits than the coverage path (see TrimAndGate):
        // its surviving paragraph may ADD text (run smaller than singular → drop the coverage-derived
        // lower floor) AND its members may DROP text (run BIGGER than singular → widen the slack-derived
        // upper bound to SplitAddedTextMaxSlack). The ≥2-phrase-member + slack gates in TrimAndGate do
        // the real filtering; these bounds only prune windows that cannot possibly qualify (perf).
        double effectiveSlack = settings.MergeSplitAllowAddedText
            ? Math.Max(settings.SplitForeignSlack, settings.SplitAddedTextMaxSlack)
            : settings.SplitForeignSlack;
        double maxWindowContent = singularContent / (1.0 - effectiveSlack);
        double minWindowContent = settings.SplitCoverageThreshold * singularContent;
        if (settings.MergeSplitAllowAddedText)
            minWindowContent = Math.Min(minWindowContent, 2 * MinMatchedWordsPerSplitFragment);

        // Retention prefilter (exact necessary condition, pure performance; issue #863). TrimAndGate passes a
        // window only if its edge-trimmed sub-window keeps at most effectiveSlack of its content unmatched and
        // covers at least the lower of the two coverage floors of the singular. Every LCS-matched content token
        // is shared by MatchKey, so a member can contribute at most its content overlap with the singular. When
        // no contiguous sub-window of two or more members can meet both floors on that bound, TrimAndGate is
        // certain to return null and its LCS is skipped. Two unrelated long documents otherwise scored nearly
        // every window: their paragraphs all share a couple of common words, so the phrase prefilter admits them.
        double minCoverage = settings.MergeSplitAllowAddedText
            ? Math.Min(settings.SplitCoverageThreshold, settings.SplitAddedTextMinCoverage)
            : settings.SplitCoverageThreshold;
        var contentOverlap = new int[pluralTo - pluralFrom];
        Array.Fill(contentOverlap, -1);
        int ContentOverlap(int pj)
        {
            int idx = pj - pluralFrom;
            if (contentOverlap[idx] < 0)
                contentOverlap[idx] = pluralBlocks[pj] is IrParagraph pp ? similarity.ContentOverlap(singular, pp) : 0;
            return contentOverlap[idx];
        }
        bool SomeSubWindowCanPass(int a, int b)
        {
            const double Tolerance = 1e-9;
            for (int lo = a; lo < b; lo++)
            {
                int bound = 0, content = 0;
                for (int hi = lo; hi <= b; hi++)
                {
                    bound += ContentOverlap(hi);
                    content += pluralContent(hi);
                    if (hi == lo)
                        continue;
                    int matched = Math.Min(bound, singularContent);
                    double coverage = singularContent == 0 ? 0.0 : (double)matched / singularContent;
                    double slack = content == 0 ? 0.0 : (double)(content - matched) / content;
                    if (coverage >= minCoverage - Tolerance && slack <= effectiveSlack + Tolerance)
                        return true;
                }
            }
            return false;
        }

        // A COVERAGE-path window is returned immediately (shortest-qualifying-first, ascending a then b —
        // the pre-2026-07 behavior: the smallest window already clearing the coverage bar is complete, so
        // absorbing more members only adds foreign content). An ADDED-TEXT-path window (coverage waived)
        // is NOT returned eagerly: because its coverage floor is far below 1.0, a truncated prefix of a
        // genuine multi-member merge/split would qualify first (a full-coverage 3-way split's 2-member
        // prefix covers ~0.67 ≥ SplitAddedTextMinCoverage). Instead the highest-coverage added-text window
        // is remembered and returned only if NO coverage-path window qualifies anywhere — so a clean split
        // still fires at its complete member count while an added-text merge fires at its best window.
        List<int>? bestAddedText = null;
        double bestAddedTextCoverage = -1.0;
        for (int a = pluralFrom; a < pluralTo; a++)
        {
            if (!Eligible(a))
                continue;
            int windowContent = pluralContent(a);
            int phraseCandidates = PhraseCandidate(a) ? 1 : 0;
            for (int b = a + 1; b < pluralTo && b - a + 1 <= settings.SplitMaxRunLength; b++)
            {
                if (!Eligible(b))
                    break; // adjacency requirement: the window must be a contiguous eligible run
                windowContent += pluralContent(b);
                if (PhraseCandidate(b))
                    phraseCandidates++;
                if (windowContent > maxWindowContent)
                    break; // adding members only grows content — no longer window from this start qualifies
                if (windowContent < minWindowContent)
                    continue; // too little content to cover the singular side yet — extend the window
                if (phraseCandidates < 2)
                    continue; // Gate 1 cannot pass: fewer than two members share ≥ Min words with the singular
                if (!SomeSubWindowCanPass(a, b))
                    continue; // Gates 3+4 cannot pass on any trim of this window
                var trimmed = TrimAndGate(singular, partner, a, b, pluralBlocks, pluralMatch, settings,
                    out bool viaCoveragePath, out double coverage);
                if (trimmed is null)
                    continue;
                if (viaCoveragePath)
                    return trimmed;
                if (coverage > bestAddedTextCoverage)
                {
                    bestAddedTextCoverage = coverage;
                    bestAddedText = trimmed;
                }
            }
        }

        return bestAddedText;
    }

    /// <summary>
    /// Score one window, apply the R2 edge trim, and check the firing gates. Returns the trimmed
    /// member index list when the window qualifies, else null.
    /// </summary>
    /// <remarks>
    /// <b>R2 edge trim (false-positive guard).</b> Leading and trailing members with ZERO
    /// LCS-matched content tokens are dropped before gating: an unrelated edge insert (net-new
    /// neighbor paragraph) and an edge empty carrier (an empty paragraph has no content tokens, so
    /// it can never match) must not ride along in a split group just because they are adjacent.
    /// INTERIOR zero-match members — WC-1830's net-new math paragraph between the two halves — are
    /// deliberately KEPT (absorbed): they sit between matched segments, so excluding them would
    /// break the run's adjacency, and their foreign content is already priced by the slack gate.
    /// </remarks>
    private static List<int>? TrimAndGate(
        IrParagraph singular, int partner, int a, int b,
        IrNodeList<IrBlock> pluralBlocks, int[] pluralMatch, IrDiffSettings settings,
        out bool viaCoveragePath, out double coverage)
    {
        viaCoveragePath = false;
        coverage = 0.0;
        var window = new List<int>(b - a + 1);
        for (int pj = a; pj <= b; pj++)
            window.Add(pj);
        var paras = window.Select(pj => (IrParagraph)pluralBlocks[pj]).ToList();
        var score = IrSplitSegmenter.Score(singular, paras, settings);

        // R2 edge trim (see remarks).
        int lo = 0, hi = window.Count - 1;
        while (lo <= hi && score.MemberMatchedContent[lo] == 0)
            lo++;
        while (hi >= lo && score.MemberMatchedContent[hi] == 0)
            hi--;
        if (hi - lo + 1 < 2)
            return null;
        if (lo != 0 || hi != window.Count - 1)
        {
            window = window.GetRange(lo, hi - lo + 1);
            paras = paras.GetRange(lo, hi - lo + 1);
            score = IrSplitSegmenter.Score(singular, paras, settings);
        }

        // Gate 1: ≥2 members carrying at least one content token each. Interior empties are absorbed
        // but do not count toward N — a "split" whose other member is an empty carrier is not a split.
        int contentMembers = paras.Count(p => HasContentTokens(p, settings));
        if (contentMembers < 2)
            return null;

        // A split needs two phrase-sized inherited fragments, not merely two isolated retained
        // tokens. Without this guard `Video. Click.` → `Video.` + inserted math + `Click` is
        // indistinguishable to the raw LCS from a true split, yet Word treats it as one deleted
        // paragraph plus one coalesced inserted region (WC-1840). The genuine corpus splits and
        // the public split model both carry multiple inherited Word tokens in each textual half.
        int phraseMembers = score.MemberMatchedWords.Count(n => n >= MinMatchedWordsPerSplitFragment);
        if (phraseMembers < 2)
            return null;

        // Gate 2 (paired candidate only): the partner must survive the trim, and at least one OTHER
        // member must be free — otherwise nothing new is being claimed beyond the existing pairing.
        if (partner != -1)
        {
            // The window is a contiguous index range — an O(1) bounds check, not a List.Contains scan.
            if (partner < window[0] || partner > window[window.Count - 1])
                return null;
            bool anyFree = false;
            foreach (int pj in window)
                if (pj != partner && pluralMatch[pj] == -1)
                    anyFree = true;
            if (!anyFree)
                return null;
        }

        // Gates 3+4: containment thresholds on the trimmed run. Two acceptance paths:
        //   (a) COVERAGE path (original): the singular is ≥ SplitCoverageThreshold explained by the run
        //       AND the run drops ≤ SplitForeignSlack — a clean merge/split with little net-new text.
        //   (b) ADDED-TEXT path (Word-parity): the singular ADDS new text (coverage below threshold),
        //       but the run is STRONGLY retained (slack ≤ the stricter SplitAddedTextMaxSlack). Word
        //       merges "A." + "B." → "A. which C. B extended." keeping B's words as retained anchors in
        //       B's slot; requiring 90% singular coverage vetoed those. Run retention (not singular
        //       coverage) is the containment evidence here; the ≥2-phrase-member gate above still holds.
        bool coveragePath = score.Coverage >= settings.SplitCoverageThreshold
                            && score.ForeignSlack <= settings.SplitForeignSlack;
        bool addedTextPath = settings.MergeSplitAllowAddedText
                             && score.Coverage >= settings.SplitAddedTextMinCoverage
                             && score.ForeignSlack <= settings.SplitAddedTextMaxSlack;
        if (!coveragePath && !addedTextPath)
            return null;

        viaCoveragePath = coveragePath;
        coverage = score.Coverage;
        return window;
    }

    /// <summary>True iff the paragraph tokenizes to at least one content (non-Separator, non-Textbox)
    /// token — the same content rule <see cref="IrSplitSegmenter"/> scores by.</summary>
    private static bool HasContentTokens(IrParagraph p, IrDiffSettings settings)
    {
        foreach (var t in IrDiffTokenizer.Tokenize(p, settings))
            if (t.Kind is not (IrDiffTokenKind.Separator or IrDiffTokenKind.Textbox))
                return true;
        return false;
    }

    /// <summary>
    /// In-order first-to-first matching within a gap. For each free right block (in order), pair it
    /// with the FIRST still-free left block (in order) whose key matches under this pass's gate
    /// (content-equal, plus format-equal for Unchanged / format-differ for FormatOnly). This is the
    /// greedy first-to-first matching the plan specifies — it resolves repeated-boilerplate gaps
    /// (identical content+format) into one-to-one Unchanged pairs with the surplus falling out as
    /// Deleted/Inserted, with zero Moved/Modified. It is O(gap²) in the worst case — a single
    /// all-distinct-content gap of size G costs ~G²/2 comparisons, i.e. ~2M at G≈2000 (sub-ms) —
    /// but the dominant boilerplate case (a single shared key) is effectively linear; gaps are
    /// bounded by the spacing between unique anchors, so this never reintroduces a global O(n²).
    /// Scale-guard fixtures (Task 3) should size inputs against that G²/2 bound deliberately.
    /// </summary>
    private static void InOrderRefine(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        List<int> freeLeft, List<int> freeRight,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        bool requireFormatEqual, IrAlignmentKind kind, IrDiffSettings settings,
        IrBlockSimilarity similarity)
    {
        // Phase 1 — SAME-UNID identity reservation (M2.6 Task 2). Before any first-fit, pair every free right
        // block with a free left block that shares BOTH its key (ContentHash + this pass's format gate) AND its
        // persisted unid. The unid is the IR's stable per-element identity (an unchanged paragraph keeps it
        // across the two documents), so an identity-keyed pair is the genuinely-unchanged correspondence. Doing
        // this FIRST stops the plain first-fit below from stealing an identity-matched left for a DIFFERENT-unid
        // right that happens to be scanned earlier — the WC022 crossing: two adjacent empty paragraphs where a
        // bare empty (kept identity) was consumed by an earlier different-identity empty, forcing the leftover
        // to cross document order and reconstruct swapped on reject. Reserving identities keeps the pairing
        // monotonic. Pure deterministic tie-break: it only changes WHICH equal-key left fills an equal-key
        // right (same kind, same accept/reject content), never which blocks pair overall.
        //
        // In-gap pairing is ORDER-PRESERVING: a candidate that crosses any already-formed non-Moved
        // pair is rejected outright (long-range correspondence belongs exclusively to the move
        // detector). Both phases enforce it — unids are content-derived and collide across distinct
        // blocks, so even the phase-1 "identity" reservation can propose a crossing pair. Without
        // the guard, content-equal empty paragraphs pair across intervening tables and the left's
        // empties silently RELOCATE (reject then reproduces the wrong block order).
        // Candidate (l, r) is order-safe iff maxJBelow[l] < r < minJAbove[l]; the bounds are
        // rebuilt after each accepted pair (O(n) per acceptance — within the documented G² budget)
        // so the per-candidate check stays O(1) and the scale guard holds.
        // Bounds are LAZY: allocated and filled on the first actual crossing check. InOrderRefine
        // runs for every gap and most gaps never reach a check (candidates fail the content-hash
        // gate first) — an eager O(n) rebuild per gap invocation compounds to O(n²) across a
        // document's gaps and trips the aligner's scale guard.
        int n = leftMatch.Length;
        int[]? maxJBelow = null;
        int[]? minJAbove = null;
        void RebuildBounds()
        {
            maxJBelow ??= new int[n];
            minJAbove ??= new int[n];
            int running = int.MinValue;
            for (int i = 0; i < n; i++)
            {
                maxJBelow[i] = running;
                if (leftMatch[i] != -1 && leftKind[i] != IrAlignmentKind.Moved)
                    running = Math.Max(running, leftMatch[i]);
            }
            running = int.MaxValue;
            for (int i = n - 1; i >= 0; i--)
            {
                minJAbove[i] = running;
                if (leftMatch[i] != -1 && leftKind[i] != IrAlignmentKind.Moved)
                    running = Math.Min(running, leftMatch[i]);
            }
        }
        bool Crosses(int l, int r)
        {
            if (maxJBelow is null)
                RebuildBounds();
            return r <= maxJBelow![l] || r >= minJAbove![l];
        }
        // Incremental bound propagation with early termination: each position's maxJBelow only
        // ever increases (minJAbove only decreases), so total propagation work across all
        // acceptances is O(n + inversions) — amortized linear for the monotone boilerplate case
        // the scale guard times, never worse than O(n) per acceptance.
        void NoteAccepted(int l0, int r0)
        {
            if (maxJBelow is null)
                return; // bounds never materialized — next Crosses() builds them fresh
            for (int i = l0 + 1; i < n && maxJBelow[i] < r0; i++) maxJBelow[i] = r0;
            for (int i = l0 - 1; i >= 0 && minJAbove![i] > r0; i--) minJAbove[i] = r0;
        }

        foreach (int rj in freeRight)
        {
            if (rightMatch[rj] != -1)
                continue;
            // Blank-spacer FormatOnly gate — see the pass-2 call-site comment in FillOneGap. (A
            // blank can only be content-equal to another blank, so gating one side gates the pair.)
            if (!requireFormatEqual && similarity.IsBlankSpacer(rightBlocks[rj]))
                continue;
            foreach (int candLeft in freeLeft)
            {
                if (leftMatch[candLeft] != -1)
                    continue;
                if (!string.Equals(leftBlocks[candLeft].Anchor.Unid, rightBlocks[rj].Anchor.Unid,
                        StringComparison.Ordinal))
                    continue;
                if (!leftBlocks[candLeft].ContentHash.Equals(rightBlocks[rj].ContentHash))
                    continue;
                if (requireFormatEqual != FormatEqual(leftBlocks[candLeft], rightBlocks[rj], settings))
                    continue;
                if (Crosses(candLeft, rj))
                    continue;

                leftKind[candLeft] = kind;
                rightKind[rj] = kind;
                leftMatch[candLeft] = rj;
                rightMatch[rj] = candLeft;
                NoteAccepted(candLeft, rj);
                break;
            }
        }

        // Phase 2 — first-to-first in document order over whatever identity reservation left free.
        foreach (int rj in freeRight)
        {
            if (rightMatch[rj] != -1)
                continue;
            if (!requireFormatEqual && similarity.IsBlankSpacer(rightBlocks[rj]))
                continue;
            foreach (int candLeft in freeLeft)
            {
                if (leftMatch[candLeft] != -1)
                    continue;
                if (!leftBlocks[candLeft].ContentHash.Equals(rightBlocks[rj].ContentHash))
                    continue;
                bool formatEqual = FormatEqual(leftBlocks[candLeft], rightBlocks[rj], settings);
                if (requireFormatEqual != formatEqual)
                    continue; // Unchanged needs format-equal; FormatOnly needs format-differ
                if (Crosses(candLeft, rj))
                    continue;

                leftKind[candLeft] = kind;
                rightKind[rj] = kind;
                leftMatch[candLeft] = rj;
                rightMatch[rj] = candLeft;
                NoteAccepted(candLeft, rj);
                break;
            }
        }
    }

    /// <summary>
    /// Constructive half of the blank-support rule (see <see cref="ReleaseUnsupportedBlankPairs"/>):
    /// a still-free blank spacer whose PRECEDING neighbour — the block before it on both sides — is an
    /// in-place pair pairs with the still-free blank across from it, as Unchanged when format-equal
    /// and FormatOnly (a retained mark with a pPrChange) otherwise. Blanks at the END of a region are
    /// left to the renderer's backward pilcrow chain, which owns that shape (see the inline note).
    /// Decoded from Word's compare output: the blank between two paired list items keeps its mark even
    /// when the next side re-styled it, where the gap passes — which must not let blanks claim slots
    /// ahead of content — had left it as a deleted blank plus an inserted one. Runs to a fixpoint so a
    /// run of blanks pairs outward from the content at either end; monotone by construction (each new
    /// pair sits diagonally beside an in-place pair with both partners free).
    /// </summary>
    private static void PairSupportedBlanks(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks, IrBlockSimilarity similarity,
        IrDiffSettings settings, IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch)
    {
        int nLeft = leftBlocks.Count;
        int nRight = rightBlocks.Count;

        bool InPlace(int li, int rj) => li >= 0 && rj >= 0 && li < nLeft && rj < nRight &&
            leftMatch[li] == rj && rightMatch[rj] == li &&
            leftKind[li] is not (IrAlignmentKind.Moved or IrAlignmentKind.MovedModified);
        bool FreeBlank(int li, int rj) => li >= 0 && rj >= 0 && li < nLeft && rj < nRight &&
            leftMatch[li] == -1 && rightMatch[rj] == -1 &&
            similarity.IsBlankSpacer(leftBlocks[li]) && similarity.IsBlankSpacer(rightBlocks[rj]);

        bool changed = true;
        while (changed)
        {
            changed = false;
            for (int li = 0; li < nLeft; li++)
            {
                if (leftMatch[li] != -1 || !similarity.IsBlankSpacer(leftBlocks[li]))
                    continue;
                // Support from the PRECEDING pair only. A free blank at the END of a replace region
                // (the block after it on both sides is a pair) belongs to the renderer's backward
                // pilcrow chain, which opens on exactly that empty↔empty candidate and may continue
                // through a wordful member with fusion; pairing it here would split the region and
                // leave the chain without its opener.
                if (li == 0 || leftMatch[li - 1] == -1 || !InPlace(li - 1, leftMatch[li - 1]) ||
                    !FreeBlank(li, leftMatch[li - 1] + 1))
                    continue;
                int rj = leftMatch[li - 1] + 1;
                var kind = FormatEqual(leftBlocks[li], rightBlocks[rj], settings)
                    ? IrAlignmentKind.Unchanged : IrAlignmentKind.FormatOnly;
                leftKind[li] = kind;
                rightKind[rj] = kind;
                leftMatch[li] = rj;
                rightMatch[rj] = li;
                changed = true;
            }
        }
    }

    /// <summary>
    /// Word never retains a blank-spacer paragraph on its own evidence (decoded from Word's compare
    /// output). A blank has no words, so the only thing that can make its pilcrow "the same
    /// paragraph" on both sides is the matched content it sits inside: a blank between two retained or
    /// edited paragraphs is retained with them, while a blank that merely happens to exist in both of
    /// two otherwise unrelated regions is NOT an anchor — Word emits the whole region as one replace
    /// (next content inserted, base content deleted) and the two blanks go with their own sides.
    /// Anchoring such a blank fragments that single region into two halves, scatters the deletions
    /// between them and, at the spine stage, even scopes the gap fill to the wrong halves.
    /// </summary>
    /// <remarks>
    /// <para>A blank in-place pair (<paramref name="leftMatch"/>-linked, not a move) is SUPPORTED when
    /// a diagonal neighbour — the block before it on both sides, or (when the blank run touches the
    /// preceding pair on both sides, see the inline note) the block after it on both sides — is
    /// itself paired in place, and (when that neighbour is another blank pair) is supported in turn:
    /// a run of blanks borrows its support from the content at either end. The document-final
    /// pair is supported structurally: Word always pairs the two final pilcrows. Every other blank pair
    /// is released — at the spine stage (<paramref name="toFreePool"/>) back to the free pool, since the
    /// gap fill may legitimately re-pair it beside a Modified neighbour the spine could not yet see;
    /// after the gap fill to Deleted + Inserted.</para>
    /// <para>Runs in O(n) per call plus a fixpoint over the blank pairs only (each iteration marks at
    /// least one more pair supported or stops), so it never disturbs the aligner's scale guard. Blank-free
    /// alignments are untouched.</para>
    /// </remarks>
    private static void ReleaseUnsupportedBlankPairs(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks, IrBlockSimilarity similarity,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind, int[] leftMatch, int[] rightMatch,
        bool toFreePool)
    {
        int nLeft = leftBlocks.Count;
        int nRight = rightBlocks.Count;

        bool InPlaceLeft(int i) => leftMatch[i] != -1 &&
            leftKind[i] is not (IrAlignmentKind.Moved or IrAlignmentKind.MovedModified);
        bool InPlaceRight(int j) => rightMatch[j] != -1 &&
            rightKind[j] is not (IrAlignmentKind.Moved or IrAlignmentKind.MovedModified);

        // Collect the blank in-place pairs (content-equal ⇒ both blank, so testing the left suffices).
        var blankPairs = new List<int>();
        var isBlankPair = new bool[nLeft];
        for (int i = 0; i < nLeft; i++)
        {
            if (!InPlaceLeft(i) || rightMatch[leftMatch[i]] != i)
                continue;
            if (!similarity.IsBlankSpacer(leftBlocks[i]))
                continue;
            blankPairs.Add(i);
            isBlankPair[i] = true;
        }
        if (blankPairs.Count == 0)
            return;

        var supported = new bool[nLeft];
        bool SupportsFrom(int li, int rj)
        {
            if (li < 0 || rj < 0 || li >= nLeft || rj >= nRight)
                return false;
            if (!InPlaceLeft(li) || !InPlaceRight(rj))
                return false;
            return !isBlankPair[li] || supported[li];
        }

        bool changed = true;
        while (changed)
        {
            changed = false;
            foreach (int li in blankPairs)
            {
                if (supported[li])
                    continue;
                int rj = leftMatch[li];
                // Support from the PRECEDING pair, the structural final pair, or — for a run of blank
                // pairs that reaches back to the preceding in-place block on BOTH sides with nothing
                // free between — from the pair after it (identical blank runs always match). A
                // trailing blank run with free content before it on either side is the renderer's
                // backward pilcrow chain's to form or refuse: Word's rule there depends on what that
                // content is (see EmitGapArranged), which the aligner does not model.
                if ((li == nLeft - 1 && rj == nRight - 1) || SupportsFrom(li - 1, rj - 1) ||
                    (SupportsFrom(li + 1, rj + 1) && BlankRunTouchesPrecedingPair(li, rj)))
                {
                    supported[li] = true;
                    changed = true;
                }
            }
        }

        // Walk back over the run's own blank pairs; the run touches the preceding pair when the block
        // before it is in place (or the document start) on both sides — nothing free in between.
        bool BlankRunTouchesPrecedingPair(int li, int rj)
        {
            int l = li, r = rj;
            while (l > 0 && r > 0 && isBlankPair[l - 1] && leftMatch[l - 1] == r - 1)
            {
                l--;
                r--;
            }
            return (l == 0 || InPlaceLeft(l - 1)) && (r == 0 || InPlaceRight(r - 1));
        }

        foreach (int li in blankPairs)
        {
            if (supported[li])
                continue;
            int rj = leftMatch[li];
            leftMatch[li] = -1;
            rightMatch[rj] = -1;
            // Spine stage: back to the free pool (null = still free for the gap fill). After the gap
            // fill: the terminal leftover kinds, exactly as FillOneGap stamps its own unpaired blocks.
            leftKind[li] = toFreePool ? null : IrAlignmentKind.Deleted;
            rightKind[rj] = toFreePool ? null : IrAlignmentKind.Inserted;
        }
    }

    // ------------------------------------------------------------------ cross-gap fuzzy moves

    /// <summary>
    /// M2.2 Task 3 cross-gap fuzzy move detection. After ALL gap fill, the only remaining Deleted (left)
    /// and Inserted (right) blocks are content that found no in-place counterpart. A relocated-and-edited
    /// block lands here as a Deleted at its old position + an Inserted at its new position. We re-pair such
    /// blocks: among the global leftover Deleted × Inserted candidates, a pair with ≥
    /// <see cref="IrDiffSettings.MoveMinimumTokenCount"/> Word tokens on BOTH sides and similarity ≥
    /// <see cref="IrDiffSettings.MoveSimilarityThreshold"/> becomes a move.
    /// </summary>
    /// <remarks>
    /// <para><b>Greedy + deterministic.</b> Same discipline as in-gap pairing: repeatedly take the
    /// highest-scoring qualifying pair (ties: smallest left index, then smallest right index), consume
    /// both, repeat. Each block is consumed at most once.</para>
    /// <para><b>Move vs MovedModified.</b> A qualifying pair is normally <see cref="IrAlignmentKind.MovedModified"/>
    /// — the edit script re-token-diffs it (move + nested edits, the capability WmlComparer cannot
    /// express). A score of exactly 1.0 means the token multisets are identical; if additionally the
    /// ContentHashes are equal <em>and their formats compare equal</em> the blocks are exact relocations,
    /// which classify as plain <see cref="IrAlignmentKind.Moved"/>. A content-equal paragraph format delta
    /// still needs <see cref="IrAlignmentKind.MovedModified"/> so its FormatChanged token spans are rendered.
    /// In practice exact moves are already caught by off-spine anchoring, but the guard keeps this fallback
    /// consistent.</para>
    /// <para><b>Cost.</b> One similarity score per leftover Deleted × Inserted pair, then one sort of the
    /// pairs that reach the threshold (<see cref="BestFreePairs"/>): D × I scores however many moves are
    /// found, and nothing that grows with the rest of the document. Tokenization is cached (shared with
    /// in-gap pairing), so each leftover block is tokenized at most once across both passes.</para>
    /// </remarks>
    private static void DetectCrossGapMoves(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity, IrDiffSettings settings)
    {
        // Collect global leftovers in ascending index order (drives the deterministic tie-break).
        var deleted = new List<int>();
        for (int i = 0; i < leftBlocks.Count; i++)
            if (leftKind[i] == IrAlignmentKind.Deleted)
                deleted.Add(i);
        var inserted = new List<int>();
        for (int j = 0; j < rightBlocks.Count; j++)
            if (rightKind[j] == IrAlignmentKind.Inserted)
                inserted.Add(j);

        if (deleted.Count == 0 || inserted.Count == 0)
            return;

        double threshold = settings.MoveSimilarityThreshold;
        int minTokens = settings.MoveMinimumTokenCount;

        // A block-level content control owns an OOXML envelope that cannot be expressed with native move
        // markup. Even if a future similarity model assigns it text/word counts, keep it as the reversible
        // delete+insert pair established above. A block under the minimum word count is too short to be a
        // reliable move (mirrors MoveMinimumWordCount).
        bool CanMove(IrBlock block) => block is not IrSdtBlock && similarity.WordCount(block) >= minTokens;
        inserted.RemoveAll(rj => !CanMove(rightBlocks[rj]));

        var candidates = new List<(double Score, int Left, int Right)>();
        var insertedScores = similarity.ScoresAgainst(inserted.ConvertAll(rj => rightBlocks[rj]));
        foreach (int li in deleted)
        {
            if (!CanMove(leftBlocks[li]))
                continue;
            var scores = insertedScores.Of(leftBlocks[li]);
            for (int k = 0; k < inserted.Count; k++)
                if (scores[k] >= threshold)
                    candidates.Add((scores[k], li, inserted[k]));
        }

        // A rewrite is no more a moved paragraph than an edited one (issue #1739). The test runs only on the pair about
        // to be taken, and a deleted block whose best free partner is a rewrite of it is no move at all, so it runs at
        // most once per deleted block however many candidates clear the score.
        bool[]? noMove = null;
        foreach (var (bestScore, bestLeft, bestRight) in BestFreePairs(candidates, leftMatch, rightMatch))
        {
            if (noMove?[bestLeft] == true)
                continue;
            if (similarity.IsRewrite(leftBlocks[bestLeft], rightBlocks[bestRight]))
            {
                (noMove ??= new bool[leftBlocks.Count])[bestLeft] = true;
                continue;
            }

            // A paragraph plain move needs BOTH exact content and format equality. Exact paragraph text with a
            // formatting delta still needs a token diff (FormatChanged spans) so the markup can carry rPrChange
            // at the moved destination and restore the old formatting on reject. Structural blocks do not yet
            // have an equivalent in-move format projection, so retain their existing plain-move behavior.
            var leftBlock = leftBlocks[bestLeft];
            var rightBlock = rightBlocks[bestRight];
            bool needsParagraphFormatProjection = leftBlock is IrParagraph && rightBlock is IrParagraph &&
                !FormatEqual(leftBlock, rightBlock, settings);
            bool exact = bestScore >= 1.0 && leftBlock.ContentHash.Equals(rightBlock.ContentHash) &&
                !needsParagraphFormatProjection;
            var kind = exact ? IrAlignmentKind.Moved : IrAlignmentKind.MovedModified;

            leftKind[bestLeft] = kind;
            rightKind[bestRight] = kind;
            leftMatch[bestLeft] = bestRight;
            rightMatch[bestRight] = bestLeft;
        }
    }

    // ------------------------------------------------------------------ in-place order invariant (#288)

    /// <summary>
    /// One LEFT-owning unit of the alignment: a pairing that carries left content into the right-order
    /// emit at a single right position. <see cref="EmitEntries"/> walks the RIGHT document, so
    /// <c>reject ≡ left</c> reproduces the left blocks in LEFT order only when the units' right positions
    /// ascend with their left positions.
    /// </summary>
    /// <param name="LeftIndex">The unit's first left block — its position in the left document.</param>
    /// <param name="RightPosition">Where <see cref="EmitEntries"/> emits the unit's entry.</param>
    /// <param name="Weight">What keeping the unit in place is worth — the currency of the max-weight pick
    /// when a crossing has to be cut.</param>
    /// <param name="Group">Index into <c>splitGroups</c>/<c>mergeGroups</c>, or -1 for a 1:1 pair.</param>
    private readonly record struct OrderUnit(
        int LeftIndex, int RightPosition, OrderWeight Weight, int Group, IrAlignmentKind Kind);

    /// <summary>
    /// The worth of a set of in-place units, compared field by field: first the content
    /// <paramref name="Blocks"/> kept paired (2 for a 1:1 pair, 1+N for a split/merge group), then how alike
    /// the paired blocks are (1 per content-equal pair, the similarity score of a Modified pair), then the
    /// blank spacers kept. A blank spacer is interchangeable with any other, so it counts for no blocks: a
    /// blank on the wrong side of an edited table never costs the table its pairing, and the blank is the
    /// one released. Under an anchor minimum a pair of paragraphs below it, such as two position labels, counts
    /// the same way: the caller has said such a paragraph is no evidence of where the documents line up.
    /// </summary>
    private readonly record struct OrderWeight(int Blocks, double Likeness, int Blanks) : IComparable<OrderWeight>
    {
        public static OrderWeight operator +(OrderWeight a, OrderWeight b) =>
            new(a.Blocks + b.Blocks, a.Likeness + b.Likeness, a.Blanks + b.Blanks);

        public int CompareTo(OrderWeight other) =>
            (Blocks, Likeness, Blanks).CompareTo((other.Blocks, other.Likeness, other.Blanks));
    }

    /// <summary>
    /// Global ORDER guarantee for the reject direction (issue #288).
    /// <para>Some passes that form an in-gap pairing enforce the order-preserving discipline against the
    /// pairings that existed WHEN THEY RAN (<see cref="InOrderRefine"/>'s crossing bounds,
    /// <see cref="SameSlotPair"/>'s and <see cref="JunctionPair"/>'s <c>maxBelow</c>/<c>minAbove</c> sweeps);
    /// <see cref="SimilarityPair"/> pairs by content and enforces none, so a clause that moved past edited
    /// neighbours crosses their pairs (issue #1714). And nothing re-checks the pairings a LATER pass adds: the split/merge containment scan runs after the refinement passes, so a group could
    /// straddle a pair those passes had already formed between two verbatim-DUPLICATE blocks (duplicates
    /// never anchor — <see cref="BuildUniqueIndex"/> keys on unique content — so which occurrence pairs with
    /// which is decided in-gap, and the loser is free to sit on the wrong side of a group). The straddled
    /// pair then emits at ITS right position and the group at THEIRS, and reject rebuilds the two left
    /// blocks in the wrong ORDER. Content is never lost either way (the fuzzer's word multisets always
    /// matched); only the order drifts.</para>
    /// <para>Rather than teach each pass about the others, the invariant is enforced ONCE here over all
    /// left-owning units: keep a maximum-WEIGHT strictly-increasing subsequence of (left → right position)
    /// and RELEASE the rest to plain Deleted/Inserted, which is always reversible. The weight
    /// (<see cref="OrderWeight"/>) is first the blocks kept paired, so an ambiguous cut sacrifices the pairing
    /// that holds the least content (a 1:1 duplicate pair rather than a 3-block merge group), and between
    /// equal block counts the set whose pairs are most alike, so the clauses that kept their order stay in
    /// place and the one that moved past them is the one released. Because this runs before cross-gap move detection, a
    /// released pair that IS a relocation comes straight back as a Moved — often a strictly better reading
    /// than the in-place pairing it replaced.</para>
    /// <para>Fast path: an already-monotone alignment (every corpus document, and 1997 of 2000 fuzz seeds)
    /// returns after one linear scan with nothing touched, so the common path is byte-identical.</para>
    /// </summary>
    private static void EnforceInPlaceOrderMonotonicity(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks, IrBlockSimilarity similarity,
        IrDiffSettings settings, IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        List<(int SingularIndex, List<int> PluralIndexes)> splitGroups,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups)
    {
        // Under an anchor minimum a paragraph below it is weaker evidence of where the documents line up: a pair of two
        // blank paragraphs weighs as a blank spacer, and any other pair of two short paragraphs as one block instead of
        // two, so one never outweighs a pair of real content, an edited one included, but several still do.
        bool IsShortPair(int li, int rj) => settings.MinimumAnchorWordCount > 0
            && IsShortParagraph(leftBlocks[li], similarity, settings) && IsShortParagraph(rightBlocks[rj], similarity, settings);

        // Split group: keyed by its ONE left block. Merge group: keyed by its FIRST left member (the
        // later members ride the same entry, so they contribute no unit of their own).
        var splitBySingularLeft = new Dictionary<int, int>();
        for (int g = 0; g < splitGroups.Count; g++)
            splitBySingularLeft[splitGroups[g].SingularIndex] = g;
        var mergeByFirstLeft = new Dictionary<int, int>();
        for (int g = 0; g < mergeGroups.Count; g++)
            mergeByFirstLeft[mergeGroups[g].PluralIndexes[0]] = g;

        var units = new List<OrderUnit>();
        for (int li = 0; li < leftBlocks.Count; li++)
        {
            var kind = leftKind[li];
            switch (kind)
            {
                case IrAlignmentKind.Split when splitBySingularLeft.TryGetValue(li, out int sg):
                    // Emitted at the FIRST member's right position (see EmitEntries).
                    units.Add(new OrderUnit(li, splitGroups[sg].PluralIndexes[0],
                        new(1 + splitGroups[sg].PluralIndexes.Count, 0, 0), sg, IrAlignmentKind.Split));
                    break;
                case IrAlignmentKind.Merge when mergeByFirstLeft.TryGetValue(li, out int mg):
                    units.Add(new OrderUnit(li, mergeGroups[mg].SingularIndex,
                        new(1 + mergeGroups[mg].PluralIndexes.Count, 0, 0), mg, IrAlignmentKind.Merge));
                    break;
                case IrAlignmentKind.Modified when leftMatch[li] >= 0:
                    units.Add(new OrderUnit(li, leftMatch[li], new(2, 0, 0), -1, kind.Value));
                    break;
                case IrAlignmentKind.Unchanged or IrAlignmentKind.FormatOnly when leftMatch[li] >= 0:
                    units.Add(new OrderUnit(li, leftMatch[li],
                        similarity.IsBlankSpacer(leftBlocks[li]) ? new(0, 0, 1) : new(2, 1, 0), -1, kind.Value));
                    break;
                // Deleted blocks are interleaved by EmitEntries' left-anchored buckets (which follow the
                // units), and Moved/MovedModified emit a separate source op at their LEFT position — both
                // reproduce left order once the units themselves are monotone.
            }
        }

        bool monotone = true;
        for (int u = 1; u < units.Count && monotone; u++)
            monotone = units[u].RightPosition > units[u - 1].RightPosition;
        if (monotone)
            return;

        // Only a crossing needs the Modified pairs scored, so the common path never pays for it.
        for (int u = 0; u < units.Count; u++)
        {
            if (units[u] is { Group: -1, Kind: not IrAlignmentKind.Split and not IrAlignmentKind.Merge } pair &&
                IsShortPair(pair.LeftIndex, pair.RightPosition))
                units[u] = pair with
                {
                    Weight = similarity.IsBlankSpacer(leftBlocks[pair.LeftIndex]) && similarity.IsBlankSpacer(rightBlocks[pair.RightPosition])
                        ? new(0, 0, 1)
                        : new(1, pair.Kind == IrAlignmentKind.Modified
                            ? similarity.Score(leftBlocks[pair.LeftIndex], rightBlocks[pair.RightPosition]) : 1, 0),
                };
            else if (units[u] is { Kind: IrAlignmentKind.Modified } unit)
                units[u] = unit with
                {
                    Weight = new(2, similarity.Score(leftBlocks[unit.LeftIndex], rightBlocks[unit.RightPosition]), 0),
                };
        }

        var keep = MaxWeightIncreasingUnits(units, rightBlocks.Count);
        var releasedSplits = new HashSet<int>();
        var releasedMerges = new HashSet<int>();
        for (int u = 0; u < units.Count; u++)
        {
            if (keep.Contains(u))
                continue;
            var unit = units[u];
            switch (unit.Kind)
            {
                case IrAlignmentKind.Split:
                    releasedSplits.Add(unit.Group);
                    leftKind[unit.LeftIndex] = IrAlignmentKind.Deleted;
                    leftMatch[unit.LeftIndex] = -1;
                    foreach (int rj in splitGroups[unit.Group].PluralIndexes)
                    {
                        rightKind[rj] = IrAlignmentKind.Inserted;
                        rightMatch[rj] = -1;
                    }
                    break;
                case IrAlignmentKind.Merge:
                    releasedMerges.Add(unit.Group);
                    foreach (int mi in mergeGroups[unit.Group].PluralIndexes)
                    {
                        leftKind[mi] = IrAlignmentKind.Deleted;
                        leftMatch[mi] = -1;
                    }
                    rightKind[mergeGroups[unit.Group].SingularIndex] = IrAlignmentKind.Inserted;
                    rightMatch[mergeGroups[unit.Group].SingularIndex] = -1;
                    break;
                default:
                {
                    int rj = leftMatch[unit.LeftIndex];
                    leftKind[unit.LeftIndex] = IrAlignmentKind.Deleted;
                    leftMatch[unit.LeftIndex] = -1;
                    if (rj >= 0)
                    {
                        rightKind[rj] = IrAlignmentKind.Inserted;
                        rightMatch[rj] = -1;
                    }
                    break;
                }
            }
        }

        if (releasedSplits.Count > 0)
            RemoveGroupsAt(splitGroups, releasedSplits);
        if (releasedMerges.Count > 0)
            RemoveGroupsAt(mergeGroups, releasedMerges);
    }

    /// <summary>A blank paragraph, or one with words but fewer than the anchor minimum (a label). A paragraph holding only
    /// a picture, a text box or a note reference has no words and is neither.</summary>
    private static bool IsShortParagraph(IrBlock block, IrBlockSimilarity similarity, IrDiffSettings settings) =>
        block is IrParagraph p && (similarity.IsBlankSpacer(p)
            || (similarity.WordCount(p) > 0 && !similarity.HasAnchorWords(p, settings.MinimumAnchorWordCount)));

    /// <summary>
    /// Fill again each part of a gap, between two neighbouring in-place pairs, that holds a label (a paragraph with words,
    /// but fewer than the anchor minimum) left deleted and another left inserted that are the same apart from their
    /// numbers (issue #1892), as the labels of renumbered entries are: the part's deleted and inserted blocks become free,
    /// keeping nothing the first fill recorded for them, and the ordinary gap fill places them.
    /// </summary>
    /// <returns>Whether any part was filled again.</returns>
    private static bool RefillShortLeftovers(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind, int[] leftMatch, int[] rightMatch,
        IrBlockSimilarity similarity, IrDiffSettings settings,
        List<(int SingularIndex, List<int> PluralIndexes)> splitGroups,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups,
        int?[]? leftBodyFullRewriteGroups, int?[]? rightBodyFullRewriteGroups,
        bool markBodyFullRewriteGaps, ref int nextBodyFullRewriteGroupId, bool[] leftRewrites, bool[] rightRewrites)
    {
        // A label's renumbering key (a field's result, as a SEQ number, included), or null for a block that is no numbered
        // label.
        string? Numbered(IrBlock block) =>
            block is IrParagraph p && similarity.WordCount(p) > 0 && IsShortParagraph(p, similarity, settings)
                ? RenumberingKey(similarity.Text(p)) : null;

        // Every in-place correspondence, a group contributing one per member, in left order.
        var points = new List<(int Left, int Right)>();
        for (int li = 0; li < leftBlocks.Count; li++)
            if (leftMatch[li] >= 0 && leftKind[li] is IrAlignmentKind.Unchanged or IrAlignmentKind.FormatOnly
                    or IrAlignmentKind.Modified)
                points.Add((li, leftMatch[li]));
        foreach (var (singular, plural) in splitGroups)
            points.AddRange(plural.Select(rj => (singular, rj)));
        foreach (var (singular, plural) in mergeGroups)
            points.AddRange(plural.Select(li => (li, singular)));
        points.Sort();
        points.Add((leftBlocks.Count, rightBlocks.Count));

        bool refilled = false;
        int lastLeft = -1, lastRight = -1;
        foreach (var (pl, pr) in points)
        {
            int leftFrom = lastLeft + 1, rightFrom = lastRight + 1;
            lastLeft = Math.Max(lastLeft, pl);
            lastRight = Math.Max(lastRight, pr);
            var deleted = new HashSet<string>(StringComparer.Ordinal);
            for (int li = leftFrom; li < pl; li++)
                if (leftKind[li] == IrAlignmentKind.Deleted && Numbered(leftBlocks[li]) is { } label)
                    deleted.Add(label);
            bool renumbered = false;
            for (int rj = rightFrom; rj < pr && deleted.Count > 0 && !renumbered; rj++)
                renumbered = rightKind[rj] == IrAlignmentKind.Inserted && Numbered(rightBlocks[rj]) is { } label
                    && deleted.Contains(label);
            if (!renumbered)
                continue;

            for (int li = leftFrom; li < pl; li++)
                if (leftKind[li] == IrAlignmentKind.Deleted)
                {
                    leftKind[li] = null;
                    leftRewrites[li] = false;
                    if (leftBodyFullRewriteGroups is not null)
                        leftBodyFullRewriteGroups[li] = null;
                }
            for (int rj = rightFrom; rj < pr; rj++)
                if (rightKind[rj] == IrAlignmentKind.Inserted)
                {
                    rightKind[rj] = null;
                    rightRewrites[rj] = false;
                    if (rightBodyFullRewriteGroups is not null)
                        rightBodyFullRewriteGroups[rj] = null;
                }
            FillOneGap(leftBlocks, rightBlocks, leftFrom, pl, rightFrom, pr, leftKind, rightKind, leftMatch, rightMatch,
                similarity, settings, splitGroups, mergeGroups, leftBodyFullRewriteGroups, rightBodyFullRewriteGroups,
                markBodyFullRewriteGaps, ref nextBodyFullRewriteGroupId, leftRewrites, rightRewrites);
            refilled = true;
        }
        return refilled;
    }

    /// <summary>
    /// The text with each run of digits read as one numeral, so that labels differing only in their numbers share a key, or
    /// null for text without a digit. The numeral's mark is U+FFFF, which no document text holds (XML forbids it), so a
    /// "C#" is no numbered label and "K#1" and "K1#" keep different keys.
    /// </summary>
    internal static string? RenumberingKey(string text) =>
        Numerals.IsMatch(text) ? Numerals.Replace(text, "\uFFFF") : null;

    private static readonly System.Text.RegularExpressions.Regex Numerals =
        new(@"\p{Nd}+", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    private static void RemoveGroupsAt(
        List<(int SingularIndex, List<int> PluralIndexes)> groups, HashSet<int> removeIndexes)
    {
        var kept = new List<(int, List<int>)>(groups.Count - removeIndexes.Count);
        for (int g = 0; g < groups.Count; g++)
            if (!removeIndexes.Contains(g))
                kept.Add(groups[g]);
        groups.Clear();
        groups.AddRange(kept);
    }

    /// <summary>
    /// Maximum-WEIGHT strictly-increasing (by <see cref="OrderUnit.RightPosition"/>) subsequence of
    /// <paramref name="units"/>, which are already in ascending left order. Returns the kept unit indices.
    /// O(k log nRight) via a Fenwick prefix-max over the right-index domain (right positions are distinct —
    /// each right block belongs to at most one unit). Deterministic: strict <c>&gt;</c> comparisons keep the
    /// earliest-processed (smallest left index) unit on every tie, in the tree updates and the endpoint pick
    /// alike, so two <see cref="Align"/> calls on the same inputs release exactly the same units.
    /// </summary>
    private static HashSet<int> MaxWeightIncreasingUnits(List<OrderUnit> units, int nRight)
    {
        int n = units.Count;
        var result = new HashSet<int>();
        if (n == 0)
            return result;

        var treeWeight = new OrderWeight[nRight + 1];
        var treeIndex = new int[nRight + 1];
        Array.Fill(treeIndex, -1);

        void Update(int pos, OrderWeight weight, int unitIndex)
        {
            for (; pos <= nRight; pos += pos & -pos)
                if (weight.CompareTo(treeWeight[pos]) > 0)
                {
                    treeWeight[pos] = weight;
                    treeIndex[pos] = unitIndex;
                }
        }

        (OrderWeight Weight, int Index) Query(int pos)
        {
            OrderWeight bestWeight = default;
            int bestIndex = -1;
            for (; pos > 0; pos -= pos & -pos)
                if (treeWeight[pos].CompareTo(bestWeight) > 0)
                {
                    bestWeight = treeWeight[pos];
                    bestIndex = treeIndex[pos];
                }
            return (bestWeight, bestIndex);
        }

        var dp = new OrderWeight[n];
        var parent = new int[n];
        for (int u = 0; u < n; u++)
        {
            int r = units[u].RightPosition; // 0-based; positions 1..r cover right values 0..r-1
            var (predWeight, predIndex) = Query(r);
            dp[u] = units[u].Weight + predWeight;
            parent[u] = predIndex;
            Update(r + 1, dp[u], u);
        }

        OrderWeight best = default;
        int end = -1;
        for (int u = 0; u < n; u++)
            if (end == -1 || dp[u].CompareTo(best) > 0)
            {
                best = dp[u];
                end = u;
            }
        for (int u = end; u != -1; u = parent[u])
            result.Add(u);
        return result;
    }

    // ------------------------------------------------------------------ emit

    /// <summary>
    /// Emit entries in RIGHT-document order, interleaving Deleted (left-only) entries using the
    /// left-anchored unified-diff convention: each deleted left block is emitted right after the entry
    /// of the nearest PAIRED left block preceding it; deletions before any paired left block go first.
    /// M2.6: a split group emits ONE <see cref="IrAlignmentKind.Split"/> entry at its FIRST member's
    /// right position (the other members emit nothing); a merge group emits its
    /// <see cref="IrAlignmentKind.Merge"/> entry at the singular right block's position.
    /// </summary>
    private static List<IrAlignedBlock> EmitEntries(
        IrNodeList<IrBlock> leftBlocks, IrNodeList<IrBlock> rightBlocks,
        IrAlignmentKind?[] leftKind, IrAlignmentKind?[] rightKind,
        int[] leftMatch, int[] rightMatch,
        List<(int SingularIndex, List<int> PluralIndexes)> splitGroups,
        List<(int SingularIndex, List<int> PluralIndexes)> mergeGroups,
        int?[]? leftBodyFullRewriteGroups, int?[]? rightBodyFullRewriteGroups,
        bool[] leftRewrites, bool[] rightRewrites)
    {
        // O(1) lookups for the right-walk below (lookup only — never enumerated, so determinism
        // rests purely on the index-ascending walk).
        // Split group: singular = the one LEFT index, plural = the N right member indexes.
        // Merge group: singular = the one RIGHT index, plural = the N left member indexes.
        var splitByFirstMember = new Dictionary<int, (int SingularIndex, List<int> PluralIndexes)>();
        foreach (var g in splitGroups)
            splitByFirstMember[g.PluralIndexes[0]] = g;
        var mergeByRight = new Dictionary<int, (int SingularIndex, List<int> PluralIndexes)>();
        foreach (var g in mergeGroups)
            mergeByRight[g.SingularIndex] = g;

        // Group deleted left indices by the left index of the nearest preceding PAIRED left block.
        // anchorLeftIndex = the left index whose right-side entry a deletion trails; -1 = emit at front.
        // Split/merge participants have leftMatch set (the split singular; every merge member), so they
        // correctly act as lastPairedLeft anchors here; their buckets are flushed by the explicit
        // EmitDeletions calls in the walk below — each bucket exactly once.
        var deletionsAfterLeft = new Dictionary<int, List<int>>();
        int lastPairedLeft = -1;
        for (int i = 0; i < leftBlocks.Count; i++)
        {
            if (leftKind[i] == IrAlignmentKind.Deleted)
            {
                if (!deletionsAfterLeft.TryGetValue(lastPairedLeft, out var list))
                    deletionsAfterLeft[lastPairedLeft] = list = new List<int>();
                list.Add(i);
            }
            else if (leftMatch[i] != -1 &&
                     leftKind[i] is not (IrAlignmentKind.Moved or IrAlignmentKind.MovedModified))
            {
                // Only an IN-PLACE paired left anchors trailing deletions. A MOVED left's entry is
                // emitted at its destination's RIGHT position — anchoring a deletion to it would make
                // the deleted block restore at the move DESTINATION on reject instead of in its left
                // neighborhood (a reject-order corruption surfaced by the M2.6 fuzz reshuffle, seed 16:
                // [deleted, moved-away, deleted] left runs restored permuted).
                lastPairedLeft = i;
            }
        }

        var entries = new List<IrAlignedBlock>();

        // Front deletions (those preceding every paired left block).
        EmitDeletions(deletionsAfterLeft, -1, leftBlocks, entries, leftBodyFullRewriteGroups, leftRewrites);

        for (int j = 0; j < rightBlocks.Count; j++)
        {
            // A Split-stamped right index emits the group's ONE entry iff it is the FIRST member;
            // every other member is consumed silently (the TryGetValue miss below) — and must not
            // re-flush the group's deletion bucket, which the generic path would (every member's
            // rightMatch points at the same left index).
            if (rightKind[j] == IrAlignmentKind.Split)
            {
                if (splitByFirstMember.TryGetValue(j, out var sg))
                {
                    entries.Add(new IrAlignedBlock(IrAlignmentKind.Split, leftBlocks[sg.SingularIndex], null,
                        IrNodeList.From(sg.PluralIndexes.Select(rj => rightBlocks[rj]).ToList())));
                    EmitDeletions(deletionsAfterLeft, sg.SingularIndex, leftBlocks, entries,
                        leftBodyFullRewriteGroups, leftRewrites);
                }

                continue;
            }

            if (rightKind[j] == IrAlignmentKind.Merge)
            {
                // A Merge-stamped right block always has exactly one recorded group (one right per merge),
                // so a miss is an engine bug — fail loud with a clear message rather than a bare
                // KeyNotFoundException (and never a silent skip, unlike Split's expected non-first-member miss).
                if (!mergeByRight.TryGetValue(j, out var mg))
                    throw new System.InvalidOperationException(
                        $"IrBlockAligner: right block {j} is Merge-stamped but no merge group was recorded for it.");
                entries.Add(new IrAlignedBlock(IrAlignmentKind.Merge, null, rightBlocks[j],
                    IrNodeList.From(mg.PluralIndexes.Select(mi => leftBlocks[mi]).ToList())));

                // Flush the deletion bucket of EVERY left member, in ascending left order — a
                // deletion anchored to a non-final member must still flush exactly once.
                foreach (int mi in mg.PluralIndexes)
                    EmitDeletions(deletionsAfterLeft, mi, leftBlocks, entries, leftBodyFullRewriteGroups, leftRewrites);
                continue;
            }

            var kind = rightKind[j] ?? IrAlignmentKind.Inserted;
            int li = rightMatch[j];
            IrBlock? leftBlock = li != -1 ? leftBlocks[li] : null;
            entries.Add(new IrAlignedBlock(kind, leftBlock, rightBlocks[j],
                BodyFullRewriteGroupId: rightBodyFullRewriteGroups is { } rightGroups
                    ? rightGroups[j] : null,
                Rewrite: kind == IrAlignmentKind.Inserted && rightRewrites[j]));

            // After emitting a paired right block, flush deletions anchored to its left partner.
            if (li != -1)
                EmitDeletions(deletionsAfterLeft, li, leftBlocks, entries, leftBodyFullRewriteGroups, leftRewrites);
        }

        return entries;
    }

    private static void EmitDeletions(
        Dictionary<int, List<int>> deletionsAfterLeft, int anchorLeftIndex,
        IrNodeList<IrBlock> leftBlocks, List<IrAlignedBlock> entries,
        int?[]? leftBodyFullRewriteGroups, bool[] leftRewrites)
    {
        if (!deletionsAfterLeft.TryGetValue(anchorLeftIndex, out var list))
            return;
        foreach (int li in list) // already in ascending left order
            entries.Add(new IrAlignedBlock(IrAlignmentKind.Deleted, leftBlocks[li], null,
                BodyFullRewriteGroupId: leftBodyFullRewriteGroups is { } leftGroups ? leftGroups[li] : null,
                Rewrite: leftRewrites[li]));
    }
}
