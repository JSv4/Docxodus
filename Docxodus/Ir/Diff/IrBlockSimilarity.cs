#nullable enable

using System.Collections.Generic;
using Docxodus.Ir;

namespace Docxodus.Ir.Diff;

/// <summary>
/// M2.2 Task 3 block-similarity scorer for the aligner's in-gap pairing and cross-gap fuzzy-move
/// detection. Scores a (left, right) block pair in [0, 1] and caches per-block tokenization so the
/// many candidate-pair scorings inside one <see cref="IrBlockAligner.Align"/> call tokenize each block
/// at most once.
/// </summary>
/// <remarks>
/// <para><b>Score model.</b> For two <see cref="IrParagraph"/>s the score is the Jaccard index over
/// their token <c>MatchKey</c> MULTISETS (multiset intersection size / multiset union size), using the
/// SAME <see cref="IrDiffTokenizer"/> the token diff keys on — so similarity is consistent with the
/// downstream token diff (a pair the scorer rates 1.0 token-diffs to all-Equal). Multiset (not set)
/// semantics matter for repeated-word text ("the the the" vs "the the") so duplicate words contribute
/// their multiplicity. An empty-vs-empty paragraph pair scores 1.0 (both token multisets empty — they
/// ARE the same content); empty-vs-nonempty scores 0.</para>
/// <para><b>Non-paragraph blocks.</b> Tables, section breaks and opaque blocks have no token model in
/// this task, so they score 0 UNLESS their <see cref="IrBlock.ContentHash"/> is equal, in which case
/// they score 1.0 (identical content). This deliberately keeps tables OUT of fuzzy pairing here —
/// row/cell-granular table similarity is Task 4 — while still letting an exact-content non-paragraph
/// block participate (e.g. an exact table relocation the anchoring missed).</para>
/// <para><b>Cost.</b> Each <see cref="Score"/> is O(tokens) given cached tokenizations. A pass that scores
/// every pair of a gap's blocks uses <see cref="ScoresAgainst"/>, which visits only the tokens two paragraphs
/// share: a rewritten document has millions of pairs, and most of them share almost nothing.</para>
/// </remarks>
internal sealed class IrBlockSimilarity
{
    private readonly IrDiffSettings _settings;

    // Per-Align-call tokenization cache, keyed by block reference identity. A block is tokenized at most
    // once even though it is scored against many candidates. Word-count is cached alongside (cheap, and
    // the cross-gap move gate needs it for every leftover block).
    private readonly Dictionary<IrParagraph, MatchKeyBag> _bagCache =
        new(ReferenceEqualityComparer.Instance);

    // Per-Align-call table-bag cache (M2.4b Workstream C): a table is tokenized to a flattened multiset of
    // its cell-paragraph tokens (including those inside block SDTs) at most once, even though it is scored
    // against many candidates.
    private readonly Dictionary<IrTable, MatchKeyBag> _tableBagCache =
        new(ReferenceEqualityComparer.Instance);

    // Per-Align-call block-wrapper bag cache, created on first use so wrapper-free alignments allocate nothing.
    private Dictionary<IrSdtBlock, MatchKeyBag>? _wrapperBagCache;

    public IrBlockSimilarity(IrDiffSettings settings) => _settings = settings;

    /// <summary>How many times <see cref="Score"/> has run: the unit the aligner's pairing passes are costed
    /// in, so a test can pin how that cost grows without timing anything.</summary>
    public long ScoreCalls { get; private set; }

    /// <summary>
    /// Score the similarity of <paramref name="left"/> and <paramref name="right"/> in [0, 1].
    /// Paragraph pairs: Jaccard over token MatchKey multisets. Non-paragraph (or mixed) pairs: 1.0 iff
    /// ContentHash-equal, else 0.
    /// </summary>
    public double Score(IrBlock left, IrBlock right)
    {
        ScoreCalls++;
        if (left is IrParagraph lp && right is IrParagraph rp)
            return Jaccard(Bag(lp), Bag(rp));

        // Table-aware similarity (M2.4b Workstream C): score a TABLE pair by the Jaccard index over their
        // CONCATENATED cell-paragraph token multisets — the same token model paragraphs use, flattened over
        // every cell paragraph (including block-SDT children). This lets the in-gap pairing classify two
        // structurally-similar tables (e.g. the two endnote tables of WC-1750/1760, which differ only in a couple of cell words) as
        // a Modified pair, so IrTableDiffer can produce row/cell-granular edits instead of a whole-table
        // delete+insert. Exact-content tables still score 1.0 (their token multisets are identical), so this
        // never demotes an exact relocation. NB: this is an ALIGNMENT capability addition — it runs in BOTH
        // Fine and compatible modes; the produced table-row/cell ops are the engine's truth either way.
        if (left is IrTable lt && right is IrTable rt)
            return Jaccard(TableBag(lt), TableBag(rt));

        // Two block wrappers with the same own markup (issue #1143): score their carried content like a table's,
        // so an edited wrapper pairs as Modified and the diff aligns its children inside one copy of it. A
        // wrapper whose own markup changed keeps the exact-content rule and is replaced whole.
        if (left is IrSdtBlock ls && right is IrSdtBlock rs && IrSdtBlock.SameShell(ls, rs))
            return Jaccard(WrapperBag(ls), WrapperBag(rs));

        // Other non-paragraph or mixed-kind pairs: only exact content counts.
        return left.ContentHash.Equals(right.ContentHash) ? 1.0 : 0.0;
    }

    /// <summary>
    /// Scores one left block at a time against every block of <paramref name="rights"/>, each score exactly what
    /// <see cref="Score"/> returns. The right paragraphs are indexed by token, so a left paragraph visits, for each
    /// of its tokens, only the paragraphs that hold it, instead of looking all its tokens up in every one of them.
    /// <see cref="BlockScores.SharesContentWord"/> is answered from the same visit.
    /// </summary>
    public BlockScores ScoresAgainst(IReadOnlyList<IrBlock> rights) => new(this, rights);

    /// <summary>See <see cref="ScoresAgainst"/>.</summary>
    internal sealed class BlockScores
    {
        private readonly IrBlockSimilarity _similarity;
        private readonly IReadOnlyList<IrBlock> _rights;
        private readonly Dictionary<string, List<(int Right, int Count)>> _holders = new();
        private readonly Dictionary<string, List<int>> _keyHolders = new();
        private readonly Dictionary<string, List<int>> _textHolders = new(System.StringComparer.OrdinalIgnoreCase);
        private readonly int[] _shared; // the current left paragraph's token overlap with each right paragraph
        private readonly bool[] _sharesContentWord;
        private readonly double[] _scores;

        public BlockScores(IrBlockSimilarity similarity, IReadOnlyList<IrBlock> rights)
        {
            (_similarity, _rights) = (similarity, rights);
            _shared = new int[rights.Count];
            _sharesContentWord = new bool[rights.Count];
            _scores = new double[rights.Count];
            for (int j = 0; j < rights.Count; j++)
            {
                if (rights[j] is not IrParagraph paragraph)
                    continue;
                var bag = similarity.Bag(paragraph);
                foreach (var (key, count) in bag.Counts)
                    Holders(_holders, key).Add((j, count));
                foreach (var key in bag.PairingWordCounts.Keys)
                    if (!IrBlockAligner.IsFunctionWordKey(key))
                        Holders(_keyHolders, key).Add(j);
                foreach (var text in bag.ContentWordTexts)
                    Holders(_textHolders, text).Add(j);
            }

            static List<T> Holders<T>(Dictionary<string, List<T>> index, string key)
            {
                if (!index.TryGetValue(key, out var holders))
                    index[key] = holders = new();
                return holders;
            }
        }

        /// <summary>Whether the paragraph last given to <see cref="Of"/> shares a word that is not a function word
        /// with the right paragraph at <paramref name="right"/>: the same token key, or the same text in any case, as
        /// correspondence may survive a capitalization edit.</summary>
        public bool SharesContentWord(int right) => _sharesContentWord[right];

        /// <summary>The score of <paramref name="left"/> with each right block, by position. The next call reuses
        /// the returned array.</summary>
        public IReadOnlyList<double> Of(IrBlock left)
        {
            var bag = left is IrParagraph paragraph ? _similarity.Bag(paragraph) : null;
            if (bag is not null)
            {
                System.Array.Clear(_shared);
                System.Array.Clear(_sharesContentWord);
                foreach (var (key, count) in bag.Counts)
                    if (_holders.TryGetValue(key, out var holders))
                        foreach (var (right, rightCount) in holders)
                            _shared[right] += System.Math.Min(count, rightCount);
                foreach (var key in bag.PairingWordCounts.Keys)
                    if (_keyHolders.TryGetValue(key, out var holders))
                        foreach (int right in holders)
                            _sharesContentWord[right] = true;
                foreach (var text in bag.ContentWordTexts)
                    if (_textHolders.TryGetValue(text, out var holders))
                        foreach (int right in holders)
                            _sharesContentWord[right] = true;
            }
            for (int j = 0; j < _rights.Count; j++)
                if (bag is not null && _rights[j] is IrParagraph right)
                {
                    _similarity.ScoreCalls++;
                    _scores[j] = Jaccard(bag, _similarity.Bag(right), _shared[j]);
                }
                else
                    _scores[j] = _similarity.Score(left, _rights[j]);
            return _scores;
        }
    }

    /// <summary>Number of <see cref="IrDiffTokenKind.Word"/> tokens in a block: a paragraph's own, a table's
    /// across all of its cell paragraphs (so a moved-and-edited table can qualify as a move, issue #887), and
    /// 0 for any other block.</summary>
    public int WordCount(IrBlock block) => block switch
    {
        IrParagraph p => Bag(p).WordCount,
        IrTable t => TableBag(t).WordCount,
        _ => 0,
    };

    /// <summary>A paragraph's text as the tokenizer reads it, the text of fields' results and of links included.</summary>
    public string Text(IrParagraph paragraph) => string.Concat(Bag(paragraph).Tokens
        .Where(t => t.Kind is IrDiffTokenKind.Word or IrDiffTokenKind.Separator).Select(t => t.Text));

    // The tokenizer splits a word at a formatting boundary so the diff can track both
    // runs. For paragraph anchoring it is still one word. CJK elements remain separate.
    public bool HasAnchorWords(IrParagraph paragraph, int minimum)
    {
        int count = 0;
        bool insideWord = false;
        foreach (var token in Bag(paragraph).Tokens)
        {
            bool word = token.Kind == IrDiffTokenKind.Word;
            bool cjk = word && IrDiffTokenizer.IsCjk(token.Text, 0);
            if (word && (!insideWord || cjk) && ++count >= minimum)
                return true;
            insideWord = word && !cjk;
        }
        return false;
    }

    /// <summary>
    /// True iff <paramref name="block"/> is a FUNGIBLE blank-spacer paragraph: an
    /// <see cref="IrParagraph"/> whose tokens are all <see cref="IrDiffTokenKind.Separator"/> (or none)
    /// — i.e. it is empty or whitespace-only, carrying NO words and NO atomic content (image / textbox /
    /// note / tab / break / field). Such paragraphs are interchangeable (any blank matches any blank),
    /// so an asymmetric leading/trailing count can pair one across an intervening table; the crossing
    /// resolver treats them as demotable rather than pinning a heavier Modified block out of place.
    /// A table / section break / opaque block is never a blank spacer (non-paragraph → false), and nor is a paragraph
    /// with a field (<see cref="IrParagraph.FieldEnvelopeDigest"/>), such as one holding only the begin, instruction and
    /// separate characters of a table of contents whose entries follow it. Its field takes no tokens, but it is that
    /// field's part, not an empty paragraph: a copy of it dropped or added would leave the field without its begin or
    /// with two (issue #1952).
    /// </summary>
    public bool IsBlankSpacer(IrBlock block)
    {
        if (block is not IrParagraph p || p.FieldEnvelopeDigest != default)
            return false;
        foreach (var t in Bag(p).Tokens)
            if (t.Kind != IrDiffTokenKind.Separator)
                return false;
        return true;
    }

    /// <summary>The paragraph's WORD-token MatchKey multiset (key → multiplicity). Cached per Align
    /// call; used by the junction pass's uniqueness discipline.</summary>
    public IReadOnlyDictionary<string, int> WordKeys(IrParagraph paragraph) => Bag(paragraph).WordCounts;

    /// <summary>True when cached tokens contain only text (tabs and breaks included), without notes, images or
    /// other objects.</summary>
    public bool HasOnlyTextTokens(IrParagraph paragraph) => !Bag(paragraph).Tokens.Any(token => token.IsObject);

    /// <summary>
    /// True when two prose paragraphs keep too little of each other, in order, to be drawn as one edited
    /// paragraph: matched longest run first, their words and punctuation keep less than an eighth of the longer
    /// paragraph's text (issue #1739). Such a pair is replaced whole rather than diffed word by word.
    /// </summary>
    /// <remarks>
    /// <para>A reference compare edits a paragraph pair in place only while its diff keeps about an eighth of
    /// the longer paragraph's characters, each kept word counted with one space; below that it deletes the old
    /// paragraph and inserts the new one. Characters count, not words: one kept twelve-letter word holds a
    /// paragraph of short words in place, while five kept three-letter words are needed among long ones.</para>
    /// <para>The match is Ratcliff/Obershelp's: keep the common prefix and suffix, take the longest common run
    /// of what is left, and match either side of it the same way. A longest common subsequence instead threads
    /// together every chance match of a recurring short word, so two unrelated sentences sharing their articles
    /// and clause labels would clear the floor; the reference replaces those. This measure decides the pairing
    /// only; a pair kept in place is still rendered by <see cref="IrTokenDiffer"/>.</para>
    /// <para>Paragraphs carrying notes, images or other objects keep their pairing, since text length does not
    /// measure them, as does a pair whose match would visit more than <see cref="RewriteMatchCellCap"/>
    /// token cells. A tab or break is text, measured like a space (issue #1759).</para>
    /// </remarks>
    public bool IsRewrite(IrBlock left, IrBlock right)
    {
        if (left is not IrParagraph lp || right is not IrParagraph rp || !HasOnlyTextTokens(lp) || !HasOnlyTextTokens(rp))
            return false;
        var keys = new Dictionary<string, int>();
        var (a, aCredit, leftLength) = Visible(Bag(lp).Tokens, keys);
        var (b, _, rightLength) = Visible(Bag(rp).Tokens, keys);
        int floor = System.Math.Max(leftLength, rightLength);
        if (floor == 0)
            return false;

        int lo = 0, aHi = a.Count, bHi = b.Count, kept = 0;
        while (lo < aHi && lo < bHi && a[lo] == b[lo])
            kept += aCredit[lo++];
        while (aHi > lo && bHi > lo && a[aHi - 1] == b[bHi - 1])
            kept += aCredit[--aHi];
        if (kept * RewriteRetentionDivisor >= floor)
            return false; // most edits: the shared prefix and suffix alone clear the floor

        var runs = new Stack<(int ALo, int AHi, int BLo, int BHi)>();
        runs.Push((lo, aHi, lo, bHi));
        var previous = new int[b.Count + 1];
        var current = new int[b.Count + 1];
        long budget = RewriteMatchCellCap;
        while (kept * RewriteRetentionDivisor < floor && runs.Count > 0)
        {
            var (aLo, aEnd, bLo, bEnd) = runs.Pop();
            if ((budget -= (long)(aEnd - aLo) * (bEnd - bLo)) < 0)
                return false;
            // The longest common run, the earliest on the left and then on the right among equally long ones.
            int length = 0, aAt = 0, bAt = 0;
            System.Array.Clear(previous, bLo, bEnd - bLo + 1);
            for (int i = aLo; i < aEnd; i++)
            {
                current[bLo] = 0;
                for (int j = bLo; j < bEnd; j++)
                {
                    current[j + 1] = a[i] == b[j] ? previous[j] + 1 : 0;
                    if (current[j + 1] > length)
                        (length, aAt, bAt) = (current[j + 1], i + 1 - current[j + 1], j + 1 - current[j + 1]);
                }
                (previous, current) = (current, previous);
            }
            if (length == 0)
                continue;
            for (int i = aAt; i < aAt + length; i++)
                kept += aCredit[i];
            runs.Push((aLo, aAt, bLo, bAt));
            runs.Push((aAt + length, aEnd, bAt + length, bEnd));
        }
        return kept * RewriteRetentionDivisor < floor;

        // The non-blank tokens as interned keys, each with its credit when kept (its own characters and one
        // separating space), and the paragraph's whole text length. A key drops its link or interruption
        // suffix: a retargeted hyperlink keeps its text.
        static (List<int> Keys, List<int> Credits, int TextLength) Visible(
            IReadOnlyList<IrDiffToken> tokens, Dictionary<string, int> intern)
        {
            var visible = new List<int>(tokens.Count);
            var credits = new List<int>(tokens.Count);
            int textLength = 0;
            foreach (var token in tokens)
            {
                textLength += token.Text.Length;
                if (string.IsNullOrWhiteSpace(token.Text))
                    continue;
                int suffix = token.MatchKey.IndexOf('\u0001');
                string text = suffix < 0 ? token.MatchKey : token.MatchKey[..suffix];
                if (!intern.TryGetValue(text, out int key))
                    intern[text] = key = intern.Count;
                visible.Add(key);
                credits.Add(token.Text.Length + 1);
            }
            return (visible, credits, textLength);
        }
    }

    /// <summary>A pair whose match keeps less than 1/<c>RewriteRetentionDivisor</c> of the longer paragraph's
    /// text is a rewrite (<see cref="IsRewrite"/>).</summary>
    private const int RewriteRetentionDivisor = 8;

    /// <summary>How many token cells <see cref="IsRewrite"/> may visit; a pair that needs more keeps its pairing.</summary>
    private const long RewriteMatchCellCap = 1_000_000;

    /// <summary>Content-token total used by split/merge length gates, reusing cached tokenization.</summary>
    public int ContentTokenCount(IrParagraph paragraph)
    {
        int count = 0;
        foreach (var multiplicity in Bag(paragraph).ContentCounts.Values)
            count += multiplicity;
        return count;
    }

    /// <summary>
    /// How many content tokens (every kind but <see cref="IrDiffTokenKind.Separator"/> and
    /// <see cref="IrDiffTokenKind.Textbox"/>, the split scorer's content rule) the two paragraphs share by
    /// MatchKey, counting multiplicity. No in-order matching of the two can pair more content tokens than this,
    /// so it bounds <see cref="IrSplitSegmenter.Score"/>'s matched content from above (issue #863).
    /// </summary>
    public int ContentOverlap(IrParagraph a, IrParagraph b)
    {
        var (small, large) = Bag(a).ContentCounts.Count <= Bag(b).ContentCounts.Count
            ? (Bag(a).ContentCounts, Bag(b).ContentCounts)
            : (Bag(b).ContentCounts, Bag(a).ContentCounts);
        int shared = 0;
        foreach (var kv in small)
            if (large.TryGetValue(kv.Key, out int other))
                shared += System.Math.Min(kv.Value, other);
        return shared;
    }

    /// <summary>
    /// The subset of a paragraph's word-token keys that contains lexical content (at least one
    /// letter).  The weak, corpus-calibrated junction matcher uses this rather than every
    /// word-token: a shared ordinal such as <c>17</c> is positional scaffolding, not evidence that
    /// two otherwise unrelated paragraphs are revisions of one another.  Alphanumeric labels such
    /// as <c>Q1</c> remain lexical and therefore continue to count.
    /// </summary>
    public IReadOnlyDictionary<string, int> PairingWordKeys(IrParagraph paragraph) => Bag(paragraph).PairingWordCounts;

    internal static bool ContainsLetter(string value)
    {
        for (int i = 0; i < value.Length; i++)
            if (char.IsLetter(value, i))
                return true;
        return false;
    }

    /// <summary>Number of lexical word tokens used by the weak junction-pairing evidence gate.</summary>
    public int PairingWordCount(IrParagraph paragraph) => Bag(paragraph).PairingWordCount;

    /// <summary>
    /// Should a lone 1×1 gap residue of these two paragraphs force-pair as Modified? True when
    /// EITHER side has no <see cref="IrDiffTokenKind.Word"/> tokens at all (an atomic-only or empty
    /// paragraph — textboxes/images carry no lexical evidence to demand, and demoting them to
    /// Delete+Insert loses the nested textbox/image diff), or when the two sides share at least one
    /// word by RAW TEXT — punctuation-trimmed and normalized according to
    /// <see cref="IrDiffSettings.CaseInsensitive"/>, so "This." shares "This", and a
    /// hyperlink word whose target changed (different MatchKey link suffix) still counts as the
    /// same word. This is deliberately laxer than <see cref="WordOverlap"/>'s MatchKey grain: the
    /// residue test asks "is this the same block, edited?", not "do these tokens diff Equal?".
    /// A full rewrite (zero shared trimmed words, both sides lexical) returns false — the Word
    /// oracle keeps those as separate ins/del paragraphs ("24" ↔ "1.5 Line Spacing Demo").
    /// </summary>
    public bool ResidueForcePair(IrParagraph left, IrParagraph right)
    {
        var a = Bag(left);
        var b = Bag(right);
        if (a.WordCount == 0 || b.WordCount == 0)
            return true;
        // A single word replaced by a single word is "the same short label, edited" — a typo
        // ("Nested." → "Nexted.", WC043's cell), a renumbering ("Two" → "Two1", RC-0010), a
        // retargeted link text — WmlComparer pairs these positionally, and demoting them loses the
        // compat token grain (and turned RC-0010's disjoint-reviewer composition into a false
        // conflict). The oracle's kept-separate cases are all one-word-vs-MULTI-word ("24" ↔
        // "1.5 Line Spacing Demo"), which this rule does not touch.
        if (a.WordCount == 1 && b.WordCount == 1)
            return true;
        // Word's compare INTERLEAVES a residue pair (renders one mixed ins/del paragraph with retained
        // anchors) only when the two paragraphs genuinely correspond — ≥ 2 shared content words. A pair
        // sharing a SINGLE incidental word ("Size 12 … font size …" vs "… font sizes …") is a full
        // REWRITE to Word: it emits a separate inserted + deleted paragraph, not an interleave on the
        // lone "font". Our old "any shared word force-pairs" over-interleaved those (the font_size/
        // bold_italic tail-paragraph over-anchoring). Zero-overlap already stayed separate; this raises
        // the bar from 1 → 2 to match Word. (The 1-word-vs-1-word typo/renumber case above is exempt.)
        // Shared words still leave a rewrite to be replaced when they keep too little in order (#1739).
        if (IsRewrite(left, right))
            return false;
        var (small, large) = a.TrimmedWords.Count <= b.TrimmedWords.Count ? (a, b) : (b, a);
        var seen = new System.Collections.Generic.HashSet<string>();
        int shared = 0;
        foreach (var w in small.TrimmedWords)
            if (large.TrimmedWords.Contains(w) && seen.Add(w))
                shared++;
        return shared >= 2;
    }

    /// <summary>
    /// WORD-token overlap statistics for a paragraph pair: the multiset intersection size over
    /// <see cref="IrDiffTokenKind.Word"/>-kind MatchKeys only, and the Jaccard index over those
    /// word-only multisets. Separator/punctuation/atomic tokens are EXCLUDED — a shared "." or a
    /// run of shared whitespace is no evidence two paragraphs correspond (decoded from the
    /// Word's compare output: Word never pairs paragraphs on punctuation-only overlap).
    /// Empty or whitespace-only paragraphs have zero shared words, so they can never qualify.
    /// Uses the same per-Align-call bag cache as <see cref="Score"/>.
    /// </summary>
    public (int SharedWords, double WordJaccard) WordOverlap(IrParagraph left, IrParagraph right)
    {
        var a = Bag(left);
        var b = Bag(right);
        if (a.WordCount == 0 || b.WordCount == 0)
            return (0, 0.0);

        int intersection = 0;
        var (small, large) = a.WordCounts.Count <= b.WordCounts.Count ? (a, b) : (b, a);
        foreach (var kv in small.WordCounts)
            if (large.WordCounts.TryGetValue(kv.Key, out int other))
                intersection += System.Math.Min(kv.Value, other);

        int union = a.WordCount + b.WordCount - intersection;
        return (intersection, union == 0 ? 0.0 : (double)intersection / union);
    }

    /// <summary>
    /// Lexical-only variant of <see cref="WordOverlap"/> for the weak junction-pairing pass.
    /// Numeric-only tokens are deliberately excluded: otherwise synthetic or numbered documents
    /// whose paragraphs merely share their ordinal become an all-Modified diagonal despite having
    /// no common prose.
    /// </summary>
    public (int SharedWords, double WordJaccard) PairingWordOverlap(IrParagraph left, IrParagraph right)
    {
        var a = Bag(left);
        var b = Bag(right);
        if (a.PairingWordCount == 0 || b.PairingWordCount == 0)
            return (0, 0.0);

        int intersection = 0;
        var (small, large) = a.PairingWordCounts.Count <= b.PairingWordCounts.Count ? (a, b) : (b, a);
        foreach (var kv in small.PairingWordCounts)
            if (large.PairingWordCounts.TryGetValue(kv.Key, out int other))
                intersection += System.Math.Min(kv.Value, other);

        int union = a.PairingWordCount + b.PairingWordCount - intersection;
        return (intersection, union == 0 ? 0.0 : (double)intersection / union);
    }

    /// <summary>
    /// Overlap over lexical word tokens plus four-digit calendar years. The regular junction pass
    /// remains lexical-only; this score is used only by the explicit labeled-date bridge in
    /// <see cref="IsLabeledCalendarDateBridge"/>.
    /// </summary>
    public (int SharedWords, double WordJaccard) JunctionWordOverlap(IrParagraph left, IrParagraph right)
    {
        var a = Bag(left);
        var b = Bag(right);
        if (a.JunctionWordCount == 0 || b.JunctionWordCount == 0)
            return (0, 0.0);

        int intersection = 0;
        var (small, large) = a.JunctionWordCounts.Count <= b.JunctionWordCounts.Count ? (a, b) : (b, a);
        foreach (var kv in small.JunctionWordCounts)
            if (large.JunctionWordCounts.TryGetValue(kv.Key, out int other))
                intersection += System.Math.Min(kv.Value, other);

        int union = a.JunctionWordCount + b.JunctionWordCount - intersection;
        return (intersection, union == 0 ? 0.0 : (double)intersection / union);
    }

    /// <summary>
    /// Returns true only for Word's observed date-heading bridge: a year-suffixed title versus a
    /// labeled English calendar date that share exactly one calendar year and no lexical MatchKey.
    /// This is intentionally a narrow LCS fallback, not generic numeric pairing evidence.
    /// </summary>
    public bool IsLabeledCalendarDateBridge(IrParagraph left, IrParagraph right)
    {
        if (PairingWordOverlap(left, right).SharedWords != 0)
            return false;

        var a = Bag(left);
        var b = Bag(right);
        if (!TryGetSingleSharedCalendarYear(a, b, out string year))
            return false;

        return (IsLabeledCalendarDate(a, year) && IsYearSuffixedTitle(b, year)) ||
            (IsLabeledCalendarDate(b, year) && IsYearSuffixedTitle(a, year));
    }

    private static bool TryGetSingleSharedCalendarYear(
        MatchKeyBag left, MatchKeyBag right, out string sharedYear)
    {
        string? candidate = null;
        foreach (string year in left.CalendarYears)
        {
            if (!right.CalendarYears.Contains(year))
                continue;
            if (candidate is not null)
            {
                sharedYear = string.Empty;
                return false;
            }
            candidate = year;
        }
        sharedYear = candidate ?? string.Empty;
        return candidate is not null;
    }

    private static bool IsLabeledCalendarDate(MatchKeyBag bag, string year)
    {
        int firstWord = -1;
        for (int i = 0; i < bag.Tokens.Count; i++)
        {
            if (bag.Tokens[i].Kind == IrDiffTokenKind.Word)
            {
                firstWord = i;
                break;
            }
        }
        if (firstWord < 0)
            return false;

        string label = bag.Tokens[firstWord].Text;
        bool hasLabelColon = string.Equals(label, "Date:", System.StringComparison.OrdinalIgnoreCase);
        if (!hasLabelColon && !string.Equals(label, "Date", System.StringComparison.OrdinalIgnoreCase))
            return false;
        for (int i = firstWord + 1; !hasLabelColon && i < bag.Tokens.Count; i++)
        {
            var token = bag.Tokens[i];
            if (token.Kind == IrDiffTokenKind.Word)
                break;
            if (token.Kind == IrDiffTokenKind.Separator && token.Text == ":")
            {
                hasLabelColon = true;
                break;
            }
        }
        if (!hasLabelColon)
            return false;

        bool hasMonth = false, hasDay = false, hasYear = false;
        foreach (var token in bag.Tokens)
        {
            if (token.Kind != IrDiffTokenKind.Word)
                continue;
            hasMonth |= MonthNames.Contains(token.Text);
            hasDay |= IsDayOfMonth(token.Text);
            hasYear |= token.Text == year;
        }
        return hasMonth && hasDay && hasYear;
    }

    private static bool IsYearSuffixedTitle(MatchKeyBag bag, string year)
    {
        if (bag.PairingWordCount < 2)
            return false;
        for (int i = bag.Tokens.Count - 1; i >= 0; i--)
            if (bag.Tokens[i].Kind == IrDiffTokenKind.Word)
                return bag.Tokens[i].Text == year;
        return false;
    }

    private static bool IsDayOfMonth(string value)
    {
        if (value.Length > 1 && value[^1] is ',' or '.')
            value = value[..^1];
        if (value.Length is < 1 or > 2)
            return false;
        int day = 0;
        foreach (char c in value)
        {
            if (c < '0' || c > '9')
                return false;
            day = day * 10 + (c - '0');
        }
        return day is >= 1 and <= 31;
    }

    private static readonly HashSet<string> MonthNames = new(System.StringComparer.OrdinalIgnoreCase)
    {
        "January", "Jan", "February", "Feb", "March", "Mar", "April", "Apr", "May",
        "June", "Jun", "July", "Jul", "August", "Aug", "September", "Sep", "Sept",
        "October", "Oct", "November", "Nov", "December", "Dec",
    };

    private MatchKeyBag Bag(IrParagraph paragraph)
    {
        if (_bagCache.TryGetValue(paragraph, out var bag))
            return bag;
        bag = MatchKeyBag.Build(paragraph, _settings);
        _bagCache[paragraph] = bag;
        return bag;
    }

    private MatchKeyBag TableBag(IrTable table)
    {
        if (_tableBagCache.TryGetValue(table, out var bag))
            return bag;
        bag = MatchKeyBag.BuildTable(table, _settings);
        _tableBagCache[table] = bag;
        return bag;
    }

    private MatchKeyBag WrapperBag(IrSdtBlock wrapper)
    {
        _wrapperBagCache ??= new Dictionary<IrSdtBlock, MatchKeyBag>(ReferenceEqualityComparer.Instance);
        if (!_wrapperBagCache.TryGetValue(wrapper, out var bag))
            _wrapperBagCache[wrapper] = bag = MatchKeyBag.BuildBlocks(wrapper.Blocks, _settings);
        return bag;
    }

    /// <summary>
    /// Jaccard index over two token-MatchKey multisets: sum of per-key min counts (intersection) over
    /// sum of per-key max counts (union). Two empty bags score 1.0 (identical empty content).
    /// </summary>
    private static double Jaccard(MatchKeyBag a, MatchKeyBag b)
    {
        int intersection = 0;
        // Iterate the smaller bag for the intersection; union derives from totals (|A|+|B|-|A∩B|).
        var (small, large) = a.Counts.Count <= b.Counts.Count ? (a, b) : (b, a);
        foreach (var kv in small.Counts)
            if (large.Counts.TryGetValue(kv.Key, out int other))
                intersection += System.Math.Min(kv.Value, other);

        return Jaccard(a, b, intersection);
    }

    // Two empty bags are the same content.
    private static double Jaccard(MatchKeyBag a, MatchKeyBag b, int intersection)
    {
        int union = a.Total + b.Total - intersection;
        return union == 0 ? 1.0 : (double)intersection / union;
    }

    /// <summary>A token-MatchKey multiset plus the Word-kind token count (and word-only sub-multiset),
    /// built once per block.</summary>
    private sealed class MatchKeyBag
    {
        private static readonly Dictionary<string, int> EmptyCounts = new();

        private static readonly HashSet<string> EmptyWords = new();

        public Dictionary<string, int> Counts { get; }
        public Dictionary<string, int> WordCounts { get; }  // Word-kind tokens only, by MatchKey
        public Dictionary<string, int> ContentCounts { get; } // all but Separator/Textbox tokens, by MatchKey
        public Dictionary<string, int> PairingWordCounts { get; } // Word keys containing at least one letter
        public Dictionary<string, int> JunctionWordCounts { get; } // lexical keys plus year-like values
        public IReadOnlyList<IrDiffToken> Tokens { get; }
        public HashSet<string> CalendarYears { get; }
        public HashSet<string> TrimmedWords { get; }        // raw word texts, punct-trimmed + case-folded
        public HashSet<string> ContentWordTexts { get; } = new(System.StringComparer.OrdinalIgnoreCase);
        public int Total { get; }      // sum of all multiplicities (every token kind)
        public int WordCount { get; }  // Word-kind tokens only
        public int PairingWordCount { get; } // Word-kind tokens carrying lexical (not ordinal-only) content
        public int JunctionWordCount { get; } // Lexical tokens plus semantic calendar years

        private MatchKeyBag(Dictionary<string, int> counts, Dictionary<string, int> wordCounts,
            Dictionary<string, int> pairingWordCounts, Dictionary<string, int> junctionWordCounts,
            IReadOnlyList<IrDiffToken> tokens, HashSet<string> calendarYears, HashSet<string> trimmedWords,
            int total, int wordCount, int pairingWordCount, int junctionWordCount, Dictionary<string, int> contentCounts)
        {
            Counts = counts;
            ContentCounts = contentCounts;
            WordCounts = wordCounts;
            PairingWordCounts = pairingWordCounts;
            JunctionWordCounts = junctionWordCounts;
            Tokens = tokens;
            CalendarYears = calendarYears;
            TrimmedWords = trimmedWords;
            Total = total;
            WordCount = wordCount;
            PairingWordCount = pairingWordCount;
            JunctionWordCount = junctionWordCount;
            foreach (var token in tokens)
                if (token.Kind == IrDiffTokenKind.Word && ContainsLetter(token.Text) &&
                    !IrBlockAligner.IsFunctionWordKey(token.MatchKey))
                    ContentWordTexts.Add(token.Text);
        }

        // Regenerating the contents gives every heading a new bookmark. Pair the
        // entries by what they show. The token diff still compares the actual targets.
        private static string PairingKey(IrDiffToken token, IrParagraph paragraph, IrDiffSettings settings)
        {
            var key = token.MatchKey;
            if (!settings.DrawFieldCodeChangesInPlace || settings.PreserveInputRevisions || paragraph.FieldEnvelopeDigest == default)
                return key;
            const string bookmark = "\u0001lnk:#_Toc";
            int target = key.IndexOf(bookmark, System.StringComparison.Ordinal);
            return target < 0 ? key : key[..(target + bookmark.Length)];
        }

        public static MatchKeyBag Build(IrParagraph paragraph, IrDiffSettings settings)
        {
            var tokens = IrDiffTokenizer.Tokenize(paragraph, settings);
            var counts = new Dictionary<string, int>();
            var contentCounts = new Dictionary<string, int>();
            var wordCounts = new Dictionary<string, int>();
            var pairingWordCounts = new Dictionary<string, int>();
            var junctionWordCounts = new Dictionary<string, int>();
            var calendarYears = new HashSet<string>(System.StringComparer.Ordinal);
            var trimmedWords = new HashSet<string>();
            int wordCount = 0, pairingWordCount = 0, junctionWordCount = 0;
            foreach (var t in tokens)
            {
                string key = PairingKey(t, paragraph, settings);
                counts[key] = counts.TryGetValue(key, out int c) ? c + 1 : 1;
                if (t.Kind is not (IrDiffTokenKind.Separator or IrDiffTokenKind.Textbox))
                    contentCounts[key] = contentCounts.TryGetValue(key, out int k) ? k + 1 : 1;
                if (t.Kind == IrDiffTokenKind.Word)
                {
                    wordCounts[key] = wordCounts.TryGetValue(key, out int w) ? w + 1 : 1;
                    wordCount++;
                    if (ContainsLetter(t.Text))
                    {
                        pairingWordCounts[key] = pairingWordCounts.TryGetValue(key, out int p) ? p + 1 : 1;
                        pairingWordCount++;
                    }
                    if (ContainsLetter(t.Text) || IsCalendarYear(t.Text))
                    {
                        junctionWordCounts[key] = junctionWordCounts.TryGetValue(key, out int j) ? j + 1 : 1;
                        junctionWordCount++;
                    }
                    if (IsCalendarYear(t.Text))
                        calendarYears.Add(t.Text);
                    AddLexicalPieces(t.Text, trimmedWords, settings);
                }
            }
            return new MatchKeyBag(
                counts, wordCounts, pairingWordCounts, junctionWordCounts, tokens, calendarYears, trimmedWords, tokens.Count,
                wordCount, pairingWordCount, junctionWordCount, contentCounts);
        }

        private static bool IsCalendarYear(string value)
        {
            if (value.Length != 4)
                return false;
            int year = 0;
            foreach (char c in value)
            {
                if (c < '0' || c > '9')
                    return false;
                year = year * 10 + (c - '0');
            }
            return year is >= 1900 and <= 2099;
        }

        /// <summary>Split a raw word on EVERY non-letter/digit character and add pieces normalized
        /// under the configured case policy — the lexical identity the 1×1-residue evidence test compares on.
        /// Word-style boundaries: "This." contributes "this"; "www.ericwhite.com" contributes
        /// "www"/"ericwhite"/"com", so a hyperlink whose target text changed one segment still
        /// shares lexical content with its original.</summary>
        private static void AddLexicalPieces(string raw, HashSet<string> sink, IrDiffSettings settings)
        {
            int start = -1;
            for (int i = 0; i <= raw.Length; i++)
            {
                bool wordChar = i < raw.Length && char.IsLetterOrDigit(raw[i]);
                if (wordChar)
                {
                    if (start < 0)
                        start = i;
                }
                else if (start >= 0)
                {
                    string piece = raw.Substring(start, i - start);
                    if (settings.CaseInsensitive)
                        piece = settings.Culture is { } culture
                            ? piece.ToLower(culture)
                            : piece.ToLowerInvariant();
                    sink.Add(piece);
                    start = -1;
                }
            }
        }

        /// <summary>Flatten a table to one MatchKey multiset over its cell-paragraph tokens (including
        /// block-SDT children) in document order, so structurally-similar tables score by shared cell content.</summary>
        public static MatchKeyBag BuildTable(IrTable table, IrDiffSettings settings)
        {
            var counts = new Dictionary<string, int>();
            int total = 0, wordCount = 0;
            foreach (var row in table.Rows)
                foreach (var cell in row.Cells)
                    AddTableBlockTokens(cell.Blocks, settings, counts, ref total, ref wordCount);
            // Table bags never feed WordOverlap/ResidueForcePair (junction pairing is
            // paragraph-only), so the word-only structures are not materialized.
            return new MatchKeyBag(
                counts, EmptyCounts, EmptyCounts, EmptyCounts, System.Array.Empty<IrDiffToken>(), EmptyWords,
                EmptyWords, total, wordCount, 0, 0, EmptyCounts);
        }

        /// <summary>Flatten a block wrapper's content to one MatchKey multiset over its paragraphs' tokens, those
        /// in nested wrappers and those in its tables' cells.</summary>
        public static MatchKeyBag BuildBlocks(IReadOnlyList<IrBlock> blocks, IrDiffSettings settings)
        {
            var counts = new Dictionary<string, int>();
            int total = 0, wordCount = 0;
            AddTableBlockTokens(blocks, settings, counts, ref total, ref wordCount, includeTables: true);
            return new MatchKeyBag(
                counts, EmptyCounts, EmptyCounts, EmptyCounts, System.Array.Empty<IrDiffToken>(), EmptyWords,
                EmptyWords, total, wordCount, 0, 0, EmptyCounts);
        }

        /// <summary>Add token keys from direct paragraphs and those reachable through block SDTs in a table cell.
        /// Block SDTs stay atomic to the aligner; this only supplies the table's content-summary heuristic.</summary>
        private static void AddTableBlockTokens(
            IReadOnlyList<IrBlock> blocks, IrDiffSettings settings, Dictionary<string, int> counts,
            ref int total, ref int wordCount, bool includeTables = false)
        {
            foreach (var block in blocks)
            {
                switch (block)
                {
                    case IrParagraph p:
                        foreach (var t in IrDiffTokenizer.Tokenize(p, settings))
                        {
                            string key = PairingKey(t, p, settings);
                            counts[key] = counts.TryGetValue(key, out int c) ? c + 1 : 1;
                            total++;
                            if (t.Kind == IrDiffTokenKind.Word)
                                wordCount++;
                        }
                        break;
                    case IrSdtBlock sdt:
                        AddTableBlockTokens(sdt.Blocks, settings, counts, ref total, ref wordCount, includeTables);
                        break;
                    case IrTable table when includeTables:
                        foreach (var row in table.Rows)
                            foreach (var cell in row.Cells)
                                AddTableBlockTokens(cell.Blocks, settings, counts, ref total, ref wordCount, includeTables);
                        break;
                }
            }
        }
    }
}
