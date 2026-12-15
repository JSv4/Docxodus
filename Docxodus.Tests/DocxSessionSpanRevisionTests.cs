using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// <see cref="DocxSession.ReplaceTextAtSpan"/> inside and beside existing tracked revisions: the
/// span path the browser editor sends every keystroke through. Each test reads the paragraph back
/// as a compact shape — <c>"text"</c> for a run, <c>ins:Author[...]</c> for a revision envelope —
/// so the markup a reviewer would see is the assertion.
/// </summary>
public class DocxSessionSpanRevisionTests
{
    private const string Date = "2026-05-01T09:00:00Z";

    // ─── Deleting from the session author's own pending insertion (issue #1316) ───

    [Fact]
    public void Backspace_InOwnPendingInsertion_RemovesTheCharacter()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Parties "));
        Assert.True(session.ReplaceTextAtSpan(p, 8, 0, "bindingg").Success);

        var edit = session.ReplaceTextAtSpan(p, 15, 1, "");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("\"Parties \" ins:Pat[\"binding\"]", Shape(session, p));
        Assert.Equal(new[] { "insert:Pat:binding" }, Revisions(session));
        Assert.Equal("Parties binding", Accepted(session));
        Assert.Equal("Parties ", Rejected(session));
    }

    [Fact]
    public void Correction_InOwnPendingInsertion_StaysOneInsertion()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Fee: "));
        Assert.True(session.ReplaceTextAtSpan(p, 5, 0, "teh clause").Success);

        var edit = session.ReplaceTextAtSpan(p, 6, 2, "he");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("\"Fee: \" ins:Pat[\"the clause\"]", Shape(session, p));
        Assert.Equal(new[] { "insert:Pat:the clause" }, Revisions(session));
    }

    [Fact]
    public void DeletingAllOfOwnPendingInsertion_LeavesNoRevision()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Parties "));
        Assert.True(session.ReplaceTextAtSpan(p, 8, 0, "abc").Success);

        Assert.True(session.ReplaceTextAtSpan(p, 8, 3, "").Success);

        Assert.Equal("\"Parties \"", Shape(session, p));
        Assert.Empty(Revisions(session));
    }

    [Fact]
    public void Replacement_AcrossOriginalTextAndOwnInsertion_DeletesOnlyTheOriginal()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Run("Parties "), Ins("Pat", 1, Run("binding")));

        // "s bi": the original "s " is deleted under tracking, Pat's own "bi" is simply removed.
        var edit = session.ReplaceTextAtSpan(p, 6, 4, "X");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("\"Partie\" del:Pat[\"s \"] ins:Pat[\"X\"] ins:Pat[\"nding\"]", Shape(session, p));
        Assert.Equal("PartieXnding", Accepted(session));
        Assert.Equal("Parties ", Rejected(session));
    }

    [Fact]
    public void Control_BackspaceInAnotherAuthorsInsertion_IsADeletionInsideIt()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Run("Parties "), Ins("Alex", 1, Run("bindingg")));

        Assert.True(session.ReplaceTextAtSpan(p, 15, 1, "").Success);

        Assert.Equal("\"Parties \" ins:Alex[\"binding\" del:Pat[\"g\"]]", Shape(session, p));
        Assert.Equal("Parties binding", Accepted(session));
    }

    [Fact]
    public void Control_BackspaceInOwnMoveDestination_IsADeletionInsideIt()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Run("Parties "), new XElement(W.moveTo, Stamp("Pat", 1), Run("bindingg")));

        Assert.True(session.ReplaceTextAtSpan(p, 15, 1, "").Success);

        Assert.Equal("\"Parties \" moveTo:Pat[\"binding\" del:Pat[\"g\"]]", Shape(session, p));
    }

    [Theory]
    [InlineData(4, 1, "", "\"Pa \" ins:Pat[\"a⇥cd\"]")]
    [InlineData(6, 1, "X", "\"Pa \" ins:Pat[\"ab⇥Xd\"]")]
    public void EditInOwnPendingInsertion_KeepsATabBetweenTwoTextNodesInPlace(int start, int length, string replace, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Pa "), Ins("Pat", 1,
            new XElement(W.r, new XElement(W.t, "ab"), new XElement(W.tab), new XElement(W.t, "cd"))));

        Assert.True(session.ReplaceTextAtSpan(p, start, length, replace).Success);

        Assert.Equal(shape, Shape(session, p));
    }

    [Fact]
    public void EditInOwnPendingInsertion_KeepsABreakBetweenTwoTextNodesInPlace()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Pa "), Ins("Pat", 1,
            new XElement(W.r, new XElement(W.t, "ab"), new XElement(W.br), new XElement(W.t, "cd"))));

        Assert.True(session.ReplaceTextAtSpan(p, 3, 2, "").Success);

        Assert.Equal("\"Pa \" ins:Pat[\"↵cd\"]", Shape(session, p));
    }

    [Fact]
    public void ReplaceTextRangeAndReplaceMatch_InOwnPendingInsertion_EditItInPlace()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Fee: "));
        Assert.True(session.ReplaceTextAtSpan(p, 5, 0, "teh clause").Success);

        Assert.True(Assert.Single(session.ReplaceTextRange(p, "teh", "the")).Success);
        Assert.True(session.ReplaceMatch(Assert.Single(session.Grep("clause")), "term").Success);

        Assert.Equal("\"Fee: \" ins:Pat[\"the term\"]", Shape(session, p));
        Assert.Equal(new[] { "insert:Pat:the term" }, Revisions(session));
    }

    [Fact]
    public void BackspaceInOwnPendingInsertion_UndoesAndRedoes()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Parties "));
        Assert.True(session.ReplaceTextAtSpan(p, 8, 0, "bindingg").Success);
        var typed = Shape(session, p);

        Assert.True(session.ReplaceTextAtSpan(p, 15, 1, "").Success);
        Assert.True(session.Undo());
        Assert.Equal(typed, Shape(session, p));
        Assert.True(session.Redo());

        Assert.Equal("\"Parties \" ins:Pat[\"binding\"]", Shape(session, p));
    }

    [Fact]
    public void BackspaceInOwnPendingInsertionInsideAHyperlink_RemovesTheCharacter()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("See "),
            new XElement(W.hyperlink, new XAttribute(W.anchor, "terms"), Ins("Pat", 1, Run("termss"))));

        Assert.True(session.ReplaceTextAtSpan(p, 9, 1, "").Success);

        Assert.Equal("\"See \" hyperlink[ins:Pat[\"terms\"]]", Shape(session, p));
    }

    [Fact]
    public void EditInOwnPendingInsertion_KeepsABookmarkInside()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Pa "),
            Ins("Pat", 1, Bookmark(W.bookmarkStart), Run("bindingg"), Bookmark(W.bookmarkEnd)));

        Assert.True(session.ReplaceTextAtSpan(p, 10, 1, "").Success);

        Assert.Equal("\"Pa \" ins:Pat[bookmarkStart[] \"binding\" bookmarkEnd[]]", Shape(session, p));
    }

    [Fact]
    public void Control_RemovingAPictureFromAnotherAuthorsInsertion_IsRefused()
    {
        // A control for the image ops' own-insertion check, now OwnPendingInsertion: another
        // author's insertion is refused before that check runs, so this passed before too.
        // Alex inserts a picture under tracking; Pat then tries to remove it with tracking on.
        byte[] bytes;
        using (var alex = new DocxSession(Build(Run("Logo: ")), new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Alex",
        }))
        {
            var anchor = alex.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
            Assert.True(alex.InsertImage(anchor, 6, DocxSessionImageTests.Png(2, 3)).Success);
            bytes = alex.Save();
        }
        using var pat = new DocxSession(bytes, new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Pat",
        });
        var before = pat.GetPackageContentHash();

        var removed = pat.RemoveImage(Assert.Single(pat.ListImages()).Id);

        Assert.False(removed.Success);
        Assert.Equal(before, pat.GetPackageContentHash());
    }

    // ─── Untracked typing strictly inside a tracked insertion (issue #1319) ───

    /// <summary>Alex's insertion <c>amount</c> as one run, or as <c>amo</c> + bold <c>unt</c>.</summary>
    private static object[] FeeAmountDue(string author, bool twoRuns) => new object[]
    {
        Run("Fee "),
        Ins(author, 1, twoRuns ? new object[] { Run("amo"), Run("unt", bold: true) } : new object[] { Run("amount") }),
        Run(" due"),
    };

    [Theory]
    [InlineData("Alex", false)]
    [InlineData("Alex", true)]
    [InlineData("Pat", false)]
    [InlineData("Pat", true)]
    public void Untracked_TextTypedInsideAnInsertion_SplitsItAroundAPlainRun(string insertionAuthor, bool twoRuns)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", FeeAmountDue(insertionAuthor, twoRuns));

        var edit = session.ReplaceTextAtSpan(p, 7, 0, "XY");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal($"\"Fee \" ins:{insertionAuthor}[\"amo\"] \"XY\" ins:{insertionAuthor}[\"unt\"] \" due\"",
            Shape(session, p));
        var halves = XElement.Parse(session.Raw.GetXml(p)).Elements(W.ins).ToArray();
        Assert.Equal(Date, (string?)halves[1].Attribute(W.date));
        Assert.NotEqual((string?)halves[0].Attribute(W.id), (string?)halves[1].Attribute(W.id));
        Assert.Equal("Fee amoXYunt due", Accepted(session));
        Assert.Equal("Fee XY due", Rejected(session));
    }

    [Fact]
    public void Untracked_SplitInsideAnInsertion_KeepsEachHalfsFormatting()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", FeeAmountDue("Alex", twoRuns: true));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        var halves = XElement.Parse(session.Raw.GetXml(p)).Elements(W.ins).ToArray();
        Assert.Null(halves[0].Element(W.r)!.Element(W.rPr));
        Assert.NotNull(halves[1].Element(W.r)!.Element(W.rPr)?.Element(W.b));
    }

    [Theory]
    [InlineData(4, "\"Fee XY\" ins:Alex[\"amount\"] \" due\"")]
    [InlineData(10, "\"Fee \" ins:Alex[\"amount\"] \"XY\" \" due\"")]
    public void Control_UntrackedTextAtAnInsertionsEdge_StaysOutsideIt(int offset, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", FeeAmountDue("Alex", twoRuns: false));

        Assert.True(session.ReplaceTextAtSpan(p, offset, 0, "XY").Success);

        Assert.Equal(shape, Shape(session, p));
    }


    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Untracked_TextTypedInsideAnInsertionInAHyperlink_SplitsOnlyTheInsertion(bool twoRuns)
    {
        var amount = (XElement)FeeAmountDue("Alex", twoRuns)[1];
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            Run("Fee "), new XElement(W.hyperlink, new XAttribute(W.anchor, "fees"), amount), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        Assert.Equal("\"Fee \" hyperlink[ins:Alex[\"amo\"] \"XY\" ins:Alex[\"unt\"]] \" due\"", Shape(session, p));
        Assert.Equal("Fee XY due", Rejected(session));
    }

    [Fact]
    public void Untracked_TextTypedInsideAnInsertionInAContentControl_SplitsOnlyTheInsertion()
    {
        var amount = (XElement)FeeAmountDue("Alex", twoRuns: true)[1];
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            Run("Fee "), new XElement(W.sdt, new XElement(W.sdtPr), new XElement(W.sdtContent, amount)), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        Assert.Equal("\"Fee \" sdt[sdtPr[] sdtContent[ins:Alex[\"amo\"] \"XY\" ins:Alex[\"unt\"]]] \" due\"", Shape(session, p));
    }

    [Fact]
    public void Untracked_TextTypedInsideAContentControlInAnInsertion_StaysWhereItLands()
    {
        // Nothing between the text and the insertion can be cut, so it behaves as before.
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Fee "), Ins("Alex", 1,
            new XElement(W.sdt, new XElement(W.sdtPr), new XElement(W.sdtContent, Run("amo"), Run("unt", bold: true)))), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        Assert.Equal("\"Fee \" ins:Alex[sdt[sdtPr[] sdtContent[\"amo\" \"XY\" \"unt\"]]] \" due\"", Shape(session, p));
    }

    [Fact]
    public void Untracked_ReplacementInsideAnInsertion_GoesOutsideIt()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", FeeAmountDue("Alex", twoRuns: false));

        Assert.True(session.ReplaceTextAtSpan(p, 6, 2, "XY").Success);

        Assert.Equal("\"Fee \" ins:Alex[\"am\"] \"XY\" ins:Alex[\"nt\"] \" due\"", Shape(session, p));
        Assert.Equal("Fee amXYnt due", Accepted(session));
        Assert.Equal("Fee XY due", Rejected(session));
    }

    [Fact]
    public void Untracked_ReplacementInsideAnInsertion_KeepsATabOnItsSide()
    {
        // The editor's fallback for an offset the zero-length path refuses: a run with a tab after text.
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Fee "), Ins("Alex", 1,
            new XElement(W.r, new XElement(W.t, "amo"), new XElement(W.tab), new XElement(W.t, "unt"))), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 5, 1, "mXY").Success);

        Assert.Equal("\"Fee \" ins:Alex[\"a\"] \"mXY\" ins:Alex[\"o⇥unt\"] \" due\"", Shape(session, p));
    }

    [Fact]
    public void Untracked_ReplacementInAFieldResultInsideAnInsertion_SurvivesItsReject()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Fee "), Ins("Alex", 1, Run("amo"),
            FieldChar("begin"), new XElement(W.r, new XElement(W.instrText, " PAGE ")), FieldChar("separate"),
            Run("12"), FieldChar("end")), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 1, "1XY").Success);

        Assert.Equal("Fee 1XY due", Rejected(session));
    }

    [Fact]
    public void Untracked_TextAtTheStartOfAnInsertionAfterAnEmptyRun_LeavesNoEmptyHalf()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            Ins("Alex", 1, new XElement(W.r, new XElement(W.rPr, new XElement(W.b))), Run("amount")), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 0, 0, "XY").Success);

        Assert.Equal(new[] { "insert:Alex:amount" }, Revisions(session));
    }

    private static object[] FeeMovedAmountDue(bool twoRuns) => new object[]
    {
        Run("Fee "),
        new XElement(W.moveToRangeStart, Stamp("Alex", 10), new XAttribute(W.name, "move1")),
        new XElement(W.moveTo, Stamp("Alex", 11),
            twoRuns ? new object[] { Run("amo"), Run("unt", bold: true) } : new object[] { Run("amount") }),
        new XElement(W.moveToRangeEnd, new XAttribute(W.id, 10)),
        Run(" due"),
    };

    [Theory]
    [InlineData(TrackedChangeMode.Accept, false, 7, 0, "XY")]
    [InlineData(TrackedChangeMode.Accept, true, 7, 0, "XY")]
    [InlineData(TrackedChangeMode.Accept, false, 6, 1, "oXY")]
    [InlineData(TrackedChangeMode.RenderInline, false, 7, 0, "XY")]
    [InlineData(TrackedChangeMode.RenderInline, true, 7, 0, "XY")]
    [InlineData(TrackedChangeMode.RenderInline, false, 6, 1, "oXY")]
    public void TextInsideAMoveDestination_IsRefused(TrackedChangeMode mode, bool twoRuns, int start, int length, string text)
    {
        var (session, p) = Open(mode, "Pat", FeeMovedAmountDue(twoRuns));
        var before = session.GetPackageContentHash();

        var edit = session.ReplaceTextAtSpan(p, start, length, text);

        Assert.False(edit.Success);
        Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, edit.Error!.Code);
        Assert.Equal(before, session.GetPackageContentHash());
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept)]
    [InlineData(TrackedChangeMode.RenderInline)]
    public void TextAtTheEndOfAMoveDestination_LandsOutsideTheMovedRange(TrackedChangeMode mode)
    {
        var (session, p) = Open(mode, "Pat", FeeMovedAmountDue(twoRuns: false));

        Assert.True(session.ReplaceTextAtSpan(p, 10, 0, "XY").Success);

        var shape = Shape(session, p);
        Assert.True(shape.IndexOf("moveToRangeEnd", StringComparison.Ordinal) < shape.IndexOf("XY", StringComparison.Ordinal), shape);
        Assert.Equal("Fee amountXY due", Accepted(session));
        // Untracked, the text is nobody's change and survives rejecting the move.
        if (mode == TrackedChangeMode.Accept) Assert.Equal("Fee XY due", Rejected(session));
    }

    // ─── Tracked typing strictly inside an insertion (issue #1318) ───

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Tracked_TextTypedInsideAnotherAuthorsInsertion_SplitsItAroundOurs(bool twoRuns)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", FeeAmountDue("Alex", twoRuns));

        var edit = session.ReplaceTextAtSpan(p, 7, 0, "XY");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("\"Fee \" ins:Alex[\"amo\"] ins:Pat[\"XY\"] ins:Alex[\"unt\"] \" due\"", Shape(session, p));
        var insertions = XElement.Parse(session.Raw.GetXml(p)).Elements(W.ins).ToArray();
        Assert.Equal(3, insertions.Select(i => (string?)i.Attribute(W.id)).Distinct().Count());
        Assert.Equal(("Alex", Date), ((string?)insertions[2].Attribute(W.author), (string?)insertions[2].Attribute(W.date)));
        Assert.Equal(new[] { "insert:Alex:amo", "insert:Pat:XY", "insert:Alex:unt" }, Revisions(session));
        Assert.Equal("Fee amoXYunt due", Accepted(session));
        Assert.Equal("Fee  due", Rejected(session));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Tracked_TextTypedInsideAnotherAuthorsInsertionInAHyperlink_SplitsOnlyTheirInsertion(bool twoRuns)
    {
        var amount = (XElement)FeeAmountDue("Alex", twoRuns)[1];
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Run("Fee "), new XElement(W.hyperlink, new XAttribute(W.anchor, "fees"), amount), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        Assert.Equal("\"Fee \" hyperlink[ins:Alex[\"amo\"] ins:Pat[\"XY\"] ins:Alex[\"unt\"]] \" due\"", Shape(session, p));
        Assert.Contains("insert:Pat:XY", Revisions(session));
    }

    [Fact]
    public void Tracked_TextTypedInsideAnotherAuthorsInsertionInAContentControl_SplitsOnlyTheirInsertion()
    {
        var amount = (XElement)FeeAmountDue("Alex", twoRuns: true)[1];
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Run("Fee "), new XElement(W.sdt, new XElement(W.sdtPr), new XElement(W.sdtContent, amount)), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        Assert.Equal("\"Fee \" sdt[sdtPr[] sdtContent[ins:Alex[\"amo\"] ins:Pat[\"XY\"] ins:Alex[\"unt\"]]] \" due\"", Shape(session, p));
    }

    [Fact]
    public void Tracked_ReplacementInsideAnotherAuthorsInsertion_PutsOursBesideTheirs()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", FeeAmountDue("Alex", twoRuns: false));

        Assert.True(session.ReplaceTextAtSpan(p, 6, 2, "XY").Success);

        Assert.Equal("\"Fee \" ins:Alex[\"am\" del:Pat[\"ou\"]] ins:Pat[\"XY\"] ins:Alex[\"nt\"] \" due\"", Shape(session, p));
        Assert.Equal("Fee amXYnt due", Accepted(session));
        Assert.Equal("Fee  due", Rejected(session));
    }

    [Theory]
    [InlineData(false, "\"Fee \" ins:Pat[\"amoXYunt\"] \" due\"")]
    [InlineData(true, "\"Fee \" ins:Pat[\"amoXY\" \"unt\"] \" due\"")]
    public void Tracked_TextTypedInsideOwnInsertion_ExtendsIt(bool twoRuns, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", FeeAmountDue("Pat", twoRuns));

        var edit = session.ReplaceTextAtSpan(p, 7, 0, "XY");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(shape, Shape(session, p));
        Assert.Equal(new[] { "insert:Pat:amoXYunt" }, Revisions(session));
    }

    [Fact]
    public void Tracked_TextTypedInsideOwnInsertion_DoesNotTakeAnotherReviewersFormatChange()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Fee "), Ins("Pat", 1,
            new XElement(W.r, new XElement(W.rPr, new XElement(W.b), new XElement(W.rPrChange, Stamp("Bob", 2), new XElement(W.rPr))),
                new XElement(W.t, "amount"))), Run(" due"));

        Assert.True(session.ReplaceTextAtSpan(p, 7, 0, "XY").Success);

        Assert.Equal("\"Fee \" ins:Pat[\"amo\" \"XY\" \"unt\"] \" due\"", Shape(session, p));
        var xy = XElement.Parse(session.Raw.GetXml(p)).Descendants(W.r).Single(r => r.Value == "XY");
        Assert.NotNull(xy.Element(W.rPr)?.Element(W.b));
        Assert.Null(xy.Descendants(W.rPrChange).FirstOrDefault());
    }

    [Fact]
    public void Tracked_FormattedTextTypedInsideAnotherAuthorsInsertion_FormatsOnlyTheNewText()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", FeeAmountDue("Alex", twoRuns: false));

        var edit = session.ReplaceTextAtSpanWithFormat(p, 7, 0, "XY", new FormatOp { Bold = true });

        Assert.True(edit.Success, edit.Error?.Message);
        var runs = session.GetFormatting(p)!.Runs;
        Assert.Equal("Fee amoXYunt due", string.Concat(runs.Select(r => r.Text)));
        Assert.Equal("XY", string.Concat(runs.Where(r => r.Effective.Bold is true).Select(r => r.Text)));
        Assert.Equal("\"Fee \" ins:Alex[\"amo\"] ins:Pat[\"XY\"] ins:Alex[\"unt\"] \" due\"", Shape(session, p));
    }

    [Fact]
    public void Control_TrackedTextAtTheEndOfAnotherAuthorsInsertion_IsASiblingInsertion()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", FeeAmountDue("Alex", twoRuns: false));

        Assert.True(session.ReplaceTextAtSpan(p, 10, 0, "XY").Success);

        Assert.Equal("\"Fee \" ins:Alex[\"amount\"] ins:Pat[\"XY\"] \" due\"", Shape(session, p));
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept, "Alex", "XY", "\"Fee\" bookmarkStart[] \"XY\" bookmarkEnd[] \" due\"")]
    [InlineData(TrackedChangeMode.RenderInline, "Pat", "", "\"Fee\" bookmarkStart[] bookmarkEnd[] \" due\"")]
    public void RemovingAllOfAnInsertionAroundABookmark_LeavesNoEmptyInsertion(
        TrackedChangeMode mode, string insertionAuthor, string replace, string shape)
    {
        // Untracked, Alex's whole insertion is typed over; tracked, Pat deletes all of her own.
        var (session, p) = Open(mode, "Pat", Run("Fee"),
            Ins(insertionAuthor, 1, Bookmark(W.bookmarkStart), Run(" amount"), Bookmark(W.bookmarkEnd)), Run(" due"));

        var edit = session.ReplaceTextAtSpan(p, 3, 7, replace);

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(shape, Shape(session, p));
        Assert.DoesNotContain(Revisions(session), r => r.StartsWith("insert:", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept, "Alex", false)]
    [InlineData(TrackedChangeMode.Accept, "Alex", true)]
    [InlineData(TrackedChangeMode.Accept, "Pat", false)]
    [InlineData(TrackedChangeMode.Accept, "Pat", true)]
    [InlineData(TrackedChangeMode.RenderInline, "Alex", false)]
    [InlineData(TrackedChangeMode.RenderInline, "Alex", true)]
    [InlineData(TrackedChangeMode.RenderInline, "Pat", false)]
    [InlineData(TrackedChangeMode.RenderInline, "Pat", true)]
    public void TypingInsideAnInsertionInASimpleField_IsRefusedWithoutMutation(
        TrackedChangeMode tracking, string insertionAuthor, bool twoRuns)
    {
        var insertion = (XElement)FeeAmountDue(insertionAuthor, twoRuns)[1];
        var (session, p) = Open(tracking, "Pat", Run("Fee "),
            new XElement(W.fldSimple, new XAttribute(W.instr, " DOCPROPERTY Title "), insertion), Run(" due"));
        var before = session.Raw.GetXml(p);
        var version = session.Version;
        var revisions = Revisions(session);

        var edit = session.ReplaceTextAtSpan(p, 7, 0, "XY");

        Assert.False(edit.Success);
        Assert.Equal(EditErrorCode.OffsetOutOfRange, edit.Error?.Code);
        Assert.Equal(before, session.Raw.GetXml(p));
        Assert.Equal(version, session.Version);
        Assert.Equal(revisions, Revisions(session));
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept, 4)]
    [InlineData(TrackedChangeMode.Accept, 10)]
    [InlineData(TrackedChangeMode.RenderInline, 4)]
    [InlineData(TrackedChangeMode.RenderInline, 10)]
    public void TypingAtASimpleFieldEdge_GoesOutsideTheCachedResult(TrackedChangeMode tracking, int offset)
    {
        var field = new XElement(W.fldSimple, new XAttribute(W.instr, " DOCPROPERTY Title "),
            Ins("Alex", 1, Run("amount")));
        var (session, p) = Open(tracking, "Pat", Run("Fee "), field, Run(" due"));

        var edit = session.ReplaceTextAtSpan(p, offset, 0, "XY");

        Assert.True(edit.Success, edit.Error?.Message);
        var paragraph = XElement.Parse(session.Raw.GetXml(p));
        Assert.Equal("amount", paragraph.Element(W.fldSimple)?.Value);
        Assert.Equal(offset == 4 ? "Fee XYamount due" : "Fee amountXY due", Accepted(session));
        if (tracking == TrackedChangeMode.RenderInline)
            Assert.Equal("Fee  due", Rejected(session));
        else
            Assert.Equal("Fee XY due", Rejected(session));
    }

    // ─── Which side of tracked deleted text a zero-length insertion goes on (issue #1290) ───

    internal static object[] TenantPromptlyRepaint() => new object[]
    {
        Run("The tenant shall "), Del("A", 1, "promptly "), Run("repaint"),
    };

    [Theory]
    [InlineData(null, "\"The tenant shall \" ins:Pat[\"Y\"] del:A[\"promptly \"] \"repaint\"")]
    [InlineData(DeletedTextSide.Before, "\"The tenant shall \" ins:Pat[\"Y\"] del:A[\"promptly \"] \"repaint\"")]
    [InlineData(DeletedTextSide.After, "\"The tenant shall \" del:A[\"promptly \"] ins:Pat[\"Y\"] \"repaint\"")]
    public void Tracked_InsertionBesideADeletion_GoesOnTheRequestedSide(DeletedTextSide? side, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", TenantPromptlyRepaint());

        var edit = side is { } s ? session.ReplaceTextAtSpan(p, 17, 0, "Y", s) : session.ReplaceTextAtSpan(p, 17, 0, "Y");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(shape, Shape(session, p));
        Assert.Equal("The tenant shall Yrepaint", Accepted(session));
        Assert.Equal("The tenant shall promptly repaint", Rejected(session));
    }

    [Theory]
    [InlineData(DeletedTextSide.Before, "\"The tenant shall Y\" del:A[\"promptly \"] \"repaint\"")]
    [InlineData(DeletedTextSide.After, "\"The tenant shall \" del:A[\"promptly \"] \"Yrepaint\"")]
    public void Untracked_InsertionBesideADeletion_ExtendsTheRunOnTheRequestedSide(DeletedTextSide side, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", TenantPromptlyRepaint());

        Assert.True(session.ReplaceTextAtSpan(p, 17, 0, "Y", side).Success);

        Assert.Equal(shape, Shape(session, p));
    }

    [Theory]
    [InlineData(null, "ins:Pat[\"Y\"] bookmarkStart[] del:A[\"Gone heading\"] bookmarkEnd[]")]
    [InlineData(DeletedTextSide.Before, "bookmarkStart[] ins:Pat[\"Y\"] del:A[\"Gone heading\"] bookmarkEnd[]")]
    [InlineData(DeletedTextSide.After, "bookmarkStart[] del:A[\"Gone heading\"] ins:Pat[\"Y\"] bookmarkEnd[]")]
    public void Tracked_InsertionIntoADeletedHeadingInsideABookmark_StaysInTheBookmarkWhenASideIsGiven(
        DeletedTextSide? side, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Bookmark(W.bookmarkStart), Del("A", 1, "Gone heading"), Bookmark(W.bookmarkEnd));

        var edit = side is { } s ? session.ReplaceTextAtSpan(p, 0, 0, "Y", s) : session.ReplaceTextAtSpan(p, 0, 0, "Y");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(shape, Shape(session, p));
    }

    [Theory]
    [InlineData(DeletedTextSide.Before, "\"See \" commentRangeStart[] ins:Pat[\"Y\"] del:A[\"old \"] \"text\"")]
    [InlineData(DeletedTextSide.After, "\"See \" commentRangeStart[] del:A[\"old \"] ins:Pat[\"Y\"] \"text\"")]
    public void Tracked_InsertionBesideADeletion_LeavesARangeMarkerWithTheLiveText(DeletedTextSide side, string shape)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat",
            Run("See "), new XElement(W.commentRangeStart, new XAttribute(W.id, 0)), Del("A", 1, "old "), Run("text"));

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "Y", side).Success);

        Assert.Equal(shape, Shape(session, p));
    }

    // ─── Which side of a note citation a zero-length insertion goes on (issue #1940) ───

    private static XElement Citation() => new(W.r,
        new XElement(W.rPr, new XElement(W.vertAlign, new XAttribute(W.val, "superscript"))),
        new XElement(W.footnoteReference, new XAttribute(W.id, 1)));

    [Theory]
    [InlineData(TrackedChangeMode.Accept, null, "LeadX^fn rest")]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.Before, "LeadX^fn rest")]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.After, "Lead^fnX rest")]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.Before, "Lead+[X]^fn rest")]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.After, "Lead^fn+[X] rest")]
    public void InsertionBesideANoteCitation_GoesOnTheRequestedSide(TrackedChangeMode tracking, DeletedTextSide? side, string flat)
    {
        // A citation takes no room in the offsets either, so an editor's caret right after one named the offset before it,
        // and the text typed there was saved before the citation (issue #1940).
        var (session, p) = Open(tracking, "Pat", Run("Lead"), Citation(), Run(" rest"));

        var edit = side is { } s ? session.ReplaceTextAtSpan(p, 4, 0, "X", s) : session.ReplaceTextAtSpan(p, 4, 0, "X");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(flat, Flat(session, p));
    }

    [Fact]
    public void InsertionAfterANoteCitationThatEndsTheParagraph_IsNotSuperscript()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Lead"), Citation());

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "X", DeletedTextSide.After).Success);

        Assert.Equal("Lead^fnX", Flat(session, p));
        Assert.DoesNotContain(XElement.Parse(session.Raw.GetXml(p)).Descendants(W.r),
            r => r.Descendants(W.t).Any(t => t.Value == "X") && r.Descendants(W.vertAlign).Any());
    }

    [Theory]
    [InlineData("A")]   // another author's insertion: the text stays out of it
    [InlineData("Pat")] // the session author's own
    public void Tracked_InsertionAfterAnInsertedNoteCitation_GoesAfterIt(string citationAuthor)
    {
        // With tracking on, a citation the session inserts is wrapped in a w:ins (an inserted footnote): the side passes it
        // as a citation alone, and the text goes after the insertion, in an insertion of its own (#1940 review).
        var inserted = new XElement(W.ins, new XAttribute(W.id, 3), new XAttribute(W.author, citationAuthor),
            new XAttribute(W.date, Date), Citation());
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Lead"), inserted, Run(" rest"));

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "X", DeletedTextSide.After).Success);

        Assert.Equal("Lead+[^fn]+[X] rest", Flat(session, p));
    }

    [Theory]
    // Two citations: the side cannot name a place between them, so it passes neither (#1940 review).
    [InlineData(true, "LeadX^fn^fn rest")]
    // A citation and then a deletion: the side cannot tell them apart either.
    [InlineData(false, "Lead+[X]^fn-[ gone] rest")]
    public void Control_ANoteCitationBesideOtherContentTakingNoRoom_IsNotPassed(bool twoCitations, string flat)
    {
        var second = twoCitations ? Citation() : Del("A", 1, " gone");
        var (session, p) = Open(twoCitations ? TrackedChangeMode.Accept : TrackedChangeMode.RenderInline, "Pat",
            Run("Lead"), Citation(), second, Run(" rest"));

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "X", DeletedTextSide.After).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    [Fact]
    public void InsertionBesideTwoCitationsInOneRun_DoesNotPassEither()
    {
        var pair = Citation();
        pair.Add(new XElement(W.footnoteReference, new XAttribute(W.id, 2)));
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Lead"), pair, Run(" rest"));

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "X", DeletedTextSide.After).Success);

        Assert.Equal("LeadX^fn^fn rest", Flat(session, p));
    }

    [Fact]
    public void Control_ADeletionBeforeANoteCitation_TakesTheSideAndTheCitationStays()
    {
        // The side passes a citation only when it is the only such content at the offset: here a deletion comes first,
        // so text typed between the deletion and the citation stays between them.
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Lead"), Del("A", 1, " gone"), Citation(), Run(" rest"));

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "X", DeletedTextSide.After).Success);

        Assert.Equal("Lead-[ gone]+[X]^fn rest", Flat(session, p));
    }

    [Theory]
    [InlineData(DeletedTextSide.Before)]
    [InlineData(DeletedTextSide.After)]
    public void Control_WithNoDeletionAtTheOffset_TheSideChangesNothing(DeletedTextSide side)
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", Run("Fee "), Run("due", bold: true));

        Assert.True(session.ReplaceTextAtSpan(p, 4, 0, "Y", side).Success);

        Assert.Equal("\"Fee \" ins:Pat[\"Y\"] \"due\"", Shape(session, p));
    }

    [Fact]
    public void Tracked_FormattedInsertionAfterADeletion_GoesAfterItAndIsFormatted()
    {
        var (session, p) = Open(TrackedChangeMode.RenderInline, "Pat", TenantPromptlyRepaint());

        var edit = session.ReplaceTextAtSpanWithFormat(p, 17, 0, "Y", new FormatOp { Bold = true }, DeletedTextSide.After);

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("\"The tenant shall \" del:A[\"promptly \"] ins:Pat[\"Y\"] \"repaint\"", Shape(session, p));
        Assert.Equal("Y", string.Concat(session.GetFormatting(p)!.Runs.Where(r => r.Effective.Bold is true).Select(r => r.Text)));
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.Before)]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.After)]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.Before)]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.After)]
    public void DeletedTextSide_InsideALiveRun_DoesNotJumpToALaterDeletion(
        TrackedChangeMode tracking, DeletedTextSide side)
    {
        var (session, p) = Open(tracking, "Pat", TenantPromptlyRepaint());

        var edit = session.ReplaceTextAtSpan(p, 2, 0, "Y", side);

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("ThYe tenant shall repaint", Accepted(session));
        Assert.Contains("delete:A:promptly ", Revisions(session));
        Assert.Equal(tracking == TrackedChangeMode.Accept
            ? "ThYe tenant shall promptly repaint" : "The tenant shall promptly repaint", Rejected(session));
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.Before)]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.After)]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.Before)]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.After)]
    public void DeletedTextSide_BesideAMoveSource_KeepsNewTextOutsideItsRange(
        TrackedChangeMode tracking, DeletedTextSide side)
    {
        var (session, p) = Open(tracking, "Pat", Run("Fee "),
            new XElement(W.moveFromRangeStart, Stamp("Alex", 10), new XAttribute(W.name, "move1")),
            new XElement(W.moveFrom, Stamp("Alex", 11), new XElement(W.r, new XElement(W.delText, "amount"))),
            new XElement(W.moveFromRangeEnd, new XAttribute(W.id, 10)), Run("due "),
            new XElement(W.moveToRangeStart, Stamp("Alex", 12), new XAttribute(W.name, "move1")),
            new XElement(W.moveTo, Stamp("Alex", 13), Run("amount")),
            new XElement(W.moveToRangeEnd, new XAttribute(W.id, 12)));

        var edit = session.ReplaceTextAtSpan(p, 4, 0, "XY", side);

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("Fee XYdue amount", Accepted(session));
        Assert.Equal(tracking == TrackedChangeMode.RenderInline ? "Fee amountdue "
            : side == DeletedTextSide.Before ? "Fee XYamountdue " : "Fee amountXYdue ", Rejected(session));
    }

    // A picture in the source range beside the moved text, outside `w:moveFrom`, is in the range too (issue #1898).
    [Theory]
    [InlineData(TrackedChangeMode.Accept, false, false)]
    [InlineData(TrackedChangeMode.Accept, true, false)]
    [InlineData(TrackedChangeMode.RenderInline, false, false)]
    [InlineData(TrackedChangeMode.RenderInline, true, false)]
    [InlineData(TrackedChangeMode.Accept, false, true)]
    [InlineData(TrackedChangeMode.Accept, true, true)]
    public void DeletedTextSide_OutsideAMoveSourceParagraph_IsRefusedWithoutMutation(
        TrackedChangeMode tracking, bool after, bool picture)
    {
        using var stream = new MemoryStream();
        object[] tail = picture ? [Picture()] : [];
        stream.Write(Build([Run("Fee "),
            new XElement(W.moveFromRangeStart, Stamp("Alex", 10), new XAttribute(W.name, "move1")),
            new XElement(W.moveFrom, Stamp("Alex", 11), new XElement(W.r, new XElement(W.delText, "amount"))), .. tail]));
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var xml = document.MainDocumentPart!.GetXDocument();
            xml.Root!.Element(W.body)!.Add(
                new XElement(W.p, picture ? Picture() : null,
                    new XElement(W.moveFrom, Stamp("Alex", 14), new XElement(W.r, new XElement(W.delText, " more"))),
                    new XElement(W.moveFromRangeEnd, new XAttribute(W.id, 10)), Run("due")),
                new XElement(W.p,
                    new XElement(W.moveToRangeStart, Stamp("Alex", 12), new XAttribute(W.name, "move1")),
                    new XElement(W.moveTo, Stamp("Alex", 13), Run("amount more")),
                    new XElement(W.moveToRangeEnd, new XAttribute(W.id, 12))));
            document.MainDocumentPart.PutXDocument(xml);
        }
        using var session = new DocxSession(stream.ToArray(), new DocxSessionSettings
        {
            TrackedChanges = tracking, RevisionAuthor = "Pat",
        });
        var p = session.FindByText(after ? "Fee" : "due")!.Anchor.Id;
        var before = session.Raw.GetXml(p);
        var version = session.Version;

        var edit = session.ReplaceTextAtSpan(p, after ? 4 : 0, 0, "XY",
            after ? DeletedTextSide.After : DeletedTextSide.Before);

        Assert.False(edit.Success);
        Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, edit.Error?.Code);
        Assert.Equal(before, session.Raw.GetXml(p));
        Assert.Equal(version, session.Version);
    }

    // ─── The side of other content that takes no room in the offsets: a picture, a field that counts no text (issue #1898) ───

    private static object[] EmptyPageField() => new object[]
    {
        FieldChar("begin"), new XElement(W.r, new XElement(W.instrText, " PAGE ")), FieldChar("separate"), FieldChar("end"),
    };

    private static XElement Picture() => new(W.r, new XElement(W.drawing));

    [Theory]
    [InlineData(TrackedChangeMode.Accept, null, "Pg x{ PAGE |}")]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.Before, "Pg x{ PAGE |}")]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.After, "Pg { PAGE |}x")]
    [InlineData(TrackedChangeMode.RenderInline, null, "Pg +[x]{ PAGE |}")]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.Before, "Pg +[x]{ PAGE |}")]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.After, "Pg { PAGE |}+[x]")]
    public void InsertionBesideAFieldThatCountsNoText_GoesOnTheRequestedSide(
        TrackedChangeMode tracking, DeletedTextSide? side, string flat)
    {
        var (session, p) = Open(tracking, "Pat", [Run("Pg "), .. EmptyPageField()]);

        var edit = side is { } s ? session.ReplaceTextAtSpan(p, 3, 0, "x", s) : session.ReplaceTextAtSpan(p, 3, 0, "x");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(flat, Flat(session, p));
    }

    [Theory]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.Before, "Lead x▣ tail")]
    [InlineData(TrackedChangeMode.Accept, DeletedTextSide.After, "Lead ▣x tail")]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.Before, "Lead +[x]▣ tail")]
    [InlineData(TrackedChangeMode.RenderInline, DeletedTextSide.After, "Lead ▣+[x] tail")]
    public void InsertionBesideAPicture_GoesOnTheRequestedSide(TrackedChangeMode tracking, DeletedTextSide side, string flat)
    {
        var (session, p) = Open(tracking, "Pat", Run("Lead "), Picture(), Run(" tail"));

        Assert.True(session.ReplaceTextAtSpan(p, 5, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    [Theory]
    [InlineData(DeletedTextSide.Before, "Lead x▣-[old ]{ PAGE |} tail")]
    [InlineData(DeletedTextSide.After, "Lead ▣-[old ]{ PAGE |}x tail")]
    public void AnInsertionGoesBesideAllTheContentThatTakesNoRoomAtTheOffset(DeletedTextSide side, string flat)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            [Run("Lead "), Picture(), Del("A", 1, "old "), .. EmptyPageField(), Run(" tail")]);

        Assert.True(session.ReplaceTextAtSpan(p, 5, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    [Theory]
    [InlineData(DeletedTextSide.Before, "x{ PAGE |}tail")]
    [InlineData(DeletedTextSide.After, "{ PAGE |}xtail")]
    public void AtTheStartOfAParagraph_TheSideOfAFieldThatCountsNoText_KeepsTheParagraphProperties(
        DeletedTextSide side, string flat)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            [new XElement(W.pPr, new XElement(W.jc, new XAttribute(W.val, "center"))), .. EmptyPageField(), Run("tail")]);

        Assert.True(session.ReplaceTextAtSpan(p, 0, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
        Assert.Equal(W.pPr, XElement.Parse(session.Raw.GetXml(p)).Elements().First().Name);
    }

    [Theory]
    [InlineData(DeletedTextSide.Before, false, "x{ PAGE |}")]
    [InlineData(DeletedTextSide.After, false, "{ PAGE |}x")]
    [InlineData(DeletedTextSide.Before, true, "x{ PAGE |}")]
    [InlineData(DeletedTextSide.After, true, "{ PAGE |}x")]
    public void InAParagraphHoldingOnlyAFieldThatCountsNoText_TheInsertionGoesOnTheRequestedSide(
        DeletedTextSide side, bool withProperties, string flat)
    {
        object[] properties = withProperties ? [new XElement(W.pPr, new XElement(W.jc, new XAttribute(W.val, "center")))] : [];
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", [.. properties, .. EmptyPageField()]);

        Assert.True(session.ReplaceTextAtSpan(p, 0, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
        if (withProperties) Assert.Equal(W.pPr, XElement.Parse(session.Raw.GetXml(p)).Elements().First().Name);
    }

    // A field's result run can hold an empty `w:t`, which counts no text either.
    [Theory]
    [InlineData(false, false, DeletedTextSide.Before, "x{ PAGE |}")]
    [InlineData(false, false, DeletedTextSide.After, "{ PAGE |}x")]
    [InlineData(false, true, DeletedTextSide.Before, "Pg x{ PAGE |} tail")]
    [InlineData(false, true, DeletedTextSide.After, "Pg { PAGE |}x tail")]
    [InlineData(true, true, DeletedTextSide.Before, "Pg x{ PAGE |} tail")]
    [InlineData(true, true, DeletedTextSide.After, "Pg { PAGE |}x tail")]
    public void TheSideOfAFieldWhoseResultIsAnEmptyText_GoesOnTheRequestedSide(
        bool simple, bool withText, DeletedTextSide side, string flat)
    {
        var result = new XElement(W.r, new XElement(W.t));
        object[] field = simple
            ? [new XElement(W.fldSimple, new XAttribute(W.instr, " PAGE "), result)]
            :
            [
                FieldChar("begin"), new XElement(W.r, new XElement(W.instrText, " PAGE ")), FieldChar("separate"),
                result, FieldChar("end"),
            ];
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", withText ? [Run("Pg "), .. field, Run(" tail")] : field);

        Assert.True(session.ReplaceTextAtSpan(p, withText ? 3 : 0, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    [Theory]
    [InlineData(DeletedTextSide.Before)]
    [InlineData(DeletedTextSide.After)]
    public void Control_AFieldWhoseResultHasText_IsNotSteppedInto(DeletedTextSide side)
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            Run("Pg "), FieldChar("begin"), new XElement(W.r, new XElement(W.instrText, " PAGE ")), FieldChar("separate"),
            Run("1"), FieldChar("end"));

        Assert.True(session.ReplaceTextAtSpan(p, 3, 0, "x", side).Success);

        Assert.Equal("Pg x{ PAGE |1}", Flat(session, p));
    }

    // A field's characters can share a run with the text beside it, as generated documents write them, and so can a
    // picture (python-docx's add_picture): the side still puts the insertion beside the field or picture.
    [Theory]
    [InlineData("begin in the text's run", DeletedTextSide.Before, "Pg x{ PAGE |} tail")]
    [InlineData("begin in the text's run", DeletedTextSide.After, "Pg { PAGE |}x tail")]
    [InlineData("end in the text's run", DeletedTextSide.Before, "Pg x{ PAGE |} tail")]
    [InlineData("end in the text's run", DeletedTextSide.After, "Pg { PAGE |}x tail")]
    public void TheSideOfAFieldThatCountsNoText_HoldsWhenItsCharactersShareARunWithText(string shape, DeletedTextSide side, string flat)
    {
        static XElement Text(string text) => new(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text);
        static XElement Mark(string kind) => new(W.fldChar, new XAttribute(W.fldCharType, kind));
        var code = new object[] { new XElement(W.r, new XElement(W.instrText, " PAGE ")), FieldChar("separate") };
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", shape == "begin in the text's run"
            ? new object[] { new XElement(W.r, Text("Pg "), Mark("begin")), code, FieldChar("end"), Run(" tail") }
            : new object[] { Run("Pg "), FieldChar("begin"), code, new XElement(W.r, Mark("end"), Text(" tail")) });

        Assert.True(session.ReplaceTextAtSpan(p, 3, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    // An empty text ending the run shows nothing, so it is not the run's text: with no side asked for, text typed before
    // a whole field sharing the run goes before the field, as when the run ends at the field.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TextTypedBeforeAFieldSharingItsRun_GoesBeforeTheField_PastAnEmptyTextEndingTheRun(bool emptyText)
    {
        static XElement Text(string text) => new(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text);
        static XElement Mark(string kind) => new(W.fldChar, new XAttribute(W.fldCharType, kind));
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", new XElement(W.r, Text("Pg "), Mark("begin"),
            new XElement(W.instrText, " PAGE "), Mark("separate"), Mark("end"), emptyText ? Text("") : null), Run(" tail"));

        Assert.True(session.ReplaceTextAtSpan(p, 3, 0, "x").Success);

        Assert.Equal("Pg x{ PAGE |} tail", Flat(session, p));
    }

    // Word marks where it last broke a page inside a run, and an empty text shows nothing: neither is the run's text. A
    // note reference between the text and the picture shows something, so the side does not pass it: the run is left
    // whole, and text put after a picture that ends the run goes after the run, and text at the start of a run that opens
    // with a picture goes before the run, on either side.
    [Theory]
    [InlineData("after the text", DeletedTextSide.Before, "Lead x▣ tail")]
    [InlineData("after the text", DeletedTextSide.After, "Lead ▣x tail")]
    [InlineData("before the text", DeletedTextSide.Before, "Lead x▣ tail")]
    [InlineData("before the text", DeletedTextSide.After, "Lead ▣x tail")]
    [InlineData("after the text, past a page-break mark", DeletedTextSide.Before, "Lead x▣ tail")]
    [InlineData("after the text, past a page-break mark", DeletedTextSide.After, "Lead ▣x tail")]
    [InlineData("after the text, before an empty text", DeletedTextSide.Before, "Lead x▣ tail")]
    [InlineData("after the text, before an empty text", DeletedTextSide.After, "Lead ▣x tail")]
    [InlineData("after the text, past a note reference", DeletedTextSide.After, "Lead ^fn▣x tail")]
    [InlineData("opening the paragraph, past an empty text", DeletedTextSide.Before, "x▣Lead tail")]
    [InlineData("opening the paragraph, past an empty text", DeletedTextSide.After, "▣xLead tail")]
    [InlineData("opening the paragraph, past a note reference", DeletedTextSide.Before, "x▣^fnLead tail")]
    [InlineData("opening the paragraph, past a note reference", DeletedTextSide.After, "x▣^fnLead tail")]
    public void TheSideOfAPicture_HoldsWhenItSharesARunWithText(string shape, DeletedTextSide side, string flat)
    {
        static XElement Text(string text) => new(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text);
        static XElement Note() => new(W.footnoteReference, new XAttribute(W.id, 1));
        var picture = new XElement(W.drawing);
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", shape switch
        {
            "after the text" => new object[] { new XElement(W.r, Text("Lead "), picture), Run(" tail") },
            "after the text, past a page-break mark" =>
                new object[] { new XElement(W.r, Text("Lead "), new XElement(W.lastRenderedPageBreak), picture), Run(" tail") },
            "after the text, before an empty text" => new object[] { new XElement(W.r, Text("Lead "), picture, Text("")), Run(" tail") },
            "after the text, past a note reference" => new object[] { new XElement(W.r, Text("Lead "), Note(), picture), Run(" tail") },
            "opening the paragraph, past an empty text" => new object[] { new XElement(W.r, Text(""), picture, Text("Lead")), Run(" tail") },
            "opening the paragraph, past a note reference" =>
                new object[] { new XElement(W.r, Text(""), picture, Note(), Text("Lead")), Run(" tail") },
            _ => new object[] { Run("Lead "), new XElement(W.r, picture, Text(" tail")) },
        });
        var offset = shape.StartsWith("opening", StringComparison.Ordinal) ? 0 : 5;

        Assert.True(session.ReplaceTextAtSpan(p, offset, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    // A generated document can write a picture, or a whole field that counts no text, between two texts of one run. The
    // offset is then inside the run; with a side, the run is cut there and the side holds as above.
    [Theory]
    [InlineData(TrackedChangeMode.Accept, false, DeletedTextSide.Before, "Lead x▣ tail")]
    [InlineData(TrackedChangeMode.Accept, false, DeletedTextSide.After, "Lead ▣x tail")]
    [InlineData(TrackedChangeMode.RenderInline, false, DeletedTextSide.Before, "Lead +[x]▣ tail")]
    [InlineData(TrackedChangeMode.RenderInline, false, DeletedTextSide.After, "Lead ▣+[x] tail")]
    [InlineData(TrackedChangeMode.Accept, true, DeletedTextSide.Before, "Lead x{ PAGE |} tail")]
    [InlineData(TrackedChangeMode.Accept, true, DeletedTextSide.After, "Lead { PAGE |}x tail")]
    public void TheSideOfContentTakingNoRoom_HoldsWhenTextSharesItsRunOnBothSides(
        TrackedChangeMode tracking, bool field, DeletedTextSide side, string flat)
    {
        var (session, p) = Open(tracking, "Pat", TextAroundContentTakingNoRoom(field));

        var edit = session.ReplaceTextAtSpan(p, 5, 0, "x", side);

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(flat, Flat(session, p));
    }

    // The cut is made only for a side, or with none at a field's character before any picture, and undone when the
    // insertion is refused, as it is inside a move destination or a simple field's result.
    [Theory]
    [InlineData("no side", EditErrorCode.OffsetOutOfRange)]
    [InlineData("no side, a picture before a field", EditErrorCode.OffsetOutOfRange)]
    [InlineData("move destination", EditErrorCode.UnsupportedInlineBoundary)]
    [InlineData("simple field", EditErrorCode.OffsetOutOfRange)]
    public void Control_InsideARunOfTextAroundAPicture_ARefusedInsertionLeavesTheRunWhole(string shape, EditErrorCode code)
    {
        var run = TextAroundContentTakingNoRoom(field: shape == "no side, a picture before a field");
        if (run.Element(W.fldChar) is { } begin) begin.AddBeforeSelf(new XElement(W.drawing));
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Pre "), shape switch
        {
            "move destination" => new XElement(W.moveTo, Stamp("Alex", 11), run),
            "simple field" => new XElement(W.fldSimple, new XAttribute(W.instr, " QUOTE x "), run),
            _ => run,
        });
        var before = session.Raw.GetXml(p);
        var version = session.Version;

        var edit = shape.StartsWith("no side", StringComparison.Ordinal)
            ? session.ReplaceTextAtSpan(p, 9, 0, "x")
            : session.ReplaceTextAtSpan(p, 9, 0, "x", DeletedTextSide.After);

        Assert.False(edit.Success);
        Assert.Equal(code, edit.Error?.Code);
        Assert.Equal(before, session.Raw.GetXml(p));
        Assert.Equal(version, session.Version);
    }

    private static XElement TextAroundContentTakingNoRoom(bool field)
    {
        static XElement Text(string text) => new(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text);
        static XElement Mark(string kind) => new(W.fldChar, new XAttribute(W.fldCharType, kind));
        object[] middle = field
            ? [Mark("begin"), new XElement(W.instrText, " PAGE "), Mark("separate"), Mark("end")]
            : [new XElement(W.drawing)];
        return new XElement(W.r, Text("Lead "), middle, Text(" tail"));
    }

    // A tracked deletion can hold a field that spans paragraphs, as a deleted table of contents does. Removed text is
    // passed whole, so the field characters in it open or close nothing the side must keep whole.
    [Theory]
    [InlineData(true, DeletedTextSide.After, "Lead -[{|Entry one]x")]
    [InlineData(true, DeletedTextSide.Before, "Lead x-[{|Entry one]")]
    [InlineData(false, DeletedTextSide.Before, "x-[Entry two}] tail")]
    [InlineData(false, DeletedTextSide.After, "-[Entry two}]x tail")]
    public void TheSideOfADeletedFieldThatSpansParagraphs_GoesOnTheRequestedSide(
        bool first, DeletedTextSide side, string flat)
    {
        static XElement DeletedText(string text) =>
            new(W.r, new XElement(W.delText, new XAttribute(XNamespace.Xml + "space", "preserve"), text));
        using var stream = new MemoryStream();
        stream.Write(Build([Run("Lead "), new XElement(W.del, Stamp("Alex", 1), FieldChar("begin"),
            new XElement(W.r, new XElement(W.delInstrText, " TOC ")), FieldChar("separate"), DeletedText("Entry one"))]));
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var xml = document.MainDocumentPart!.GetXDocument();
            xml.Root!.Element(W.body)!.Add(new XElement(W.p,
                new XElement(W.del, Stamp("Alex", 2), DeletedText("Entry two"), FieldChar("end")), Run(" tail")));
            document.MainDocumentPart.PutXDocument(xml);
        }
        using var session = new DocxSession(stream.ToArray(), new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.Accept, RevisionAuthor = "Pat",
        });
        var p = session.FindByText(first ? "Lead" : "tail")!.Anchor.Id;

        var edit = session.ReplaceTextAtSpan(p, first ? 5 : 0, 0, "x", side);

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(flat, Flat(session, p));
    }

    // Accepting a move deletes everything between its source range markers, a picture outside `w:moveFrom` included, so
    // text put beside a picture in a move's source range goes outside the range, as beside the moved text itself.
    [Theory]
    [InlineData("picture after the moved text", DeletedTextSide.After, "Lead «MF[moved]▣»x tail")]
    [InlineData("picture before the moved text", DeletedTextSide.Before, "Lead x«▣MF[moved]» tail")]
    [InlineData("picture after the range", DeletedTextSide.After, "Lead «MF[moved]»▣x tail")]
    // Control: moved text without range markers is no range, and accepting it deletes only itself.
    [InlineData("no range markers", DeletedTextSide.After, "Lead MF[moved]▣x tail")]
    public void TheSideOfAPictureInAMovesSourceRange_KeepsTheInsertionOutsideTheRange(
        string shape, DeletedTextSide side, string flat)
    {
        var moved = new XElement(W.moveFrom, Stamp("Alex", 6),
            new XElement(W.r, new XElement(W.delText, "moved")));
        var start = new XElement(W.moveFromRangeStart, new XAttribute(W.id, 5), new XAttribute(W.name, "move1"));
        var end = new XElement(W.moveFromRangeEnd, new XAttribute(W.id, 5));
        object[] range = shape switch
        {
            "picture after the moved text" => [start, moved, Picture(), end],
            "picture before the moved text" => [start, Picture(), moved, end],
            "no range markers" => [moved, Picture()],
            _ => [start, moved, end, Picture()],
        };
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", [Run("Lead "), .. range, Run(" tail")]);

        Assert.True(session.ReplaceTextAtSpan(p, 5, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    // A move's source range can begin in one paragraph and end in the next, with a picture outside `w:moveFrom` beside the
    // marker in this one: the range is open there though no marker of it is behind the picture in its paragraph.
    [Theory]
    [InlineData("ends here", DeletedTextSide.After, "▣»x due")]
    [InlineData("begins here", DeletedTextSide.Before, "Fee x«▣")]
    [InlineData("ends here", DeletedTextSide.Before, null)]
    [InlineData("begins here", DeletedTextSide.After, null)]
    public void TheSideOfAPictureInAMoveSourceRangeOfTwoParagraphs_StaysOutsideTheRange(
        string shape, DeletedTextSide side, string? flat)
    {
        var start = new XElement(W.moveFromRangeStart, Stamp("Alex", 10), new XAttribute(W.name, "move1"));
        var moved = new XElement(W.moveFrom, Stamp("Alex", 11), new XElement(W.r, new XElement(W.delText, "amount")));
        var end = new XElement(W.moveFromRangeEnd, new XAttribute(W.id, 10));
        var (first, second) = shape == "ends here"
            ? (new object[] { Run("Fee "), start, moved }, new object[] { Picture(), end, Run(" due") })
            : (new object[] { Run("Fee "), start, Picture() }, new object[] { moved, end, Run(" due") });
        using var stream = new MemoryStream();
        stream.Write(Build(first));
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var xml = document.MainDocumentPart!.GetXDocument();
            xml.Root!.Element(W.body)!.Add(new XElement(W.p, second));
            document.MainDocumentPart.PutXDocument(xml);
        }
        using var session = new DocxSession(stream.ToArray(), new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.Accept, RevisionAuthor = "Pat",
        });
        var p = session.FindByText(shape == "ends here" ? "due" : "Fee")!.Anchor.Id;
        var before = session.Raw.GetXml(p);

        var edit = session.ReplaceTextAtSpan(p, shape == "ends here" ? 0 : 4, 0, "x", side);

        if (flat is null)
        {
            Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, edit.Error?.Code);
            Assert.Equal(before, session.Raw.GetXml(p));
        }
        else
        {
            Assert.True(edit.Success, edit.Error?.Message);
            Assert.Equal(flat, Flat(session, p));
        }
    }

    // A link ends at its last content, so text put after a picture ending a link goes after the link, as text typed at the
    // end of the link's text does; text put before a picture starting a link goes before it. Text put between a link's text
    // and its picture stays in the link.
    [Theory]
    [InlineData("text and picture in one run", 5, DeletedTextSide.After, "L[Lead ▣]x tail")]
    [InlineData("text and picture in one run", 5, DeletedTextSide.Before, "L[Lead x▣] tail")]
    [InlineData("text and picture in two runs", 5, DeletedTextSide.After, "L[Lead ▣]x tail")]
    [InlineData("text and picture in two runs", 5, DeletedTextSide.Before, "L[Lead x▣] tail")]
    [InlineData("picture before the text", 0, DeletedTextSide.Before, "xL[▣Lead] tail")]
    [InlineData("picture before the text", 0, DeletedTextSide.After, "L[▣xLead] tail")]
    public void AtALinksEdge_TheSideOfAPicture_KeepsTheInsertionOutsideTheLink(
        string shape, int offset, DeletedTextSide side, string flat)
    {
        static XElement Text(string text) => new(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text);
        var link = new XElement(W.hyperlink, new XAttribute(W.anchor, "fees"), shape switch
        {
            "text and picture in one run" => new object[] { new XElement(W.r, Text("Lead "), new XElement(W.drawing)) },
            "text and picture in two runs" => new object[] { Run("Lead "), Picture() },
            _ => new object[] { Picture(), Run("Lead") },
        });
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", link, Run(" tail"));

        Assert.True(session.ReplaceTextAtSpan(p, offset, 0, "x", side).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    // Only removed text, pictures and fields that count no text are passed: a note or comment reference shows its mark, and
    // a move destination's range marker bounds the moved text, so the insertion stops beside them, as it did before.
    [Theory]
    [InlineData("footnote reference", "Lead -[old]x^fn tail")]
    [InlineData("comment reference", "Lead -[old]x^cm tail")]
    [InlineData("move destination", "Lead -[old]x⟨MT[moved]⟩ tail")]
    public void AfterRemovedText_AnInsertionStopsAtContentThatShowsSomething(string shape, string flat)
    {
        object[] next = shape switch
        {
            "footnote reference" => new object[] { new XElement(W.r, new XElement(W.footnoteReference, new XAttribute(W.id, 1))) },
            "comment reference" => new object[] { new XElement(W.r, new XElement(W.commentReference, new XAttribute(W.id, 1))) },
            _ => new object[]
            {
                new XElement(W.moveToRangeStart, Stamp("Alex", 10), new XAttribute(W.name, "move1")),
                new XElement(W.moveTo, Stamp("Alex", 11), Run("moved")),
                new XElement(W.moveToRangeEnd, new XAttribute(W.id, 10)),
            },
        };
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", [Run("Lead "), Del("A", 1, "old"), .. next, Run(" tail")]);

        Assert.True(session.ReplaceTextAtSpan(p, 5, 0, "x", DeletedTextSide.After).Success);

        Assert.Equal(flat, Flat(session, p));
    }

    // ─── Untracked whole-paragraph replacement keeps pending removed text (issue #1292) ───

    [Fact]
    public void Untracked_ReplaceTextOfAParagraphWhoseOnlyTextIsDeleted_KeepsTheDeletion()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Del("Reviewer", 1, "Gone clause"));

        var edit = session.ReplaceText(p, "New text");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal("del:Reviewer[\"Gone clause\"] \"New text\"", Shape(session, p));
        Assert.Equal(new[] { "delete:Reviewer:Gone clause" }, Revisions(session));
        Assert.Equal("New text", Accepted(session));
        Assert.Equal("Gone clauseNew text", Rejected(session));
    }

    [Fact]
    public void Untracked_ReplaceText_PutsAMidParagraphDeletionAfterTheNewTextRatherThanInsideIt()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Keep "), Del("Reviewer", 1, "gone "), Run("rest"));

        Assert.True(session.ReplaceText(p, "New words").Success);

        Assert.Equal("\"New words\" del:Reviewer[\"gone \"]", Shape(session, p));
    }

    [Fact]
    public void Untracked_ReplaceText_KeepsAMoveSourceWithItsRange()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            new XElement(W.moveFromRangeStart, new XAttribute(W.id, 5), new XAttribute(W.name, "move1")),
            new XElement(W.moveFrom, Stamp("Reviewer", 6),
                new XElement(W.r, new XElement(W.delText, new XAttribute(XNamespace.Xml + "space", "preserve"), "Moved"))),
            new XElement(W.moveFromRangeEnd, new XAttribute(W.id, 5)));

        Assert.True(session.ReplaceText(p, "New text").Success);

        Assert.Equal("moveFromRangeStart[] moveFrom:Reviewer[\"Moved\"] moveFromRangeEnd[] \"New text\"", Shape(session, p));
    }

    [Fact]
    public void Control_UntrackedReplaceText_StillReplacesLiveTextAndInsertions()
    {
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", Run("Old "), Ins("Alex", 1, Run("words")));

        Assert.True(session.ReplaceText(p, "New text").Success);

        Assert.Equal("\"New text\"", Shape(session, p));
        Assert.Empty(Revisions(session));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Untracked_ReplaceText_KeepsBookmarksInsideAPreservedDeletion(bool hasLivePrefix)
    {
        var deletion = new XElement(W.del, Stamp("Reviewer", 1), Bookmark(W.bookmarkStart),
            new XElement(W.r, new XElement(W.delText, "Gone clause")), Bookmark(W.bookmarkEnd));
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat",
            hasLivePrefix ? Run("Keep ") : null!, deletion);
        var before = new XElement(XElement.Parse(session.Raw.GetXml(p)).Element(W.del)!);

        var edit = session.ReplaceText(p, "New text");

        Assert.True(edit.Success, edit.Error?.Message);
        var paragraph = XElement.Parse(session.Raw.GetXml(p));
        Assert.True(XNode.DeepEquals(before, paragraph.Element(W.del)), paragraph.ToString());
        Assert.Empty(paragraph.Elements(W.bookmarkStart));
        Assert.Empty(paragraph.Elements(W.bookmarkEnd));
        Assert.Equal("New text", Accepted(session));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Untracked_ReplaceText_KeepsABookmarkSpanningPreservedRemovedAndLiveText(bool startInsideDeletion)
    {
        var start = Bookmark(W.bookmarkStart);
        var end = Bookmark(W.bookmarkEnd);
        var deletion = new XElement(W.del, Stamp("Reviewer", 1), startInsideDeletion ? start : null,
            new XElement(W.r, new XElement(W.delText, "Gone clause")), startInsideDeletion ? null : end);
        var (session, p) = Open(TrackedChangeMode.Accept, "Pat", startInsideDeletion ? null! : start,
            Run("Keep "), deletion, Run("rest"), startInsideDeletion ? end : null!);

        var edit = session.ReplaceText(p, "New replacement words");

        Assert.True(edit.Success, edit.Error?.Message);
        var paragraph = XElement.Parse(session.Raw.GetXml(p));
        var savedStart = paragraph.Descendants(W.bookmarkStart).Single();
        var savedEnd = paragraph.Descendants(W.bookmarkEnd).Single();
        Assert.True(XNode.DocumentOrderComparer.Compare(savedStart, savedEnd) < 0, paragraph.ToString());
        Assert.Equal(startInsideDeletion, savedStart.Parent?.Name == W.del);
        Assert.Equal(!startInsideDeletion, savedEnd.Parent?.Name == W.del);
    }

    [Theory]
    [InlineData("hyperlink")]
    [InlineData("content control")]
    [InlineData("simple field")]
    public void Untracked_ReplaceText_KeepsADeletionInsideAnOtherwiseEmptyContainer(string kind)
    {
        var deletion = Del("Reviewer", 1, "Gone clause");
        var container = kind switch
        {
            "hyperlink" => new XElement(W.hyperlink, new XAttribute(W.anchor, "fees"), deletion),
            "content control" => new XElement(W.sdt, new XElement(W.sdtPr), new XElement(W.sdtContent, deletion)),
            _ => new XElement(W.fldSimple, new XAttribute(W.instr, " DOCPROPERTY Title "), deletion),
        };
        var bytes = Build(container);
        using (var input = WordprocessingDocument.Open(new MemoryStream(bytes), false))
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(input));
        using var session = new DocxSession(bytes, new DocxSessionSettings { TrackedChanges = TrackedChangeMode.Accept });
        var p = session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
        var before = XElement.Parse(session.Raw.GetXml(p)).Descendants(W.del).Single().ToString();

        var edit = session.ReplaceText(p, "New text");

        Assert.True(edit.Success, edit.Error?.Message);
        Assert.Equal(before, XElement.Parse(session.Raw.GetXml(p)).Descendants(W.del).Single().ToString());
        Assert.Equal(new[] { "delete:Reviewer:Gone clause" }, Revisions(session));
        Assert.Equal("New text", Accepted(session));
        Assert.Equal("Gone clauseNew text", Rejected(session));
    }

    // ─── Helpers ─────────────────────────────────────────────────────────

    internal static XElement Run(string text, bool bold = false) => new(W.r,
        bold ? new XElement(W.rPr, new XElement(W.b)) : null,
        new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), text));

    internal static object[] Stamp(string author, int id) => new object[]
    {
        new XAttribute(W.id, id), new XAttribute(W.author, author), new XAttribute(W.date, Date),
    };

    private static XElement Ins(string author, int id, params object[] content) =>
        new(W.ins, Stamp(author, id), content);

    internal static XElement Del(string author, int id, string text) => new(W.del, Stamp(author, id),
        new XElement(W.r, new XElement(W.delText, new XAttribute(XNamespace.Xml + "space", "preserve"), text)));

    private static XElement FieldChar(string type) =>
        new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, type)));

    private static XElement Bookmark(XName marker) => marker == W.bookmarkStart
        ? new XElement(marker, new XAttribute(W.id, 10), new XAttribute(W.name, "_Toc1"))
        : new XElement(marker, new XAttribute(W.id, 10));

    private static (DocxSession Session, string Anchor) Open(
        TrackedChangeMode tracking, string author, params object[] paragraphContent)
    {
        var session = new DocxSession(Build(paragraphContent), new DocxSessionSettings
        {
            TrackedChanges = tracking,
            RevisionAuthor = author,
        });
        return (session, session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id);
    }

    /// <summary>A document whose body is one paragraph holding <paramref name="paragraphContent"/>.</summary>
    internal static byte[] Build(params object[] paragraphContent)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(new XDocument(new XElement(W.styles)));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(new XDocument(new XElement(W.settings)));
            main.PutXDocument(new XDocument(new XElement(W.document,
                new XAttribute(XNamespace.Xmlns + "w", W.w),
                new XElement(W.body, new XElement(W.p, paragraphContent)))));
        }
        return stream.ToArray();
    }

    /// <summary>The paragraph's content as runs and revision envelopes, ignoring properties,
    /// ids and dates: <c>"Fee " ins:Alex["amo"]</c>.</summary>
    private static string Shape(DocxSession session, string anchor) =>
        Shape(XElement.Parse(session.Raw.GetXml(anchor)));

    private static string Shape(XElement container) => string.Join(" ", container.Elements()
        .Where(e => e.Name != W.pPr && e.Name != W.rPr)
        .Select(e => e.Name == W.r
            ? "\"" + string.Concat(e.Elements().Select(t => t.Name == W.t || t.Name == W.delText ? t.Value
                : t.Name == W.tab ? "⇥" : t.Name == W.br ? "↵" : "")) + "\""
            : $"{e.Name.LocalName}{(e.Attribute(W.author) is { } a ? ":" + a.Value : "")}[{Shape(e)}]"));

    /// <summary>The paragraph in document order: its text, a field (complex or simple) as <c>{code|result}</c>, a picture
    /// as <c>▣</c>, a hyperlink as <c>L[…]</c>, tracked insertions and deletions as <c>+[…]</c> and <c>-[…]</c>, and a
    /// move's source as <c>MF[…]</c> in its range's <c>«…»</c>.</summary>
    private static string Flat(DocxSession session, string anchor) => Flat(XElement.Parse(session.Raw.GetXml(anchor)));

    private static string Flat(XElement container) => string.Concat(container.Elements().Select(e =>
        e.Name == W.ins ? "+[" + Flat(e) + "]"
        : e.Name == W.del ? "-[" + Flat(e) + "]"
        : e.Name == W.moveTo ? "MT[" + Flat(e) + "]"
        : e.Name == W.hyperlink ? "L[" + Flat(e) + "]"
        : e.Name == W.fldSimple ? "{" + (string?)e.Attribute(W.instr) + "|" + Flat(e) + "}"
        : e.Name == W.moveFrom ? "MF[" + Flat(e) + "]"
        : e.Name == W.moveFromRangeStart ? "«" : e.Name == W.moveFromRangeEnd ? "»"
        : e.Name == W.moveToRangeStart ? "⟨" : e.Name == W.moveToRangeEnd ? "⟩"
        : e.Name == W.r ? string.Concat(e.Elements().Select(c =>
            c.Name == W.t || c.Name == W.delText || c.Name == W.instrText ? c.Value
            : c.Name == W.drawing ? "▣"
            : c.Name == W.footnoteReference ? "^fn" : c.Name == W.commentReference ? "^cm"
            : c.Name == W.fldChar ? (string?)c.Attribute(W.fldCharType) switch { "begin" => "{", "separate" => "|", _ => "}" }
            : ""))
        : e.Name == W.pPr ? "" : Flat(e)));

    private static string[] Revisions(DocxSession session) =>
        session.ListRevisions().Select(r => $"{r.Type}:{r.Author}:{r.Text}").ToArray();

    private static string Accepted(DocxSession session) => ParagraphText(
        RevisionProcessor.AcceptRevisions(new WmlDocument("a.docx", session.Save())).DocumentByteArray);

    private static string Rejected(DocxSession session) => ParagraphText(
        RevisionProcessor.RejectRevisions(new WmlDocument("r.docx", session.Save())).DocumentByteArray);

    private static string ParagraphText(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        return string.Concat(document.MainDocumentPart!.GetXDocument().Descendants(W.t).Select(t => t.Value));
    }
}
