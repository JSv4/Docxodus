// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Ir;
using Docxodus.Ir.Diff;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Work that must grow with the document and once grew with its square. Each test measures the memory one
/// thread allocates, which is the same on every machine, for a document and for one several times longer.
/// </summary>
public class LargeDocumentScalingTests
{
    private const string W = "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'";

    [Fact]
    public void ReadingTheCodesOfNestedFields_BuildsEachCodeOnce()
    {
        long Cost(int depth)
        {
            const string open = "<w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText>IF 1 = </w:instrText></w:r>",
                close = "<w:r><w:fldChar w:fldCharType='end'/></w:r>";
            using var stream = new MemoryStream(Docx(
                $"<w:p>{string.Concat(Enumerable.Repeat(open, depth))}{string.Concat(Enumerable.Repeat(close, depth))}</w:p>").DocumentByteArray);
            using var document = WordprocessingDocument.Open(stream, false);
            FieldRetriever.AnnotateWithFieldInfo(document.MainDocumentPart!);
            var root = document.MainDocumentPart!.GetXDocument().Root!;
            return Allocated(() =>
            {
                for (int id = 1; id <= depth; id++)
                    FieldRetriever.InstrText(root, id);
            });
        }
        // A code holds the codes nested in it, so four times the fields make sixteen times the text to build.
        // Building every nested code again for each field around it made it 56 times.
        Assert.InRange(Cost(100), 0, 20 * Cost(25));
    }

    [Fact]
    public void ComparingALongRunOfRemovedBlankParagraphs_GrowsWithTheRun()
    {
        long Cost(int blanks)
        {
            var left = IrReader.Read(Docx(string.Concat(Enumerable.Repeat("<w:p/>", blanks))), DocxDiff.ReadOpts);
            var right = IrReader.Read(Docx("<w:p/>"), DocxDiff.ReadOpts);
            var settings = DocxCompare.ApplyFrontDoorRevisionPolicy(null).ToIrDiffSettings();
            return Allocated(() => IrEditScriptBuilder.Build(left, right, settings));
        }
        Cost(10); // so that neither measurement pays for what the first call sets up

        // Four times the run once cost 11 times as much: each paragraph of it collected the rest of the run.
        Assert.InRange(Cost(1000), 0, 5 * Cost(250));
    }

    private static long Allocated(Action action)
    {
        long before = GC.GetAllocatedBytesForCurrentThread();
        action();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    private static WmlDocument Docx(string body)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Write(main, $"<w:document {W}><w:body>{body}</w:body></w:document>");
            Write(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {W}/>");
            Write(main.AddNewPart<DocumentSettingsPart>(), $"<w:settings {W}/>");
        }
        return new WmlDocument("d.docx", stream.ToArray());

        static void Write(OpenXmlPart part, string xml)
        {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(xml);
        }
    }
}
