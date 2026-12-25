// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq;
using System.Xml.Linq;

namespace Docxodus.Internal;

/// <summary>
/// The space between a table's cells (<c>w:tblCellSpacing</c>). Cells with space between them share no border:
/// the table's outer borders frame the whole table, and each cell is boxed on all four sides inside it.
/// </summary>
internal static class TableCellSpacing
{
    /// <summary>
    /// The space, in twips, on each side of every cell of <paramref name="table"/>; 0 when its cells touch. Two
    /// cells are twice this apart, and so are the outer cells and the table's edge. A row can state its own value;
    /// the first row's counts for the table, as HTML has one value for a table.
    /// </summary>
    internal static decimal Of(XElement table)
    {
        var row = WordprocessingMLUtil.TableRows(table).FirstOrDefault();
        var spacing = row?.Element(W.trPr)?.Element(W.tblCellSpacing)
            ?? row?.Element(W.tblPrEx)?.Element(W.tblCellSpacing)
            ?? (table.Element(PtOpenXml.pt + "tblPr") ?? table.Element(W.tblPr))?.Element(W.tblCellSpacing);
        return (string?)spacing?.Attribute(W.type) is null or "dxa"
            && WordprocessingMLUtil.TryAttributeToTwips(spacing?.Attribute(W._w)) is > 0 and var twips ? twips : 0;
    }

    /// <summary>
    /// The space between two cells that have <paramref name="twips"/> each, as the whole pixels CSS gets, and the points
    /// left over. The export's Chromium drops a fraction of <c>border-spacing</c>, which would lift every row.
    /// </summary>
    internal static (int Pixels, decimal RestInPoints) Between(decimal twips)
    {
        const int twipsPerPixel = 15;
        var pixels = (int)(twips * 2 / twipsPerPixel);
        return (pixels, (twips * 2 - pixels * twipsPerPixel) / 20m);
    }
}
