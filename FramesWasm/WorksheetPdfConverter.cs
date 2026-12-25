using OfficeOpenXml;
using OfficeOpenXml.Style;
using PdfSharp;
using PdfSharp.Drawing;
using PdfSharp.Fonts;
using PdfSharp.Pdf;

namespace FramesWasm;

/// <summary>
/// Draws a worksheet onto A4 PDF pages, keeping its column widths, row heights, merged cells,
/// font sizes, alignment and borders, so that the PDF matches the Excel bill.
/// </summary>
public static class WorksheetPdfConverter
{
    private const double SideMargin = 50, TopMargin = 54;
    private const double CellPadding = 2;
    private const double PointsPerPixel = 0.75;

    /// <param name="ws">The worksheet to convert. Its formulas are calculated first.</param>
    /// <param name="regularFont">TrueType font used for normal text.</param>
    /// <param name="boldFont">TrueType font used for bold text.</param>
    public static byte[] Convert(ExcelWorksheet ws, byte[] regularFont, byte[] boldFont)
    {
        BillFontResolver.Register(regularFont, boldFont);
        ws.Workbook.Calculate();

        var areas = GetAreas(ws);

        using var document = new PdfDocument();
        document.Info.Title = ws.Cells[1, 1].Text;

        if (areas.Count == 0)
        {
            document.AddPage().Size = PageSize.A4;
            return Save(document);
        }

        var firstCol = areas.Min(x => x.FromCol);
        var lastCol = areas.Max(x => x.ToCol);
        var colX = new double[lastCol + 2];
        for (var col = firstCol; col <= lastCol; col++)
            colX[col + 1] = colX[col] + GetColumnWidth(ws, col);

        var a4 = PageSizeConverter.ToSize(PageSize.A4);
        var scale = Math.Min(1, (a4.Width - 2 * SideMargin) / colX[lastCol + 1]);
        var left = (a4.Width - colX[lastCol + 1] * scale) / 2;

        foreach (var (firstRow, lastRow) in GetPages(ws, areas, (a4.Height - 2 * TopMargin) / scale))
        {
            var page = document.AddPage();
            page.Size = PageSize.A4;
            using var gfx = XGraphics.FromPdfPage(page);
            gfx.TranslateTransform(left, TopMargin);
            gfx.ScaleTransform(scale);

            var rowY = new double[lastRow - firstRow + 2];
            for (var row = firstRow; row <= lastRow; row++)
                rowY[row - firstRow + 1] = rowY[row - firstRow] + ws.Row(row).Height;

            foreach (var area in areas.Where(x => x.FromRow >= firstRow && x.ToRow <= lastRow))
            {
                var topLeft = new XPoint(colX[area.FromCol], rowY[area.FromRow - firstRow]);
                var bottomRight = new XPoint(colX[area.ToCol + 1], rowY[area.ToRow - firstRow + 1]);
                DrawArea(gfx, ws, area, new XRect(topLeft, bottomRight));
            }
        }

        return Save(document);
    }

    private static byte[] Save(PdfDocument document)
    {
        using var output = new MemoryStream();
        document.Save(output, false);
        return output.ToArray();
    }

    /// <summary>Every visible cell; a merged range counts as a single area.</summary>
    private static List<Area> GetAreas(ExcelWorksheet ws)
    {
        List<Area> areas = [];
        if (ws.Dimension is null)
            return areas;

        for (var row = 1; row <= ws.Dimension.End.Row; row++)
        {
            for (var col = 1; col <= ws.Dimension.End.Column; col++)
            {
                var area = new Area(row, col, row, col);
                if (ws.MergedCells[row, col] is { } address)
                {
                    var merged = new ExcelAddress(address);
                    if (merged.Start.Row != row || merged.Start.Column != col)
                        continue;
                    area = new Area(row, col, merged.End.Row, merged.End.Column);
                }

                var start = ws.Cells[row, col];
                var startBorder = start.Style.Border;
                var endBorder = ws.Cells[area.ToRow, area.ToCol].Style.Border;
                if (!string.IsNullOrEmpty(start.Text)
                    || startBorder.Top.Style != ExcelBorderStyle.None
                    || startBorder.Left.Style != ExcelBorderStyle.None
                    || endBorder.Right.Style != ExcelBorderStyle.None
                    || endBorder.Bottom.Style != ExcelBorderStyle.None)
                    areas.Add(area);
            }
        }

        return areas;
    }

    /// <summary>
    /// Splits the rows into pages, breaking at an empty row where possible so that an item's
    /// table is not cut in half.
    /// </summary>
    private static IEnumerable<(int FirstRow, int LastRow)> GetPages(
        ExcelWorksheet ws, List<Area> areas, double pageHeight)
    {
        var usedRows = areas.SelectMany(x => Enumerable.Range(x.FromRow, x.ToRow - x.FromRow + 1)).ToHashSet();
        var endRow = usedRows.Max();
        var first = 1;

        while (first <= endRow)
        {
            var last = first;
            var height = ws.Row(first).Height;
            while (last < endRow && height + ws.Row(last + 1).Height <= pageHeight)
                height += ws.Row(++last).Height;

            if (last < endRow && usedRows.Contains(last + 1))
            {
                var emptyRow = last;
                while (emptyRow > first && usedRows.Contains(emptyRow))
                    emptyRow--;
                if (emptyRow > first)
                    last = emptyRow;
            }

            yield return (first, last);

            first = last + 1;
            while (first <= endRow && !usedRows.Contains(first))
                first++;
        }
    }

    private static void DrawArea(XGraphics gfx, ExcelWorksheet ws, Area area, XRect rect)
    {
        var cell = ws.Cells[area.FromRow, area.FromCol];

        if (!string.IsNullOrEmpty(cell.Text))
            DrawText(gfx, cell, rect);

        var start = cell.Style.Border;
        var end = ws.Cells[area.ToRow, area.ToCol].Style.Border;
        DrawLine(gfx, start.Top.Style, rect.TopLeft, rect.TopRight);
        DrawLine(gfx, start.Left.Style, rect.TopLeft, rect.BottomLeft);
        DrawLine(gfx, end.Right.Style, rect.TopRight, rect.BottomRight);
        DrawLine(gfx, end.Bottom.Style, rect.BottomLeft, rect.BottomRight);
    }

    private static void DrawText(XGraphics gfx, ExcelRange cell, XRect rect)
    {
        var style = cell.Style.Font.Bold ? XFontStyleEx.Bold : XFontStyleEx.Regular;
        var font = new XFont(BillFontResolver.Family, cell.Style.Font.Size, style);

        // Shrink text that is too wide, so that amounts are never cut off.
        var available = rect.Width - 2 * CellPadding;
        var width = gfx.MeasureString(cell.Text, font).Width;
        if (width > available)
            font = new XFont(BillFontResolver.Family, font.Size * available / width, style);

        var format = new XStringFormat
        {
            LineAlignment = XLineAlignment.Center,
            Alignment = cell.Style.HorizontalAlignment switch
            {
                ExcelHorizontalAlignment.Center => XStringAlignment.Center,
                ExcelHorizontalAlignment.Right => XStringAlignment.Far,
                ExcelHorizontalAlignment.General when cell.Value is not string => XStringAlignment.Far,
                _ => XStringAlignment.Near
            }
        };

        var textRect = new XRect(rect.X + CellPadding, rect.Y, available, rect.Height);
        gfx.DrawString(cell.Text, font, XBrushes.Black, textRect, format);
    }

    private static void DrawLine(XGraphics gfx, ExcelBorderStyle style, XPoint from, XPoint to)
    {
        if (style is ExcelBorderStyle.None)
            return;

        var width = style switch
        {
            ExcelBorderStyle.Thick => 2.25,
            ExcelBorderStyle.Medium => 1.5,
            _ => 0.75
        };
        gfx.DrawLine(new XPen(XColors.Black, width) { LineCap = XLineCap.Square }, from, to);
    }

    /// <summary>Excel stores widths in characters, each 7 pixels wide for the default font.</summary>
    private static double GetColumnWidth(ExcelWorksheet ws, int col)
        => ws.Column(col).Width * 7 * PointsPerPixel;

    private sealed record Area(int FromRow, int FromCol, int ToRow, int ToCol);

    /// <summary>PDFsharp cannot read system fonts in the browser, so it is given the font files.</summary>
    private sealed class BillFontResolver(byte[] regular, byte[] bold) : IFontResolver
    {
        public const string Family = "Bill";
        private const string RegularFace = "Bill#Regular", BoldFace = "Bill#Bold";

        public static void Register(byte[] regular, byte[] bold)
        {
            if (GlobalFontSettings.FontResolver is null)
                GlobalFontSettings.FontResolver = new BillFontResolver(regular, bold);
        }

        public FontResolverInfo ResolveTypeface(string familyName, bool isBold, bool isItalic)
            => new(isBold ? BoldFace : RegularFace);

        public byte[] GetFont(string faceName) => faceName == BoldFace ? bold : regular;
    }
}
