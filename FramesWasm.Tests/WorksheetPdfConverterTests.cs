using System.Globalization;
using FramesWasm.Pages;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace FramesWasm.Tests;

public sealed class WorksheetPdfConverterTests : IDisposable
{
    private readonly CultureInfo _originalCulture = CultureInfo.CurrentCulture;

    static WorksheetPdfConverterTests()
        => ExcelPackage.License.SetNonCommercialPersonal("FramesWasm.Tests");

    public WorksheetPdfConverterTests() => CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

    public void Dispose() => CultureInfo.CurrentCulture = _originalCulture;

    [Theory]
    [InlineData(2025, 2, 2)]
    [InlineData(2024, 2, 3)]
    [InlineData(2025, 4, 5)]
    [InlineData(2025, 1, 8)]
    public void Convert_ContainsAllTextFromWorksheet(int year, int month, int itemCount)
    {
        using var package = GenerateBill(year, month, itemCount);
        var ws = package.Workbook.Worksheets[0];

        using var pdf = PdfDocument.Open(Convert(ws));

        Assert.Equal(WorksheetWords(ws).Order(), PdfWords(pdf).Order());
    }

    [Fact]
    public void Convert_StartsNewPageAtTheTopOfAnItem()
    {
        using var package = GenerateBill(2025, 1, 4);

        using var pdf = PdfDocument.Open(Convert(package.Workbook.Worksheets[0]));

        var firstWords = pdf.GetPage(2).GetWords().OrderByDescending(x => x.BoundingBox.Bottom).Take(2);
        Assert.Equal(["Item3", "Item4"], firstWords.Select(x => x.Text).Order());
    }

    [Fact]
    public void Convert_NeverSplitsAnItemAcrossPages()
    {
        using var package = GenerateBill(2025, 1, 8);

        using var pdf = PdfDocument.Open(Convert(package.Workbook.Worksheets[0]));

        // Item names are bold only in the heading of their table, which ends with the rate.
        var pages = pdf.GetPages().Select(x => x.GetWords().ToList()).ToList();
        Assert.True(pages.Count > 2);
        Assert.Equal(8, pages.Sum(CountHeadings));
        Assert.All(pages, x => Assert.Equal(CountHeadings(x), x.Count(w => w.Text == "Rate")));

        static int CountHeadings(List<Word> words) => words.Count(x => x.Text.StartsWith("Item") && IsBold(x));
    }

    [Fact]
    public void Convert_TableLongerThanAPage_ContinuesOnNextPage()
    {
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Bill");
        for (var row = 1; row <= 120; row++)
            ws.Cells[row, 1].Value = row;

        using var pdf = PdfDocument.Open(Convert(ws));

        Assert.True(pdf.NumberOfPages > 1);
        Assert.Equal(Enumerable.Range(1, 120).Select(x => x.ToString()), PdfWords(pdf));
    }

    [Fact]
    public void Convert_PagesAreA4WithContentInsideTheMargins()
    {
        using var package = GenerateBill(2025, 1, 8);

        using var pdf = PdfDocument.Open(Convert(package.Workbook.Worksheets[0]));

        Assert.All(pdf.GetPages(), page =>
        {
            Assert.Equal(595, page.Width, 1.0);
            Assert.Equal(842, page.Height, 1.0);
            Assert.All(page.Letters, x =>
            {
                Assert.InRange(x.BoundingBox.Left, 49, page.Width - 49);
                Assert.InRange(x.BoundingBox.Bottom, 53, page.Height - 53);
            });
        });
    }

    [Fact]
    public void Convert_WideWorksheet_IsScaledToFitThePage()
    {
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Bill");
        for (var col = 1; col <= 30; col++)
            ws.Cells[1, col].Value = col;

        using var pdf = PdfDocument.Open(Convert(ws));

        var page = pdf.GetPage(1);
        Assert.Equal(30, page.GetWords().Count());
        Assert.All(page.Letters, x => Assert.InRange(x.BoundingBox.Right, 0, page.Width));
    }

    [Fact]
    public void Convert_KeepsBoldTextAndColumnPositions()
    {
        using var package = GenerateBill(2025, 1, 2);

        using var pdf = PdfDocument.Open(Convert(package.Workbook.Worksheets[0]));

        var words = pdf.GetPage(1).GetWords().ToList();
        var title = words.Single(x => x.Text == "January");
        var left = words.First(x => x.Text == "Item1");
        var right = words.First(x => x.Text == "Item2");
        var dates = words.Where(x => x.Text == "01-Jan-2025").ToList();

        Assert.True(IsBold(title) && IsBold(left) && IsBold(right));
        Assert.Equal(2, dates.Count);
        Assert.All(dates, x => Assert.False(IsBold(x)));
        Assert.Equal(22, title.Letters[0].PointSize, 0.5);
        Assert.Equal(11, dates[0].Letters[0].PointSize, 0.5);

        // Title above the headings, headings side by side, dates below them.
        Assert.True(title.BoundingBox.Bottom > left.BoundingBox.Top);
        Assert.Equal(left.BoundingBox.Bottom, right.BoundingBox.Bottom, 0.5);
        Assert.True(left.BoundingBox.Right < right.BoundingBox.Left);
        Assert.All(dates, x => Assert.True(x.BoundingBox.Top < left.BoundingBox.Bottom));
    }

    [Theory]
    [InlineData(ExcelHorizontalAlignment.Left, "text", 0)]
    [InlineData(ExcelHorizontalAlignment.Center, "text", 0.5)]
    [InlineData(ExcelHorizontalAlignment.Right, "text", 1)]
    [InlineData(ExcelHorizontalAlignment.General, "text", 0)]
    [InlineData(ExcelHorizontalAlignment.General, 123, 1)]
    public void Convert_AlignsTextLikeExcel(ExcelHorizontalAlignment alignment, object value, double position)
    {
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Bill");
        ws.Column(1).Width = 40;
        ws.Cells[1, 1].Value = value;
        ws.Cells[1, 1].Style.HorizontalAlignment = alignment;

        using var pdf = PdfDocument.Open(Convert(ws));

        // The single 210pt wide column is centred on the page.
        var page = pdf.GetPage(1);
        var box = page.GetWords().Single().BoundingBox;
        var free = 210 - box.Width;
        Assert.Equal(position, (box.Left - (page.Width - 210) / 2) / free, 0.05);
    }

    [Theory]
    [InlineData(ExcelBorderStyle.Thin, 0.75)]
    [InlineData(ExcelBorderStyle.Medium, 1.5)]
    [InlineData(ExcelBorderStyle.Thick, 2.25)]
    public void Convert_MergedCells_DrawsOnlyTheOuterBorder(ExcelBorderStyle style, double width)
    {
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Bill");
        var cells = ws.Cells["A1:B2"];
        cells.Merge = true;
        cells.Style.Border.Top.Style = style;
        cells.Style.Border.Left.Style = style;
        cells.Style.Border.Right.Style = style;
        cells.Style.Border.Bottom.Style = style;

        using var pdf = PdfDocument.Open(Convert(ws));

        var lines = pdf.GetPage(1).Paths.Where(x => x.IsStroked).ToList();
        Assert.Equal(4, lines.Count);
        Assert.All(lines, x => Assert.Equal(width, x.LineWidth, 0.01));
    }

    [Fact]
    public void Convert_KeepsLongTextInsideThePage()
    {
        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Bill");
        ws.Cells[1, 1].Value = new string('W', 200);

        using var pdf = PdfDocument.Open(Convert(ws));

        var page = pdf.GetPage(1);
        Assert.Equal(200, page.Letters.Count);
        Assert.All(page.Letters, x => Assert.InRange(x.BoundingBox.Right, 0, page.Width));
    }

    [Fact]
    public void Convert_EmptyWorksheet_ReturnsBlankPage()
    {
        using var package = new ExcelPackage();

        using var pdf = PdfDocument.Open(Convert(package.Workbook.Worksheets.Add("Bill")));

        Assert.Equal(1, pdf.NumberOfPages);
    }

    private static byte[] Convert(ExcelWorksheet ws)
        => WorksheetPdfConverter.Convert(ws, ReadFile("fonts/Carlito-Regular.ttf"), ReadFile("fonts/Carlito-Bold.ttf"));

    private static byte[] ReadFile(string path) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, path));

    private static bool IsBold(Word word) => word.Letters.All(x => x.FontName!.Contains("Bold"));

    private static IEnumerable<string> PdfWords(PdfDocument pdf)
        => pdf.GetPages().SelectMany(x => x.GetWords()).Select(x => x.Text);

    private static IEnumerable<string> WorksheetWords(ExcelWorksheet ws)
    {
        for (var row = 1; row <= ws.Dimension.End.Row; row++)
            for (var col = 1; col <= ws.Dimension.End.Column; col++)
            {
                // A merged range shows only the value of its first cell.
                if (ws.MergedCells[row, col] is { } merged && !merged.StartsWith(ws.Cells[row, col].Address + ":"))
                    continue;

                foreach (var word in ws.Cells[row, col].Text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
                    yield return word;
            }
    }

    private static ExcelPackage GenerateBill(int year, int month, int itemCount)
    {
        var days = DateTime.DaysInMonth(year, month);
        var items = Enumerable.Range(1, itemCount).Select(i => new GridItem
        {
            Name = $"Item{i}",
            Rate = i * 1.5m,
            Lines = [.. Enumerable.Range(0, days).Select(d => d % 3 == 0 ? 0 : d + i)]
        }).ToList();
        var paid = new Dictionary<DateOnly, decimal> { [new(year, month, 5)] = 300m, [new(year, month, 9)] = 200.5m };

        var package = new ExcelPackage(new MemoryStream(ReadFile($"templates/{days}.xlsx")));
        new BillGeneratorService(package.Workbook.Worksheets[0], year, month, items, paid, 1000m).GenerateBill();
        return package;
    }
}
