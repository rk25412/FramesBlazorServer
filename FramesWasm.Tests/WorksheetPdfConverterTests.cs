using System.Globalization;
using FramesWasm.Pages;
using OfficeOpenXml;
using UglyToad.PdfPig;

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
