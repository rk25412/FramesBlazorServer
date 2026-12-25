using System.Globalization;
using FramesWasm.Pages;
using OfficeOpenXml;

namespace FramesWasm.Tests;

public sealed class BillGeneratorServiceTests : IDisposable
{
    private const int LeftCol = 2, RightCol = 6;

    private readonly CultureInfo _originalCulture = CultureInfo.CurrentCulture;

    static BillGeneratorServiceTests()
        => ExcelPackage.License.SetNonCommercialPersonal("FramesWasm.Tests");

    // Month names in the bill depend on the current culture.
    public BillGeneratorServiceTests() => CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

    public void Dispose() => CultureInfo.CurrentCulture = _originalCulture;

    [Theory]
    [InlineData(2025, 2, 2)]
    [InlineData(2024, 2, 3)]
    [InlineData(2025, 4, 4)]
    [InlineData(2025, 1, 5)]
    public void GenerateBill_CalculatesGrandTotal(int year, int month, int itemCount)
    {
        var items = Enumerable.Range(1, itemCount)
            .Select(i => Item($"Item{i}", i * 1.5m, year, month, (1, i), (15, 10)))
            .ToList();

        using var package = Generate(year, month, items, lastMonthAmt: 1000m, 300m, 200m);
        var ws = package.Workbook.Worksheets[0];

        var monthName = new DateTime(year, month, 1).ToString("MMM");
        var expected = items.Sum(x => x.TotalAmt) + 1000m - 500m;
        Assert.Equal(expected, ValueBeside(ws, $"{monthName} Total", RightCol));
        Assert.Equal(items.Sum(x => x.TotalAmt), ValueBeside(ws, monthName, RightCol));
        Assert.Equal(500m, ValueBeside(ws, "Left", LeftCol));
    }

    [Fact]
    public void GenerateBill_WritesHeaderAndPreviousMonthAcrossYearBoundary()
    {
        using var package = Generate(2025, 1, TwoItems(2025, 1), lastMonthAmt: 750m, 100m);
        var ws = package.Workbook.Worksheets[0];

        Assert.Equal("January 2025", ws.Cells[1, 1].Text);
        Assert.Equal(750m, ValueBeside(ws, "Dec", LeftCol));
    }

    [Fact]
    public void GenerateBill_FirstTwoItems_ListEveryDayWithDashForZero()
    {
        using var package = Generate(2025, 2, TwoItems(2025, 2), lastMonthAmt: 0m, 100m);
        var ws = package.Workbook.Worksheets[0];

        Assert.Equal("Ring", ws.Cells[6, LeftCol].Text);
        Assert.Equal("Ilet", ws.Cells[6, RightCol].Text);
        Assert.Equal("01-Feb-2025", ws.Cells[7, LeftCol].Text);
        Assert.Equal(5, ws.Cells[7, LeftCol + 1].GetValue<int>());
        Assert.Equal("-", ws.Cells[8, LeftCol + 1].Text);
        Assert.Equal("28-Feb-2025", ws.Cells[34, LeftCol].Text);
        Assert.Equal("Total", ws.Cells[35, LeftCol].Text);
    }

    [Fact]
    public void GenerateBill_AdditionalItems_ListOnlyNonZeroDays()
    {
        var items = TwoItems(2025, 2);
        items.Add(Item("Extra", 3m, 2025, 2, (4, 7), (20, 8)));

        using var package = Generate(2025, 2, items, lastMonthAmt: 0m, 100m);
        var ws = package.Workbook.Worksheets[0];

        Assert.Equal("Extra", ws.Cells[54, LeftCol].Text);
        Assert.Equal("04-Feb-2025", ws.Cells[55, LeftCol].Text);
        Assert.Equal("20-Feb-2025", ws.Cells[56, LeftCol].Text);
        Assert.Equal("Total", ws.Cells[57, LeftCol].Text);
        Assert.Equal(45m, ws.Cells[59, LeftCol].GetValue<decimal>());
    }

    [Fact]
    public void GenerateBill_DuplicateItemNames_ListsAndTotalsEach()
    {
        List<GridItem> items =
        [
            Item("Ring", 2m, 2025, 2, (1, 5)),
            Item("Ring", 4m, 2025, 2, (2, 6))
        ];

        using var package = Generate(2025, 2, items, lastMonthAmt: 0m, 100m);
        var ws = package.Workbook.Worksheets[0];

        // Summary starts at row 57 when there are only two items.
        Assert.Equal("Ring", ws.Cells[57, LeftCol].Text);
        Assert.Equal(10m, ws.Cells[57, LeftCol + 1].GetValue<decimal>());
        Assert.Equal("Ring", ws.Cells[58, LeftCol].Text);
        Assert.Equal(24m, ws.Cells[58, LeftCol + 1].GetValue<decimal>());
        Assert.Equal(34m, ValueBeside(ws, "Feb", RightCol));
    }

    private static List<GridItem> TwoItems(int year, int month) =>
    [
        Item("Ring", 2m, year, month, (1, 5)),
        Item("Ilet", 4m, year, month, (2, 6))
    ];

    private static GridItem Item(string name, decimal rate, int year, int month, params (int Day, int Qty)[] entries)
    {
        var lines = new int[DateTime.DaysInMonth(year, month)];
        foreach (var (day, qty) in entries)
            lines[day - 1] = qty;

        return new GridItem { Name = name, Rate = rate, Lines = [.. lines] };
    }

    private static ExcelPackage Generate(
        int year, int month, List<GridItem> items, decimal lastMonthAmt, params decimal[] payments)
    {
        var template = Helper.GetExcelTemplateName(Helper.GetNoOfDays(year, month));
        using var input = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "templates", template));
        var package = new ExcelPackage(input);

        var paid = payments.Select((amt, i) => (amt, i))
            .ToDictionary(x => new DateOnly(year, month, x.i + 1), x => x.amt);

        new BillGeneratorService(package.Workbook.Worksheets[0], year, month, items, paid, lastMonthAmt)
            .GenerateBill();
        package.Workbook.Calculate();
        return package;
    }

    /// <summary>Value to the right of the last cell in <paramref name="col"/> containing the label.</summary>
    private static decimal ValueBeside(ExcelWorksheet ws, string label, int col)
    {
        var row = Enumerable.Range(1, ws.Dimension.End.Row).Last(r => ws.Cells[r, col].Text == label);
        return ws.Cells[row, col + 1].GetValue<decimal>();
    }
}
