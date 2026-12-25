namespace FramesWasm.Tests;

public class HelperTests
{
    [Theory]
    [InlineData(2025, 2, 28)]
    [InlineData(2024, 2, 29)]
    [InlineData(2025, 4, 30)]
    [InlineData(2025, 12, 31)]
    public void GetNoOfDays_ReturnsDaysInMonth(int year, int month, int expected)
        => Assert.Equal(expected, Helper.GetNoOfDays(year, month));

    [Theory]
    [InlineData(28)]
    [InlineData(29)]
    [InlineData(30)]
    [InlineData(31)]
    public void GetExcelTemplateName_ReturnsTemplateThatExists(int days)
    {
        var name = Helper.GetExcelTemplateName(days);

        Assert.Equal($"{days}.xlsx", name);
        Assert.True(File.Exists(Path.Combine(AppContext.BaseDirectory, "templates", name)));
    }

    [Theory]
    [InlineData(27)]
    [InlineData(32)]
    public void GetExcelTemplateName_InvalidDays_Throws(int days)
        => Assert.Throws<InvalidDataException>(() => Helper.GetExcelTemplateName(days));

    [Fact]
    public void GetMonths_ReturnsTwelveNamedMonths()
    {
        var months = Helper.GetMonths().ToList();

        Assert.Equal(Enumerable.Range(1, 12), months.Select(x => x.Value));
        Assert.All(months, x => Assert.False(string.IsNullOrWhiteSpace(x.Text)));
    }

    [Fact]
    public void ParsePayments_SkipsBlankLinesAndAddsSameDate()
    {
        var payments = Helper.ParsePayments("01/02/2025 - 100\r\n\r\n15/02/2025 - 20\r\n01/02/2025 - 50\r\n");

        Assert.Equal(2, payments.Count);
        Assert.Equal(150m, payments[new DateOnly(2025, 2, 1)]);
        Assert.Equal(20m, payments[new DateOnly(2025, 2, 15)]);
    }

    [Theory]
    [InlineData("garbage")]
    [InlineData("01/02/2025")]
    [InlineData("2025-02-01 - 100")]
    [InlineData("30/02/2025 - 100")]
    [InlineData("01/02/2025 - abc")]
    public void ParsePayments_InvalidLine_ThrowsWithLineNumber(string line)
    {
        var ex = Assert.Throws<FormatException>(() => Helper.ParsePayments($"01/02/2025 - 100\n\n{line}"));

        Assert.StartsWith("Line 3 ", ex.Message);
    }

    [Fact]
    public void GetYears_ReturnsTenConsecutiveYearsIncludingCurrent()
    {
        var years = Helper.GetYears().ToList();

        Assert.Equal(Enumerable.Range(years[0].Value, 10), years.Select(x => x.Value));
        Assert.Contains(DateTime.Now.Year, years.Select(x => x.Value));
        Assert.All(years, x => Assert.Equal(x.Value.ToString(), x.Text));
    }

    [Theory]
    [InlineData("data.txt")]
    [InlineData("DATA.TXT")]
    public async Task ReadFileAsString_TextFile_ReturnsContents(string name)
        => Assert.Equal("1\n2", await Helper.ReadFileAsString(new FakeBrowserFile(name, "1\n2")));

    [Fact]
    public async Task ReadFileAsString_OtherExtension_ReturnsNull()
        => Assert.Null(await Helper.ReadFileAsString(new FakeBrowserFile("data.csv", "1\n2")));
}
