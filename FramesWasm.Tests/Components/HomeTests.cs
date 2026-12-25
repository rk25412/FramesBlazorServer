using Bunit;
using FramesWasm.Pages;
using Microsoft.AspNetCore.Components.Forms;

namespace FramesWasm.Tests.Components;

public class HomeTests : ComponentTestBase
{
    private static readonly int Year = DateTime.Now.Year;

    private static string FileFor(int month)
        => string.Join("\n", Enumerable.Repeat("1", DateTime.DaysInMonth(Year, month)));

    private IRenderedComponent<Home> RenderForMonth(int month)
    {
        var cut = Render<Home>();
        cut.FindAll("select")[1].Change(Year.ToString());
        cut.FindAll("select")[0].Change(month.ToString());
        return cut;
    }

    private static void FillRow(IRenderedComponent<Home> cut, int row, int month)
    {
        cut.FindComponents<GridRow>()[row].FindAll("input")[1].Change("2");
        Upload(cut.FindComponents<GridRow>()[row], "data.txt", FileFor(month));
        cut.WaitForAssertion(() => Assert.Contains("Total:", cut.FindComponents<GridRow>()[row].Markup));
    }

    private static void ClickGenerate(IRenderedComponent<Home> cut)
        => cut.FindAll("button").Single(x => x.TextContent.Trim() == "Generate Bill").Click();

    private static void ClickAddItem(IRenderedComponent<Home> cut)
        => cut.FindAll("button").Single(x => x.TextContent.Trim() == "Add Item").Click();

    [Fact]
    public void InitialRender_ShowsDefaultItemsAndTwelveMonths()
    {
        var cut = Render<Home>();

        Assert.Equal(["Ring", "Ilet"], cut.FindComponents<GridRow>().Select(x => x.Instance.GridItem.Name));
        Assert.Equal(12, cut.FindAll("select")[0].QuerySelectorAll("option").Length);
    }

    [Fact]
    public void AddItem_AddsBlankRowAndKeepsUploadedData()
    {
        var cut = RenderForMonth(1);
        FillRow(cut, 0, 1);

        ClickAddItem(cut);

        var rows = cut.FindComponents<GridRow>();
        Assert.Equal(3, rows.Count);
        Assert.Equal("", rows[2].Instance.GridItem.Name);
        Assert.Equal(31, rows[0].Instance.GridItem.TotalLines);
    }

    [Theory]
    [InlineData(0, "4")]
    [InlineData(1, null)]
    public void ChangingMonthOrYear_ClearsUploadedFiles(int select, string? value)
    {
        var cut = RenderForMonth(1);
        FillRow(cut, 0, 1);

        cut.FindAll("select")[select].Change(value ?? (Year - 1).ToString());

        Assert.Empty(cut.FindComponents<GridRow>()[0].Instance.GridItem.Lines);
        Assert.Equal(2, cut.FindComponents<InputFile>().Count);
    }

    [Fact]
    public void Generate_WithIncompleteItems_ShowsAlertInsteadOfSummary()
    {
        var dialog = RenderDialogHost();
        var cut = RenderForMonth(1);
        FillRow(cut, 0, 1); // the second item has no rate or file

        ClickGenerate(cut);

        dialog.WaitForAssertion(() => Assert.Contains("Data Error, check all the data", dialog.Markup));
        Assert.Empty(dialog.FindComponents<GenerateBillStep2>());
    }

    [Fact]
    public void Generate_WithUnnamedItem_ShowsAlertInsteadOfSummary()
    {
        var dialog = RenderDialogHost();
        var cut = RenderForMonth(1);
        FillRow(cut, 0, 1);
        FillRow(cut, 1, 1);
        cut.FindComponents<GridRow>()[0].FindAll("input")[0].Change("");

        ClickGenerate(cut);

        dialog.WaitForAssertion(() => Assert.Contains("Data Error, check all the data", dialog.Markup));
        Assert.Empty(dialog.FindComponents<GenerateBillStep2>());
    }

    [Fact]
    public void Generate_WithValidItems_OpensSummaryForSelectedPeriod()
    {
        var dialog = RenderDialogHost();
        var cut = RenderForMonth(1);
        FillRow(cut, 0, 1);
        FillRow(cut, 1, 1);

        ClickGenerate(cut);

        dialog.WaitForAssertion(() => Assert.Single(dialog.FindComponents<GenerateBillStep2>()));
        var step2 = dialog.FindComponent<GenerateBillStep2>().Instance;
        Assert.Equal((1, Year), (step2.Month, step2.Year));
        Assert.Equal(["Ring", "Ilet"], step2.Items.Select(x => x.Name));
    }
}
