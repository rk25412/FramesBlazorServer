using Bunit;
using FramesWasm.Pages;
using Microsoft.AspNetCore.Components.Forms;

namespace FramesWasm.Tests.Components;

public class GridRowTests : ComponentTestBase
{
    private readonly GridItem _item = new() { Name = "Ring", Rate = 2m };

    // February 2025: 28 days.
    private IRenderedComponent<GridRow> RenderRow() => Render<GridRow>(p => p
        .Add(x => x.GridItem, _item)
        .AddCascadingValue("SelectedMonth", 2)
        .AddCascadingValue("SelectedYear", 2025));

    [Fact]
    public void EditingInputs_UpdatesItem()
    {
        var cut = RenderRow();

        cut.FindAll("input")[0].Change("Bangle");
        cut.FindAll("input")[1].Change("3.5");

        Assert.Equal("Bangle", _item.Name);
        Assert.Equal(3.5m, _item.Rate);
    }

    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    public void Upload_ValidFile_StoresLinesAndShowsTotal(string newLine)
    {
        var cut = RenderRow();

        Upload(cut, "ring.txt", string.Join(newLine, Enumerable.Repeat("3", 28)));

        cut.WaitForAssertion(() => Assert.Contains("Total: 84", cut.Markup));
        Assert.Equal(Enumerable.Repeat(3, 28), _item.Lines);
        Assert.Empty(cut.FindComponents<InputFile>());
    }

    [Fact]
    public void Upload_NonNumericLines_CountAsZero()
    {
        var cut = RenderRow();

        Upload(cut, "ring.txt", string.Join("\n", new[] { " 5 ", "-", "abc", "" }.Concat(Enumerable.Repeat("1", 24))));

        cut.WaitForAssertion(() => Assert.Contains("Total: 29", cut.Markup));
        Assert.Equal([5, 0, 0, 0], _item.Lines.Take(4));
    }

    [Theory]
    [InlineData(27)]
    [InlineData(29)]
    public void Upload_WrongNumberOfLines_ShowsAlertAndStoresNothing(int count)
    {
        var dialog = RenderDialogHost();
        var cut = RenderRow();

        Upload(cut, "ring.txt", string.Join("\n", Enumerable.Repeat("1", count)));

        AssertErrorAlert(dialog, "File must have 28 lines, one per day");
        Assert.Empty(_item.Lines);
        Assert.Single(cut.FindComponents<InputFile>());
    }

    [Theory]
    [InlineData("ring.csv", "1")]
    [InlineData("ring.txt", "")]
    [InlineData("ring.txt", "  \n ")]
    public void Upload_WrongTypeOrBlankFile_ShowsAlertAndStoresNothing(string name, string contents)
    {
        var dialog = RenderDialogHost();
        var cut = RenderRow();

        Upload(cut, name, contents);

        AssertErrorAlert(dialog, "Select text file");
        Assert.Empty(_item.Lines);
    }

    [Fact]
    public void Delete_ClearsLinesAndShowsFileInputAgain()
    {
        var cut = RenderRow();
        Upload(cut, "ring.txt", string.Join("\n", Enumerable.Repeat("3", 28)));
        cut.WaitForElement("button.btn-danger").Click();

        Assert.Empty(_item.Lines);
        Assert.Single(cut.FindComponents<InputFile>());
    }
}
