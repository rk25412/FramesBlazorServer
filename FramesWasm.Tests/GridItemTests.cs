using FramesWasm.Pages;

namespace FramesWasm.Tests;

public class GridItemTests
{
    [Fact]
    public void Totals_AreCalculatedFromLinesAndRate()
    {
        var item = new GridItem { Name = "Ring", Rate = 2.5m, Lines = [1, 0, 3] };

        Assert.Equal(4, item.TotalLines);
        Assert.Equal(10m, item.TotalAmt);
    }

    [Fact]
    public void TotalAmt_WithoutRate_IsZero()
        => Assert.Equal(0m, new GridItem { Lines = [1, 2] }.TotalAmt);
}
