using Bunit;
using FramesWasm.Pages;
using OfficeOpenXml;
using UglyToad.PdfPig;

namespace FramesWasm.Tests.Components;

/// <summary>Goes from the first page to the downloaded PDF using the files in testData.</summary>
public class PdfDownloadFlowTests : ComponentTestBase
{
    static PdfDownloadFlowTests()
        => ExcelPackage.License.SetNonCommercialPersonal("FramesWasm.Tests");

    [Theory]
    [InlineData(1, "31.txt", "January", "Jan")]
    [InlineData(4, "30.txt", "April", "Apr")]
    public void SampleFiles_ProducePdfWithCorrectTotals(int month, string file, string monthName, string shortName)
    {
        var year = DateTime.Now.Year;
        var dialog = RenderDialogHost();
        var home = Render<Home>();
        home.FindAll("select")[0].Change(month.ToString());

        var rates = new[] { "2.5", "3.5" };
        for (var i = 0; i < rates.Length; i++)
        {
            var row = home.FindComponents<GridRow>()[i];
            row.FindAll("input")[1].Change(rates[i]);
            Upload(row, file, ReadSample(file));
            row.WaitForAssertion(() => Assert.Contains("Total: 777", row.Markup));
        }

        home.FindAll("button").Single(x => x.TextContent.Trim() == "Generate Bill").Click();
        dialog.WaitForAssertion(() => Assert.Single(dialog.FindComponents<GenerateBillStep2>()));
        var step2 = dialog.FindComponent<GenerateBillStep2>();
        step2.Find("input.form-control").Change("60000");
        Upload(step2, "payment.txt", ReadSample("payment.txt"));
        step2.WaitForAssertion(() => Assert.Contains("Payments", step2.Markup));

        _ = step2.Find("form").SubmitAsync();
        ChooseFormat(dialog, "PDF");

        dialog.WaitForAssertion(
            () => Assert.Single(JSInterop.Invocations["downloadFile"]), TimeSpan.FromSeconds(10));
        var arguments = JSInterop.Invocations["downloadFile"].Single().Arguments;
        Assert.Equal($"Bill_{year}_{month}.pdf", arguments[0]);

        using var pdf = PdfDocument.Open(Assert.IsType<byte[]>(arguments[2]));
        var text = string.Join(' ', pdf.GetPages().SelectMany(x => x.GetWords()).Select(x => x.Text));
        Assert.StartsWith($"{monthName} {year}", text);
        Assert.Contains("1942.5", text); // 777 x 2.5
        Assert.Contains("2719.5", text); // 777 x 3.5
        Assert.Contains("51000", text);  // paid
        // 4662 for the items, plus 60000 from last month, less 51000 paid.
        Assert.Contains($"{shortName} Total 13662", text);
    }

    private static string ReadSample(string name)
        => File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "testData", name));
}
