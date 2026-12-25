using Bunit;
using FramesWasm.Pages;
using Microsoft.AspNetCore.Components.Forms;
using Microsoft.Extensions.DependencyInjection;
using OfficeOpenXml;
using Radzen;
using UglyToad.PdfPig;

namespace FramesWasm.Tests.Components;

public class GenerateBillStep2Tests : ComponentTestBase
{
    // Bill generation runs in the background and holds the busy dialog open for a second.
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(10);

    static GenerateBillStep2Tests()
        => ExcelPackage.License.SetNonCommercialPersonal("FramesWasm.Tests");

    private IRenderedComponent<GenerateBillStep2> RenderStep2() => Render<GenerateBillStep2>(p => p
        .Add(x => x.Items,
        [
            new GridItem { Name = "Ring", Rate = 2m, Lines = [.. Enumerable.Repeat(1, 28)] },
            new GridItem { Name = "Ilet", Rate = 3m, Lines = [.. Enumerable.Repeat(2, 28)] }
        ])
        .Add(x => x.Month, 2)
        .Add(x => x.Year, 2025));

    private static void UploadPayments(IRenderedComponent<GenerateBillStep2> cut)
    {
        Upload(cut, "paid.txt", "01/02/2025 - 100\n15/02/2025 - 50.50");
        cut.WaitForAssertion(() => Assert.Contains("Payments", cut.Markup));
    }

    [Fact]
    public void Render_ShowsItemSummary()
    {
        var rows = RenderStep2().FindAll("tbody tr");

        Assert.Equal(2, rows.Count);
        Assert.Contains("Ring", rows[0].TextContent);
        Assert.Contains("56.00", rows[0].TextContent);
        Assert.Contains("168.00", rows[1].TextContent);
    }

    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    public void Upload_ValidPayments_ListsDatesAndAmounts(string newLine)
    {
        var cut = RenderStep2();

        Upload(cut, "paid.txt", $"01/02/2025 - 100{newLine}15/02/2025 - 50.50{newLine}");

        cut.WaitForAssertion(() => Assert.Equal(2, cut.FindAll("table").Count));
        var rows = cut.FindAll("table")[1].QuerySelectorAll("tbody tr");
        Assert.Equal(2, rows.Length);
        Assert.Contains("01/02/2025", rows[0].TextContent);
        Assert.Contains("100.00", rows[0].TextContent);
        Assert.Contains("15/02/2025", rows[1].TextContent);
        Assert.Contains("50.50", rows[1].TextContent);
    }

    [Theory]
    [InlineData("paid.csv", "01/02/2025 - 100")]
    [InlineData("paid.txt", "")]
    public void Upload_WrongTypeOrEmptyFile_ShowsAlert(string name, string contents)
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();

        Upload(cut, name, contents);

        AssertErrorAlert(dialog, "Select text file");
        Assert.Single(cut.FindComponents<InputFile>());
    }

    [Fact]
    public void Upload_InvalidPaymentLine_ShowsAlertAndAllowsRetry()
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();

        Upload(cut, "paid.txt", "01/02/2025 - 100\ngarbage");

        AssertErrorAlert(dialog, "Line 2 is not valid. Expected: dd/MM/yyyy - amount");
        dialog.Find(".rz-dialog-alert-buttons button").Click();
        UploadPayments(cut);
    }

    [Fact]
    public void Upload_PaymentsOnSameDate_ShowsCombinedAmount()
    {
        var cut = RenderStep2();

        Upload(cut, "paid.txt", "01/02/2025 - 100\n01/02/2025 - 50.50");

        cut.WaitForAssertion(() => Assert.Equal(2, cut.FindAll("table").Count));
        var row = Assert.Single(cut.FindAll("table")[1].QuerySelectorAll("tbody tr"));
        Assert.Contains("150.50", row.TextContent);
    }

    [Fact]
    public void Reset_RemovesPayments()
    {
        var cut = RenderStep2();
        UploadPayments(cut);

        cut.Find("a").Click();

        Assert.Single(cut.FindAll("table"));
        Assert.Single(cut.FindComponents<InputFile>());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("0")]
    public void Submit_InvalidLastMonthAmount_DoesNotGenerate(string? amount)
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        UploadPayments(cut);
        if (amount is not null)
            cut.Find("input.form-control").Change(amount);

        cut.Find("form").Submit();

        Assert.Contains("invalid", cut.Find("input.form-control").ClassList);
        Assert.DoesNotContain("Generating Bill", dialog.Markup);
        Assert.Empty(JSInterop.Invocations["downloadFile"]);
    }

    [Fact]
    public void Submit_WithoutPayments_ShowsAlert()
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        cut.Find("input.form-control").Change("1000");

        _ = cut.Find("form").SubmitAsync();

        AssertErrorAlert(dialog, "Upload payment file");
        Assert.Empty(JSInterop.Invocations["downloadFile"]);
    }

    [Fact]
    public void Submit_FormatDialogClosed_DownloadsNothing()
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        UploadPayments(cut);
        cut.Find("input.form-control").Change("1000");

        var submit = cut.Find("form").SubmitAsync();
        dialog.WaitForAssertion(() => Assert.Single(dialog.FindComponents<DownloadFormatDialog>()));
        dialog.Find(".rz-dialog-titlebar-close").Click();

        cut.WaitForAssertion(() => Assert.True(submit.IsCompletedSuccessfully));
        Assert.DoesNotContain("Generating Bill", dialog.Markup);
        Assert.Empty(JSInterop.Invocations["downloadFile"]);
    }

    [Fact]
    public void Submit_PdfChosen_DownloadsPdf()
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        UploadPayments(cut);
        cut.Find("input.form-control").Change("1000");

        _ = cut.Find("form").SubmitAsync();
        ChooseFormat(dialog, "PDF");

        cut.WaitForAssertion(() => Assert.Single(JSInterop.Invocations["downloadFile"]), Timeout);
        var arguments = JSInterop.Invocations["downloadFile"].Single().Arguments;
        Assert.Equal("Bill_2025_2.pdf", arguments[0]);
        Assert.Equal("application/pdf", arguments[1]);
        using var pdf = PdfDocument.Open(Assert.IsType<byte[]>(arguments[2]));
        var words = pdf.GetPages().SelectMany(x => x.GetWords()).Select(x => x.Text).ToList();
        Assert.Contains("1073.5", words);

        dialog.WaitForAssertion(() => Assert.DoesNotContain("Generating Bill", dialog.Markup), Timeout);
    }

    [Fact]
    public void Submit_ExcelChosen_DownloadsBillAndClosesBusyDialog()
    {
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        UploadPayments(cut);
        cut.Find("input.form-control").Change("1000");

        _ = cut.Find("form").SubmitAsync();
        ChooseFormat(dialog, "Excel");

        cut.WaitForAssertion(() => Assert.Single(JSInterop.Invocations["downloadFile"]), Timeout);
        Assert.Equal("Bill_2025_2.xlsx", JSInterop.Invocations["downloadFile"].Single().Arguments[0]);
        var bytes = Assert.IsType<byte[]>(JSInterop.Invocations["downloadFile"].Single().Arguments[2]);
        using var package = new ExcelPackage(new MemoryStream(bytes));
        package.Workbook.Calculate();
        var ws = package.Workbook.Worksheets[0];
        Assert.Equal("February 2025", ws.Cells[1, 1].Text);
        var totalRow = Enumerable.Range(1, ws.Dimension.End.Row).Single(r => ws.Cells[r, 6].Text == "Feb Total");
        // 56 + 168 for the items, plus 1000 from last month, less 150.50 paid.
        Assert.Equal(1073.5m, ws.Cells[totalRow, 7].GetValue<decimal>());

        dialog.WaitForAssertion(() => Assert.DoesNotContain("Generating Bill", dialog.Markup), Timeout);
    }

    [Theory]
    [InlineData("templates/", "Excel")]
    [InlineData("templates/", "PDF")]
    [InlineData("fonts/", "PDF")]
    public void Submit_FileMissingOnServer_NotifiesErrorAndDownloadsNothing(string missing, string format)
    {
        MissingFiles.Add(missing);
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        UploadPayments(cut);
        cut.Find("input.form-control").Change("1000");

        _ = cut.Find("form").SubmitAsync();
        ChooseFormat(dialog, format);

        var notifications = Services.GetRequiredService<NotificationService>();
        cut.WaitForAssertion(() => Assert.Single(notifications.Messages), Timeout);
        Assert.Equal(NotificationSeverity.Error, notifications.Messages.Single().Severity);
        Assert.Empty(JSInterop.Invocations["downloadFile"]);
        dialog.WaitForAssertion(() => Assert.DoesNotContain("Generating Bill", dialog.Markup), Timeout);
    }

    [Fact]
    public void Submit_ExcelChosen_DoesNotNeedPdfFonts()
    {
        MissingFiles.Add("fonts/");
        var dialog = RenderDialogHost();
        var cut = RenderStep2();
        UploadPayments(cut);
        cut.Find("input.form-control").Change("1000");

        _ = cut.Find("form").SubmitAsync();
        ChooseFormat(dialog, "Excel");

        cut.WaitForAssertion(() => Assert.Single(JSInterop.Invocations["downloadFile"]), Timeout);
    }
}
