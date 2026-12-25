using System.Globalization;
using Bunit;
using FramesWasm.Pages;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Forms;
using Microsoft.Extensions.DependencyInjection;
using Radzen;
using Radzen.Blazor;

namespace FramesWasm.Tests.Components;

public abstract class ComponentTestBase : BunitContext
{
    private readonly CultureInfo _originalCulture = CultureInfo.CurrentCulture;

    protected ComponentTestBase()
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        JSInterop.Mode = JSRuntimeMode.Loose;
        Services.AddRadzenComponents();
        Services.AddScoped(_ => new HttpClient(new StaticFileHandler(path => !MissingFiles.Any(path.Contains)))
        {
            BaseAddress = new Uri("http://localhost/")
        });
    }

    /// <summary>Folders or files, such as "fonts/", that the server responds to with 404.</summary>
    protected List<string> MissingFiles { get; } = [];

    /// <summary>Renders the host that alerts and dialogs appear in, as MainLayout does.</summary>
    protected IRenderedComponent<RadzenDialog> RenderDialogHost() => Render<RadzenDialog>();

    protected static void AssertErrorAlert(IRenderedComponent<RadzenDialog> dialog, string message)
        => dialog.WaitForAssertion(() =>
        {
            Assert.Equal("Error", dialog.Find(".rz-dialog-title").TextContent.Trim());
            Assert.Equal(message, dialog.Find(".rz-dialog-alert-message").TextContent.Trim());
        });

    protected static void ChooseFormat(IRenderedComponent<RadzenDialog> dialog, string format)
    {
        dialog.WaitForAssertion(() => Assert.Single(dialog.FindComponents<DownloadFormatDialog>()));
        dialog.FindComponent<DownloadFormatDialog>().FindAll("button")
            .Single(x => x.TextContent.Trim() == format).Click();
    }

    /// <summary>
    /// Starts an upload without waiting for it. bUnit's UploadFiles blocks until the handler
    /// finishes, which never happens when the handler is waiting for an alert to be dismissed.
    /// </summary>
    protected static void Upload(IRenderedComponent<IComponent> cut, string name, string contents)
    {
        var input = cut.FindComponent<InputFile>();
        var args = new InputFileChangeEventArgs([new FakeBrowserFile(name, contents)]);
        _ = input.InvokeAsync(() => input.Instance.OnChange.InvokeAsync(args));
    }

    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        CultureInfo.CurrentCulture = _originalCulture;
    }

    private sealed class StaticFileHandler(Func<string, bool> available) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(
            HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var path = Path.Combine(AppContext.BaseDirectory, request.RequestUri!.AbsolutePath.TrimStart('/'));
            var response = available(request.RequestUri.AbsolutePath) && File.Exists(path)
                ? new HttpResponseMessage { Content = new ByteArrayContent(File.ReadAllBytes(path)) }
                : new HttpResponseMessage(System.Net.HttpStatusCode.NotFound);
            return Task.FromResult(response);
        }
    }
}
