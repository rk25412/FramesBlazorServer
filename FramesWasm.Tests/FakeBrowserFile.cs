using System.Text;
using Microsoft.AspNetCore.Components.Forms;

namespace FramesWasm.Tests;

internal sealed class FakeBrowserFile(string name, string contents) : IBrowserFile
{
    private readonly byte[] _bytes = Encoding.UTF8.GetBytes(contents);

    public string Name => name;
    public DateTimeOffset LastModified => DateTimeOffset.UnixEpoch;
    public long Size => _bytes.Length;
    public string ContentType => "text/plain";

    public Stream OpenReadStream(long maxAllowedSize = 512000, CancellationToken cancellationToken = default)
        => new MemoryStream(_bytes);
}
