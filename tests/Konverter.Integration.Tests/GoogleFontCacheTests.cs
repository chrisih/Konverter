using System.Net;
using System.Text;
using Konverter.Infrastructure.Rendering;

namespace Konverter.Integration.Tests;

public sealed class GoogleFontCacheTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-fonts-" + Guid.NewGuid().ToString("N"));
    private static readonly byte[] Font = [0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 2];

    [Fact]
    public async Task DownloadsEveryStyleAndLicenseThenUsesVerifiedCacheWithoutNetwork()
    {
        using var handler = new Handler();
        using var client = new HttpClient(handler);
        var cache = new GoogleFontCache(client, _root);
        var folder = await cache.EnsureAsync("Test Family");
        Assert.NotNull(folder);
        Assert.Equal(4, handler.Requests.Count);
        Assert.All(handler.Requests, uri => Assert.StartsWith("https://raw.githubusercontent.com/google/fonts/main/ofl/testfamily/", uri));
        Assert.Equal(Font, await File.ReadAllBytesAsync(Path.Combine(folder, "Test-Regular.ttf")));
        Assert.Equal(Font, await File.ReadAllBytesAsync(Path.Combine(folder, "Test-Bold.ttf")));
        Assert.True(File.Exists(Path.Combine(folder, "OFL.txt")));
        handler.Offline = true;
        Assert.Equal(folder, await cache.EnsureAsync("Test Family"));
        Assert.Single(await cache.GetCachedDirectoriesAsync());
        Assert.Equal(4, handler.Requests.Count);
        await File.WriteAllTextAsync(Path.Combine(folder, "Test-Regular.ttf"), "corrupted");
        Assert.Empty(await cache.GetCachedDirectoriesAsync());
        await Assert.ThrowsAsync<HttpRequestException>(() => cache.EnsureAsync("Test Family"));
        handler.Offline = false;
        Assert.Equal(folder, await cache.EnsureAsync("Test Family"));
        Assert.Single(await cache.GetCachedDirectoriesAsync());
    }

    [Fact]
    public async Task MissingFamilyChecksAllGoogleLicenseRootsAndDoesNotInventSubstitute()
    {
        using var handler = new Handler { Missing = true };
        using var client = new HttpClient(handler);
        Assert.Null(await new GoogleFontCache(client, _root).EnsureAsync("Missing Family"));
        Assert.Equal(3, handler.Requests.Count);
        Assert.All(handler.Requests, uri => Assert.EndsWith("/missingfamily/METADATA.pb", uri));
    }

    [Theory]
    [InlineData("../../evil")]
    [InlineData("https://example.org/font")]
    [InlineData("+mn-lt")]
    public async Task DocumentInputCannotSupplyDownloadUrlsOrPaths(string family)
    {
        using var handler = new Handler();
        using var client = new HttpClient(handler);
        Assert.Null(await new GoogleFontCache(client, _root).EnsureAsync(family));
        Assert.Empty(handler.Requests);
    }

    [Theory]
    [InlineData("traversal")]
    [InlineData("html")]
    [InlineData("oversized")]
    [InlineData("license")]
    public async Task InvalidDownloadNeverPublishesUsableCacheEntry(string failure)
    {
        using var handler = new Handler { Failure = failure };
        using var client = new HttpClient(handler);
        var cache = new GoogleFontCache(client, _root);
        await Assert.ThrowsAsync<InvalidDataException>(() => cache.EnsureAsync("Test Family"));
        Assert.Empty(await cache.GetCachedDirectoriesAsync());
        Assert.Empty(Directory.EnumerateDirectories(_root, ".download-*"));
    }

    private sealed class Handler : HttpMessageHandler
    {
        public List<string> Requests { get; } = [];
        public bool Missing { get; init; }
        public bool Offline { get; set; }
        public string? Failure { get; init; }
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            if (Offline) throw new HttpRequestException("offline");
            var uri = request.RequestUri!.AbsoluteUri;
            Requests.Add(uri);
            if (Missing || (Failure == "license" && uri.EndsWith("OFL.txt")))
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            var regular = Failure == "traversal" ? "../../evil.ttf" : "Test-Regular.ttf";
            var metadata = $"name: \"Test Family\"\nfonts {{\n filename: \"{regular}\"\n}}\nfonts {{\n filename: \"Test-Bold.ttf\"\n}}";
            var bytes = uri.EndsWith("METADATA.pb") ? Encoding.UTF8.GetBytes(metadata)
                : uri.EndsWith("OFL.txt") ? "Test license"u8.ToArray()
                : Failure == "html" ? "<html>not a font</html>"u8.ToArray() : Font;
            var response = new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(bytes) };
            if (Failure == "oversized" && uri.EndsWith(".ttf")) response.Content.Headers.ContentLength = 17 * 1024 * 1024;
            return Task.FromResult(response);
        }
    }
    public void Dispose() { if (Directory.Exists(_root)) Directory.Delete(_root, true); }
}
