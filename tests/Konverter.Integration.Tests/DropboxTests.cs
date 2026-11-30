using System.Net;
using System.Text.Json;
using Konverter.Core.Assets;
using Konverter.Infrastructure.Documents;
using Konverter.Infrastructure.Storage;
using Konverter.Web.Integrations;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;

namespace Konverter.Integration.Tests;

public sealed class DropboxTests : IAsyncLifetime
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-dropbox-" + Guid.NewGuid().ToString("N"));
    private ServiceProvider _services = null!;
    private readonly Remote _remote = new();
    private DropboxLibrary _library = null!;
    private IDbContextFactory<AppDbContext> Factory => _services.GetRequiredService<IDbContextFactory<AppDbContext>>();
    public async Task InitializeAsync()
    {
        Directory.CreateDirectory(_root);
        _services = new ServiceCollection().AddDbContextFactory<AppDbContext>(o => o.UseSqlite($"Data Source={Path.Combine(_root, "test.db")};Pooling=False"))
            .AddScoped<IAssetStore>(s => new FileAssetStore(s.GetRequiredService<IDbContextFactory<AppDbContext>>(), new OpenXmlTemplateInspector(), _root)).BuildServiceProvider();
        await using var db = await Factory.CreateDbContextAsync(); await db.Database.MigrateAsync();
        _library = new(Factory, new EphemeralDataProtectionProvider(), new Clients(_remote), _services.GetRequiredService<IServiceScopeFactory>(), new() { AppKey = "test-app", AppSecret = "test-secret" });
        await _library.ConnectAsync("test-refresh-token");
    }
    public async Task DisposeAsync() { await _services.DisposeAsync(); _remote.Dispose(); Directory.Delete(_root, true); }

    [Fact]
    public async Task TokensAreProtectedRefreshIsCoordinatedAndAmbiguityRemainsVisible()
    {
        await using (var db = await Factory.CreateDbContextAsync())
            Assert.DoesNotContain("test-refresh-token", (await db.DropboxConnections.SingleAsync()).ProtectedRefreshToken);
        _remote.Paginate = true;
        var results = await Task.WhenAll(Enumerable.Range(0, 3).Select(_ => _library.SearchAsync("Lied Name")));
        Assert.Equal(1, _remote.Refreshes);
        Assert.Equal(2, _remote.Listings);
        Assert.All(results, files => Assert.Equal(2, files.Count));
        Assert.All(results, files => Assert.NotEqual(files[0].Id, files[1].Id));
        Assert.Equal(2, (await _library.SearchAsync("Lied")).Count);
        Assert.Equal(2, _remote.Listings); // A different query reuses the local catalog.
        Assert.Equal("LIED NAME", DropboxLibrary.Normalize("Lied--Name"));
    }

    [Fact]
    public async Task ExactRevisionIsCachedAndRemainsUsableWithoutConnection()
    {
        var file = new DropboxFile("id:one", "r1", "Lied.png", "/Lied.png", Remote.Png.Length);
        var first = await _library.MaterializeAsync(file);
        await _library.DisconnectAsync();
        Assert.False(await _library.IsConnectedAsync());
        var cached = await _library.MaterializeAsync(file);
        Assert.Equal(first.Id, cached.Id);
        Assert.Equal(1, _remote.Downloads);
        await _library.ConnectAsync("new-refresh-token");
        _remote.Revision = "r2";
        var second = await _library.MaterializeAsync(file with { Revision = "r2" });
        Assert.NotEqual(first.Id, second.Id);
        Assert.Equal(first.LogicalAssetId, second.LogicalAssetId);
    }

    [Fact]
    public async Task WrongRevisionAndRevokedAuthorizationNeverCreateAssets()
    {
        _remote.Revision = "changed";
        await Assert.ThrowsAsync<InvalidDataException>(() => _library.MaterializeAsync(new("id:one", "r1", "Lied.png", "/Lied.png", Remote.Png.Length)));
        await using var db = await Factory.CreateDbContextAsync();
        Assert.Empty(await db.AssetVersions.ToListAsync());
        _remote.Revoked = true;
        await _library.ConnectAsync("revoked-refresh-token");
        var error = await Assert.ThrowsAsync<InvalidDataException>(() => _library.SearchAsync("Lied"));
        Assert.DoesNotContain("revoked-refresh-token", error.Message);
    }

    private sealed class Clients(Remote remote) : IHttpClientFactory
    { public HttpClient CreateClient(string name) => new(remote, disposeHandler: false); }
    private sealed class Remote : HttpMessageHandler
    {
        public static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=");
        public bool Paginate { get; set; }
        public bool Revoked { get; set; }
        public string Revision { get; set; } = "r1";
        public int Refreshes;
        public int Downloads;
        public int Listings;
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellation)
        {
            if (Revoked) return new(HttpStatusCode.Unauthorized);
            var path = request.RequestUri!.AbsolutePath;
            if (path.EndsWith("/token", StringComparison.Ordinal))
            {
                Interlocked.Increment(ref Refreshes);
                return Json("""{"access_token":"test-access","expires_in":3600}""");
            }
            Assert.Equal("Bearer", request.Headers.Authorization?.Scheme);
            if (path.EndsWith("/download", StringComparison.Ordinal))
            {
                Interlocked.Increment(ref Downloads);
                Assert.Contains("rev:r", request.Headers.GetValues("Dropbox-API-Arg").Single());
                var response = new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Png) };
                response.Headers.Add("Dropbox-API-Result", JsonSerializer.Serialize(new { id = "id:one", rev = Revision, name = "Lied.png" }));
                return response;
            }
            var continued = path.EndsWith("/continue", StringComparison.Ordinal);
            Interlocked.Increment(ref Listings);
            if (continued) Assert.Contains("next", await request.Content!.ReadAsStringAsync(cancellation));
            var id = continued ? "id:two" : "id:one";
            return Json(JsonSerializer.Serialize(new { entries = new[] { new Dictionary<string, object> { [".tag"] = "file", ["id"] = id,
                ["rev"] = "r1", ["name"] = continued ? "Lied-Name.pptx" : "Lied Name.pptx", ["path_display"] = "/" + id, ["size"] = 123 } },
                has_more = Paginate && !continued, cursor = "next" }));
        }
        private static HttpResponseMessage Json(string text) => new(HttpStatusCode.OK) { Content = new StringContent(text, System.Text.Encoding.UTF8, "application/json") };
    }
}
