using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using Konverter.Core.Assets;
using Konverter.Core.Planning;
using Konverter.Infrastructure.Documents;
using Konverter.Infrastructure.Storage;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;

namespace Konverter.Integration.Tests;

public sealed class AssetStoreTests : IAsyncLifetime
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-assets-" + Guid.NewGuid().ToString("N"));
    private ServiceProvider _services = null!;
    private FileAssetStore _assets = null!;
    private IDbContextFactory<AppDbContext> Factory => _services.GetRequiredService<IDbContextFactory<AppDbContext>>();
    private static string Template(string name = "Stream_Master.potx") => Path.Combine(AppContext.BaseDirectory, "ReferenceTemplates", name);
    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=");

    public async Task InitializeAsync()
    {
        Directory.CreateDirectory(_root);
        _services = new ServiceCollection().AddDbContextFactory<AppDbContext>(o => o.UseSqlite($"Data Source={Path.Combine(_root, "test.db")};Pooling=False")).BuildServiceProvider();
        await using var db = await Factory.CreateDbContextAsync();
        await db.Database.MigrateAsync();
        _assets = new(Factory, new OpenXmlTemplateInspector(), _root);
    }

    public async Task DisposeAsync() { await _services.DisposeAsync(); Directory.Delete(_root, true); }

    [Theory]
    [InlineData("Stream_Master.potx", 960, 540)]
    [InlineData("Beamer_Master.potx", 720, 540)]
    public void ActualTemplatesProvideRealLayoutGeometry(string name, double width, double height)
    {
        var manifest = new OpenXmlTemplateInspector().Inspect(Template(name));
        Assert.Equal(width, manifest.WidthPt);
        Assert.Equal(height, manifest.HeightPt);
        Assert.Equal(10, manifest.Layouts.Count);
        Assert.Contains("Montserrat", manifest.Fonts);
        var profile = manifest.ToProfile(PresentationTarget.Stream);
        Assert.Equal(10, profile.Layouts.Count);
        Assert.True(profile.Layouts[SlideKind.Gemeindelied].ContentWidthPt > width * .6);
        if (name.StartsWith("Beamer", StringComparison.Ordinal))
            Assert.DoesNotContain(manifest.Layouts.Single(l => l.Name == "Gebet").Placeholders, p => p.Name == "Titel");
    }

    [Fact]
    public async Task UploadedVersionsHaveImmutableBytesAndBasenameOnly()
    {
        var original = await _assets.UploadAsync(new MemoryStream(Png), "C:\\private\\outside\\bild.png", AssetKind.Media);
        var second = await _assets.UploadAsync(new MemoryStream(Png), "bild-neu.png", AssetKind.Media, original.LogicalAssetId);
        Assert.Equal("bild.png", original.OriginalName);
        Assert.NotEqual(original.Id, second.Id);
        Assert.Equal(original.LogicalAssetId, second.LogicalAssetId);
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(Png)), original.SHA256);
        await using var stream = await _assets.OpenReadAsync(original.Id);
        using var actual = new MemoryStream();
        await stream.CopyToAsync(actual);
        Assert.Equal(Png, actual.ToArray());
        Assert.Equal(2, (await _assets.ListAsync()).Count);
        Assert.All(Directory.GetFiles(Path.Combine(_root, "assets")), p => Assert.DoesNotContain("bild", Path.GetFileName(p)));
    }

    [Fact]
    public async Task TemplateInspectionIsPersistedAndWrongAssetKindsCannotBeAssigned()
    {
        await using var file = File.OpenRead(Template());
        var template = await _assets.UploadAsync(file, "Stream_Master.potx", AssetKind.Template);
        Assert.Equal(10, (await _assets.GetAsync(template.Id))!.Template!.Layouts.Count);
        var store = new SqlitePlanStore(Factory);
        var plan = await store.CreateAsync("Ablauf", new(2026, 12, 6), "tester");
        await Assert.ThrowsAsync<ArgumentException>(() => store.SaveAsync(plan with
        { Items = [new() { Kind = SlideKind.Bild, Mode = ContentMode.Media, AssetVersionId = template.Id }] }));
        var saved = await store.SaveAsync(plan with { StreamTemplateVersionId = template.Id });
        Assert.Equal(template.Id, (await store.GetAsync(saved.Id))!.StreamTemplateVersionId);
        await using var db = await Factory.CreateDbContextAsync();
        db.AssetVersions.Remove(await db.AssetVersions.SingleAsync(a => a.Id == template.Id));
        await Assert.ThrowsAsync<DbUpdateException>(() => db.SaveChangesAsync());
    }

    [Theory]
    [InlineData("fake.png")]
    [InlineData("fake.pptx")]
    [InlineData("fake.exe")]
    public async Task InvalidUploadsLeaveNoMetadataOrTemporaryFiles(string name)
    {
        await Assert.ThrowsAsync<InvalidDataException>(() => _assets.UploadAsync(new MemoryStream("not-an-image-or-office-document"u8.ToArray()), name, AssetKind.Media));
        Assert.Empty(await _assets.ListAsync());
        if (Directory.Exists(Path.Combine(_root, "assets"))) Assert.Empty(Directory.GetFiles(Path.Combine(_root, "assets")));
    }

    [Fact]
    public async Task OversizedUploadIsStoppedAndCleanedUp()
    {
        using var content = new MemoryStream(new byte[FileAssetStore.MaxUploadBytes + 1]);
        await Assert.ThrowsAsync<InvalidDataException>(() => _assets.UploadAsync(content, "big.png", AssetKind.Media));
        Assert.Empty(await _assets.ListAsync());
        Assert.Empty(Directory.GetFiles(Path.Combine(_root, "assets")));
    }

    [Fact]
    public async Task CancelledUploadDoesNotCreateAnAsset()
    {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => _assets.UploadAsync(new MemoryStream(Png), "image.png", AssetKind.Media, cancellationToken: cancellation.Token));
        Assert.Empty(await _assets.ListAsync());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ExternalRelationshipsAndArchiveTraversalAreRejected(bool external)
    {
        using var bytes = new MemoryStream();
        await using (var file = File.OpenRead(Template())) await file.CopyToAsync(bytes);
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            if (external)
            {
                var entry = archive.GetEntry("ppt/_rels/presentation.xml.rels")!;
                XDocument xml;
                using (var stream = entry.Open()) xml = XDocument.Load(stream);
                xml.Root!.Add(new XElement(xml.Root.Name.Namespace + "Relationship",
                    new XAttribute("Id", "external"), new XAttribute("Type", "image"),
                    new XAttribute("TargetMode", "External"), new XAttribute("Target", "http://127.0.0.1/private")));
                entry.Delete();
                using var target = archive.CreateEntry("ppt/_rels/presentation.xml.rels").Open();
                xml.Save(target);
            }
            else archive.CreateEntry("../outside.txt");
        }
        bytes.Position = 0;
        await Assert.ThrowsAsync<InvalidDataException>(() => _assets.UploadAsync(bytes, "template.potx", AssetKind.Template));
        Assert.Empty(await _assets.ListAsync());
    }
}
