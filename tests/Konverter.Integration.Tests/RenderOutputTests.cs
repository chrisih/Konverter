using System.Text.Json;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Storage;
using Konverter.Web.Rendering;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging.Abstractions;

namespace Konverter.Integration.Tests;

public sealed class RenderOutputTests : IAsyncLifetime
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-output-" + Guid.NewGuid().ToString("N"));
    private TestFactory _factory = null!;
    private RenderOutputStore _outputs = null!;
    public async Task InitializeAsync()
    {
        Directory.CreateDirectory(_root);
        _factory = new(new DbContextOptionsBuilder<AppDbContext>().UseSqlite($"Data Source={Path.Combine(_root, "test.db")};Pooling=False").Options);
        await using var db = _factory.CreateDbContext();
        await db.Database.MigrateAsync();
        _outputs = new(_root, _factory);
    }
    public Task DisposeAsync() { Directory.Delete(_root, true); return Task.CompletedTask; }

    private async Task<Guid> SeedAsync(RenderJobStatus status)
    {
        var id = Guid.NewGuid();
        await using var db = _factory.CreateDbContext();
        db.RenderJobs.Add(new() { Id = id, Status = status });
        await db.SaveChangesAsync();
        var directory = _outputs.ResultDirectory(id);
        foreach (var target in Enum.GetValues<PresentationTarget>())
        {
            Directory.CreateDirectory(Path.Combine(directory, target.ToString()));
            await File.WriteAllBytesAsync(Path.Combine(directory, target.ToString(), "presentation.pptx"), [1, 2, 3]);
            await File.WriteAllBytesAsync(Path.Combine(directory, target.ToString(), "slide-0001.png"), [4, 5, 6]);
        }
        // Paths in the manifest must never control which files are served.
        var result = new RenderResult("test-engine", false, 1, "../../outside.pptx", ["../../outside.png"], ["Test warning"], 1);
        await File.WriteAllTextAsync(Path.Combine(directory, "result.json"), JsonSerializer.Serialize(new RenderExecutionResult([result, result])));
        return id;
    }

    [Theory]
    [InlineData(RenderJobStatus.Queued)]
    [InlineData(RenderJobStatus.Running)]
    [InlineData(RenderJobStatus.Failed)]
    [InlineData(RenderJobStatus.Cancelled)]
    public async Task ExistingBytesAreNeverPublishedWithoutSuccessfulJobState(RenderJobStatus status)
    {
        var id = await SeedAsync(status);
        Assert.Null(await _outputs.GetAsync(id));
        Assert.Null(await _outputs.OpenAsync(id, PresentationTarget.Stream, null));
    }

    [Fact]
    public async Task SuccessfulOutputsUseFixedPathsAndValidateSlideBounds()
    {
        var id = await SeedAsync(RenderJobStatus.Succeeded);
        Assert.NotNull(await _outputs.GetAsync(id));
        await using var pptx = (await _outputs.OpenAsync(id, PresentationTarget.Stream, null))!;
        Assert.Equal(1, pptx.ReadByte());
        await using var png = (await _outputs.OpenAsync(id, PresentationTarget.Beamer, 1))!;
        Assert.Equal(4, png.ReadByte());
        Assert.Null(await _outputs.OpenAsync(id, PresentationTarget.Stream, 0));
        Assert.Null(await _outputs.OpenAsync(id, PresentationTarget.Stream, 2));
        Assert.Null(await _outputs.OpenAsync(id, (PresentationTarget)99, null));
        Assert.Null(await _outputs.OpenAsync(Guid.NewGuid(), PresentationTarget.Stream, null));
    }

    [Fact]
    public async Task RetentionRemovesOnlyExpiredGeneratedBytesAndKeepsAuditRecords()
    {
        var old = await SeedAsync(RenderJobStatus.Succeeded);
        var current = await SeedAsync(RenderJobStatus.Succeeded);
        await using (var db = _factory.CreateDbContext())
        {
            var job = await db.RenderJobs.SingleAsync(j => j.Id == old);
            job.FinishedAtUtcTicks = DateTimeOffset.UtcNow.AddDays(-3).UtcTicks;
            await db.SaveChangesAsync();
        }
        var original = Path.Combine(_root, "original-asset.txt");
        await File.WriteAllTextAsync(original, "preserve");
        using var services = new ServiceCollection().AddSingleton<IDbContextFactory<AppDbContext>>(_factory).BuildServiceProvider();
        var configuration = new ConfigurationBuilder().AddInMemoryCollection(new Dictionary<string, string?> { ["Storage:ExportRetentionDays"] = "1" }).Build();
        using var service = new ExportRetentionService(services.GetRequiredService<IServiceScopeFactory>(), _outputs, configuration, NullLogger<ExportRetentionService>.Instance);
        await service.StartAsync(CancellationToken.None);
        try
        {
            for (var attempt = 0; attempt < 100 && Directory.Exists(_outputs.ResultDirectory(old)); attempt++) await Task.Delay(20);
            Assert.False(Directory.Exists(_outputs.ResultDirectory(old)));
            Assert.True(Directory.Exists(_outputs.ResultDirectory(current)));
            Assert.True(File.Exists(original));
            await using var db = _factory.CreateDbContext();
            Assert.Equal(2, await db.RenderJobs.CountAsync());
        }
        finally { await service.StopAsync(CancellationToken.None); }
    }

    [Fact]
    public async Task IncompleteOutputsAreUnavailableEvenWithSuccessfulState()
    {
        var id = await SeedAsync(RenderJobStatus.Succeeded);
        File.Delete(Path.Combine(_outputs.ResultDirectory(id), "Beamer", "slide-0001.png"));
        Assert.Null(await _outputs.GetAsync(id));
        Assert.Null(await _outputs.OpenAsync(id, PresentationTarget.Stream, null));
    }

    private sealed class TestFactory(DbContextOptions<AppDbContext> options) : IDbContextFactory<AppDbContext>
    { public AppDbContext CreateDbContext() => new(options); }
}
