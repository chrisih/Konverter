using System.Text.Json;
using Konverter.Core.Assets;
using Konverter.Core.Catalog;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Storage;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;

namespace Konverter.Integration.Tests;

public sealed class RenderJobStoreTests : IAsyncLifetime
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-jobs-" + Guid.NewGuid().ToString("N"));
    private readonly TestClock _clock = new();
    private ServiceProvider _services = null!;
    private IDbContextFactory<AppDbContext> Factory => _services.GetRequiredService<IDbContextFactory<AppDbContext>>();
    private SqlitePlanStore _plans = null!;
    private SqliteRenderJobStore Jobs() => new(Factory, new PlanCompiler(new EvtSongCatalog()), _clock);
    private Plan _plan = null!;

    public async Task InitializeAsync()
    {
        Directory.CreateDirectory(_root);
        _services = new ServiceCollection().AddDbContextFactory<AppDbContext>(options => options.UseSqlite(
            new SqliteConnectionStringBuilder { DataSource = Path.Combine(_root, "test.db"), Pooling = false, ForeignKeys = true }.ToString())).BuildServiceProvider();
        await using var db = await Factory.CreateDbContextAsync();
        await db.Database.MigrateAsync();
        var template = new StoredAssetVersion
        {
            Id = Guid.NewGuid(), LogicalAssetId = Guid.NewGuid(), Kind = AssetKind.Template,
            StorageKey = "template.potx", OriginalName = "Vorlage.potx", SHA256 = "fixed-template-hash",
            TemplateJson = JsonSerializer.Serialize(new TemplateManifest(960, 540,
                Enum.GetNames<SlideKind>().Select(name => new LayoutInfo(name, [new("Inhalt", 1, null, 600)])).ToArray(), ["Arial"]))
        };
        db.AssetVersions.Add(template);
        await db.SaveChangesAsync();
        _plans = new(Factory);
        _plan = await _plans.CreateAsync("Sonntag", new(2026, 12, 6), "creator");
        _plan = await _plans.SaveAsync(_plan with
        {
            StreamTemplateVersionId = template.Id, BeamerTemplateVersionId = template.Id,
            Items = [new() { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 1-3" }]
        });
    }

    public async Task DisposeAsync() { await _services.DisposeAsync(); Directory.Delete(_root, true); }

    [Fact]
    public async Task ReopenedJobPreservesPlanCompiledTextsAndVersionHashesAfterEdits()
    {
        var job = await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "requester");
        await _plans.SaveAsync(_plan with { Name = "Geändert", Items = [] });
        var reopened = Jobs();
        var snapshot = (await reopened.GetSnapshotAsync(job.Id))!;
        Assert.Equal(1, snapshot.SchemaVersion);
        Assert.Equal("Sonntag", snapshot.Plan.Name);
        Assert.Equal(_plan.Revision, snapshot.Plan.Revision);
        Assert.Equal("EG 161, 1-3", Assert.Single(snapshot.Plan.Items).SongSelection);
        Assert.Equal(2, snapshot.Targets.Count);
        Assert.All(snapshot.Targets, target => Assert.True(target.Slides.Count >= 4));
        Assert.Contains(snapshot.Targets[0].Slides, slide => !string.IsNullOrWhiteSpace(slide.Content));
        Assert.Equal("fixed-template-hash", Assert.Single(snapshot.Assets).SHA256);
        Assert.Equal("requester", Assert.Single(await reopened.ListAsync()).RequestedBy);
        Assert.Empty(await reopened.ListAsync(Guid.NewGuid()));
        Assert.Null(await reopened.GetSnapshotAsync(Guid.NewGuid()));
    }

    [Fact]
    public async Task InvalidStaleAndArchivedPlansDoNotCreateJobs()
    {
        await Assert.ThrowsAsync<PlanConflictException>(() => Jobs().EnqueueAsync(_plan.Id, _plan.Revision - 1, "user"));
        var invalid = await _plans.SaveAsync(_plan with { Items = [] });
        await Assert.ThrowsAsync<InvalidDataException>(() => Jobs().EnqueueAsync(invalid.Id, invalid.Revision, "user"));
        await _plans.ArchiveAsync(invalid.Id, invalid.Revision);
        await Assert.ThrowsAsync<PlanConflictException>(() => Jobs().EnqueueAsync(invalid.Id, invalid.Revision + 1, "user"));
        Assert.Empty(await Jobs().ListAsync());
    }

    [Fact]
    public async Task ConcurrentWorkersCanClaimAJobOnlyOnce()
    {
        var job = await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "user");
        var leases = await Task.WhenAll(Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)), Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)));
        var lease = Assert.Single(leases.OfType<RenderJobLease>());
        Assert.Equal(job.Id, lease.Job.Id);
        Assert.Equal(RenderJobStatus.Running, lease.Job.Status);
        Assert.Equal(1, lease.Job.Attempt);
    }

    [Fact]
    public async Task QueuedCancellationIsTerminalAndNeverClaimed()
    {
        var job = await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "user");
        Assert.True(await Jobs().CancelAsync(job.Id));
        Assert.False(await Jobs().CancelAsync(job.Id));
        Assert.Null(await Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)));
        var cancelled = Assert.Single(await Jobs().ListAsync());
        Assert.Equal(RenderJobStatus.Cancelled, cancelled.Status);
        Assert.NotNull(cancelled.FinishedAtUtc);
    }

    [Fact]
    public async Task CancellationWinsOverWorkerSuccessAndStopsRenewal()
    {
        var job = await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "user");
        var lease = (await Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)))!;
        Assert.True(await Jobs().CancelAsync(job.Id));
        Assert.False(await Jobs().RenewAsync(job.Id, lease.Token, TimeSpan.FromMinutes(1)));
        Assert.True(await Jobs().FinishAsync(job.Id, lease.Token, true));
        Assert.Equal(RenderJobStatus.Cancelled, Assert.Single(await Jobs().ListAsync()).Status);
    }

    [Fact]
    public async Task ExpiredLeaseIsFailedAndOldWorkerCannotPublishOrRenew()
    {
        var job = await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "user");
        var lease = (await Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)))!;
        _clock.Advance(TimeSpan.FromMinutes(2));
        Assert.False(await Jobs().FinishAsync(job.Id, lease.Token, true));
        Assert.False(await Jobs().RenewAsync(job.Id, lease.Token, TimeSpan.FromMinutes(1)));
        Assert.Equal(1, await Jobs().FailExpiredAsync());
        Assert.Equal(0, await Jobs().FailExpiredAsync());
        var failed = Assert.Single(await Jobs().ListAsync());
        Assert.Equal(RenderJobStatus.Failed, failed.Status);
        Assert.Contains("unterbrochen", failed.Error);
        Assert.Null(await Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)));
    }

    [Fact]
    public async Task OnlyCurrentLeaseCanRenewAndFinishOnce()
    {
        var job = await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "user");
        var lease = (await Jobs().TryClaimAsync(TimeSpan.FromMinutes(1)))!;
        Assert.False(await Jobs().FinishAsync(job.Id, Guid.NewGuid(), true));
        Assert.False(await Jobs().RenewAsync(job.Id, Guid.NewGuid(), TimeSpan.FromMinutes(1)));
        _clock.Advance(TimeSpan.FromSeconds(40));
        Assert.True(await Jobs().RenewAsync(job.Id, lease.Token, TimeSpan.FromMinutes(1)));
        _clock.Advance(TimeSpan.FromSeconds(40));
        Assert.True(await Jobs().FinishAsync(job.Id, lease.Token, false, "Renderfehler"));
        Assert.False(await Jobs().FinishAsync(job.Id, lease.Token, true));
        var failed = Assert.Single(await Jobs().ListAsync());
        Assert.Equal(RenderJobStatus.Failed, failed.Status);
        Assert.Equal("Renderfehler", failed.Error);
    }

    [Fact]
    public async Task JobRetainsAssetReferencesEvenWhenPlanNoLongerUsesThem()
    {
        await Jobs().EnqueueAsync(_plan.Id, _plan.Revision, "user");
        await _plans.SaveAsync(_plan with { StreamTemplateVersionId = null, BeamerTemplateVersionId = null, Items = [] });
        await using var db = await Factory.CreateDbContextAsync();
        db.AssetVersions.Remove(await db.AssetVersions.SingleAsync());
        await Assert.ThrowsAsync<DbUpdateException>(() => db.SaveChangesAsync());
    }

    private sealed class TestClock : TimeProvider
    {
        private DateTimeOffset _now = new(2026, 11, 27, 12, 0, 0, TimeSpan.Zero);
        public override DateTimeOffset GetUtcNow() => _now;
        public void Advance(TimeSpan duration) => _now += duration;
    }
}
