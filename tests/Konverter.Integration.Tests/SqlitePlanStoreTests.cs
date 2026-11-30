using Konverter.Core.Planning;
using Konverter.Infrastructure.Storage;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;

namespace Konverter.Integration.Tests;

public sealed class SqlitePlanStoreTests : IAsyncLifetime
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-store-" + Guid.NewGuid().ToString("N"));
    private ServiceProvider _services = null!;
    private SqlitePlanStore _store = null!;

    public async Task InitializeAsync()
    {
        Directory.CreateDirectory(_root);
        _services = new ServiceCollection().AddDbContextFactory<AppDbContext>(options =>
            options.UseSqlite(new SqliteConnectionStringBuilder { DataSource = Path.Combine(_root, "test.db"), Pooling = false }.ToString()))
            .BuildServiceProvider();
        await using var db = await _services.GetRequiredService<IDbContextFactory<AppDbContext>>().CreateDbContextAsync();
        await db.Database.MigrateAsync();
        _store = new(_services.GetRequiredService<IDbContextFactory<AppDbContext>>());
    }

    public async Task DisposeAsync() { await _services.DisposeAsync(); Directory.Delete(_root, true); }

    [Fact]
    public async Task ServiceTemplateCreatesIndependentPlansWithChosenDates()
    {
        var source = await _store.ImportAsync("Gottesdienst", new(2026, 12, 6),
            [new() { Kind = SlideKind.Titelfolie, Title = "Willkommen" },
             new() { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 1-3" }], "author");
        var template = await _store.SaveAsTemplateAsync(source.Id, source.Revision, "Standardsonntag", "author");
        Assert.True(template.IsTemplate);
        Assert.False((await _store.GetAsync(source.Id))!.IsTemplate);
        Assert.Equal(source.Items.Select(i => i.Title), template.Items.Select(i => i.Title));
        var plan = await _store.CreateFromTemplateAsync(template.Id, "Dritter Advent", new(2026, 12, 13), "editor");
        Assert.False(plan.IsTemplate);
        Assert.Equal("Dritter Advent", plan.Name);
        Assert.Equal(new DateOnly(2026, 12, 13), plan.ServiceDate);
        Assert.Equal("editor", plan.CreatedBy);
        Assert.Equal("EG 161, 1-3", plan.Items[1].SongSelection);
        Assert.Empty(plan.Items.Select(i => i.Id).Intersect(template.Items.Select(i => i.Id)));
        await _store.SaveAsync(plan with { Items = [plan.Items[0] with { Title = "Geändert" }] });
        Assert.Equal(2, (await _store.GetAsync(template.Id))!.Items.Count);
        Assert.Equal("Willkommen", (await _store.GetAsync(template.Id))!.Items[0].Title);
        Assert.Contains(await _store.ListAsync(), p => p.Id == template.Id && p.IsTemplate);
        await Assert.ThrowsAsync<PlanConflictException>(() => _store.SaveAsTemplateAsync(source.Id, source.Revision + 1, "Veraltet", "author"));
        await Assert.ThrowsAsync<PlanConflictException>(() => _store.CreateFromTemplateAsync(source.Id, "Falsch", new(2026, 12, 13), "editor"));
        await _store.ArchiveAsync(template.Id, template.Revision);
        await Assert.ThrowsAsync<PlanConflictException>(() => _store.CreateFromTemplateAsync(template.Id, "Archiviert", new(2026, 12, 13), "editor"));
    }

    [Fact]
    public async Task ImportIsAtomicAndCreatesIndependentOrderedItems()
    {
        var item = new PlanItem { Kind = SlideKind.Predigt, Content = "Importtext", Title = "Predigt" };
        var imported = await _store.ImportAsync("Altplan", new(2026, 12, 24), [item, item], "importer");
        var reopened = (await _store.GetAsync(imported.Id))!;
        Assert.Equal(1, reopened.Revision);
        Assert.Equal(2, reopened.Items.Count);
        Assert.Equal("Importtext", reopened.Items[0].Content);
        Assert.NotEqual(reopened.Items[0].Id, reopened.Items[1].Id);
        Assert.DoesNotContain(reopened.Items, i => i.Id == item.Id);
        await Assert.ThrowsAsync<ArgumentException>(() => _store.ImportAsync("Ungültig", new(2026, 12, 24),
            [item with { AssetVersionId = Guid.NewGuid() }], "importer"));
        Assert.Single(await _store.ListAsync());
    }

    [Fact]
    public async Task ImportAndSaveRejectOversizedPlanTextBeforeWriting()
    {
        var oversized = new PlanItem { Kind = SlideKind.Predigt, Content = new string('x', PlanContentLimits.MaxContentCharacters + 1) };
        await Assert.ThrowsAsync<ArgumentException>(() => _store.ImportAsync("Zu groß", new(2026, 12, 24), [oversized], "importer"));
        Assert.Empty(await _store.ListAsync());

        var plan = await _store.CreateAsync("Plan", new(2026, 12, 24), "creator");
        await Assert.ThrowsAsync<ArgumentException>(() => _store.SaveAsync(plan with { Items = [oversized] }));
        Assert.Empty((await _store.GetAsync(plan.Id))!.Items);
        Assert.Equal(1, (await _store.GetAsync(plan.Id))!.Revision);
    }

    [Fact]
    public async Task SaveAndReopenPreserveAllFieldsOrderAndCreator()
    {
        var plan = await _store.CreateAsync("Sonntag", new(2026, 12, 6), "creator");
        var assetId = Guid.NewGuid();
        await using (var db = await _services.GetRequiredService<IDbContextFactory<AppDbContext>>().CreateDbContextAsync())
        {
            db.AssetVersions.Add(new() { Id = assetId, LogicalAssetId = Guid.NewGuid(), Kind = Core.Assets.AssetKind.Media,
                StorageKey = "metadata-only-test.png", MediaType = "image/png" });
            await db.SaveChangesAsync();
        }
        var items = new[]
        {
            new PlanItem { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 1-3", Title = "Titel", Content = "ä\nü", Subtitle = "Fuß", Author = "Autor", Copyright = "Copyright" },
            new PlanItem { Kind = SlideKind.Gebet, Mode = ContentMode.Psalm, PsalmNumber = 726 },
            new PlanItem { Kind = SlideKind.Bild, Mode = ContentMode.Media, AssetVersionId = assetId }
        };
        var saved = await _store.SaveAsync(plan with { Items = items });
        var reopened = await new SqlitePlanStore(_services.GetRequiredService<IDbContextFactory<AppDbContext>>()).GetAsync(plan.Id);
        Assert.NotNull(reopened);
        Assert.Equal(2, saved.Revision);
        Assert.Equal(items, reopened.Items);
        Assert.Equal("creator", reopened.CreatedBy);
        Assert.Equal(plan.CreatedAtUtc, reopened.CreatedAtUtc);
        Assert.True(reopened.UpdatedAtUtc >= reopened.CreatedAtUtc);
        Assert.Equal(new DateOnly(2026, 12, 6), reopened.ServiceDate);
    }

    [Fact]
    public async Task ConcurrentEditorsCannotSilentlyOverwriteEachOther()
    {
        var original = await _store.CreateAsync("Original", new(2026, 12, 6), "creator");
        var first = original with { Name = "Bearbeitung A", Items = [new() { Content = "Erhalten" }] };
        await _store.SaveAsync(first);
        await Assert.ThrowsAsync<PlanConflictException>(() => _store.SaveAsync(original with { Name = "Veraltet" }));
        var actual = await _store.GetAsync(original.Id);
        Assert.Equal("Bearbeitung A", actual!.Name);
        Assert.Equal("Erhalten", Assert.Single(actual.Items).Content);
    }

    [Fact]
    public async Task SimultaneousWritersProduceOneWinner()
    {
        var plan = await _store.CreateAsync("Plan", new(2026, 12, 6), "creator");
        async Task<bool> Write(string name)
        {
            try { await _store.SaveAsync(plan with { Name = name }); return true; }
            catch (PlanConflictException) { return false; }
        }
        var results = await Task.WhenAll(Task.Run(() => Write("A")), Task.Run(() => Write("B")));
        Assert.Single(results, success => success);
        Assert.Equal(2, (await _store.GetAsync(plan.Id))!.Revision);
    }

    [Fact]
    public async Task ChildWriteFailureRollsBackRevisionNameAndPreviousItems()
    {
        var other = await _store.CreateAsync("Anderer Plan", new(2026, 12, 6), "creator");
        var occupiedItem = new PlanItem { Content = "Anderer Inhalt" };
        await _store.SaveAsync(other with { Items = [occupiedItem] });
        var original = await _store.CreateAsync("Original", new(2026, 12, 6), "creator");
        await Assert.ThrowsAsync<DbUpdateException>(() => _store.SaveAsync(original with { Name = "Fehler", Items = [occupiedItem] }));
        var actual = await _store.GetAsync(original.Id);
        Assert.Equal("Original", actual!.Name);
        Assert.Equal(1, actual.Revision);
        Assert.Empty(actual.Items);
    }

    [Fact]
    public async Task CopyGetsIndependentIdsAndArchivePreventsFurtherWrites()
    {
        var original = await _store.CreateAsync("Sonntag", new(2026, 12, 6), "creator");
        original = await _store.SaveAsync(original with { Items = [new() { Content = "Originaltext" }] });
        var copy = await _store.DuplicateAsync(original.Id, "second-user");
        Assert.NotEqual(original.Id, copy.Id);
        Assert.NotEqual(original.Items[0].Id, copy.Items[0].Id);
        Assert.Equal("Originaltext", copy.Items[0].Content);
        Assert.Equal("second-user", copy.CreatedBy);
        await _store.ArchiveAsync(original.Id, original.Revision);
        await Assert.ThrowsAsync<PlanConflictException>(() => _store.SaveAsync(original));
        Assert.DoesNotContain(await _store.ListAsync(), p => p.Id == original.Id);
        Assert.Contains(await _store.ListAsync(archived: true), p => p.Id == original.Id);
        Assert.Equal(3, (await _store.GetAsync(original.Id))!.Revision);
    }
}
