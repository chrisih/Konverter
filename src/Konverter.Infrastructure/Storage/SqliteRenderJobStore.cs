using System.Text.Json;
using Konverter.Core.Assets;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Infrastructure.Storage;

public sealed class SqliteRenderJobStore(IDbContextFactory<AppDbContext> factory, IPlanCompiler compiler, TimeProvider clock) : IRenderJobStore
{
    public async Task<RenderJob> EnqueueAsync(Guid planId, long expectedRevision, string requestedBy, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(requestedBy);
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        // Keep plan, templates, compiled text and asset hashes in one consistent database snapshot.
        await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
        var stored = await db.Plans.AsNoTracking().Include(p => p.Items).SingleOrDefaultAsync(p => p.Id == planId, cancellationToken);
        if (stored is null || stored.Revision != expectedRevision || stored.ArchivedAtUtc is not null) throw new PlanConflictException();
        var plan = SqlitePlanStore.ToPlan(stored);
        try { PlanContentLimits.Validate(plan.Items); }
        catch (ArgumentException ex) { throw new InvalidDataException(ex.Message, ex); }
        if (plan.StreamTemplateVersionId is null || plan.BeamerTemplateVersionId is null)
            throw new InvalidDataException("Bitte beide Vorlagen auswählen und den Ablauf speichern.");
        var ids = plan.Items.Where(i => i.Mode == ContentMode.Media).Select(i => i.AssetVersionId)
            .Append(plan.StreamTemplateVersionId).Append(plan.BeamerTemplateVersionId).OfType<Guid>().Distinct().ToArray();
        var assets = (await db.AssetVersions.AsNoTracking().Where(a => ids.Contains(a.Id)).ToListAsync(cancellationToken))
            .Select(FileAssetStore.ToVersion).ToArray();
        if (assets.Length != ids.Length) throw new InvalidDataException("Eine Dateiversion fehlt.");
        if (plan.Items.Where(i => i.Mode == ContentMode.Media).Any(i => i.AssetVersionId is null
            || assets.Single(a => a.Id == i.AssetVersionId).Kind != AssetKind.Media))
            throw new InvalidDataException("Eine Medienzuordnung fehlt oder ist ungültig.");
        var targets = new List<RenderTargetSnapshot>();
        foreach (var target in Enum.GetValues<PresentationTarget>())
        {
            var templateId = target == PresentationTarget.Stream ? plan.StreamTemplateVersionId.Value : plan.BeamerTemplateVersionId.Value;
            var template = assets.Single(a => a.Id == templateId);
            if (template.Kind != AssetKind.Template || template.Template is null) throw new InvalidDataException("Die Vorlage ist ungültig.");
            var compilation = compiler.Compile(plan, template.Template.ToProfile(target));
            if (!compilation.IsValid) throw new InvalidDataException(string.Join("; ", compilation.Issues.Select(i => i.Message)));
            if (compilation.Slides.Count is 0 or > 1000) throw new InvalidDataException("Der Ablauf muss 1 bis 1000 Folieninhalte enthalten.");
            targets.Add(new(target, templateId, compilation.Slides));
        }
        var job = new StoredRenderJob
        {
            Id = Guid.NewGuid(), PlanId = plan.Id, PlanName = plan.Name, PlanRevision = plan.Revision,
            RequestedBy = requestedBy, CreatedAtUtcTicks = clock.GetUtcNow().UtcTicks,
            SnapshotJson = JsonSerializer.Serialize(new RenderJobSnapshot(1, plan, targets, assets)),
            Assets = ids.Select(id => new StoredRenderJobAsset { AssetVersionId = id }).ToList()
        };
        db.RenderJobs.Add(job);
        await db.SaveChangesAsync(cancellationToken);
        await transaction.CommitAsync(cancellationToken);
        return ToJob(job);
    }

    public async Task<IReadOnlyList<RenderJob>> ListAsync(Guid? planId = null, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        return (await db.RenderJobs.AsNoTracking().Where(j => planId == null || j.PlanId == planId)
            .OrderByDescending(j => j.CreatedAtUtcTicks).ThenBy(j => j.Id).Take(100)
            .Select(j => new StoredRenderJob { Id = j.Id, PlanId = j.PlanId, PlanName = j.PlanName, PlanRevision = j.PlanRevision,
                RequestedBy = j.RequestedBy, CreatedAtUtcTicks = j.CreatedAtUtcTicks, Status = j.Status,
                CancellationRequested = j.CancellationRequested, Attempt = j.Attempt, FinishedAtUtcTicks = j.FinishedAtUtcTicks, Error = j.Error })
            .ToListAsync(cancellationToken)).Select(ToJob).ToArray();
    }

    public async Task<RenderJobSnapshot?> GetSnapshotAsync(Guid id, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var json = await db.RenderJobs.Where(j => j.Id == id).Select(j => j.SnapshotJson).SingleOrDefaultAsync(cancellationToken);
        return json is null ? null : JsonSerializer.Deserialize<RenderJobSnapshot>(json);
    }

    public async Task<bool> CancelAsync(Guid id, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var now = clock.GetUtcNow().UtcTicks;
        return await db.RenderJobs.Where(j => j.Id == id && (j.Status == RenderJobStatus.Queued || j.Status == RenderJobStatus.Running))
            .ExecuteUpdateAsync(update => update.SetProperty(j => j.CancellationRequested, true)
                .SetProperty(j => j.Status, j => j.Status == RenderJobStatus.Queued ? RenderJobStatus.Cancelled : j.Status)
                .SetProperty(j => j.FinishedAtUtcTicks, j => j.Status == RenderJobStatus.Queued ? now : j.FinishedAtUtcTicks), cancellationToken) == 1;
    }

    public async Task<RenderJobLease?> TryClaimAsync(TimeSpan leaseDuration, CancellationToken cancellationToken = default)
    {
        ValidateDuration(leaseDuration);
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        for (var attempt = 0; attempt < 8; attempt++)
        {
            var id = await db.RenderJobs.Where(j => j.Status == RenderJobStatus.Queued && !j.CancellationRequested)
                .OrderBy(j => j.CreatedAtUtcTicks).ThenBy(j => j.Id).Select(j => (Guid?)j.Id).FirstOrDefaultAsync(cancellationToken);
            if (id is null) return null;
            var token = Guid.NewGuid();
            var expires = clock.GetUtcNow().Add(leaseDuration).UtcTicks;
            var changed = await db.RenderJobs.Where(j => j.Id == id && j.Status == RenderJobStatus.Queued && !j.CancellationRequested)
                .ExecuteUpdateAsync(update => update.SetProperty(j => j.Status, RenderJobStatus.Running)
                    .SetProperty(j => j.LeaseToken, token).SetProperty(j => j.LeaseExpiresAtUtcTicks, expires)
                    .SetProperty(j => j.Attempt, j => j.Attempt + 1), cancellationToken);
            if (changed != 1) continue;
            var job = await db.RenderJobs.AsNoTracking().SingleAsync(j => j.Id == id, cancellationToken);
            return new(ToJob(job), token, JsonSerializer.Deserialize<RenderJobSnapshot>(job.SnapshotJson)!);
        }
        return null;
    }

    public async Task<bool> RenewAsync(Guid id, Guid token, TimeSpan leaseDuration, CancellationToken cancellationToken = default)
    {
        ValidateDuration(leaseDuration);
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var now = clock.GetUtcNow();
        var expires = now.Add(leaseDuration).UtcTicks;
        return await db.RenderJobs.Where(j => j.Id == id && j.LeaseToken == token && j.Status == RenderJobStatus.Running
            && !j.CancellationRequested && j.LeaseExpiresAtUtcTicks > now.UtcTicks)
            .ExecuteUpdateAsync(update => update.SetProperty(j => j.LeaseExpiresAtUtcTicks, expires), cancellationToken) == 1;
    }

    public async Task<bool> FinishAsync(Guid id, Guid token, bool succeeded, string? error = null, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var now = clock.GetUtcNow().UtcTicks;
        var message = error is null ? null : error[..Math.Min(error.Length, 1000)];
        return await db.RenderJobs.Where(j => j.Id == id && j.LeaseToken == token && j.Status == RenderJobStatus.Running && j.LeaseExpiresAtUtcTicks > now)
            .ExecuteUpdateAsync(update => update.SetProperty(j => j.Status, j => j.CancellationRequested ? RenderJobStatus.Cancelled
                    : succeeded ? RenderJobStatus.Succeeded : RenderJobStatus.Failed)
                .SetProperty(j => j.Error, j => j.CancellationRequested ? null : message).SetProperty(j => j.FinishedAtUtcTicks, now)
                .SetProperty(j => j.LeaseToken, (Guid?)null).SetProperty(j => j.LeaseExpiresAtUtcTicks, (long?)null), cancellationToken) == 1;
    }

    public async Task<int> FailExpiredAsync(CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var now = clock.GetUtcNow().UtcTicks;
        return await db.RenderJobs.Where(j => j.Status == RenderJobStatus.Running && j.LeaseExpiresAtUtcTicks <= now)
            .ExecuteUpdateAsync(update => update.SetProperty(j => j.Status, j => j.CancellationRequested ? RenderJobStatus.Cancelled : RenderJobStatus.Failed)
                .SetProperty(j => j.Error, j => j.CancellationRequested ? null : "Die Verarbeitung wurde unterbrochen. Bitte einen neuen Auftrag erstellen.")
                .SetProperty(j => j.FinishedAtUtcTicks, now).SetProperty(j => j.LeaseToken, (Guid?)null)
                .SetProperty(j => j.LeaseExpiresAtUtcTicks, (long?)null), cancellationToken);
    }

    private static void ValidateDuration(TimeSpan duration)
    {
        if (duration < TimeSpan.FromSeconds(10) || duration > TimeSpan.FromMinutes(10))
            throw new ArgumentOutOfRangeException(nameof(duration));
    }

    private static RenderJob ToJob(StoredRenderJob job) => new(job.Id, job.PlanId, job.PlanName, job.PlanRevision,
        job.RequestedBy, new(job.CreatedAtUtcTicks, TimeSpan.Zero), job.Status, job.CancellationRequested, job.Attempt,
        job.FinishedAtUtcTicks is { } ticks ? new DateTimeOffset(ticks, TimeSpan.Zero) : null, job.Error);
}
