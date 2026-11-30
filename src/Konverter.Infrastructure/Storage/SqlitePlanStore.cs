using Konverter.Core.Planning;
using Microsoft.EntityFrameworkCore;
using Konverter.Core.Assets;

namespace Konverter.Infrastructure.Storage;

public sealed class SqlitePlanStore(IDbContextFactory<AppDbContext> factory) : IPlanStore
{
    public async Task<Plan> ImportAsync(string name, DateOnly date, IReadOnlyList<PlanItem> items, string createdBy, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(createdBy);
        PlanContentLimits.Validate(items);
        if (items.Count == 0 || items.Any(i => !Enum.IsDefined(i.Kind) || !Enum.IsDefined(i.Mode)))
            throw new ArgumentException("Der Import enthält keine oder ungültige Ablaufpunkte.");
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var ids = items.Select(i => i.AssetVersionId).OfType<Guid>().Distinct().ToArray();
        if (await db.AssetVersions.CountAsync(a => ids.Contains(a.Id) && a.Kind == AssetKind.Media, cancellationToken) != ids.Length)
            throw new ArgumentException("Eine Medienzuordnung ist ungültig.");
        var now = DateTimeOffset.UtcNow;
        var plan = new StoredPlan { Id = Guid.NewGuid(), Name = ValidateName(name), ServiceDate = date, Revision = 1,
            CreatedBy = createdBy, CreatedAtUtc = now, UpdatedAtUtc = now };
        plan.Items = items.Select((item, position) => new StoredPlanItem { Id = Guid.NewGuid(), PlanId = plan.Id, Position = position,
            Kind = item.Kind, Mode = item.Mode, Title = item.Title, Content = item.Content, Subtitle = item.Subtitle,
            Author = item.Author, Copyright = item.Copyright, SongSelection = item.SongSelection, PsalmNumber = item.PsalmNumber, AssetVersionId = item.AssetVersionId }).ToList();
        db.Plans.Add(plan);
        await db.SaveChangesAsync(cancellationToken); // One atomic insert, including all imported rows.
        return ToPlan(plan);
    }

    public async Task<IReadOnlyList<PlanSummary>> ListAsync(bool archived = false, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        return await db.Plans.AsNoTracking().Where(p => archived ? p.ArchivedAtUtc != null : p.ArchivedAtUtc == null)
            .OrderByDescending(p => p.ServiceDate).ThenBy(p => p.Name)
            .Select(p => new PlanSummary(p.Id, p.Name, p.ServiceDate, p.Revision, p.UpdatedAtUtc, p.ArchivedAtUtc, p.IsTemplate))
            .ToListAsync(cancellationToken);
    }

    public async Task<Plan?> GetAsync(Guid id, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var entity = await db.Plans.AsNoTracking().Include(p => p.Items).SingleOrDefaultAsync(p => p.Id == id, cancellationToken);
        return entity is null ? null : ToPlan(entity);
    }

    public async Task<Plan> CreateAsync(string name, DateOnly date, string createdBy, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(createdBy);
        var now = DateTimeOffset.UtcNow;
        var entity = new StoredPlan
        {
            Id = Guid.NewGuid(), Name = ValidateName(name), ServiceDate = date, Revision = 1,
            CreatedAtUtc = now, UpdatedAtUtc = now, CreatedBy = createdBy
        };
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        db.Plans.Add(entity);
        await db.SaveChangesAsync(cancellationToken);
        return ToPlan(entity);
    }

    public async Task<Plan> SaveAsync(Plan plan, CancellationToken cancellationToken = default)
    {
        var name = ValidateName(plan.Name);
        PlanContentLimits.Validate(plan.Items);
        if (plan.Items.Select(i => i.Id).Distinct().Count() != plan.Items.Count
            || plan.Items.Any(i => i.Id == Guid.Empty || !Enum.IsDefined(i.Kind) || !Enum.IsDefined(i.Mode)))
            throw new ArgumentException("Der Ablauf enthält ungültige oder zu viele Einträge.");

        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
        var mediaIds = plan.Items.Where(i => i.AssetVersionId.HasValue).Select(i => i.AssetVersionId!.Value).Distinct().ToArray();
        if (await db.AssetVersions.CountAsync(a => mediaIds.Contains(a.Id) && a.Kind == AssetKind.Media, cancellationToken) != mediaIds.Length)
            throw new ArgumentException("Mindestens eine Medienzuordnung ist ungültig.");
        var templateIds = new[] { plan.StreamTemplateVersionId, plan.BeamerTemplateVersionId }.OfType<Guid>().Distinct().ToArray();
        if (await db.AssetVersions.CountAsync(a => templateIds.Contains(a.Id) && a.Kind == AssetKind.Template, cancellationToken) != templateIds.Length)
            throw new ArgumentException("Mindestens eine Vorlagenzuordnung ist ungültig.");
        var now = DateTimeOffset.UtcNow;
        // Claim the expected revision with one atomic UPDATE before touching any child rows.
        var changed = await db.Plans.Where(p => p.Id == plan.Id && p.Revision == plan.Revision && p.ArchivedAtUtc == null)
            .ExecuteUpdateAsync(update => update.SetProperty(p => p.Name, name)
                .SetProperty(p => p.ServiceDate, plan.ServiceDate)
                .SetProperty(p => p.Revision, p => p.Revision + 1)
                .SetProperty(p => p.StreamTemplateVersionId, plan.StreamTemplateVersionId)
                .SetProperty(p => p.BeamerTemplateVersionId, plan.BeamerTemplateVersionId)
                .SetProperty(p => p.UpdatedAtUtc, now), cancellationToken);
        if (changed != 1) throw new PlanConflictException();

        await db.PlanItems.Where(i => i.PlanId == plan.Id).ExecuteDeleteAsync(cancellationToken);
        db.PlanItems.AddRange(plan.Items.Select((item, position) => new StoredPlanItem
        {
            Id = item.Id, PlanId = plan.Id, Position = position, Kind = item.Kind, Mode = item.Mode,
            Title = item.Title, Content = item.Content, Subtitle = item.Subtitle, Author = item.Author,
            Copyright = item.Copyright, SongSelection = item.SongSelection, PsalmNumber = item.PsalmNumber,
            AssetVersionId = item.AssetVersionId
        }));
        await db.SaveChangesAsync(cancellationToken);
        var saved = await db.Plans.AsNoTracking().Include(p => p.Items).SingleAsync(p => p.Id == plan.Id, cancellationToken);
        await transaction.CommitAsync(cancellationToken);
        return ToPlan(saved);
    }

    public async Task<Plan> DuplicateAsync(Guid id, string createdBy, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(createdBy);
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var source = await db.Plans.AsNoTracking().Include(p => p.Items).SingleAsync(p => p.Id == id, cancellationToken);
        var now = DateTimeOffset.UtcNow;
        source.Id = Guid.NewGuid();
        source.Name = source.Name[..Math.Min(source.Name.Length, 192)] + " (Kopie)";
        source.Revision = 1;
        source.CreatedAtUtc = source.UpdatedAtUtc = now;
        source.CreatedBy = createdBy;
        source.ArchivedAtUtc = null;
        foreach (var item in source.Items) { item.Id = Guid.NewGuid(); item.PlanId = source.Id; }
        db.Plans.Add(source);
        await db.SaveChangesAsync(cancellationToken);
        return ToPlan(source);
    }

    public async Task ArchiveAsync(Guid id, long revision, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var now = DateTimeOffset.UtcNow;
        var changed = await db.Plans.Where(p => p.Id == id && p.Revision == revision && p.ArchivedAtUtc == null)
            .ExecuteUpdateAsync(update => update.SetProperty(p => p.ArchivedAtUtc, now)
                .SetProperty(p => p.UpdatedAtUtc, now).SetProperty(p => p.Revision, p => p.Revision + 1), cancellationToken);
        if (changed != 1) throw new PlanConflictException();
    }

    public Task<Plan> SaveAsTemplateAsync(Guid id, long revision, string name, string createdBy, CancellationToken cancellationToken = default)
        => CopyTemplateAsync(id, revision, name, null, createdBy, cancellationToken);

    public Task<Plan> CreateFromTemplateAsync(Guid id, string name, DateOnly date, string createdBy, CancellationToken cancellationToken = default)
        => CopyTemplateAsync(id, null, name, date, createdBy, cancellationToken);

    private async Task<Plan> CopyTemplateAsync(Guid id, long? revision, string name, DateOnly? date, string createdBy, CancellationToken cancellationToken)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(createdBy);
        name = ValidateName(name);
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var source = await db.Plans.AsNoTracking().Include(p => p.Items)
            .SingleOrDefaultAsync(p => p.Id == id && p.ArchivedAtUtc == null, cancellationToken);
        if (source is null || (revision.HasValue && source.Revision != revision) || (!revision.HasValue && !source.IsTemplate))
            throw new PlanConflictException();
        source.Id = Guid.NewGuid(); source.Name = name; source.IsTemplate = revision.HasValue;
        if (date.HasValue) source.ServiceDate = date.Value;
        source.Revision = 1; source.CreatedBy = createdBy;
        source.CreatedAtUtc = source.UpdatedAtUtc = DateTimeOffset.UtcNow;
        foreach (var item in source.Items) { item.Id = Guid.NewGuid(); item.PlanId = source.Id; }
        db.Plans.Add(source);
        await db.SaveChangesAsync(cancellationToken);
        return ToPlan(source);
    }

    private static string ValidateName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Trim().Length > 200)
            throw new ArgumentException("Bitte einen Namen mit 1 bis 200 Zeichen eingeben.");
        return name.Trim();
    }

    internal static Plan ToPlan(StoredPlan entity) => new()
    {
        Id = entity.Id, Name = entity.Name, ServiceDate = entity.ServiceDate, Revision = entity.Revision,
        CreatedAtUtc = entity.CreatedAtUtc, UpdatedAtUtc = entity.UpdatedAtUtc,
        CreatedBy = entity.CreatedBy, ArchivedAtUtc = entity.ArchivedAtUtc, IsTemplate = entity.IsTemplate,
        StreamTemplateVersionId = entity.StreamTemplateVersionId, BeamerTemplateVersionId = entity.BeamerTemplateVersionId,
        Items = entity.Items.OrderBy(i => i.Position).Select(i => new PlanItem
        {
            Id = i.Id, Kind = i.Kind, Mode = i.Mode, Title = i.Title, Content = i.Content,
            Subtitle = i.Subtitle, Author = i.Author, Copyright = i.Copyright,
            SongSelection = i.SongSelection, PsalmNumber = i.PsalmNumber, AssetVersionId = i.AssetVersionId
        }).ToArray()
    };
}
