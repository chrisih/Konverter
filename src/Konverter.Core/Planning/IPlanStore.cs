namespace Konverter.Core.Planning;

public interface IPlanStore
{
    Task<IReadOnlyList<PlanSummary>> ListAsync(bool archived = false, CancellationToken cancellationToken = default);
    Task<Plan?> GetAsync(Guid id, CancellationToken cancellationToken = default);
    Task<Plan> CreateAsync(string name, DateOnly date, string createdBy, CancellationToken cancellationToken = default);
    Task<Plan> ImportAsync(string name, DateOnly date, IReadOnlyList<PlanItem> items, string createdBy, CancellationToken cancellationToken = default);
    Task<Plan> SaveAsync(Plan plan, CancellationToken cancellationToken = default);
    Task<Plan> DuplicateAsync(Guid id, string createdBy, CancellationToken cancellationToken = default);
    Task<Plan> SaveAsTemplateAsync(Guid id, long revision, string name, string createdBy, CancellationToken cancellationToken = default);
    Task<Plan> CreateFromTemplateAsync(Guid id, string name, DateOnly date, string createdBy, CancellationToken cancellationToken = default);
    Task ArchiveAsync(Guid id, long revision, CancellationToken cancellationToken = default);
}

public sealed record PlanSummary(Guid Id, string Name, DateOnly ServiceDate, long Revision,
    DateTimeOffset UpdatedAtUtc, DateTimeOffset? ArchivedAtUtc, bool IsTemplate = false);

public sealed class PlanConflictException() : Exception(
    "Dieser Ablauf wurde inzwischen geändert. Deine Eingaben wurden nicht überschrieben. Sichere deine Eingaben, bevor du den gespeicherten Stand erneut lädst.");
