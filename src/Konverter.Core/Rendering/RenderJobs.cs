using Konverter.Core.Assets;
using Konverter.Core.Planning;

namespace Konverter.Core.Rendering;

public enum RenderJobStatus { Queued, Running, Succeeded, Failed, Cancelled }
public sealed record RenderTargetSnapshot(PresentationTarget Target, Guid TemplateVersionId, IReadOnlyList<SlideDescription> Slides);
public sealed record RenderJobSnapshot(int SchemaVersion, Plan Plan, IReadOnlyList<RenderTargetSnapshot> Targets,
    IReadOnlyList<AssetVersion> Assets);
public sealed record RenderJob(Guid Id, Guid PlanId, string PlanName, long PlanRevision, string RequestedBy,
    DateTimeOffset CreatedAtUtc, RenderJobStatus Status, bool CancellationRequested, int Attempt,
    DateTimeOffset? FinishedAtUtc, string? Error);
public sealed record RenderJobLease(RenderJob Job, Guid Token, RenderJobSnapshot Snapshot);
public sealed record RenderExecutionInput(RenderJobSnapshot Snapshot, IReadOnlyDictionary<Guid, string> AssetPaths);
public sealed record RenderExecutionResult(IReadOnlyList<RenderResult> Targets);

public interface IRenderJobStore
{
    Task<RenderJob> EnqueueAsync(Guid planId, long expectedRevision, string requestedBy, CancellationToken cancellationToken = default);
    Task<IReadOnlyList<RenderJob>> ListAsync(Guid? planId = null, CancellationToken cancellationToken = default);
    Task<RenderJobSnapshot?> GetSnapshotAsync(Guid id, CancellationToken cancellationToken = default);
    Task<bool> CancelAsync(Guid id, CancellationToken cancellationToken = default);
    Task<RenderJobLease?> TryClaimAsync(TimeSpan leaseDuration, CancellationToken cancellationToken = default);
    Task<bool> RenewAsync(Guid id, Guid token, TimeSpan leaseDuration, CancellationToken cancellationToken = default);
    Task<bool> FinishAsync(Guid id, Guid token, bool succeeded, string? error = null, CancellationToken cancellationToken = default);
    Task<int> FailExpiredAsync(CancellationToken cancellationToken = default);
}
