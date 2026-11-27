using Konverter.Core.Rendering;

namespace Konverter.Infrastructure.Storage;

public sealed class StoredRenderJob
{
    public Guid Id { get; set; }
    public Guid PlanId { get; set; }
    public string PlanName { get; set; } = "";
    public long PlanRevision { get; set; }
    public string RequestedBy { get; set; } = "";
    public long CreatedAtUtcTicks { get; set; }
    public RenderJobStatus Status { get; set; }
    public bool CancellationRequested { get; set; }
    public int Attempt { get; set; }
    public Guid? LeaseToken { get; set; }
    public long? LeaseExpiresAtUtcTicks { get; set; }
    public long? FinishedAtUtcTicks { get; set; }
    public string? Error { get; set; }
    public string SnapshotJson { get; set; } = "";
    public List<StoredRenderJobAsset> Assets { get; set; } = [];
}

public sealed class StoredRenderJobAsset
{
    public Guid RenderJobId { get; set; }
    public Guid AssetVersionId { get; set; }
}
