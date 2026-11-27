using Konverter.Core.Assets;

namespace Konverter.Infrastructure.Storage;

public sealed class StoredAssetVersion
{
    public Guid Id { get; set; }
    public Guid LogicalAssetId { get; set; }
    public string OriginalName { get; set; } = "";
    public AssetKind Kind { get; set; }
    public string MediaType { get; set; } = "";
    public long ByteLength { get; set; }
    public string SHA256 { get; set; } = "";
    public string StorageKey { get; set; } = "";
    public long CreatedAtUtcTicks { get; set; }
    public string? TemplateJson { get; set; }
}
