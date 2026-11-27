using Konverter.Core.Planning;

namespace Konverter.Core.Assets;

public enum AssetKind { Media, Template }

public sealed record PlaceholderInfo(string Name, uint? Index, string? Type, double? WidthPt);
public sealed record LayoutInfo(string Name, IReadOnlyList<PlaceholderInfo> Placeholders);
public sealed record TemplateManifest(double WidthPt, double HeightPt,
    IReadOnlyList<LayoutInfo> Layouts, IReadOnlyList<string> Fonts)
{
    public TargetProfile ToProfile(PresentationTarget target) => new(target, WidthPt, HeightPt,
        Layouts.Where(l => Enum.TryParse<SlideKind>(l.Name, true, out var kind) && Enum.IsDefined(kind))
            .ToDictionary(l => Enum.Parse<SlideKind>(l.Name, true),
                l => new LayoutGeometry(l.Placeholders.FirstOrDefault(p => p.Name == "Inhalt")?.WidthPt)));
}

public sealed record AssetVersion(Guid Id, Guid LogicalAssetId, string OriginalName, AssetKind Kind,
    string MediaType, long ByteLength, string SHA256, DateTimeOffset CreatedAtUtc, TemplateManifest? Template);

public interface IAssetStore
{
    Task<IReadOnlyList<AssetVersion>> ListAsync(CancellationToken cancellationToken = default);
    Task<AssetVersion?> GetAsync(Guid id, CancellationToken cancellationToken = default);
    Task<AssetVersion> UploadAsync(Stream content, string originalName, AssetKind kind,
        Guid? logicalAssetId = null, CancellationToken cancellationToken = default);
    Task<Stream> OpenReadAsync(Guid id, CancellationToken cancellationToken = default);
}

public interface ITemplateInspector
{
    TemplateManifest Inspect(string path);
}
