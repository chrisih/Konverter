using Konverter.Core.Planning;

namespace Konverter.Core.Rendering;

public enum RenderAssetKind { Image, Presentation }
public sealed record RenderAsset(string Path, RenderAssetKind Kind);
public sealed record RenderRequest(string TemplatePath, PresentationTarget Target,
    IReadOnlyList<SlideDescription> Slides, IReadOnlyDictionary<Guid, RenderAsset> Assets);
public sealed record RenderFontFile(string FileName, string SHA256, string Source);
public sealed record RenderEnvironment(string Framework, string OperatingSystem, string Architecture,
    IReadOnlyList<RenderFontFile> ProvidedFontFiles);
public sealed record RenderResult(string EngineVersion, bool Licensed, int SlideCount,
    string PresentationPath, IReadOnlyList<string> PreviewPaths, IReadOnlyList<string> Warnings, double ElapsedSeconds,
    long PeakWorkingSetBytes = 0, RenderEnvironment? Environment = null);

public interface IPresentationRenderer
{
    RenderResult Render(RenderRequest request, string outputDirectory);
}
