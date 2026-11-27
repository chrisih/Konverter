using Konverter.Core.Planning;

namespace Konverter.Core.Rendering;

public enum RenderAssetKind { Image, Presentation }
public sealed record RenderAsset(string Path, RenderAssetKind Kind);
public sealed record RenderRequest(string TemplatePath, PresentationTarget Target,
    IReadOnlyList<SlideDescription> Slides, IReadOnlyDictionary<Guid, RenderAsset> Assets);
public sealed record RenderResult(string EngineVersion, bool Licensed, int SlideCount,
    string PresentationPath, IReadOnlyList<string> PreviewPaths, IReadOnlyList<string> Warnings, double ElapsedSeconds, long PeakWorkingSetBytes = 0);

public interface IPresentationRenderer
{
    RenderResult Render(RenderRequest request, string outputDirectory);
}
