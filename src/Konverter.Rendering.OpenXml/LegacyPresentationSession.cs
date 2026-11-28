namespace Konverter.Rendering.OpenXml;

/// <summary>Normalizes PPT with macros disabled and links unrefreshed, then validates OOXML.</summary>
public sealed class LegacyPresentationSession : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "konverter-legacy-" + Guid.NewGuid().ToString("N"));
    public LegacyPresentationSession() => Directory.CreateDirectory(_directory);
    public string Normalize(string path)
    {
        if (!Path.GetExtension(path).Equals(".ppt", StringComparison.OrdinalIgnoreCase))
        {
            OpenXmlPresentationBuilder.Validate(path);
            return path;
        }
        var normalized = Path.Combine(_directory, Guid.NewGuid().ToString("N") + ".pptx");
        LibreOfficePresentationRenderer.Convert(path, normalized, "pptx");
        OpenXmlPresentationBuilder.Validate(normalized);
        return normalized;
    }
    public void Dispose() => Directory.Delete(_directory, recursive: true);
}
