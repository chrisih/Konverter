using System.Diagnostics;
using Konverter.Core.Rendering;

namespace Konverter.Rendering.OpenXml;

public sealed class LibreOfficePresentationRenderer : IPresentationRenderer
{
    public static int Convert(string source, string destination, string format)
    {
        if (!OperatingSystem.IsLinux())
            throw new PlatformNotSupportedException("Der Präsentationsexport läuft im Linux-Docker-Image mit LibreOffice.");
        var count = NativeCommand.Run("/usr/bin/python3", [Path.Combine(AppContext.BaseDirectory, "office_bridge.py"),
            Path.GetFullPath(source), Path.GetFullPath(destination), format]);
        if (!File.Exists(destination) || new FileInfo(destination).Length == 0 || !int.TryParse(count, out var slides))
            throw new InvalidDataException("LibreOffice hat keine vollständige Ausgabe erzeugt.");
        return slides;
    }

    public static IReadOnlyList<string> Rasterize(string source, string directory, int width, int height)
    {
        OpenXmlPresentationBuilder.Validate(source);
        Directory.CreateDirectory(directory);
        var pdf = Path.Combine(directory, "slides.pdf");
        var count = Convert(source, pdf, "pdf");
        var prefix = Path.Combine(directory, "page");
        NativeCommand.Run("pdftoppm", ["-png", "-scale-to-x", width.ToString(System.Globalization.CultureInfo.InvariantCulture),
            "-scale-to-y", height.ToString(System.Globalization.CultureInfo.InvariantCulture), pdf, prefix]);
        var paths = Directory.GetFiles(directory, "page-*.png")
            .OrderBy(p => int.Parse(Path.GetFileNameWithoutExtension(p)[5..], System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        if (paths.Length != count) throw new InvalidDataException("Die Anzahl der Vorschaubilder stimmt nicht mit der Präsentation überein.");
        return paths;
    }

    public RenderResult Render(RenderRequest request, string outputDirectory)
    {
        var watch = Stopwatch.StartNew();
        Directory.CreateDirectory(outputDirectory);
        if (Directory.EnumerateFileSystemEntries(outputDirectory).Any())
            throw new ArgumentException("Das Ausgabeverzeichnis muss leer sein.", nameof(outputDirectory));
        var work = Path.Combine(outputDirectory, ".working");
        Directory.CreateDirectory(work);
        try
        {
            var (width, height) = OpenXmlPresentationBuilder.Canvas(request.TemplatePath);
            var sourceImages = new Dictionary<string, IReadOnlyList<string>>(StringComparer.Ordinal);
            IReadOnlyList<string> Images(RenderAsset asset)
            {
                if (!sourceImages.TryGetValue(asset.Path, out var images))
                {
                    images = Rasterize(asset.Path, Path.Combine(work, "source-" + sourceImages.Count), width, height);
                    sourceImages.Add(asset.Path, images);
                }
                return images;
            }
            var resultPath = Path.Combine(outputDirectory, "presentation.pptx");
            var count = OpenXmlPresentationBuilder.Build(request, resultPath, Images);
            var previews = Rasterize(resultPath, Path.Combine(work, "preview"), width, height);
            if (previews.Count != count) throw new InvalidDataException("Die Vorschau ist unvollständig.");
            var finalPreviews = new List<string>();
            for (var i = 0; i < previews.Count; i++)
            {
                var destination = Path.Combine(outputDirectory, $"slide-{i + 1:D4}.png");
                File.Move(previews[i], destination);
                finalPreviews.Add(destination);
            }
            var version = NativeCommand.Run("soffice", ["--version"], 10);
            // Licensed remains true for backwards-compatible stored manifests: no evaluation restrictions.
            return new($"Open XML SDK {typeof(DocumentFormat.OpenXml.OpenXmlElement).Assembly.GetName().Version}; {version}",
                true, count, resultPath, finalPreviews, [], watch.Elapsed.TotalSeconds,
                Math.Max(NativeCommand.PeakWorkingSetBytes, Process.GetCurrentProcess().PeakWorkingSet64));
        }
        finally { Directory.Delete(work, recursive: true); }
    }
}
