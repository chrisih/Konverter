using System.Runtime.InteropServices;
using System.Text.Json;
using Konverter.Core.Catalog;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Documents;
using Konverter.Rendering.OpenXml;

if (args.Length == 3 && args[0] == "render")
    return await RenderCommand.RunAsync(args[1], args[2]);

if (args.Length != 3 || args[0] != "probe")
{
    Console.Error.WriteLine("Usage: Konverter.RenderWorker probe <repository-root> <output-directory>");
    return 2;
}
try
{
    var root = Path.GetFullPath(args[1]);
    var output = Path.Combine(Path.GetFullPath(args[2]), DateTime.UtcNow.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N")[..6]);
    Directory.CreateDirectory(output);
    using var fonts = new FontconfigSession();
    using var legacy = new LegacyPresentationSession();
    var sourcePath = Path.Combine(output, "source.pptx");
    var legacyPath = Path.Combine(output, "source.ppt");
    var imagePath = Path.Combine(output, "source.png");
    var fixture = Path.Combine(root, "Konverter", "Stream_Master.potx");
    var sourceSlide = new SlideDescription(Guid.NewGuid(), SlideKind.Titelfolie,
        "Importierte Präsentation – äöü", "Referenztext", "Importprüfung", "Konverter", "Testinhalt");
    OpenXmlPresentationBuilder.Build(new(fixture, PresentationTarget.Stream, [sourceSlide, sourceSlide],
        new Dictionary<Guid, RenderAsset>()), sourcePath, _ => throw new InvalidOperationException());
    _ = await RenderFontLoader.PrepareAsync([sourcePath], fonts);
    LibreOfficePresentationRenderer.Convert(sourcePath, legacyPath, "ppt");
    var sourcePreviews = LibreOfficePresentationRenderer.Rasterize(sourcePath, Path.Combine(output, "source-preview"), 1920, 1080);
    File.Copy(sourcePreviews[0], imagePath);
    var pptxId = Guid.NewGuid(); var pptId = Guid.NewGuid(); var imageId = Guid.NewGuid();
    var sources = new Dictionary<Guid, RenderAsset>
    {
        [pptxId] = new(sourcePath, RenderAssetKind.Presentation),
        [pptId] = new(legacy.Normalize(legacyPath), RenderAssetKind.Presentation),
        [imageId] = new(imagePath, RenderAssetKind.Image)
    };
    var plan = new Plan
    {
        Name = "Renderingreferenz",
        Items = Enum.GetValues<SlideKind>().Select(kind => new PlanItem
        {
            Kind = kind, Title = "Gottesdienst – " + kind,
            Content = "Willkommen zum Gottesdienst.\nDieser Text prüft Umlaute, Zeilenumbrüche und das Vorlagenlayout.",
            Subtitle = "Referenzprüfung", Author = "Konverter", Copyright = "Testinhalt",
            Mode = kind == SlideKind.Gemeindelied ? ContentMode.Song : kind == SlideKind.Gebet ? ContentMode.Psalm
                : kind is SlideKind.Bandlied or SlideKind.Bildpredigt or SlideKind.Bild ? ContentMode.Media : ContentMode.Manual,
            SongSelection = "EG 161, 1-3", PsalmNumber = 726,
            AssetVersionId = kind == SlideKind.Bandlied ? pptId : kind == SlideKind.Bildpredigt ? pptxId : kind == SlideKind.Bild ? imageId : null
        }).ToArray()
    };
    var compiler = new PlanCompiler(new EvtSongCatalog());
    var inspector = new OpenXmlTemplateInspector();
    var renderer = new LibreOfficePresentationRenderer();
    var results = new List<RenderResult>();
    var requiredFonts = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
    foreach (var target in Enum.GetValues<PresentationTarget>())
    {
        var template = Path.Combine(root, "Konverter", target == PresentationTarget.Stream ? "Stream_Master.potx" : "Beamer_Master.potx");
        var manifest = inspector.Inspect(template);
        requiredFonts.UnionWith(manifest.Fonts);
        var compiled = compiler.Compile(plan, manifest.ToProfile(target));
        if (!compiled.IsValid) throw new InvalidDataException(string.Join("; ", compiled.Issues.Select(i => i.Message)));
        var fontWarnings = await RenderFontLoader.PrepareAsync(new[] { template }.Concat(sources.Values
            .Where(a => a.Kind == RenderAssetKind.Presentation).Select(a => a.Path)), fonts);
        var result = renderer.Render(new(template, target, compiled.Slides, sources), Path.Combine(output, target.ToString()));
        result = result with { Warnings = fontWarnings.Warnings.Concat(result.Warnings).Distinct().ToArray(),
            Environment = fontWarnings.Environment };
        var expectedSlides = compiled.Slides.Sum(slide => slide.AssetVersionId is { } id && id != imageId ? 2 : 1);
        if (result.SlideCount != expectedSlides || result.PreviewPaths.Count != expectedSlides
            || !File.Exists(result.PresentationPath) || result.PreviewPaths.Any(path => !File.Exists(path)))
            throw new InvalidDataException("Folienzahl oder Ausgabedateien entsprechen nicht dem Referenzplan.");
        results.Add(result);
        Console.WriteLine($"{target}: {result.SlideCount} slides, {result.PreviewPaths.Count} previews, licensed={result.Licensed}, {result.ElapsedSeconds:F1}s");
    }
    var linuxContainerRun = OperatingSystem.IsLinux() &&
        (Environment.GetEnvironmentVariable("DOTNET_RUNNING_IN_CONTAINER") == "true" || File.Exists("/.dockerenv"));
    var remaining = new List<string>
    {
        "Real Office reference comparison",
        "Font approval"
    };
    if (!linuxContainerRun) remaining.Add("Target Linux/Docker run");
    var report = new
    {
        Runtime = RuntimeInformation.FrameworkDescription, OS = RuntimeInformation.OSDescription,
        Architecture = RuntimeInformation.ProcessArchitecture.ToString(), Layouts = Enum.GetNames<SlideKind>(),
        LinuxContainerRun = linuxContainerRun,
        RequiredFonts = requiredFonts,
        ConfiguredFontSubstitutions = new[]
        {
            "Arial -> Arimo when Arial is unavailable",
            "KG Broken Vessels Sketch -> Montserrat when the source font is unavailable"
        },
        PeakWorkingSetBytes = System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64,
        SourceFormats = new[] { "PPTX", "PPT", "PNG" }, ImagePlacement = "StretchToTargetCanvasThenImagePlaceholder",
        Results = results, GatePassed = false, Remaining = remaining
    };
    var reportPath = Path.Combine(output, "report.json");
    await File.WriteAllTextAsync(reportPath, JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true }));
    Console.WriteLine($"Report: {reportPath}");
    return 0;
}
catch (Exception exception)
{
    Console.Error.WriteLine($"Probe failed: {exception.GetType().Name}: {exception.Message}");
    return 1;
}
