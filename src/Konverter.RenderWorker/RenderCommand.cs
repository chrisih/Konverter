using System.Text.Json;
using Konverter.Core.Rendering;
using Konverter.Rendering.OpenXml;

internal static class RenderCommand
{
    public static async Task<int> RunAsync(string inputPath, string outputPath)
    {
        try
        {
            var input = JsonSerializer.Deserialize<RenderExecutionInput>(await File.ReadAllTextAsync(inputPath))
                ?? throw new InvalidDataException("Auftragsdaten fehlen.");
            if (input.Snapshot.SchemaVersion != 1 || input.Snapshot.Targets.Count is < 1 or > 2)
                throw new InvalidDataException("Unbekannte Auftragsversion.");
            var renderer = new LibreOfficePresentationRenderer();
            using var fonts = new FontconfigSession();
            using var legacy = new LegacyPresentationSession();
            var assets = input.Snapshot.Assets.Where(a => a.Kind == Konverter.Core.Assets.AssetKind.Media)
                .ToDictionary(a => a.Id, a => new RenderAsset(input.AssetPaths[a.Id], a.MediaType.StartsWith("image/", StringComparison.Ordinal)
                    ? RenderAssetKind.Image : RenderAssetKind.Presentation));
            foreach (var pair in assets.Where(a => a.Value.Kind == RenderAssetKind.Presentation).ToArray())
                assets[pair.Key] = pair.Value with { Path = legacy.Normalize(pair.Value.Path) };
            var fontWarnings = await RenderFontLoader.PrepareAsync(input.Snapshot.Targets.Select(t => input.AssetPaths[t.TemplateVersionId])
                .Concat(assets.Values.Where(a => a.Kind == RenderAssetKind.Presentation).Select(a => a.Path)), fonts);
            var results = new List<RenderResult>();
            foreach (var target in input.Snapshot.Targets)
            {
                var result = renderer.Render(new(input.AssetPaths[target.TemplateVersionId], target.Target, target.Slides, assets),
                    Path.Combine(outputPath, target.Target.ToString()));
                results.Add(result with { Warnings = fontWarnings.Warnings.Concat(result.Warnings).Distinct().ToArray(),
                    Environment = fontWarnings.Environment });
            }
            await File.WriteAllTextAsync(Path.Combine(outputPath, "result.json"), JsonSerializer.Serialize(new RenderExecutionResult(results)));
            return 0;
        }
        catch (Exception exception)
        {
            // Detailed diagnostics stay in the worker's bounded server log, never in the browser.
            Console.Error.WriteLine($"Rendering failed: {exception.GetType().Name}: {exception.Message}");
            return 1;
        }
    }
}
