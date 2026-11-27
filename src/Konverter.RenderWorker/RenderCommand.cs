using System.Text.Json;
using Aspose.Slides;
using Konverter.Core.Rendering;
using Konverter.Rendering.Aspose;

internal static class RenderCommand
{
    public static async Task<int> RunAsync(string inputPath, string outputPath)
    {
        try
        {
            var input = JsonSerializer.Deserialize<RenderExecutionInput>(await File.ReadAllTextAsync(inputPath))
                ?? throw new InvalidDataException("Auftragsdaten fehlen.");
            if (input.Snapshot.SchemaVersion != 1 || input.Snapshot.Targets.Count != 2)
                throw new InvalidDataException("Unbekannte Auftragsversion.");
            var license = Environment.GetEnvironmentVariable("KONVERTER_ASPOSE_LICENSE");
            if (!string.IsNullOrWhiteSpace(license)) new License().SetLicense(license);
            if (!new License().IsLicensed() && Environment.GetEnvironmentVariable("KONVERTER_ALLOW_EVALUATION") != "true")
                throw new InvalidDataException("Keine Renderinglizenz konfiguriert.");
            var fonts = Environment.GetEnvironmentVariable("KONVERTER_FONT_DIRECTORY");
            if (!string.IsNullOrWhiteSpace(fonts)) FontsLoader.LoadExternalFonts([Path.GetFullPath(fonts)]);
            var renderer = new AsposePresentationRenderer();
            var assets = input.Snapshot.Assets.Where(a => a.Kind == Konverter.Core.Assets.AssetKind.Media)
                .ToDictionary(a => a.Id, a => new RenderAsset(input.AssetPaths[a.Id], a.MediaType.StartsWith("image/", StringComparison.Ordinal)
                    ? RenderAssetKind.Image : RenderAssetKind.Presentation));
            var results = new List<RenderResult>();
            foreach (var target in input.Snapshot.Targets)
                results.Add(renderer.Render(new(input.AssetPaths[target.TemplateVersionId], target.Target, target.Slides, assets),
                    Path.Combine(outputPath, target.Target.ToString())));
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
