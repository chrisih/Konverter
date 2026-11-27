using Aspose.Slides;
using Konverter.Infrastructure.Rendering;
using Konverter.Rendering.Aspose;
using Konverter.Core.Rendering;

internal static class RenderFontLoader
{
    internal sealed record PreparedFonts(IReadOnlyList<string> Warnings, RenderEnvironment? Environment);
    public static void LoadConfiguredFonts()
    {
        var configuredDirectory = Environment.GetEnvironmentVariable("KONVERTER_FONT_DIRECTORY");
        var bundled = Path.Combine(AppContext.BaseDirectory, "fonts", "google");
        if (Directory.Exists(bundled)) FontsLoader.LoadExternalFonts([bundled]);
        if (!string.IsNullOrWhiteSpace(configuredDirectory))
        {
            if (!Directory.Exists(configuredDirectory))
                throw new DirectoryNotFoundException($"Das konfigurierte Schriftverzeichnis fehlt: {configuredDirectory}");
            FontsLoader.LoadExternalFonts([Path.GetFullPath(configuredDirectory)]);
        }
    }

    public static async Task<PreparedFonts> PrepareAsync(IEnumerable<string> presentationPaths)
    {
        var cachePath = Environment.GetEnvironmentVariable("KONVERTER_GOOGLE_FONT_CACHE")
            ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Konverter", "google-font-cache");
        // All document names are mapped to fixed paths under Google's official font repository.
        // No URLs from presentations or downloaded metadata are followed.
        using var handler = new HttpClientHandler { AllowAutoRedirect = false };
        using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(8) };
        var cache = new GoogleFontCache(client, cachePath);
        var warnings = new List<string>();
        using var budget = new CancellationTokenSource(TimeSpan.FromSeconds(25));
        try
        {
            LoadConfiguredFonts();
            await LoadCacheAsync(cache, budget.Token);
            var paths = presentationPaths.Distinct(StringComparer.Ordinal).ToArray();
            var missing = AsposePresentationRenderer.FindMissingFonts(paths);
            foreach (var family in missing.Take(32))
            {
                try
                {
                    var folder = await cache.EnsureAsync(family, budget.Token);
                    warnings.Add(folder is null ? $"Schrift nicht bei Google Fonts verfügbar: {family}"
                        : $"Schrift aus Google Fonts geladen: {family}");
                }
                catch (Exception ex) when (ex is HttpRequestException or OperationCanceledException or IOException or InvalidDataException or UnauthorizedAccessException)
                { warnings.Add($"Google-Font konnte nicht geladen werden: {family}. Vorhandener Ersatz wird verwendet."); }
            }
            if (missing.Count > 32) warnings.Add("Mehr als 32 fehlende Schriftfamilien: weitere Google-Font-Downloads in diesem Auftrag ausgelassen.");
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException)
        { warnings.Add("Google-Font-Cache ist momentan nicht verfügbar. Vorhandene Schriftarten werden verwendet."); }
        // Clear native font lookup caches after disposing all inspected documents, before actual rendering.
        FontsLoader.ClearCache();
        LoadConfiguredFonts();
        using var localBudget = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        try { await LoadCacheAsync(cache, localBudget.Token); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException)
        { warnings.Add("Google-Font-Cache konnte nicht vollständig geladen werden."); }
        RenderEnvironment? environment = null;
        using var diagnosticsBudget = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        try
        {
            var directories = new List<(string Path, string Source)>
            { (Path.Combine(AppContext.BaseDirectory, "fonts", "google"), "Bundled Google Fonts") };
            var configured = Environment.GetEnvironmentVariable("KONVERTER_FONT_DIRECTORY");
            if (!string.IsNullOrWhiteSpace(configured)) directories.Add((configured, "Configured fonts"));
            foreach (var folder in await cache.GetCachedDirectoriesAsync(diagnosticsBudget.Token))
                directories.Add((folder, "Google Fonts cache"));
            environment = await RenderEnvironmentCollector.CaptureAsync(directories, diagnosticsBudget.Token);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException or InvalidDataException)
        { warnings.Add("Die Font-Prüfsummen konnten nicht vollständig erfasst werden."); }
        return new(warnings, environment);
    }

    private static async Task LoadCacheAsync(GoogleFontCache cache, CancellationToken cancellation)
    {
        foreach (var folder in await cache.GetCachedDirectoriesAsync(cancellation))
            foreach (var file in Directory.EnumerateFiles(folder, "*.ttf"))
                FontsLoader.LoadExternalFont(await File.ReadAllBytesAsync(file, cancellation));
    }
}
