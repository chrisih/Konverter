using Konverter.Infrastructure.Rendering;
using Konverter.Rendering.OpenXml;
using Konverter.Core.Rendering;

internal static class RenderFontLoader
{
    internal sealed record PreparedFonts(IReadOnlyList<string> Warnings, RenderEnvironment? Environment);

    public static async Task<PreparedFonts> PrepareAsync(IEnumerable<string> presentationPaths, FontconfigSession fonts)
    {
        var paths = presentationPaths.Distinct(StringComparer.Ordinal).ToArray();
        var cachePath = Environment.GetEnvironmentVariable("KONVERTER_GOOGLE_FONT_CACHE")
            ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Konverter", "google-font-cache");
        using var handler = new HttpClientHandler { AllowAutoRedirect = false };
        using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(8) };
        var cache = new GoogleFontCache(client, cachePath);
        var warnings = new List<string>();
        var directories = new List<(string Path, string Source)>
        { (Path.Combine(AppContext.BaseDirectory, "fonts", "google"), "Bundled Google Fonts") };
        var configured = Environment.GetEnvironmentVariable("KONVERTER_FONT_DIRECTORY");
        if (!string.IsNullOrWhiteSpace(configured))
        {
            if (!Directory.Exists(configured)) throw new DirectoryNotFoundException("Das konfigurierte Schriftverzeichnis fehlt.");
            directories.Add((configured, "Configured fonts"));
        }
        using var budget = new CancellationTokenSource(TimeSpan.FromSeconds(25));
        try
        {
            foreach (var folder in await cache.GetCachedDirectoriesAsync(budget.Token))
                directories.Add((folder, "Google Fonts cache"));
            fonts.Configure(directories.Select(d => d.Path));
            var missing = fonts.Missing(paths);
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
        using var localBudget = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        try
        {
            foreach (var folder in await cache.GetCachedDirectoriesAsync(localBudget.Token))
                if (!directories.Any(d => d.Path == folder)) directories.Add((folder, "Google Fonts cache"));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException)
        { warnings.Add("Google-Font-Cache konnte nicht vollständig geladen werden."); }
        fonts.Configure(directories.Select(d => d.Path));
        warnings.AddRange(fonts.Substitutions(paths));
        RenderEnvironment? environment = null;
        using var diagnosticsBudget = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        try { environment = await RenderEnvironmentCollector.CaptureAsync(directories, diagnosticsBudget.Token); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException or InvalidDataException)
        { warnings.Add("Die Font-Prüfsummen konnten nicht vollständig erfasst werden."); }
        return new(warnings, environment);
    }
}
