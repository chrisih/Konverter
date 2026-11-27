using Aspose.Slides;

internal static class RenderFontLoader
{
    public static void LoadConfiguredFonts()
    {
        var configuredDirectory = Environment.GetEnvironmentVariable("KONVERTER_FONT_DIRECTORY");
        var fontDirectory = string.IsNullOrWhiteSpace(configuredDirectory)
            ? Path.Combine(AppContext.BaseDirectory, "fonts", "google")
            : Path.GetFullPath(configuredDirectory);

        if (!Directory.Exists(fontDirectory))
        {
            if (!string.IsNullOrWhiteSpace(configuredDirectory))
                throw new DirectoryNotFoundException($"Das konfigurierte Schriftverzeichnis fehlt: {fontDirectory}");
            return;
        }

        FontsLoader.LoadExternalFonts([fontDirectory]);
    }
}
