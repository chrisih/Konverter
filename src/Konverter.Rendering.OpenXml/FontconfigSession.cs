using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace Konverter.Rendering.OpenXml;

/// <summary>Worker-local Fontconfig configuration; does not install fonts into the operating system.</summary>
public sealed class FontconfigSession : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "konverter-fonts-" + Guid.NewGuid().ToString("N"));
    private readonly string? _previous = Environment.GetEnvironmentVariable("FONTCONFIG_FILE");
    public FontconfigSession() => Directory.CreateDirectory(_directory);

    public void Configure(IEnumerable<string> directories)
    {
        var root = new XElement("fontconfig", new XElement("include", "/etc/fonts/fonts.conf"),
            new XElement("cachedir", Path.Combine(_directory, "cache")),
            directories.Where(Directory.Exists).Distinct(StringComparer.Ordinal).Select(d => new XElement("dir", Path.GetFullPath(d))));
        var path = Path.Combine(_directory, "fonts.conf");
        new XDocument(root).Save(path);
        Environment.SetEnvironmentVariable("FONTCONFIG_FILE", path);
        var installed = InstalledFamilies();
        foreach (var (original, fallback) in new[] { ("Arial", "Arimo"), ("KG Broken Vessels Sketch", "Montserrat") })
            if (!installed.Contains(original))
                root.Add(new XElement("alias", new XElement("family", original),
                    new XElement("prefer", new XElement("family", fallback))));
        new XDocument(root).Save(path);
    }

    public IReadOnlyList<string> Missing(IEnumerable<string> paths)
    {
        var installed = InstalledFamilies();
        return RequiredFonts(paths).Where(f => !installed.Contains(f)).ToArray();
    }

    private static HashSet<string> InstalledFamilies() => NativeCommand.Run("fc-list", ["--format", "%{family}\n"], 10)
        .Split(['\n', ','], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
        .ToHashSet(StringComparer.OrdinalIgnoreCase);

    public IReadOnlyList<string> Substitutions(IEnumerable<string> paths) => Missing(paths)
        .Select(f => $"Schrift ersetzt: {f} → {NativeCommand.Run("fc-match", ["--format", "%{family}", "--", f], 5)}").ToArray();

    public static IReadOnlyList<string> RequiredFonts(IEnumerable<string> paths)
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var fonts = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in paths.Distinct(StringComparer.Ordinal))
        {
            OpenXmlPresentationBuilder.Validate(path);
            using var zip = ZipFile.OpenRead(path);
            foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("ppt/", StringComparison.Ordinal)
                && e.FullName.EndsWith(".xml", StringComparison.Ordinal)))
            {
                using var stream = entry.Open();
                using var reader = XmlReader.Create(stream, new XmlReaderSettings
                { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 10 * 1024 * 1024 });
                var xml = XDocument.Load(reader);
                // Skip theme fallback lists for unused scripts, but include explicit and Latin theme fonts.
                fonts.UnionWith(xml.Descendants().Where(e => e.Name == a + "latin" || e.Name == a + "ea"
                    || e.Name == a + "cs" || e.Name == a + "sym").Attributes("typeface")
                    .Select(f => f.Value).Where(f => !string.IsNullOrWhiteSpace(f) && !f.StartsWith('+')));
            }
        }
        return fonts.ToArray();
    }

    public void Dispose()
    {
        Environment.SetEnvironmentVariable("FONTCONFIG_FILE", _previous);
        Directory.Delete(_directory, recursive: true);
    }
}
