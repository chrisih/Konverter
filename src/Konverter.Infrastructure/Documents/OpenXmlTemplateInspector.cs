using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Konverter.Core.Assets;
using Konverter.Core.Planning;

namespace Konverter.Infrastructure.Documents;

/// <summary>Inspects Open XML packages without Office or a native renderer.</summary>
public sealed class OpenXmlTemplateInspector : ITemplateInspector
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public TemplateManifest Inspect(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        ValidatePackage(zip);
        var presentation = ReadXml(zip, "ppt/presentation.xml");
        var size = presentation.Root?.Element(P + "sldSz") ?? throw new InvalidDataException("Folienmaße fehlen.");
        var width = (double?)size.Attribute("cx") / 12700;
        var height = (double?)size.Attribute("cy") / 12700;
        if (width is not > 0 or > 10000 || height is not > 0 or > 10000)
            throw new InvalidDataException("Ungültige Folienmaße.");

        var layouts = new List<LayoutInfo>();
        var presentationLinks = Relationships(zip, "ppt/presentation.xml");
        foreach (var masterId in presentation.Descendants(P + "sldMasterId"))
        {
            var masterPath = ResolveLink(presentationLinks, (string?)masterId.Attribute(R + "id"));
            var master = ReadXml(zip, masterPath);
            var links = Relationships(zip, masterPath);
            foreach (var layoutId in master.Descendants(P + "sldLayoutId"))
            {
                var layoutPath = ResolveLink(links, (string?)layoutId.Attribute(R + "id"));
                var layout = ReadXml(zip, layoutPath);
                var name = (string?)layout.Root?.Element(P + "cSld")?.Attribute("name");
                if (string.IsNullOrWhiteSpace(name)) throw new InvalidDataException("Ein Layout hat keinen Namen.");
                var placeholders = new List<PlaceholderInfo>();
                foreach (var shape in layout.Descendants(P + "sp"))
                {
                    var ph = shape.Descendants(P + "ph").FirstOrDefault();
                    if (ph is null) continue;
                    var properties = shape.Descendants(P + "cNvPr").FirstOrDefault();
                    var extent = shape.Element(P + "spPr")?.Element(A + "xfrm")?.Element(A + "ext");
                    placeholders.Add(new((string?)properties?.Attribute("name") ?? "", (uint?)ph.Attribute("idx") ?? 0,
                        (string?)ph.Attribute("type"), (double?)extent?.Attribute("cx") / 12700));
                }
                layouts.Add(new(name, placeholders));
            }
        }
        if (layouts.Count == 0 || !layouts.Any(l => Enum.TryParse<SlideKind>(l.Name, true, out var kind) && Enum.IsDefined(kind)))
            throw new InvalidDataException("Die Vorlage enthält keine unterstützten Layouts.");
        if (layouts.Select(l => l.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != layouts.Count)
            throw new InvalidDataException("Layoutnamen müssen innerhalb einer Vorlage eindeutig sein.");
        var fonts = zip.Entries.Where(e => e.FullName.StartsWith("ppt/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal))
            .SelectMany(e => ReadXml(zip, e.FullName).Descendants().Attributes("typeface").Select(a => a.Value))
            .Where(f => !string.IsNullOrWhiteSpace(f) && !f.StartsWith('+')).Distinct(StringComparer.OrdinalIgnoreCase).Order().ToArray();
        return new(width.Value, height.Value, layouts, fonts);
    }

    public static void ValidatePackage(ZipArchive zip)
    {
        if (zip.Entries.Count > 5000 || zip.Entries.Sum(e => e.Length) > 256L * 1024 * 1024)
            throw new InvalidDataException("Das entpackte Dokument ist zu groß.");
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in zip.Entries)
        {
            if (!names.Add(entry.FullName) || entry.FullName.Contains('\\') || entry.FullName.StartsWith('/')
                || entry.FullName.Split('/').Any(p => p is ".." or "."))
                throw new InvalidDataException("Das Dokument enthält ungültige oder doppelte Paketpfade.");
            if (entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                var rels = ReadXml(zip, entry.FullName);
                if (rels.Root?.Elements().Any(e => string.Equals((string?)e.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) == true)
                    throw new InvalidDataException("Externe Verknüpfungen sind nicht erlaubt. Bitte die Inhalte in die Datei einbetten.");
            }
            if (entry.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Präsentationen mit Makros werden nicht unterstützt.");
        }
        var types = ReadXml(zip, "[Content_Types].xml");
        if (!types.Descendants().Any(e => ((string?)e.Attribute("ContentType")) is
            "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml" or
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"))
            throw new InvalidDataException("Keine unterstützte PowerPoint-Datei.");
        _ = ReadXml(zip, "ppt/presentation.xml");
    }

    private static XDocument ReadXml(ZipArchive zip, string name)
    {
        var entry = zip.GetEntry(name) ?? throw new InvalidDataException($"Dokumentbestandteil fehlt: {name}");
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings
        { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 10 * 1024 * 1024 });
        return XDocument.Load(reader);
    }

    private static Dictionary<string, string> Relationships(ZipArchive zip, string part)
    {
        var split = part.LastIndexOf('/');
        var folder = split < 0 ? "" : part[..(split + 1)];
        var filename = part[(split + 1)..];
        var root = ReadXml(zip, folder + "_rels/" + filename + ".rels").Root
            ?? throw new InvalidDataException("Beziehungen fehlen.");
        var links = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var relationship in root.Elements())
        {
            var id = (string?)relationship.Attribute("Id");
            var target = (string?)relationship.Attribute("Target");
            if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(target)
                || !links.TryAdd(id, ResolvePath(folder, target)))
                throw new InvalidDataException("Ungültige oder doppelte Dokumentbeziehung.");
        }
        return links;
    }

    private static string ResolveLink(Dictionary<string, string> links, string? id) =>
        id is not null && links.TryGetValue(id, out var path) ? path : throw new InvalidDataException("Eine Layoutbeziehung fehlt.");

    private static string ResolvePath(string folder, string target)
    {
        if (target.Contains(':') || target.Contains('\\') || target.Contains('%'))
            throw new InvalidDataException("Ungültiger Beziehungspfad.");
        var parts = new List<string>();
        foreach (var part in (target.StartsWith('/') ? target[1..] : folder + target).Split('/'))
        {
            if (part is "" or ".") continue;
            if (part == "..")
            {
                if (parts.Count == 0) throw new InvalidDataException("Beziehung verlässt das Dokument.");
                parts.RemoveAt(parts.Count - 1);
            }
            else parts.Add(part);
        }
        return string.Join('/', parts);
    }
}
