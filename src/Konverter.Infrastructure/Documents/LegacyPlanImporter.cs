using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Konverter.Core.Planning;

namespace Konverter.Infrastructure.Documents;

public sealed record LegacyImportRow(int Number, string OriginalKind, PlanItem? Item, string? MediaReference,
    IReadOnlyList<string> Warnings, string? Error);
public sealed record LegacyImportReport(string Worksheet, IReadOnlyList<LegacyImportRow> Rows);

/// <summary>Reads workbook data only. Never evaluates formulas, macros or external connections.</summary>
public sealed class LegacyPlanImporter
{
    public const long MaxBytes = 8 * 1024 * 1024;
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public async Task<LegacyImportReport> ReadAsync(Stream input, string name, CancellationToken cancellationToken = default)
    {
        if (Path.GetExtension(name).ToLowerInvariant() is not (".xlsx" or ".xlsm"))
            throw new InvalidDataException("Bitte eine XLSX- oder XLSM-Datei verwenden. Binäre XLS-Dateien werden nicht unterstützt.");
        using var bytes = new MemoryStream();
        var buffer = new byte[81920];
        int read;
        while ((read = await input.ReadAsync(buffer, cancellationToken)) > 0)
        {
            if (bytes.Length + read > MaxBytes) throw new InvalidDataException("Die Arbeitsmappe überschreitet 8 MiB.");
            await bytes.WriteAsync(buffer.AsMemory(0, read), cancellationToken);
        }
        bytes.Position = 0;
        try
        {
            using var zip = new ZipArchive(bytes, ZipArchiveMode.Read);
            if (zip.Entries.Count > 5000 || zip.Entries.Sum(e => e.Length) > 64L * 1024 * 1024
                || zip.Entries.Select(e => e.FullName).Distinct(StringComparer.OrdinalIgnoreCase).Count() != zip.Entries.Count
                || zip.Entries.Any(e => e.FullName.Contains('\\') || e.FullName.StartsWith('/') || e.FullName.Split('/').Any(p => p is ".." or ".")))
                throw new InvalidDataException("Ungültige oder zu große Arbeitsmappe.");
            var sheets = Xml(zip, "xl/workbook.xml").Descendants(S + "sheet").ToArray();
            var sheet = sheets.SingleOrDefault(e => string.Equals((string?)e.Attribute("name"), "Ablauf", StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidDataException("Das bekannte Arbeitsblatt „Ablauf“ fehlt.");
            var sheetId = (string?)sheet.Attribute(R + "id");
            var relationship = Xml(zip, "xl/_rels/workbook.xml.rels").Root?.Elements()
                .SingleOrDefault(e => (string?)e.Attribute("Id") == sheetId);
            var target = (string?)relationship?.Attribute("Target");
            if (relationship is null || (string?)relationship.Attribute("TargetMode") == "External" || string.IsNullOrEmpty(target))
                throw new InvalidDataException("Die Arbeitsblattbeziehung ist ungültig.");
            var path = target.StartsWith('/') ? target[1..] : "xl/" + target;
            if (path.Contains(':') || path.Contains('\\') || path.Split('/').Any(p => p is ".." or "."))
                throw new InvalidDataException("Ungültiger Arbeitsblattpfad.");
            var strings = zip.GetEntry("xl/sharedStrings.xml") is null ? []
                : Xml(zip, "xl/sharedStrings.xml").Descendants(S + "si").Select(Text).ToArray();
            var rows = new List<LegacyImportRow>();
            var seen = new HashSet<int>();
            foreach (var row in Xml(zip, path).Descendants(S + "row"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!int.TryParse((string?)row.Attribute("r"), out var number) || number < 1 || number > 10000 || !seen.Add(number))
                    throw new InvalidDataException("Ungültige oder doppelte Zeilennummer.");
                if (number < 4) continue;
                var values = new Dictionary<char, string>();
                var warnings = new List<string>();
                string? error = null;
                foreach (var cell in row.Elements(S + "c"))
                {
                    var address = (string?)cell.Attribute("r") ?? "";
                    if (address.Length < 2 || address[0] is < 'B' or > 'G' || address[1..] != number.ToString()) continue;
                    var value = (string?)cell.Element(S + "v") ?? "";
                    var type = (string?)cell.Attribute("t");
                    if (cell.Element(S + "f") is not null)
                    {
                        if (cell.Element(S + "v") is null || value.Length == 0) error = "Formel ohne gespeicherten Ergebniswert; bitte in Excel neu berechnen oder die Zeile ausschließen.";
                        else warnings.Add($"{address}: gespeicherter Formelwert, nicht neu berechnet.");
                    }
                    if (type == "e") error = $"{address}: Excel-Fehlerwert {value}.";
                    if (type == "s")
                    {
                        if (!int.TryParse(value, out var index) || index < 0 || index >= strings.Length) throw new InvalidDataException("Ungültiger Textverweis.");
                        value = strings[index];
                    }
                    else if (type == "inlineStr") value = Text(cell.Element(S + "is"));
                    if (!values.TryAdd(address[0], value)) throw new InvalidDataException("Doppelte Zelladresse.");
                }
                if (values.Values.All(string.IsNullOrWhiteSpace)) continue;
                string V(char column) => values.GetValueOrDefault(column, "");
                var originalKind = V('B').Trim();
                PlanItem? item = null;
                string? media = null;
                if (!Enum.TryParse<SlideKind>(originalKind, true, out var kind) || !Enum.IsDefined(kind) || int.TryParse(originalKind, out _))
                    error = "Unbekannter oder fehlender Folientyp. Zeile prüfen und ausdrücklich ausschließen.";
                else
                {
                    // The desktop converter used the title when Excel's content cell was empty/null.
                    var content = string.IsNullOrEmpty(V('C')) ? V('D') : V('C');
                    if (kind is SlideKind.Bild or SlideKind.Bildpredigt or SlideKind.Bandlied)
                    { media = content; warnings.Add("Medienquelle bitte einer hochgeladenen Dateiversion zuordnen; lokale Pfade werden nicht geöffnet."); }
                    if (kind is SlideKind.Gemeindelied or SlideKind.Gebet)
                        warnings.Add("Als manueller Text übernommen. Automatische Katalogauflösung nur bewusst aktivieren; ausgeschriebene Folgezeilen dann ausschließen.");
                    item = new() { Kind = kind, Mode = media is not null ? ContentMode.Media : ContentMode.Manual,
                        Title = V('D'), Content = content, Subtitle = V('E'), Author = V('F'), Copyright = V('G'), SongSelection = V('E') };
                }
                if (number > 199) warnings.Add("Diese Zeile lag außerhalb des bisherigen Bereichs B4:G199 und wird ebenfalls angeboten.");
                rows.Add(new(number, originalKind, item, media, warnings, error));
                if (rows.Count > 2000) throw new InvalidDataException("Mehr als 2000 Ablaufzeilen werden nicht unterstützt.");
            }
            if (rows.Count == 0) throw new InvalidDataException("Keine Ablaufzeilen gefunden.");
            try { PlanContentLimits.Validate(rows.Where(r => r.Item is not null).Select(r => r.Item!).ToArray()); }
            catch (ArgumentException ex) { throw new InvalidDataException(ex.Message, ex); }
            return new("Ablauf", rows.OrderBy(r => r.Number).ToArray());
        }
        catch (Exception ex) when (ex is XmlException or FormatException or InvalidOperationException)
        { throw new InvalidDataException("Die Arbeitsmappe enthält eine ungültige Dokumentstruktur.", ex); }
    }

    private static string Text(XElement? element) => string.Concat(element?.Descendants(S + "t").Select(t => t.Value) ?? []);
    private static XDocument Xml(ZipArchive zip, string name)
    {
        using var stream = (zip.GetEntry(name) ?? throw new InvalidDataException($"Dokumentbestandteil fehlt: {name}")).Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 16 * 1024 * 1024 });
        return XDocument.Load(reader);
    }
}
