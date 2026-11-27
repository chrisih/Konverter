using Konverter.Core.Catalog;

namespace Konverter.Core.Planning;

public sealed record SlideDescription(
    Guid SourceItemId, SlideKind Layout, string Title, string Content,
    string Subtitle, string Author, string Copyright, Guid? AssetVersionId = null);

public sealed record CompilationIssue(Guid ItemId, string Message);

public sealed record CompilationResult(
    IReadOnlyList<SlideDescription> Slides, IReadOnlyList<CompilationIssue> Issues)
{
    public bool IsValid => Issues.Count == 0;
}

public interface IPlanCompiler
{
    CompilationResult Compile(Plan plan, TargetProfile profile);
}

/// <summary>Produces semantic slides; media descriptions are expanded by the document adapter.</summary>
public sealed class PlanCompiler(ISongCatalog catalog) : IPlanCompiler
{
    public CompilationResult Compile(Plan plan, TargetProfile profile)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(profile);
        if (!double.IsFinite(profile.WidthPt) || !double.IsFinite(profile.HeightPt)
            || profile.WidthPt <= 0 || profile.HeightPt <= 0)
            throw new ArgumentException("Die Folienmaße müssen positiv und endlich sein.", nameof(profile));

        var slides = new List<SlideDescription>();
        var issues = new List<CompilationIssue>();
        foreach (var item in plan.Items)
        {
            if (!profile.Layouts.TryGetValue(item.Kind, out var geometry))
            {
                issues.Add(new(item.Id, $"Das Layout '{item.Kind}' fehlt in der Vorlage."));
                continue;
            }

            try
            {
                // Compile each item atomically: an invalid verse must not publish a partial song.
                slides.AddRange(CompileItem(item, profile, geometry));
            }
            catch (Exception ex) when (ex is FormatException or InvalidDataException
                                       or FileNotFoundException or ArgumentOutOfRangeException)
            {
                issues.Add(new(item.Id, ex.Message));
            }
        }

        return new(slides.AsReadOnly(), issues.AsReadOnly());
    }

    private List<SlideDescription> CompileItem(PlanItem item, TargetProfile profile, LayoutGeometry geometry)
    {
        SlideDescription Describe(string title, string content, string subtitle) =>
            new(item.Id, item.Kind, title, NormalizeLines(content), subtitle,
                item.Author, item.Copyright, item.AssetVersionId);

        if (item.Mode == ContentMode.Song)
        {
            if (item.Kind != SlideKind.Gemeindelied)
                throw new FormatException("Automatische Liedtexte benötigen den Typ Gemeindelied.");
            var (song, selection) = catalog.ReadSongSelection(item.SongSelection);
            if (selection.Count == 0)
                throw new FormatException("Bitte mindestens eine Strophe auswählen.");
            var title = string.IsNullOrWhiteSpace(song.Title) ? item.Title : song.Title;
            var result = new List<SlideDescription>
            {
                Describe(title, profile.IsWidescreen ? "" : title, item.Subtitle)
            };
            foreach (var number in selection)
            {
                if (!song.Verses.TryGetValue(number, out var text))
                    throw new FormatException($"Vers {number} wurde nicht für EG {song.Number} gefunden.");
                var content = $"{number}) {NormalizeLines(text)}";
                if (profile.IsWidescreen && geometry.ContentWidthPt >= profile.WidthPt * 0.6)
                    content = JoinAlternatingLines(content);
                result.Add(Describe(title, content, $"Vers {number}"));
            }
            return result;
        }

        if (item.Mode == ContentMode.Psalm)
        {
            if (item.Kind != SlideKind.Gebet || item.PsalmNumber is not > 700)
                throw new FormatException("Automatische Psalmen benötigen den Typ Gebet und eine EG-Nummer über 700.");
            var psalm = catalog.ReadPsalm(item.PsalmNumber.Value);
            var result = new List<SlideDescription>
            {
                Describe(psalm.Reference, profile.IsWidescreen ? "" : psalm.Reference, item.Subtitle)
            };
            foreach (var group in psalm.Verses.Chunk(4))
                result.Add(Describe(psalm.Reference, string.Join("\n\n", group), item.Subtitle));
            return result;
        }

        if (item.Mode == ContentMode.Media)
        {
            if (item.Kind is not (SlideKind.Bandlied or SlideKind.Bildpredigt or SlideKind.Bild))
                throw new FormatException("Für diesen Folientyp ist keine Medienquelle vorgesehen.");
            if (item.AssetVersionId is null)
                throw new FormatException("Bitte eine Datei aus der Medienbibliothek zuordnen.");
            return [Describe(item.Title, item.Content, item.Subtitle)];
        }

        if (item.Mode != ContentMode.Manual)
            throw new FormatException("Unbekannter Inhaltsmodus.");
        if (item.Kind is SlideKind.Bandlied or SlideKind.Bildpredigt or SlideKind.Bild)
            throw new FormatException("Dieser Folientyp benötigt eine zugeordnete Medienquelle.");
        return [Describe(item.Title, item.Content, item.Subtitle)];
    }

    private static string NormalizeLines(string value) => value.Replace("\r\n", "\n").Replace('\r', '\n');

    private static string JoinAlternatingLines(string value)
    {
        var lines = value.Split('\n');
        return string.Concat(lines.Select((line, i) =>
            line + (i == lines.Length - 1 ? "" : i % 2 == 0 ? " " : "\n")));
    }
}
