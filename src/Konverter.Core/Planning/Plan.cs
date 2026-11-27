namespace Konverter.Core.Planning;

public enum SlideKind
{
    Titelfolie, Schriftlesung, Predigt, Bildpredigt, Bild,
    Gemeindelied, Bandlied, Musikbeitrag, Gebet, Leer
}

public enum ContentMode { Manual, Song, Psalm, Media }
public enum PresentationTarget { Stream, Beamer }

public sealed record Plan
{
    public Guid Id { get; init; } = Guid.NewGuid();
    public string Name { get; init; } = "Neuer Gottesdienst";
    public bool IsTemplate { get; init; }
    public DateOnly ServiceDate { get; init; } = DateOnly.FromDateTime(DateTime.Today);
    public long Revision { get; init; }
    public DateTimeOffset CreatedAtUtc { get; init; }
    public DateTimeOffset UpdatedAtUtc { get; init; }
    public string CreatedBy { get; init; } = "";
    public DateTimeOffset? ArchivedAtUtc { get; init; }
    public Guid? StreamTemplateVersionId { get; init; }
    public Guid? BeamerTemplateVersionId { get; init; }
    public IReadOnlyList<PlanItem> Items { get; init; } = [];
}

public sealed record PlanItem
{
    public Guid Id { get; init; } = Guid.NewGuid();
    public SlideKind Kind { get; init; }
    public ContentMode Mode { get; init; }
    public string Title { get; init; } = "";
    public string Content { get; init; } = "";
    public string Subtitle { get; init; } = "";
    public string Author { get; init; } = "";
    public string Copyright { get; init; } = "";
    public string SongSelection { get; init; } = "";
    public int? PsalmNumber { get; init; }
    public Guid? AssetVersionId { get; init; }
}

public sealed record LayoutGeometry(double? ContentWidthPt);

public sealed record TargetProfile(
    PresentationTarget Target,
    double WidthPt,
    double HeightPt,
    IReadOnlyDictionary<SlideKind, LayoutGeometry> Layouts)
{
    public bool IsWidescreen => WidthPt >= HeightPt * 1.5;
}
