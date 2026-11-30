namespace Konverter.Core.Planning;

/// <summary>Shared resource limits for every path that accepts or renders plan text.</summary>
public static class PlanContentLimits
{
    public const int MaxItems = 2000;
    public const int MaxTitleCharacters = 500;
    public const int MaxContentCharacters = 100_000;
    public const int MaxMetadataCharacters = 2_000;
    public const int MaxTotalTextCharacters = 2_000_000;

    public static void Validate(IReadOnlyList<PlanItem> items)
    {
        ArgumentNullException.ThrowIfNull(items);
        if (items.Count > MaxItems)
            throw new ArgumentException($"Ein Ablauf darf höchstens {MaxItems} Einträge enthalten.", nameof(items));

        long total = 0;
        foreach (var item in items)
        {
            ArgumentNullException.ThrowIfNull(item);
            ValidateLength(item.Title, MaxTitleCharacters, "Titel");
            ValidateLength(item.Content, MaxContentCharacters, "Inhalt");
            ValidateLength(item.Subtitle, MaxMetadataCharacters, "Untertitel");
            ValidateLength(item.Author, MaxMetadataCharacters, "Autor");
            ValidateLength(item.Copyright, MaxMetadataCharacters, "Copyright");
            ValidateLength(item.SongSelection, MaxMetadataCharacters, "Liedauswahl");
            total += item.Title.Length + item.Content.Length + item.Subtitle.Length + item.Author.Length
                + item.Copyright.Length + item.SongSelection.Length;
            if (total > MaxTotalTextCharacters)
                throw new ArgumentException(
                    $"Die Textmenge eines Ablaufs darf insgesamt höchstens {MaxTotalTextCharacters:N0} Zeichen enthalten.", nameof(items));
        }
    }

    private static void ValidateLength(string value, int maximum, string field)
    {
        if (value is null || value.Length > maximum)
            throw new ArgumentException($"Das Feld „{field}“ darf höchstens {maximum:N0} Zeichen enthalten.");
    }
}
