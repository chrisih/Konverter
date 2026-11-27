namespace Konverter.Core.Catalog;

public interface ISongCatalog
{
    IReadOnlyList<SongSummary> Search(string? query);
    Gemeindelied ReadSong(int songNumber);
    (Gemeindelied Song, IReadOnlyList<int> VerseNumbers) ReadSongSelection(string? value);
    Psalm ReadPsalm(int egNumber);
}
public sealed record SongSummary(string Number, string Title, IReadOnlyList<int> Verses);
