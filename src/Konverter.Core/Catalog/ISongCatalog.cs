namespace Konverter.Core.Catalog;

public interface ISongCatalog
{
    Gemeindelied ReadSong(int songNumber);
    (Gemeindelied Song, IReadOnlyList<int> VerseNumbers) ReadSongSelection(string? value);
    Psalm ReadPsalm(int egNumber);
}
