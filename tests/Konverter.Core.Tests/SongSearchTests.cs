using Konverter.Core.Catalog;
namespace Konverter.Core.Tests;
public sealed class SongSearchTests
{
    [Fact]
    public void SearchFindsRealTitlesAndOnlyOffersResolvableSongs()
    {
        var catalog = new EvtSongCatalog();
        var title = catalog.Search("Liebster Jesu");
        var found = Assert.Single(title, s => s.Number == "161");
        Assert.Contains(3, found.Verses);
        Assert.Contains(catalog.Search("EG 161"), s => s.Number == "161");
        Assert.All(title, song => Assert.NotEmpty(catalog.ReadSongSelection("EG " + song.Number
            + (song.Number.Contains('.') ? "" : ", " + string.Join(",", song.Verses))).Song.Verses));
        Assert.Empty(catalog.Search(new string('x', 101)));
        Assert.Empty(catalog.Search("   "));
        Assert.True(catalog.Search("Jesus").Count <= 20);
    }
}
