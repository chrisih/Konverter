using Konverter.Core.Catalog;

namespace Konverter.Core.Tests;

public sealed class EvtSongCatalogTests
{
    [Theory]
    [InlineData("EG 161, 3,1-2+2", 161, new[] { 1, 2, 3 })]
    [InlineData("EG 152, 1,3–5+9", 152, new[] { 1, 3, 4, 5, 9 })]
    public void SelectionIsSortedAndDeduplicated(string selection, int number, int[] verses)
    {
        var actual = EvtSongCatalog.ParseSelection(selection);
        Assert.Equal(number, actual.SongNumber);
        Assert.Equal(verses, actual.VerseNumbers);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("EG 161")]
    [InlineData("EG 161, 3-1")]
    [InlineData("EG 161, 0")]
    [InlineData("EG 161, 1-2147483647")]
    [InlineData("EG 161, 999999999999999999")]
    [InlineData("EG 999999999999999999, 1")]
    [InlineData("EG 161, ,")]
    public void InvalidSelectionsAreBoundedFormatErrors(string? value) =>
        Assert.Throws<FormatException>(() => EvtSongCatalog.ParseSelection(value));

    [Fact]
    public void EmbeddedDecodedResourceProvidesRealSongAndUmlauts()
    {
        var catalog = new EvtSongCatalog();
        var (song, verses) = catalog.ReadSongSelection("EG 161, 1-3");
        Assert.Equal("Liebster Jesu, wir sind hier, dich und dein Wort anzuhören", song.Title);
        Assert.Equal(new[] { 1, 2, 3 }, verses);
        Assert.Contains("anzuhören", song.Verses[1]);
        Assert.DoesNotContain('\ufffd', song.Verses[1]);
    }

    [Fact]
    public void EmbeddedResourceProvidesPsalmWithMultipleLogicalVerses()
    {
        var psalm = new EvtSongCatalog().ReadPsalm(726);
        Assert.Equal("Psalm 47", psalm.Reference);
        Assert.NotEmpty(psalm.Verses);
        Assert.Contains(psalm.Verses, verse => verse.Contains("Völker", StringComparison.Ordinal));
    }

    [Fact]
    public void InvalidPsalmNumberAndMissingSongAreExplicitErrors()
    {
        var catalog = new EvtSongCatalog();
        Assert.Throws<ArgumentOutOfRangeException>(() => catalog.ReadPsalm(700));
        Assert.Throws<FileNotFoundException>(() => catalog.ReadSong(999999));
    }

    [Fact]
    public void CatalogInstancesDoNotShareSourceCaches()
    {
        var missingFile = Path.Combine(Path.GetTempPath(), $"missing-{Guid.NewGuid():N}.evt");
        Assert.NotNull(new EvtSongCatalog().ReadSong(161));
        Assert.Throws<FileNotFoundException>(() => new EvtSongCatalog(missingFile).ReadSong(161));
    }

    [Theory]
    [InlineData("EG 177.1", "177.1")]
    public void ExistingSubNumbersSelectAllAvailableVerses(string selection, string expectedNumber)
    {
        var (song, verses) = new EvtSongCatalog().ReadSongSelection(selection);
        Assert.Equal(expectedNumber, song.Number);
        Assert.NotEmpty(song.Title);
        Assert.NotEmpty(verses);
        Assert.Equal(song.Verses.Keys.Order(), verses);
    }

    [Fact]
    public void ExistingRecordWithoutSupportedTextReportsCatalogError()
    {
        // The record exists in the embedded data, but the legacy parser finds no supported song text.
        Assert.Throws<InvalidDataException>(() => new EvtSongCatalog().ReadSongSelection("EG 178.2"));
    }
}
