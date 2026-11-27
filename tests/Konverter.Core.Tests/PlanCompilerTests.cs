using Konverter.Core.Catalog;
using Konverter.Core.Planning;

namespace Konverter.Core.Tests;

public sealed class PlanCompilerTests
{
    private readonly PlanCompiler _compiler = new(new TestCatalog());

    private static TargetProfile Profile(double width = 960, double height = 540, double contentWidth = 900) =>
        new(PresentationTarget.Stream, width, height,
            Enum.GetValues<SlideKind>().ToDictionary(k => k, _ => new LayoutGeometry(contentWidth)));

    private CompilationResult Compile(PlanItem item, TargetProfile? profile = null) =>
        _compiler.Compile(new() { Items = [item] }, profile ?? Profile());

    [Fact]
    public void SongExpandsToIntroAndSelectedVersesWithWideLineWrapping()
    {
        var result = Compile(new() { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 3,1,1", Subtitle = "EG 161" });
        Assert.True(result.IsValid);
        Assert.Equal(3, result.Slides.Count);
        Assert.Equal("", result.Slides[0].Content);
        Assert.Equal("Katalogtitel", result.Slides[0].Title);
        Assert.Equal("Vers 1", result.Slides[1].Subtitle);
        Assert.Equal("1) eins zwei\ndrei vier", result.Slides[1].Content);
        Assert.Equal("Vers 3", result.Slides[2].Subtitle);
    }

    [Theory]
    [InlineData(720, 540, 710)]
    [InlineData(960, 540, 575.99)]
    public void SongPreservesLinesForNarrowSlideOrContentBox(double width, double height, double contentWidth)
    {
        var result = Compile(new() { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 1" }, Profile(width, height, contentWidth));
        Assert.True(result.IsValid);
        Assert.Equal("1) eins\nzwei\ndrei\nvier", result.Slides[1].Content);
        Assert.Equal(width < height * 1.5 ? "Katalogtitel" : "", result.Slides[0].Content);
    }

    [Fact]
    public void LineWrappingIncludesExactAspectAndWidthBoundaries()
    {
        var result = Compile(new() { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 1" }, Profile(900, 600, 540));
        Assert.Equal("1) eins zwei\ndrei vier", result.Slides[1].Content);
    }

    [Fact]
    public void InvalidVerseDoesNotPublishPartialSong()
    {
        var item = new PlanItem { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Song, SongSelection = "EG 161, 1,99" };
        var result = Compile(item);
        Assert.False(result.IsValid);
        Assert.Empty(result.Slides);
        Assert.Equal(item.Id, Assert.Single(result.Issues).ItemId);
    }

    [Theory]
    [InlineData(1, 2)]
    [InlineData(4, 2)]
    [InlineData(5, 3)]
    [InlineData(9, 4)]
    public void PsalmsHaveIntroAndGroupsOfAtMostFourVerses(int verseCount, int expectedSlides)
    {
        var compiler = new PlanCompiler(new TestCatalog(verseCount));
        var item = new PlanItem { Kind = SlideKind.Gebet, Mode = ContentMode.Psalm, PsalmNumber = 726 };
        var result = compiler.Compile(new() { Items = [item] }, Profile());
        Assert.True(result.IsValid);
        Assert.Equal(expectedSlides, result.Slides.Count);
        Assert.Equal("Psalm 47", result.Slides[0].Title);
        Assert.Equal("", result.Slides[0].Content);
        Assert.Contains("    Antwort", result.Slides[1].Content);
    }

    [Fact]
    public void ManualSongTextIsNeverExpanded()
    {
        var result = Compile(new() { Kind = SlideKind.Gemeindelied, Mode = ContentMode.Manual, Content = "Schon ausgeschriebene Strophe", SongSelection = "EG 161, 1-3" });
        Assert.True(result.IsValid);
        Assert.Equal("Schon ausgeschriebene Strophe", Assert.Single(result.Slides).Content);
    }

    [Fact]
    public void UnknownLayoutAndMissingMediaAreErrors()
    {
        Assert.False(Compile(new() { Kind = (SlideKind)999 }).IsValid);
        Assert.False(Compile(new() { Kind = SlideKind.Bandlied, Mode = ContentMode.Media }).IsValid);
        Assert.False(Compile(new() { Kind = SlideKind.Bild, Mode = ContentMode.Manual }).IsValid);
    }

    [Fact]
    public void MediaDescriptionsRetainAssetVersionForRendererExpansion()
    {
        var asset = Guid.NewGuid();
        var result = Compile(new() { Kind = SlideKind.Bildpredigt, Mode = ContentMode.Media, AssetVersionId = asset });
        Assert.True(result.IsValid);
        Assert.Equal(asset, Assert.Single(result.Slides).AssetVersionId);
    }

    [Fact]
    public void CompilerPreservesOrderAndAllMetadataAndIsDeterministic()
    {
        var items = new[]
        {
            new PlanItem { Kind = SlideKind.Titelfolie, Title = "Gottesdienst", Author = "Autor", Copyright = "Copyright", Subtitle = "Datum", Content = "a\r\nb" },
            new PlanItem { Kind = SlideKind.Leer }
        };
        var plan = new Plan { Items = items };
        var first = _compiler.Compile(plan, Profile());
        var second = _compiler.Compile(plan, Profile());
        Assert.True(first.IsValid);
        Assert.Equal(first.Slides, second.Slides);
        Assert.Equal(items.Select(i => i.Id), first.Slides.Select(s => s.SourceItemId));
        Assert.Equal("a\nb", first.Slides[0].Content);
        Assert.Equal("Autor", first.Slides[0].Author);
        Assert.Equal("Copyright", first.Slides[0].Copyright);
        Assert.Equal("Datum", first.Slides[0].Subtitle);
    }

    private sealed class TestCatalog(int psalmVerseCount = 5) : ISongCatalog
    {
        public IReadOnlyList<SongSummary> Search(string? query) => [];
        public Gemeindelied ReadSong(int songNumber) => new(songNumber.ToString(), "Katalogtitel",
            new Dictionary<int, string> { [1] = "eins\r\nzwei\r\ndrei\r\nvier", [3] = "Strophe drei" });

        public (Gemeindelied Song, IReadOnlyList<int> VerseNumbers) ReadSongSelection(string? value)
        {
            var (song, verses) = EvtSongCatalog.ParseSelection(value);
            return (ReadSong(song), verses);
        }

        public Psalm ReadPsalm(int egNumber) => new("Psalm 47",
            Enumerable.Range(1, psalmVerseCount).Select(i => $"Vers {i}\n    Antwort").ToArray());
    }
}
