using System.Security.Cryptography;
using System.Text.Json;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Rendering;

namespace Konverter.Integration.Tests;

public sealed class RenderEnvironmentTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-font-diagnostics-" + Guid.NewGuid().ToString("N"));

    [Fact]
    public async Task ReportsFontContentsAndSourceWithoutRevealingServerDirectories()
    {
        var nested = Directory.CreateDirectory(Path.Combine(_root, "private-directory", "family")).FullName;
        var bytes = new byte[] { 0, 1, 2, 3 };
        await File.WriteAllBytesAsync(Path.Combine(nested, "Font.TTF"), bytes);
        await File.WriteAllTextAsync(Path.Combine(nested, "OFL.txt"), "license, not a font");
        var result = await RenderEnvironmentCollector.CaptureAsync([(_root, "Google Fonts cache")]);
        var font = Assert.Single(result.ProvidedFontFiles);
        Assert.Equal("Font.TTF", font.FileName);
        Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(bytes)), font.SHA256);
        Assert.Equal("Google Fonts cache", font.Source);
        Assert.NotEmpty(result.Framework);
        Assert.NotEmpty(result.OperatingSystem);
        Assert.NotEmpty(result.Architecture);
        var json = JsonSerializer.Serialize(result);
        Assert.DoesNotContain("private-directory", json);
        Assert.DoesNotContain(_root, json);
        await File.WriteAllBytesAsync(Path.Combine(nested, "Font.TTF"), [4, 5]);
        var changed = await RenderEnvironmentCollector.CaptureAsync([(_root, "Google Fonts cache")]);
        Assert.NotEqual(font.SHA256, Assert.Single(changed.ProvidedFontFiles).SHA256);
    }

    [Fact]
    public async Task MissingOptionalDirectoriesAreEmptyAndCancellationIsHonored()
    {
        var empty = await RenderEnvironmentCollector.CaptureAsync([(_root, "Configured fonts")]);
        Assert.Empty(empty.ProvidedFontFiles);
        Directory.CreateDirectory(_root);
        await File.WriteAllBytesAsync(Path.Combine(_root, "Font.otf"), [1]);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => RenderEnvironmentCollector.CaptureAsync(
            [(_root, "Configured fonts")], cancellation.Token));
    }

    [Fact]
    public void HistoricalResultManifestsRemainReadableWithoutEnvironment()
    {
        const string json = """{"EngineVersion":"old","Licensed":false,"SlideCount":1,"PresentationPath":"presentation.pptx","PreviewPaths":[],"Warnings":[],"ElapsedSeconds":1} """;
        var result = JsonSerializer.Deserialize<RenderResult>(json);
        Assert.NotNull(result);
        Assert.Null(result.Environment);
        Assert.Equal(0, result.PeakWorkingSetBytes);
    }
    public void Dispose() { if (Directory.Exists(_root)) Directory.Delete(_root, true); }
}
