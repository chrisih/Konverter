using System.Runtime.InteropServices;
using System.Security.Cryptography;
using Konverter.Core.Rendering;

namespace Konverter.Infrastructure.Rendering;

/// <summary>Records supplied font files, not every system/embedded font or the engine's font selection.</summary>
public static class RenderEnvironmentCollector
{
    public static async Task<RenderEnvironment> CaptureAsync(IEnumerable<(string Path, string Source)> directories,
        CancellationToken cancellation = default)
    {
        var files = new List<RenderFontFile>();
        foreach (var (path, source) in directories)
        {
            if (!Directory.Exists(path)) continue;
            var options = new EnumerationOptions { RecurseSubdirectories = true, AttributesToSkip = FileAttributes.ReparsePoint,
                IgnoreInaccessible = false };
            foreach (var file in Directory.EnumerateFiles(path, "*", options)
                .Where(f => Path.GetExtension(f).ToLowerInvariant() is ".ttf" or ".otf" or ".ttc")
                .Order(StringComparer.Ordinal))
            {
                cancellation.ThrowIfCancellationRequested();
                if (files.Count >= 512) throw new InvalidDataException("Mehr als 512 bereitgestellte Fontdateien.");
                await using var stream = File.OpenRead(file);
                var hash = Convert.ToHexStringLower(await SHA256.HashDataAsync(stream, cancellation));
                files.Add(new(Path.GetFileName(file), hash, source));
            }
        }
        return new(RuntimeInformation.FrameworkDescription, RuntimeInformation.OSDescription,
            RuntimeInformation.ProcessArchitecture.ToString(), files.Distinct().ToArray());
    }
}
