using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Konverter.Infrastructure.Storage;

namespace Konverter.Infrastructure.Rendering;

/// <summary>Downloads exact families, all advertised TTF styles and licenses from google/fonts.</summary>
public sealed class GoogleFontCache(HttpClient client, string directory)
{
    private const string Origin = "https://raw.githubusercontent.com/google/fonts/main/";
    private const int MaxFileBytes = 16 * 1024 * 1024;
    private readonly string _root = Path.GetFullPath(directory);
    public sealed record CachedFile(string Name, string Sha256);
    public sealed record Manifest(string Family, string Source, IReadOnlyList<CachedFile> Files);

    public async Task<string?> EnsureAsync(string family, CancellationToken cancellation = default)
    {
        var key = FamilyKey(family);
        if (key is null) return null;
        Directory.CreateDirectory(_root);
        var folder = Path.Combine(_root, key);
        if (await IsValidAsync(folder, family, cancellation)) return folder;
        // Separate target workers share this cache; never expose partial downloads as a usable family.
        await using var gate = await LockAsync(Path.Combine(_root, key + ".lock"), cancellation);
        if (await IsValidAsync(folder, family, cancellation)) return folder;
        foreach (var licenseRoot in new[] { "ofl", "apache", "ufl" })
        {
            var source = Origin + licenseRoot + "/" + key + "/";
            var metadata = await ReadAsync(source + "METADATA.pb", 256 * 1024, cancellation);
            if (metadata is null) continue;
            var text = Encoding.UTF8.GetString(metadata);
            var name = Regex.Match(text, "\\Aname: \\\"([^\\\"]+)\\\"", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
            if (!name.Success || !string.Equals(name.Groups[1].Value, family.Trim(), StringComparison.OrdinalIgnoreCase)) continue;
            var files = Regex.Matches(text, "(?m)^\\s*filename: \\\"([^\\\"]+)\\\"", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1))
                .Select(m => m.Groups[1].Value).Distinct(StringComparer.Ordinal).ToArray();
            if (files.Length is < 1 or > 32 || files.Any(f => !SafeFontFile(f))) throw new InvalidDataException("Ungültige Google-Font-Metadaten.");
            byte[]? license = null;
            var licenseName = "";
            foreach (var candidate in licenseRoot == "ofl" ? new[] { "OFL.txt" } : licenseRoot == "apache" ? new[] { "LICENSE.txt" } : new[] { "LICENCE.txt", "UFL.txt", "LICENSE.txt" })
            {
                license = await ReadAsync(source + candidate, 256 * 1024, cancellation);
                if (license is { Length: > 0 }) { licenseName = candidate; break; }
            }
            if (license is not { Length: > 0 }) throw new InvalidDataException("Die Google-Font-Lizenz fehlt.");
            DiskSpace.RequireAvailable(_root, 512L * 1024 * 1024);
            var staging = Path.Combine(_root, ".download-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(staging);
            try
            {
                var stored = new List<CachedFile>();
                var total = 0;
                foreach (var file in files)
                {
                    var bytes = await ReadAsync(source + Uri.EscapeDataString(file), MaxFileBytes, cancellation)
                        ?? throw new InvalidDataException("Google-Font-Datei fehlt.");
                    total += bytes.Length;
                    if (total > 64 * 1024 * 1024 || !IsFont(bytes)) throw new InvalidDataException("Ungültige oder zu große Google-Font-Datei.");
                    await File.WriteAllBytesAsync(Path.Combine(staging, file), bytes, cancellation);
                    stored.Add(new(file, Convert.ToHexStringLower(SHA256.HashData(bytes))));
                }
                await File.WriteAllBytesAsync(Path.Combine(staging, licenseName), license, cancellation);
                stored.Add(new(licenseName, Convert.ToHexStringLower(SHA256.HashData(license))));
                await File.WriteAllBytesAsync(Path.Combine(staging, "METADATA.pb"), metadata, cancellation);
                stored.Add(new("METADATA.pb", Convert.ToHexStringLower(SHA256.HashData(metadata))));
                await File.WriteAllTextAsync(Path.Combine(staging, "manifest.json"), JsonSerializer.Serialize(new Manifest(family.Trim(), source, stored)), cancellation);
                // Invalidate an incomplete/changed entry before replacing its individual files.
                Directory.CreateDirectory(folder);
                File.Delete(Path.Combine(folder, "manifest.json"));
                foreach (var file in Directory.EnumerateFiles(staging).Where(f => Path.GetFileName(f) != "manifest.json"))
                    File.Move(file, Path.Combine(folder, Path.GetFileName(file)), overwrite: true);
                File.Move(Path.Combine(staging, "manifest.json"), Path.Combine(folder, "manifest.json"), overwrite: true);
                return folder;
            }
            finally { Directory.Delete(staging, recursive: true); }
        }
        return null;
    }

    public async Task<IReadOnlyList<string>> GetCachedDirectoriesAsync(CancellationToken cancellation = default)
    {
        var result = new List<string>();
        if (!Directory.Exists(_root)) return result;
        foreach (var folder in Directory.EnumerateDirectories(_root).Where(p => !Path.GetFileName(p).StartsWith('.')))
            if (await IsValidAsync(folder, null, cancellation)) result.Add(folder);
        return result;
    }

    private static string? FamilyKey(string family)
    {
        if (string.IsNullOrWhiteSpace(family) || family.Length > 120) return null;
        var key = new string(family.Where(char.IsAsciiLetterOrDigit).Select(char.ToLowerInvariant).ToArray());
        return key.Length > 0 && family.All(c => char.IsAsciiLetterOrDigit(c) || c is ' ' or '-' or '\'') ? key : null;
    }
    private static bool SafeFontFile(string name) => name.Length < 180 && !name.StartsWith('.')
        && name.EndsWith(".ttf", StringComparison.OrdinalIgnoreCase)
        && name.All(c => char.IsAsciiLetterOrDigit(c) || " .,_[]-".Contains(c));
    private static bool IsFont(byte[] bytes) => bytes.Length >= 12 &&
        (bytes.AsSpan(0, 4).SequenceEqual(new byte[] { 0, 1, 0, 0 }) || bytes.AsSpan(0, 4).SequenceEqual("OTTO"u8));

    private static async Task<bool> IsValidAsync(string folder, string? family, CancellationToken cancellation)
    {
        try
        {
            var marker = Path.Combine(folder, "manifest.json");
            if (!File.Exists(marker) || new FileInfo(marker).Length > 64 * 1024) return false;
            var manifest = JsonSerializer.Deserialize<Manifest>(await File.ReadAllTextAsync(marker, cancellation));
            if (manifest is null || manifest.Files is null || manifest.Files.Count is < 3 or > 34
                || FamilyKey(manifest.Family) != Path.GetFileName(folder)
                || (family is not null && !string.Equals(manifest.Family, family.Trim(), StringComparison.OrdinalIgnoreCase))) return false;
            if (!manifest.Files.Any(f => SafeFontFile(f.Name)) || !manifest.Files.Any(f => f.Name is "OFL.txt" or "LICENSE.txt" or "LICENCE.txt" or "UFL.txt")) return false;
            foreach (var file in manifest.Files)
            {
                if (!(SafeFontFile(file.Name) || file.Name is "METADATA.pb" or "OFL.txt" or "LICENSE.txt" or "LICENCE.txt" or "UFL.txt")) return false;
                var path = Path.Combine(folder, file.Name);
                if (!File.Exists(path) || new FileInfo(path).Length > MaxFileBytes) return false;
                await using var input = File.OpenRead(path);
                if (!string.Equals(Convert.ToHexStringLower(await SHA256.HashDataAsync(input, cancellation)), file.Sha256, StringComparison.Ordinal)) return false;
            }
            return true;
        }
        catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException or ArgumentException) { return false; }
    }

    private async Task<byte[]?> ReadAsync(string url, int limit, CancellationToken cancellation)
    {
        using var response = await client.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancellation);
        if (response.StatusCode == HttpStatusCode.NotFound) return null;
        response.EnsureSuccessStatusCode();
        if (response.Content.Headers.ContentLength > limit) throw new InvalidDataException("Google-Font-Download zu groß.");
        await using var stream = await response.Content.ReadAsStreamAsync(cancellation);
        using var buffer = new MemoryStream();
        var bytes = new byte[81920];
        int count;
        while ((count = await stream.ReadAsync(bytes, cancellation)) > 0)
        {
            if (buffer.Length + count > limit) throw new InvalidDataException("Google-Font-Download zu groß.");
            buffer.Write(bytes, 0, count);
        }
        return buffer.ToArray();
    }
    private static async Task<FileStream> LockAsync(string path, CancellationToken cancellation)
    {
        while (true)
        {
            cancellation.ThrowIfCancellationRequested();
            try { return new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException) { await Task.Delay(100, cancellation); }
        }
    }
}
