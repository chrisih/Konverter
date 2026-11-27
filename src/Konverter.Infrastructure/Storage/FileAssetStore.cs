using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml;
using Konverter.Core.Assets;
using Konverter.Infrastructure.Documents;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Infrastructure.Storage;

public sealed class FileAssetStore(IDbContextFactory<AppDbContext> factory, ITemplateInspector inspector, string dataPath) : IAssetStore
{
    public const long MaxUploadBytes = 32L * 1024 * 1024;
    private readonly string _directory = Path.Combine(Path.GetFullPath(dataPath), "assets");

    public async Task<IReadOnlyList<AssetVersion>> ListAsync(CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        return (await db.AssetVersions.AsNoTracking().OrderByDescending(a => a.CreatedAtUtcTicks).ToListAsync(cancellationToken))
            .Select(ToVersion).ToArray();
    }

    public async Task<AssetVersion?> GetAsync(Guid id, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var asset = await db.AssetVersions.AsNoTracking().SingleOrDefaultAsync(a => a.Id == id, cancellationToken);
        return asset is null ? null : ToVersion(asset);
    }

    public async Task<Stream> OpenReadAsync(Guid id, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        var asset = await db.AssetVersions.AsNoTracking().SingleOrDefaultAsync(a => a.Id == id, cancellationToken)
            ?? throw new FileNotFoundException("Die gewählte Dateiversion existiert nicht.");
        // Keys are generated here. Never use browser-supplied names or paths for file access.
        if (asset.StorageKey != Path.GetFileName(asset.StorageKey) || asset.StorageKey.Contains('\\'))
            throw new InvalidDataException("Ungültiger gespeicherter Dateischlüssel.");
        return new FileStream(Path.Combine(_directory, asset.StorageKey), FileMode.Open, FileAccess.Read, FileShare.Read);
    }

    public async Task<AssetVersion> UploadAsync(Stream content, string originalName, AssetKind kind,
        Guid? logicalAssetId = null, CancellationToken cancellationToken = default)
    {
        var name = Path.GetFileName(originalName.Replace('\\', '/'));
        if (string.IsNullOrWhiteSpace(name) || name.Length > 200 || !Enum.IsDefined(kind))
            throw new InvalidDataException("Bitte einen gültigen Dateinamen mit höchstens 200 Zeichen verwenden.");
        var extension = Path.GetExtension(name).ToLowerInvariant();
        if (kind == AssetKind.Template ? extension is not (".potx" or ".pptx") : extension is not (".pptx" or ".ppt" or ".png" or ".jpg" or ".jpeg"))
            throw new InvalidDataException("Dieser Dateityp wird für die gewählte Verwendung nicht unterstützt.");

        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        if (logicalAssetId is { } logical && !await db.AssetVersions.AnyAsync(a => a.LogicalAssetId == logical && a.Kind == kind, cancellationToken))
            throw new InvalidDataException("Die zu versionierende Datei wurde nicht gefunden.");
        Directory.CreateDirectory(_directory);
        DiskSpace.RequireAvailable(_directory, 512L * 1024 * 1024 + MaxUploadBytes);
        var id = Guid.NewGuid();
        var key = id.ToString("N") + extension;
        var destination = Path.Combine(_directory, key);
        var temporary = Path.Combine(_directory, id.ToString("N") + ".upload");
        try
        {
            long length = 0;
            using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            await using (var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None, 81920, useAsync: true))
            {
                var buffer = new byte[81920];
                int read;
                while ((read = await content.ReadAsync(buffer, cancellationToken)) > 0)
                {
                    length += read;
                    if (length > MaxUploadBytes) throw new InvalidDataException("Die Datei überschreitet das Uploadlimit von 32 MiB.");
                    hash.AppendData(buffer, 0, read);
                    await file.WriteAsync(buffer.AsMemory(0, read), cancellationToken);
                }
            }
            if (length == 0) throw new InvalidDataException("Leere Dateien werden nicht unterstützt.");
            var type = ValidateFile(temporary, extension);
            var manifest = kind == AssetKind.Template ? inspector.Inspect(temporary) : null;
            var entity = new StoredAssetVersion
            {
                Id = id, LogicalAssetId = logicalAssetId ?? Guid.NewGuid(), OriginalName = name, Kind = kind,
                MediaType = type, ByteLength = length, SHA256 = Convert.ToHexStringLower(hash.GetHashAndReset()),
                StorageKey = key, CreatedAtUtcTicks = DateTimeOffset.UtcNow.UtcTicks,
                TemplateJson = manifest is null ? null : JsonSerializer.Serialize(manifest)
            };
            await using var transaction = await db.Database.BeginTransactionAsync(cancellationToken);
            db.AssetVersions.Add(entity);
            await db.SaveChangesAsync(cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            File.Move(temporary, destination);
            // Once published, finish the short commit even if the browser disconnects.
            await transaction.CommitAsync(CancellationToken.None);
            return ToVersion(entity);
        }
        catch (Exception ex) when (ex is XmlException or OverflowException)
        {
            throw new InvalidDataException("Die Dokumentstruktur ist ungültig.", ex);
        }
        finally
        {
            if (File.Exists(temporary)) File.Delete(temporary);
            // A failed commit may leave an unreferenced immutable file. Preserve it rather than
            // risk deleting bytes for a commit whose outcome is unknown; M13 can reconcile orphans.
        }
    }

    internal static AssetVersion ToVersion(StoredAssetVersion entity) => new(entity.Id, entity.LogicalAssetId,
        entity.OriginalName, entity.Kind, entity.MediaType, entity.ByteLength, entity.SHA256,
        new DateTimeOffset(entity.CreatedAtUtcTicks, TimeSpan.Zero),
        entity.TemplateJson is null ? null : JsonSerializer.Deserialize<TemplateManifest>(entity.TemplateJson));

    private static string ValidateFile(string path, string extension)
    {
        if (extension is ".pptx" or ".potx")
        {
            using var zip = ZipFile.OpenRead(path);
            OpenXmlTemplateInspector.ValidatePackage(zip);
            return extension == ".pptx" ? "application/vnd.openxmlformats-officedocument.presentationml.presentation"
                : "application/vnd.openxmlformats-officedocument.presentationml.template";
        }
        var bytes = File.ReadAllBytes(path);
        if (extension == ".ppt")
        {
            if (bytes.Length < 512 || !bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 }))
                throw new InvalidDataException("Keine gültige binäre Office-Datei.");
            // The worker must additionally validate the PowerPoint stream before conversion.
            return "application/vnd.ms-powerpoint";
        }
        int width = 0, height = 0;
        if (extension == ".png")
        {
            if (bytes.Length < 33 || !bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 })
                || !bytes.AsSpan(12, 4).SequenceEqual("IHDR"u8)) throw new InvalidDataException("Keine gültige PNG-Datei.");
            width = BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(16, 4));
            height = BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(20, 4));
        }
        else
        {
            if (bytes.Length < 4 || bytes[0] != 0xff || bytes[1] != 0xd8) throw new InvalidDataException("Keine gültige JPEG-Datei.");
            var offset = 2;
            while (offset + 4 <= bytes.Length)
            {
                if (bytes[offset++] != 0xff) break;
                while (offset < bytes.Length && bytes[offset] == 0xff) offset++;
                if (offset >= bytes.Length) break;
                var marker = bytes[offset++];
                if (marker is 0xda or 0xd9) break;
                if (marker is >= 0xd0 and <= 0xd7 or 0x01) continue;
                if (offset + 2 > bytes.Length) break;
                var size = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(offset, 2));
                if (size < 2 || offset + size > bytes.Length) break;
                if (marker is >= 0xc0 and <= 0xcf && marker is not (0xc4 or 0xc8 or 0xcc) && size >= 7)
                {
                    height = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(offset + 3, 2));
                    width = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(offset + 5, 2));
                    break;
                }
                offset += size;
            }
        }
        if (width <= 0 || height <= 0 || (long)width * height > 40_000_000)
            throw new InvalidDataException("Ungültige Bildmaße oder mehr als 40 Megapixel.");
        return extension == ".png" ? "image/png" : "image/jpeg";
    }
}
