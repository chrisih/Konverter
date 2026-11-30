using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;
using System.Text.RegularExpressions;
using Konverter.Core.Assets;
using Konverter.Infrastructure.Storage;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Web.Integrations;

public sealed class DropboxOptions
{
    public string AppKey { get; set; } = "";
    public string AppSecret { get; set; } = "";
    public string? AppSecretFile { get; set; }
    public string RootPath { get; set; } = "";
    public bool Configured => !string.IsNullOrWhiteSpace(AppKey) && !string.IsNullOrWhiteSpace(AppSecret);
}
public sealed record DropboxFile(string Id, string Revision, string Name, string Path, long Size);

/// <summary>One administrator-managed connection. Tokens never enter Blazor state or worker input.</summary>
public sealed class DropboxLibrary(IDbContextFactory<AppDbContext> factory, IDataProtectionProvider protection,
    IHttpClientFactory clients, IServiceScopeFactory scopes, DropboxOptions options)
{
    private readonly IDataProtector _protector = protection.CreateProtector("Konverter.Dropbox.RefreshToken.v1");
    private readonly SemaphoreSlim _tokens = new(1);
    private readonly SemaphoreSlim _downloads = new(1);
    private readonly SemaphoreSlim _catalogRefresh = new(1);
    private IReadOnlyList<CatalogEntry>? _catalog;
    private DateTimeOffset _catalogLoadedAt;
    private string? _accessToken;
    private DateTimeOffset _expires;
    private static readonly TimeSpan CatalogLifetime = TimeSpan.FromMinutes(5);
    private sealed record CatalogEntry(DropboxFile File, string SearchName);
    public async Task<bool> IsConnectedAsync(CancellationToken cancellation = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellation);
        return await db.DropboxConnections.AnyAsync(cancellation);
    }
    public async Task ConnectAsync(string refreshToken, CancellationToken cancellation = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(refreshToken);
        await _tokens.WaitAsync(cancellation);
        try
        {
            await using var db = await factory.CreateDbContextAsync(cancellation);
            var connection = await db.DropboxConnections.SingleOrDefaultAsync(cancellation);
            if (connection is null) { connection = new() { Id = 1 }; db.DropboxConnections.Add(connection); }
            connection.ProtectedRefreshToken = _protector.Protect(refreshToken);
            connection.ConnectedAtUtc = DateTimeOffset.UtcNow;
            await db.SaveChangesAsync(cancellation);
            _accessToken = null;
            InvalidateCatalog();
        }
        finally { _tokens.Release(); }
    }
    public async Task DisconnectAsync(CancellationToken cancellation = default)
    {
        await _tokens.WaitAsync(cancellation);
        try
        {
            await using var db = await factory.CreateDbContextAsync(cancellation);
            await db.DropboxConnections.ExecuteDeleteAsync(cancellation);
            _accessToken = null;
            InvalidateCatalog();
        }
        finally { _tokens.Release(); }
    }
    private async Task<string> AccessTokenAsync(CancellationToken cancellation)
    {
        await _tokens.WaitAsync(cancellation);
        try
        {
            if (_accessToken is not null && _expires > DateTimeOffset.UtcNow.AddMinutes(1)) return _accessToken;
            if (!options.Configured) throw new InvalidDataException("Die Dropbox-App ist nicht konfiguriert.");
            await using var db = await factory.CreateDbContextAsync(cancellation);
            var connection = await db.DropboxConnections.SingleOrDefaultAsync(cancellation)
                ?? throw new InvalidDataException("Bitte Dropbox administrativ verbinden.");
            string refresh;
            try { refresh = _protector.Unprotect(connection.ProtectedRefreshToken); }
            catch (System.Security.Cryptography.CryptographicException) { throw new InvalidDataException("Die Dropbox-Verbindung kann nicht entschlüsselt werden. Bitte erneut verbinden."); }
            using var response = await clients.CreateClient("Dropbox").PostAsync("https://api.dropboxapi.com/oauth2/token",
                new FormUrlEncodedContent(new Dictionary<string, string> { ["grant_type"] = "refresh_token", ["refresh_token"] = refresh,
                    ["client_id"] = options.AppKey, ["client_secret"] = options.AppSecret }), cancellation);
            EnsureSuccess(response);
            using var json = JsonDocument.Parse(await response.Content.ReadAsStringAsync(cancellation));
            _accessToken = json.RootElement.GetProperty("access_token").GetString() ?? throw new InvalidDataException("Dropbox lieferte kein Zugriffstoken.");
            _expires = DateTimeOffset.UtcNow.AddSeconds(json.RootElement.GetProperty("expires_in").GetInt32());
            return _accessToken;
        }
        finally { _tokens.Release(); }
    }
    public async Task<IReadOnlyList<DropboxFile>> SearchAsync(string? query, CancellationToken cancellation = default)
    {
        if (string.IsNullOrWhiteSpace(query) || query.Length > 100) return [];
        var normalized = Normalize(query);
        if (normalized.Length == 0) return [];
        var catalog = await CatalogAsync(cancellation);
        return catalog.Where(f => f.SearchName.Contains(normalized, StringComparison.Ordinal))
            .OrderBy(f => f.File.Path, StringComparer.OrdinalIgnoreCase).Take(100).Select(f => f.File).ToArray();
    }
    private async Task<IReadOnlyList<CatalogEntry>> CatalogAsync(CancellationToken cancellation)
    {
        if (_catalog is { } current && _catalogLoadedAt + CatalogLifetime > DateTimeOffset.UtcNow) return current;
        await _catalogRefresh.WaitAsync(cancellation);
        try
        {
            if (_catalog is { } refreshed && _catalogLoadedAt + CatalogLifetime > DateTimeOffset.UtcNow) return refreshed;
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
            timeout.CancelAfter(TimeSpan.FromSeconds(60));
            var files = await LoadCatalogAsync(timeout.Token);
            _catalog = files.Select(file => new CatalogEntry(file, Normalize(Path.GetFileNameWithoutExtension(file.Name)))).ToArray();
            _catalogLoadedAt = DateTimeOffset.UtcNow;
            return _catalog;
        }
        finally { _catalogRefresh.Release(); }
    }
    private async Task<IReadOnlyList<DropboxFile>> LoadCatalogAsync(CancellationToken cancellation)
    {
        var token = await AccessTokenAsync(cancellation);
        var files = new Dictionary<string, DropboxFile>();
        var scanned = 0;
        string? cursor = null;
        for (var page = 0; page < 100; page++)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, "https://api.dropboxapi.com/2/files/" + (cursor is null ? "list_folder" : "list_folder/continue"));
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            request.Content = cursor is null ? JsonContent.Create(new { path = options.RootPath, recursive = true, limit = 2000, include_deleted = false }) : JsonContent.Create(new { cursor });
            using var response = await clients.CreateClient("Dropbox").SendAsync(request, cancellation);
            EnsureSuccess(response);
            using var json = JsonDocument.Parse(await response.Content.ReadAsStringAsync(cancellation));
            foreach (var file in json.RootElement.GetProperty("entries").EnumerateArray())
            {
                if (++scanned > 10000) throw new InvalidDataException("Die Dropbox-Bibliothek ist zu groß. Bitte einen engeren Stammordner konfigurieren.");
                var tag = file.GetProperty(".tag").GetString();
                if (tag != "file") continue;
                var name = file.GetProperty("name").GetString()!;
                if (Path.GetExtension(name).ToLowerInvariant() is not (".ppt" or ".pptx" or ".png" or ".jpg" or ".jpeg")) continue;
                var id = file.GetProperty("id").GetString()!;
                files[id] = new(id, file.GetProperty("rev").GetString()!, name, file.GetProperty("path_display").GetString() ?? name, file.GetProperty("size").GetInt64());
                if (files.Count > 10000) throw new InvalidDataException("Die Dropbox-Bibliothek ist zu groß. Bitte einen engeren Stammordner konfigurieren.");
            }
            if (!json.RootElement.GetProperty("has_more").GetBoolean())
                return files.Values.ToArray();
            cursor = json.RootElement.GetProperty("cursor").GetString();
            if (string.IsNullOrEmpty(cursor)) throw new InvalidDataException("Dropbox lieferte keine Fortsetzung.");
        }
        throw new InvalidDataException("Zu viele Dropbox-Ergebnisse. Bitte den Stammordner einschränken.");
    }
    private void InvalidateCatalog()
    {
        _catalog = null;
        _catalogLoadedAt = default;
    }
    public async Task<AssetVersion> MaterializeAsync(DropboxFile file, CancellationToken cancellation = default)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
        timeout.CancelAfter(TimeSpan.FromMinutes(2)); cancellation = timeout.Token;
        await _downloads.WaitAsync(cancellation);
        try
        {
            await using var scope = scopes.CreateAsyncScope();
            var assets = scope.ServiceProvider.GetRequiredService<IAssetStore>();
            await using var db = await factory.CreateDbContextAsync(cancellation);
            var cached = await db.DropboxAssets.SingleOrDefaultAsync(a => a.FileId == file.Id && a.Revision == file.Revision, cancellation);
            if (cached is not null && await assets.GetAsync(cached.AssetVersionId, cancellation) is { } existing) return existing;
            if (file.Size > FileAssetStore.MaxUploadBytes) throw new InvalidDataException("Die Dropbox-Datei überschreitet das Uploadlimit.");
            using var request = new HttpRequestMessage(HttpMethod.Post, "https://content.dropboxapi.com/2/files/download");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await AccessTokenAsync(cancellation));
            request.Headers.Add("Dropbox-API-Arg", JsonSerializer.Serialize(new { path = "rev:" + file.Revision }));
            using var response = await clients.CreateClient("Dropbox").SendAsync(request, HttpCompletionOption.ResponseHeadersRead, cancellation);
            EnsureSuccess(response);
            if (!response.Headers.TryGetValues("Dropbox-API-Result", out var values)) throw new InvalidDataException("Dropbox-Dateimetadaten fehlen.");
            using var metadata = JsonDocument.Parse(values.Single());
            if (metadata.RootElement.GetProperty("id").GetString() != file.Id || metadata.RootElement.GetProperty("rev").GetString() != file.Revision)
                throw new InvalidDataException("Die Dropbox-Dateiversion stimmt nicht mit der Auswahl überein.");
            var previous = await db.DropboxAssets.Where(a => a.FileId == file.Id).Select(a => (Guid?)a.AssetVersionId).FirstOrDefaultAsync(cancellation);
            var logical = previous is { } previousId ? (await assets.GetAsync(previousId, cancellation))?.LogicalAssetId : null;
            await using var stream = await response.Content.ReadAsStreamAsync(cancellation);
            var asset = await assets.UploadAsync(stream, metadata.RootElement.GetProperty("name").GetString()!, AssetKind.Media, logical, cancellation);
            db.DropboxAssets.Add(new() { FileId = file.Id, Revision = file.Revision, AssetVersionId = asset.Id });
            await db.SaveChangesAsync(cancellation);
            return asset;
        }
        finally { _downloads.Release(); }
    }
    public static string Normalize(string value) => Regex.Replace(value.Normalize().ToUpperInvariant(), @"[\s\p{P}]+", " ").Trim();
    private static void EnsureSuccess(HttpResponseMessage response)
    {
        if (response.IsSuccessStatusCode) return;
        if (response.StatusCode is System.Net.HttpStatusCode.Unauthorized or System.Net.HttpStatusCode.BadRequest)
            throw new InvalidDataException("Die Dropbox-Berechtigung ist abgelaufen oder wurde entzogen. Bitte erneut verbinden.");
        throw new InvalidDataException("Dropbox ist nicht erreichbar oder die Dateiversion ist nicht verfügbar. Bitte später erneut versuchen.");
    }
}
