namespace Konverter.Infrastructure.Storage;
public sealed class StoredDropboxConnection
{
    public int Id { get; set; }
    public string ProtectedRefreshToken { get; set; } = "";
    public DateTimeOffset ConnectedAtUtc { get; set; }
}
public sealed class StoredDropboxAsset
{
    public string FileId { get; set; } = "";
    public string Revision { get; set; } = "";
    public Guid AssetVersionId { get; set; }
}
