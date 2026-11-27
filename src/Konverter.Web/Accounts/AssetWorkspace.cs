using Konverter.Core.Assets;

namespace Konverter.Web.Accounts;

public sealed class AssetWorkspace(PlanWorkspace plans, IAssetStore assets)
{
    public async Task<IReadOnlyList<AssetVersion>> ListAsync() { await plans.RequireUserAsync(); return await assets.ListAsync(); }
    public async Task<AssetVersion> UploadAsync(Stream stream, string name, AssetKind kind, Guid? logicalId = null)
    {
        await plans.RequireUserAsync();
        return await assets.UploadAsync(stream, name, kind, logicalId);
    }
}
