using Konverter.Core.Assets;
using Konverter.Web.Integrations;
namespace Konverter.Web.Accounts;
public sealed class DropboxWorkspace(PlanWorkspace authentication, DropboxLibrary library)
{
    public async Task<IReadOnlyList<DropboxFile>> SearchAsync(string query)
    { await authentication.RequireUserAsync(); return await library.SearchAsync(query); }
    public async Task<AssetVersion> ImportAsync(DropboxFile file)
    { await authentication.RequireUserAsync(); return await library.MaterializeAsync(file); }
}
