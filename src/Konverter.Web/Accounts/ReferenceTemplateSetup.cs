using Konverter.Core.Assets;

namespace Konverter.Web.Accounts;

public static class ReferenceTemplateSetup
{
    public static async Task InitializeAsync(IServiceProvider services)
    {
        await using var scope = services.CreateAsyncScope();
        var assets = scope.ServiceProvider.GetRequiredService<IAssetStore>();
        var existing = await assets.ListAsync();
        foreach (var name in new[] { "Stream_Master.potx", "Beamer_Master.potx" })
        {
            if (existing.Any(a => a.Kind == AssetKind.Template && a.OriginalName == name)) continue;
            var path = Path.Combine(AppContext.BaseDirectory, "ReferenceTemplates", name);
            if (!File.Exists(path)) throw new FileNotFoundException("Die mitgelieferte Referenzvorlage fehlt.", path);
            await using var stream = File.OpenRead(path);
            await assets.UploadAsync(stream, name, AssetKind.Template);
        }
    }
}
