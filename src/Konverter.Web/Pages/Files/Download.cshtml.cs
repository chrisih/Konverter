using Konverter.Core.Assets;
using Konverter.Web.Accounts;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace Konverter.Web.Pages.Files;

[Authorize(Roles = AccountSetup.PlanningRoles)]
public sealed class DownloadModel(IAssetStore assets) : PageModel
{
    public async Task<IActionResult> OnGetAsync(Guid id)
    {
        var asset = await assets.GetAsync(id, HttpContext.RequestAborted);
        if (asset is null) return NotFound();
        try
        {
            var stream = await assets.OpenReadAsync(id, HttpContext.RequestAborted);
            return new FileStreamResult(stream, asset.MediaType) { FileDownloadName = asset.OriginalName, EnableRangeProcessing = true };
        }
        catch (FileNotFoundException) { return NotFound(); }
    }
}
