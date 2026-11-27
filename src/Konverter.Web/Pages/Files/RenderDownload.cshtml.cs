using Konverter.Core.Planning;
using Konverter.Web.Accounts;
using Konverter.Web.Rendering;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace Konverter.Web.Pages.Files;

[Authorize(Roles = AccountSetup.PlanningRoles)]
public sealed class RenderDownloadModel(RenderOutputStore outputs) : PageModel
{
    public async Task<IActionResult> OnGetAsync(Guid id, string target, int? slide)
    {
        if (!Enum.TryParse<PresentationTarget>(target, true, out var parsed) || !Enum.IsDefined(parsed)) return NotFound();
        var stream = await outputs.OpenAsync(id, parsed, slide, HttpContext.RequestAborted);
        if (stream is null) return NotFound();
        Response.Headers.CacheControl = "private, no-store";
        return new FileStreamResult(stream, slide.HasValue ? "image/png" : "application/vnd.openxmlformats-officedocument.presentationml.presentation")
        { FileDownloadName = slide.HasValue ? null : $"Konverter-{parsed}-{id:N}.pptx", EnableRangeProcessing = true };
    }
}
