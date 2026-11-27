using System.IO.Compression;
using System.Text.Json;
using Konverter.Core.Planning;
using Konverter.Web.Accounts;
using Konverter.Web.Rendering;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace Konverter.Web.Pages.Files;

[Authorize(Roles = AccountSetup.PlanningRoles)]
public sealed class ExportBundleModel(RenderOutputStore outputs) : PageModel
{
    public async Task<IActionResult> OnGetAsync(Guid id)
    {
        var cancellation = HttpContext.RequestAborted;
        var result = await outputs.GetAsync(id, cancellation);
        if (result is null) return NotFound();
        var temp = new FileStream(Path.Combine(Path.GetTempPath(), "konverter-bundle-" + Guid.NewGuid().ToString("N")),
            FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 81920, FileOptions.Asynchronous | FileOptions.DeleteOnClose);
        try
        {
            using (var zip = new ZipArchive(temp, ZipArchiveMode.Create, leaveOpen: true))
            {
                foreach (var target in Enum.GetValues<PresentationTarget>())
                {
                    await using var input = await outputs.OpenAsync(id, target, null, cancellation);
                    if (input is null) throw new FileNotFoundException();
                    await using var entry = zip.CreateEntry($"Konverter-{target}.pptx", CompressionLevel.Fastest).Open();
                    await input.CopyToAsync(entry, cancellation);
                }
                await using var info = zip.CreateEntry("export-info.json").Open();
                await JsonSerializer.SerializeAsync(info, new { JobId = id, Targets = result.Targets.Select(t => new
                    { t.EngineVersion, t.Licensed, t.SlideCount, t.Warnings, t.ElapsedSeconds, t.PeakWorkingSetBytes, t.Environment }) }, cancellationToken: cancellation);
            }
            temp.Position = 0;
            Response.Headers.CacheControl = "private, no-store";
            return new FileStreamResult(temp, "application/zip") { FileDownloadName = $"Konverter-{id:N}.zip" };
        }
        catch (FileNotFoundException) { await temp.DisposeAsync(); return NotFound(); }
        catch { await temp.DisposeAsync(); throw; }
    }
}
