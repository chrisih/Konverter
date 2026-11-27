using Konverter.Web.Accounts;
using Konverter.Web.Integrations;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using System.Security.Claims;
namespace Konverter.Web.Pages.Account;

[Authorize(Roles = AccountSetup.Administrator)]
public sealed class DropboxModel(DropboxLibrary library, DropboxOptions options) : PageModel
{
    public bool Configured => options.Configured;
    public string CallbackUrl => $"{Request.Scheme}://{Request.Host}{Request.PathBase}/signin-dropbox";
    public bool SecureCallback => Request.IsHttps;
    public string RootPath => string.IsNullOrWhiteSpace(options.RootPath) ? "/" : options.RootPath;
    public bool Connected { get; private set; }
    public async Task OnGetAsync() => Connected = await library.IsConnectedAsync(HttpContext.RequestAborted);
    public IActionResult OnPostConnect()
    {
        if (!Configured) return RedirectToPage();
        var properties = new AuthenticationProperties { RedirectUri = "/account/dropbox" };
        properties.Items["localUser"] = User.FindFirstValue(ClaimTypes.NameIdentifier);
        return Challenge(properties, "Dropbox");
    }
    public async Task<IActionResult> OnPostDisconnectAsync()
    { await library.DisconnectAsync(HttpContext.RequestAborted); return RedirectToPage(); }
}
