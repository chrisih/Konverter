using System.ComponentModel.DataAnnotations;
using Konverter.Infrastructure.Storage;
using Konverter.Web.Accounts;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace Konverter.Web.Pages.Account;

[Authorize(Roles = AccountSetup.Administrator)]
public sealed class UsersModel(UserManager<AppUser> users, AppDbContext db) : PageModel
{
    [BindProperty, Required] public string UserName { get; set; } = "";
    [BindProperty, Required, MinLength(12)] public string Password { get; set; } = "";
    [BindProperty] public string Role { get; set; } = AccountSetup.Editor;
    public bool Created { get; set; }

    public async Task<IActionResult> OnPostAsync()
    {
        if (Role is not (AccountSetup.Administrator or AccountSetup.Editor))
            ModelState.AddModelError(string.Empty, "Bitte eine gültige Rolle auswählen.");
        if (!ModelState.IsValid) return Page();
        await using var transaction = await db.Database.BeginTransactionAsync();
        var user = new AppUser { UserName = UserName };
        var result = await users.CreateAsync(user, Password);
        if (result.Succeeded) result = await users.AddToRoleAsync(user, Role);
        if (!result.Succeeded)
        {
            ModelState.AddModelError(string.Empty, "Das Konto konnte nicht erstellt werden. Prüfe Benutzername und Passwortanforderungen.");
            Password = "";
            return Page();
        }
        await transaction.CommitAsync();
        Created = true;
        ModelState.Clear();
        UserName = Password = "";
        return Page();
    }
}
