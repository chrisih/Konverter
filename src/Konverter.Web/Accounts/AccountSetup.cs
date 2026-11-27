using Konverter.Infrastructure.Storage;
using Microsoft.AspNetCore.Identity;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Web.Accounts;

public static class AccountSetup
{
    public const string Administrator = "Administrator";
    public const string Editor = "Bearbeiter";
    public const string PlanningRoles = Administrator + "," + Editor;

    public static async Task InitializeAsync(IServiceProvider services, IConfiguration configuration)
    {
        await using var scope = services.CreateAsyncScope();
        var db = scope.ServiceProvider.GetRequiredService<AppDbContext>();
        await db.Database.MigrateAsync();
        await db.Database.ExecuteSqlRawAsync("PRAGMA journal_mode=WAL;");
        var roles = scope.ServiceProvider.GetRequiredService<RoleManager<IdentityRole>>();
        foreach (var role in new[] { Administrator, Editor })
            if (!await roles.RoleExistsAsync(role)) Ensure(await roles.CreateAsync(new(role)));

        var users = scope.ServiceProvider.GetRequiredService<UserManager<AppUser>>();
        if (await users.Users.AnyAsync()) return; // Never reset or re-create accounts on restart.
        var name = configuration["BootstrapAdmin:UserName"];
        var passwordFile = configuration["BootstrapAdmin:PasswordFile"];
        var password = passwordFile is null ? configuration["BootstrapAdmin:Password"]
            : (await File.ReadAllTextAsync(passwordFile)).TrimEnd('\r', '\n');
        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrEmpty(password))
        {
            scope.ServiceProvider.GetRequiredService<ILoggerFactory>().CreateLogger("AccountSetup")
                .LogWarning("Noch kein Konto eingerichtet. Beim ersten Start BootstrapAdmin:UserName und PasswordFile oder Password konfigurieren.");
            return;
        }

        // Commit user and role assignment together so a failed bootstrap remains retryable.
        await using var transaction = await db.Database.BeginTransactionAsync();
        var user = new AppUser { UserName = name };
        Ensure(await users.CreateAsync(user, password));
        Ensure(await users.AddToRoleAsync(user, Administrator));
        await transaction.CommitAsync();
    }

    private static void Ensure(IdentityResult result)
    {
        if (!result.Succeeded)
            throw new InvalidOperationException("Kontoeinrichtung fehlgeschlagen: " + string.Join(", ", result.Errors.Select(e => e.Code)));
    }
}
