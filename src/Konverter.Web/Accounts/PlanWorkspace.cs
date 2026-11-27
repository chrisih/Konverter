using Konverter.Core.Planning;
using Konverter.Infrastructure.Storage;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Identity;

namespace Konverter.Web.Accounts;

/// <summary>Authorizes every operation, including calls from an already established Blazor circuit.</summary>
public sealed class PlanWorkspace(AuthenticationStateProvider authentication, IServiceScopeFactory scopes, IPlanStore store)
{
    public async Task<string> RequireUserAsync()
    {
        var principal = (await authentication.GetAuthenticationStateAsync()).User;
        if (principal.Identity?.IsAuthenticated != true) throw new UnauthorizedAccessException("Bitte erneut anmelden.");
        await using var scope = scopes.CreateAsyncScope();
        var signIn = scope.ServiceProvider.GetRequiredService<SignInManager<AppUser>>();
        var user = await signIn.ValidateSecurityStampAsync(principal);
        var manager = scope.ServiceProvider.GetRequiredService<UserManager<AppUser>>();
        if (user is null || await manager.IsLockedOutAsync(user)) throw new UnauthorizedAccessException("Bitte erneut anmelden.");
        var roles = await manager.GetRolesAsync(user);
        if (!roles.Contains(AccountSetup.Administrator) && !roles.Contains(AccountSetup.Editor))
            throw new UnauthorizedAccessException("Für dieses Konto fehlt die Berechtigung zur Ablaufplanung.");
        return user.Id;
    }

    public async Task<IReadOnlyList<PlanSummary>> ListAsync(bool archived = false) { await RequireUserAsync(); return await store.ListAsync(archived); }
    public async Task<Plan?> GetAsync(Guid id) { await RequireUserAsync(); return await store.GetAsync(id); }
    public async Task<Plan> CreateAsync(string name, DateOnly date) => await store.CreateAsync(name, date, await RequireUserAsync());
    public async Task<Plan> ImportAsync(string name, DateOnly date, IReadOnlyList<PlanItem> items) => await store.ImportAsync(name, date, items, await RequireUserAsync());
    public async Task<Plan> SaveAsync(Plan plan) { await RequireUserAsync(); return await store.SaveAsync(plan); }
    public async Task<Plan> DuplicateAsync(Guid id) => await store.DuplicateAsync(id, await RequireUserAsync());
    public async Task<Plan> SaveAsTemplateAsync(Guid id, long revision, string name) => await store.SaveAsTemplateAsync(id, revision, name, await RequireUserAsync());
    public async Task<Plan> CreateFromTemplateAsync(Guid id, string name, DateOnly date) => await store.CreateFromTemplateAsync(id, name, date, await RequireUserAsync());
    public async Task ArchiveAsync(Guid id, long revision) { await RequireUserAsync(); await store.ArchiveAsync(id, revision); }
}
