using System.Net;
using System.Text.RegularExpressions;
using Konverter.Core.Planning;
using Konverter.Infrastructure.Storage;
using Konverter.Web.Accounts;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.Data.Sqlite;
using Microsoft.Extensions.DependencyInjection;
using System.Security.Claims;
using Microsoft.AspNetCore.Components.Authorization;

namespace Konverter.Integration.Tests;

public sealed class AccountTests : IAsyncLifetime
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-account-" + Guid.NewGuid().ToString("N"));
    private readonly string _password = Guid.NewGuid().ToString("N") + "aA1!";
    private TestApp _app = null!;

    public Task InitializeAsync() { _app = new(_root, _password); return Task.CompletedTask; }
    public async Task DisposeAsync()
    {
        await _app.DisposeAsync();
        SqliteConnection.ClearAllPools();
        if (Directory.Exists(_root)) Directory.Delete(_root, true);
    }

    [Fact]
    public async Task AnonymousRequestsCannotReadPlansAndLoginRequiresAntiforgery()
    {
        using var client = _app.Client();
        foreach (var path in new[] { "/", "/plans/" + Guid.NewGuid(), $"/plans/{Guid.NewGuid()}/jobs", $"/exports/{Guid.NewGuid()}/Stream", "/account/users" })
        {
            var response = await client.GetAsync(path);
            Assert.Equal(HttpStatusCode.Redirect, response.StatusCode);
            Assert.Contains("/account/login", response.Headers.Location!.OriginalString);
        }
        var result = await client.PostAsync("/account/login", new FormUrlEncodedContent(new Dictionary<string, string>
        { ["UserName"] = "admin", ["Password"] = _password }));
        Assert.Equal(HttpStatusCode.BadRequest, result.StatusCode);
    }

    [Fact]
    public async Task LoginRejectsExternalReturnUrlAndLogoutInvalidatesExistingCookie()
    {
        using var client = _app.Client();
        var login = await LoginAsync(client, "admin", _password, "https://example.com/evil");
        Assert.Equal(HttpStatusCode.Redirect, login.StatusCode);
        Assert.Equal("/", login.Headers.Location!.OriginalString);
        var cookie = login.Headers.GetValues("Set-Cookie").Single(c => c.StartsWith("Konverter.Auth=", StringComparison.Ordinal)).Split(';')[0];
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/")).StatusCode);
        var logoutPage = await client.GetStringAsync("/account/logout");
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/")).StatusCode); // GET never signs out.
        var logout = await client.PostAsync("/account/logout", new FormUrlEncodedContent(new Dictionary<string, string>
        { ["__RequestVerificationToken"] = Token(logoutPage) }));
        Assert.Equal(HttpStatusCode.Redirect, logout.StatusCode);
        using var staleClient = _app.Client();
        staleClient.DefaultRequestHeaders.Add("Cookie", cookie);
        Assert.Equal(HttpStatusCode.Redirect, (await staleClient.GetAsync("/")).StatusCode);
    }

    [Fact]
    public async Task BootstrapAndAuthenticationSurviveRestartWithoutPasswordReset()
    {
        using var client = _app.Client();
        var response = await LoginAsync(client, "admin", _password);
        var cookie = response.Headers.GetValues("Set-Cookie").Single(c => c.StartsWith("Konverter.Auth=", StringComparison.Ordinal)).Split(';')[0];
        Guid planId;
        using (var scope = _app.Services.CreateScope())
        {
            var users = scope.ServiceProvider.GetRequiredService<UserManager<AppUser>>();
            var admin = await users.FindByNameAsync("admin");
            Assert.True(await users.IsInRoleAsync(admin!, AccountSetup.Administrator));
            planId = (await scope.ServiceProvider.GetRequiredService<IPlanStore>().CreateAsync("Persistierter Plan", new(2026, 12, 6), admin!.Id)).Id;
        }
        await _app.DisposeAsync();
        _app = new(_root, Guid.NewGuid().ToString("N") + "aA1!");
        using var restarted = _app.Client();
        restarted.DefaultRequestHeaders.Add("Cookie", cookie);
        var page = await restarted.GetStringAsync("/");
        Assert.Contains("Persistierter Plan", page);
        Assert.Contains(planId.ToString(), page);
        using var fresh = _app.Client();
        Assert.Equal(HttpStatusCode.Redirect, (await LoginAsync(fresh, "admin", _password)).StatusCode);
        Assert.NotEmpty(Directory.GetFiles(Path.Combine(_root, "keys"), "*.xml"));
    }

    [Fact]
    public async Task EditorCanPlanButCannotManageAccounts()
    {
        using var client = _app.Client();
        _ = _app.Services;
        using (var scope = _app.Services.CreateScope())
        {
            var users = scope.ServiceProvider.GetRequiredService<UserManager<AppUser>>();
            var editor = new AppUser { UserName = "editor" };
            Assert.True((await users.CreateAsync(editor, _password)).Succeeded);
            Assert.True((await users.AddToRoleAsync(editor, AccountSetup.Editor)).Succeeded);
        }
        Assert.Equal(HttpStatusCode.Redirect, (await LoginAsync(client, "editor", _password)).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/")).StatusCode);
        var denied = await client.GetAsync("/account/users");
        Assert.Equal(HttpStatusCode.Redirect, denied.StatusCode);
        Assert.Contains("/account/denied", denied.Headers.Location!.OriginalString);
    }

    [Fact]
    public async Task FailedLoginsUseIdentityLockout()
    {
        using var client = _app.Client();
        for (var attempt = 0; attempt < 5; attempt++)
            Assert.Equal(HttpStatusCode.OK, (await LoginAsync(client, "admin", "WrongPassword!123")).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await LoginAsync(client, "admin", _password)).StatusCode);
        using var scope = _app.Services.CreateScope();
        var users = scope.ServiceProvider.GetRequiredService<UserManager<AppUser>>();
        Assert.True(await users.IsLockedOutAsync((await users.FindByNameAsync("admin"))!));
    }

    private static async Task<HttpResponseMessage> LoginAsync(HttpClient client, string name, string password, string returnUrl = "/")
    {
        var page = await client.GetStringAsync("/account/login");
        return await client.PostAsync("/account/login", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["UserName"] = name, ["Password"] = password, ["ReturnUrl"] = returnUrl,
            ["__RequestVerificationToken"] = Token(page)
        }));
    }

    [Fact]
    public async Task WorkspaceRejectsUnauthenticatedAndRevokedCircuitPrincipals()
    {
        _ = _app.Services;
        var scopes = _app.Services.GetRequiredService<IServiceScopeFactory>();
        using var scope = _app.Services.CreateScope();
        var store = scope.ServiceProvider.GetRequiredService<IPlanStore>();
        var anonymous = new PlanWorkspace(new FixedAuthentication(new ClaimsPrincipal(new ClaimsIdentity())), scopes, store);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => anonymous.ListAsync());
        var jobStore = scope.ServiceProvider.GetRequiredService<Core.Rendering.IRenderJobStore>();
        var anonymousJobs = new RenderJobWorkspace(anonymous, jobStore);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => anonymousJobs.ListAsync(Guid.NewGuid()));
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => anonymousJobs.EnqueueAsync(Guid.NewGuid(), 1));
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => anonymousJobs.CancelAsync(Guid.NewGuid()));

        var manager = scope.ServiceProvider.GetRequiredService<UserManager<AppUser>>();
        var admin = (await manager.FindByNameAsync("admin"))!;
        var signIn = scope.ServiceProvider.GetRequiredService<SignInManager<AppUser>>();
        var principal = await signIn.CreateUserPrincipalAsync(admin);
        var authenticated = new PlanWorkspace(new FixedAuthentication(principal), scopes, store);
        await authenticated.ListAsync();
        Assert.True((await manager.UpdateSecurityStampAsync(admin)).Succeeded);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => authenticated.ListAsync());
        var revokedJobs = new RenderJobWorkspace(authenticated, jobStore);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => revokedJobs.ListAsync(Guid.NewGuid()));
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => revokedJobs.EnqueueAsync(Guid.NewGuid(), 1));
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => revokedJobs.CancelAsync(Guid.NewGuid()));
    }

    [Fact]
    public async Task AdministratorCanCreateEditorThroughProtectedForm()
    {
        using var client = _app.Client();
        await LoginAsync(client, "admin", _password);
        var page = await client.GetStringAsync("/account/users");
        var result = await client.PostAsync("/account/users", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["__RequestVerificationToken"] = Token(page), ["UserName"] = "new-editor",
            ["Password"] = _password, ["Role"] = AccountSetup.Editor
        }));
        Assert.Equal(HttpStatusCode.OK, result.StatusCode);
        Assert.Contains("Das Konto wurde erstellt.", await result.Content.ReadAsStringAsync());
        using var editor = _app.Client();
        Assert.Equal(HttpStatusCode.Redirect, (await LoginAsync(editor, "new-editor", _password)).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await editor.GetAsync("/")).StatusCode);
    }

    private sealed class FixedAuthentication(ClaimsPrincipal principal) : AuthenticationStateProvider
    {
        public override Task<AuthenticationState> GetAuthenticationStateAsync() => Task.FromResult(new AuthenticationState(principal));
    }

    [Fact]
    public async Task FileDownloadsRequireAuthenticationAndPreserveExactBytes()
    {
        using var client = _app.Client();
        _ = _app.Services;
        using var scope = _app.Services.CreateScope();
        var assets = scope.ServiceProvider.GetRequiredService<Core.Assets.IAssetStore>();
        var template = Assert.Single(await assets.ListAsync(), a => a.OriginalName == "Stream_Master.potx");
        Assert.Equal(HttpStatusCode.Redirect, (await client.GetAsync($"/files/{template.Id}")).StatusCode);
        await LoginAsync(client, "admin", _password);
        var response = await client.GetAsync($"/files/{template.Id}");
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(template.ByteLength, (await response.Content.ReadAsByteArrayAsync()).LongLength);
        Assert.Equal("attachment", response.Content.Headers.ContentDisposition!.DispositionType);
        Assert.Equal(HttpStatusCode.NotFound, (await client.GetAsync($"/files/{Guid.NewGuid()}")).StatusCode);
    }

    private static string Token(string html)
    {
        var match = Regex.Match(html, "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"");
        Assert.True(match.Success, "Razor form must contain an antiforgery token.");
        return WebUtility.HtmlDecode(match.Groups[1].Value);
    }

    private sealed class TestApp(string root, string password) : WebApplicationFactory<Program>
    {
        protected override void ConfigureWebHost(IWebHostBuilder builder)
        {
            builder.UseEnvironment("Testing");
            builder.UseSetting("Storage:DataPath", root);
            builder.UseSetting("BootstrapAdmin:UserName", "admin");
            builder.UseSetting("BootstrapAdmin:Password", password);
        }

        public HttpClient Client() => CreateClient(new() { AllowAutoRedirect = false });
    }
}
