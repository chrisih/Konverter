using Konverter.Infrastructure.Storage;
using Konverter.Web.Accounts;
using Microsoft.AspNetCore.Authentication.OAuth;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Identity;
namespace Konverter.Web.Integrations;

public static class DropboxSetup
{
    public static void AddDropboxLibrary(this IServiceCollection services, IConfiguration configuration)
    {
        var settings = configuration.GetSection("Dropbox").Get<DropboxOptions>() ?? new();
        if (!string.IsNullOrWhiteSpace(settings.AppSecretFile)) settings.AppSecret = File.ReadAllText(settings.AppSecretFile).Trim();
        services.AddSingleton(settings);
        services.AddSingleton<DropboxLibrary>();
        services.AddScoped<DropboxWorkspace>();
        services.AddHttpClient("Dropbox", client => { client.Timeout = TimeSpan.FromSeconds(60); client.MaxResponseContentBufferSize = 4 * 1024 * 1024; });
        if (!settings.Configured) return;
        services.AddAuthentication().AddCookie("DropboxHandshake").AddOAuth("Dropbox", options =>
        {
            options.SignInScheme = "DropboxHandshake";
            options.ClientId = settings.AppKey; options.ClientSecret = settings.AppSecret;
            options.CallbackPath = "/signin-dropbox";
            options.AuthorizationEndpoint = "https://www.dropbox.com/oauth2/authorize";
            options.TokenEndpoint = "https://api.dropboxapi.com/oauth2/token";
            options.UsePkce = true; options.SaveTokens = false;
            options.Scope.Add("files.metadata.read"); options.Scope.Add("files.content.read");
            options.Events = new OAuthEvents
            {
                OnRedirectToAuthorizationEndpoint = context =>
                {
                    context.Response.Redirect(context.RedirectUri + "&token_access_type=offline"); return Task.CompletedTask;
                },
                OnCreatingTicket = async context =>
                {
                    var signIn = context.HttpContext.RequestServices.GetRequiredService<SignInManager<AppUser>>();
                    var manager = context.HttpContext.RequestServices.GetRequiredService<UserManager<AppUser>>();
                    var local = await context.HttpContext.AuthenticateAsync(IdentityConstants.ApplicationScheme);
                    var user = local.Principal is null ? null : await signIn.ValidateSecurityStampAsync(local.Principal);
                    if (user is null || !await manager.IsInRoleAsync(user, AccountSetup.Administrator)
                        || await manager.IsLockedOutAsync(user)
                        || !context.Properties.Items.TryGetValue("localUser", out var owner) || owner != user.Id
                        || string.IsNullOrWhiteSpace(context.RefreshToken))
                    { context.Fail("Dropbox-Verbindung nicht autorisiert."); return; }
                    await context.HttpContext.RequestServices.GetRequiredService<DropboxLibrary>().ConnectAsync(context.RefreshToken, context.HttpContext.RequestAborted);
                },
                OnTicketReceived = context =>
                { context.HandleResponse(); context.Response.Redirect("/account/dropbox"); return Task.CompletedTask; },
                OnRemoteFailure = context =>
                { context.HandleResponse(); context.Response.Redirect("/account/dropbox?error=connection"); return Task.CompletedTask; }
            };
        });
    }
}
