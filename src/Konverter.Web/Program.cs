using Konverter.Core.Catalog;
using Konverter.Core.Planning;
using Konverter.Web.Components;
using MudBlazor.Services;
using Konverter.Infrastructure.Storage;
using Konverter.Web.Accounts;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Identity;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Konverter.Core.Assets;
using Konverter.Infrastructure.Documents;

var builder = WebApplication.CreateBuilder(args);
builder.WebHost.UseStaticWebAssets();
builder.Services.AddRazorComponents().AddInteractiveServerComponents();
builder.Services.AddMudServices();
builder.Services.AddSingleton<ISongCatalog>(_ => new EvtSongCatalog());
builder.Services.AddScoped<IPlanCompiler, PlanCompiler>();
var dataPath = Path.GetFullPath(builder.Configuration["Storage:DataPath"] ?? Path.Combine(builder.Environment.ContentRootPath, "App_Data"));
Directory.CreateDirectory(dataPath);
var keysPath = Directory.CreateDirectory(Path.Combine(dataPath, "keys"));
builder.Services.AddDataProtection().PersistKeysToFileSystem(keysPath).SetApplicationName("Konverter.Web");
var connectionString = new SqliteConnectionStringBuilder { DataSource = Path.Combine(dataPath, "konverter.db"), ForeignKeys = true }.ToString();
builder.Services.AddDbContextFactory<AppDbContext>(options => options.UseSqlite(connectionString));
builder.Services.AddIdentity<AppUser, IdentityRole>(options =>
{
    options.Password.RequiredLength = 12;
    options.Lockout.MaxFailedAccessAttempts = 5;
    options.Lockout.DefaultLockoutTimeSpan = TimeSpan.FromMinutes(5);
}).AddEntityFrameworkStores<AppDbContext>().AddDefaultTokenProviders();
builder.Services.Configure<SecurityStampValidatorOptions>(options => options.ValidationInterval = TimeSpan.Zero);
builder.Services.ConfigureApplicationCookie(options =>
{
    options.LoginPath = "/account/login";
    options.AccessDeniedPath = "/account/denied";
    options.Cookie.Name = "Konverter.Auth";
    options.ExpireTimeSpan = TimeSpan.FromHours(8);
    options.SlidingExpiration = true;
});
builder.Services.AddAuthorization();
builder.Services.AddCascadingAuthenticationState();
builder.Services.AddScoped<AuthenticationStateProvider, IdentityRevalidationProvider>();
builder.Services.AddScoped<IPlanStore, SqlitePlanStore>();
builder.Services.AddScoped<PlanWorkspace>();
builder.Services.AddSingleton<ITemplateInspector, OpenXmlTemplateInspector>();
builder.Services.AddScoped<IAssetStore>(services => new FileAssetStore(
    services.GetRequiredService<IDbContextFactory<AppDbContext>>(), services.GetRequiredService<ITemplateInspector>(), dataPath));
builder.Services.AddScoped<AssetWorkspace>();
builder.Services.AddSingleton(TimeProvider.System);
builder.Services.AddScoped<Konverter.Core.Rendering.IRenderJobStore, SqliteRenderJobStore>();
builder.Services.AddScoped<RenderJobWorkspace>();
var renderOptions = builder.Configuration.GetSection("Rendering").Get<Konverter.Web.Rendering.WebRenderOptions>() ?? new();
builder.Services.AddSingleton(renderOptions);
builder.Services.AddSingleton(services => new Konverter.Web.Rendering.RenderOutputStore(dataPath,
    services.GetRequiredService<IDbContextFactory<AppDbContext>>()));
builder.Services.AddHostedService<Konverter.Web.Rendering.RenderDispatcher>();
builder.Services.AddRazorPages();
var app = builder.Build();
if (!app.Environment.IsDevelopment())
    app.UseExceptionHandler("/error", createScopeForErrors: true);
app.UseAuthentication();
app.UseAuthorization();
app.UseAntiforgery();
app.MapStaticAssets();
app.MapRazorPages();
app.MapRazorComponents<App>().AddInteractiveServerRenderMode();
await AccountSetup.InitializeAsync(app.Services, app.Configuration);
await ReferenceTemplateSetup.InitializeAsync(app.Services);
app.Run();

public partial class Program;
