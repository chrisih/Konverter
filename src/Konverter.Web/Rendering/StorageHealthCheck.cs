using Konverter.Infrastructure.Storage;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Diagnostics.HealthChecks;

namespace Konverter.Web.Rendering;

public sealed class StorageHealthCheck(IDbContextFactory<AppDbContext> factory, string dataPath) : IHealthCheck
{
    public async Task<HealthCheckResult> CheckHealthAsync(HealthCheckContext context, CancellationToken cancellationToken = default)
    {
        var probe = Path.Combine(dataPath, ".health-" + Guid.NewGuid().ToString("N"));
        try
        {
            await using var db = await factory.CreateDbContextAsync(cancellationToken);
            if (!await db.Database.CanConnectAsync(cancellationToken)) return HealthCheckResult.Unhealthy("Datenspeicher nicht erreichbar.");
            await File.WriteAllTextAsync(probe, "ok", cancellationToken);
            return HealthCheckResult.Healthy();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        { return HealthCheckResult.Unhealthy("Datenspeicher nicht beschreibbar."); }
        finally { if (File.Exists(probe)) File.Delete(probe); }
    }
}
