using Konverter.Core.Rendering;
using Konverter.Infrastructure.Storage;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Web.Rendering;

/// <summary>Opt-in expiry of generated export bytes; keeps plans, source assets and job audit records.</summary>
public sealed class ExportRetentionService(IServiceScopeFactory scopes, RenderOutputStore outputs,
    IConfiguration configuration, ILogger<ExportRetentionService> logger) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        var days = configuration.GetValue<int>("Storage:ExportRetentionDays");
        if (days <= 0) return;
        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                await using var scope = scopes.CreateAsyncScope();
                var factory = scope.ServiceProvider.GetRequiredService<IDbContextFactory<AppDbContext>>();
                await using var db = await factory.CreateDbContextAsync(stoppingToken);
                var before = DateTimeOffset.UtcNow.AddDays(-days).UtcTicks;
                var ids = await db.RenderJobs.AsNoTracking().Where(j => j.Status != RenderJobStatus.Queued && j.Status != RenderJobStatus.Running
                    && j.FinishedAtUtcTicks < before).Select(j => j.Id).ToListAsync(stoppingToken);
                foreach (var id in ids)
                {
                    stoppingToken.ThrowIfCancellationRequested();
                    var path = Path.GetDirectoryName(outputs.ResultDirectory(id))!;
                    DeleteGeneratedDirectory(path);
                }
            }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested) { break; }
            catch (Exception ex) { logger.LogWarning(ex, "Exportbereinigung fehlgeschlagen"); }
            try { await Task.Delay(TimeSpan.FromHours(1), stoppingToken); }
            catch (OperationCanceledException) { break; }
        }
    }

    private static void DeleteGeneratedDirectory(string path)
    {
        // The caller supplies only the fixed GUID job directory. Do not traverse symlinks/junctions.
        if (!Directory.Exists(path)) return;
        for (var ancestor = new DirectoryInfo(path); ancestor is not null; ancestor = ancestor.Parent)
            if (ancestor.Attributes.HasFlag(FileAttributes.ReparsePoint)) throw new IOException("Verknüpftes Datenverzeichnis wird nicht bereinigt.");
        DeleteTree(path);
    }
    private static void DeleteTree(string path)
    {
        foreach (var entry in new DirectoryInfo(path).EnumerateFileSystemInfos())
        {
            if (entry.Attributes.HasFlag(FileAttributes.ReparsePoint)) throw new IOException("Verknüpfte Exportdatei wird nicht bereinigt.");
            if (entry is DirectoryInfo) DeleteTree(entry.FullName); else entry.Delete();
        }
        Directory.Delete(path);
    }
}
