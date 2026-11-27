using System.Security.Cryptography;
using System.Text.Json;
using Konverter.Core.Assets;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Rendering;

namespace Konverter.Web.Rendering;

public sealed class WebRenderOptions
{
    public bool Enabled { get; set; }
    public string WorkerPath { get; set; } = "";
    public string DotnetPath { get; set; } = "dotnet";
    public int TimeoutSeconds { get; set; } = 180;
    public int MaxMemoryMiB { get; set; } = 1536;
    public bool AllowEvaluation { get; set; }
    public string? LicensePath { get; set; }
    public string? FontDirectory { get; set; }
}

public sealed class RenderDispatcher(IServiceScopeFactory scopes, WebRenderOptions options, RenderOutputStore outputs,
    ILogger<RenderDispatcher> logger) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        if (!options.Enabled) return;
        if (!Path.IsPathFullyQualified(options.WorkerPath) || !File.Exists(options.WorkerPath)
            || options.TimeoutSeconds is < 1 or > 3600 || options.MaxMemoryMiB is < 64 or > 16384)
            throw new InvalidOperationException("Die RenderWorker-Konfiguration ist ungültig.");
        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                await using var scope = scopes.CreateAsyncScope();
                var store = scope.ServiceProvider.GetRequiredService<IRenderJobStore>();
                await store.FailExpiredAsync(stoppingToken);
                var lease = await store.TryClaimAsync(TimeSpan.FromMinutes(2), stoppingToken);
                if (lease is null) { await Task.Delay(TimeSpan.FromSeconds(2), stoppingToken); continue; }
                await ExecuteJobAsync(scope.ServiceProvider, store, lease, stoppingToken);
            }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested) { break; }
            catch (Exception ex)
            {
                logger.LogError(ex, "Auftragsverarbeitung fehlgeschlagen");
                try { await Task.Delay(TimeSpan.FromSeconds(5), stoppingToken); }
                catch (OperationCanceledException) { break; }
            }
        }
    }

    private async Task ExecuteJobAsync(IServiceProvider services, IRenderJobStore store, RenderJobLease lease, CancellationToken stoppingToken)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(stoppingToken);
        timeout.CancelAfter(TimeSpan.FromSeconds(options.TimeoutSeconds));
        var cancellation = timeout.Token;
        var folder = outputs.AttemptDirectory(lease.Job.Id, lease.Token);
        Directory.CreateDirectory(folder);
        try
        {
            var assets = services.GetRequiredService<IAssetStore>();
            var paths = new Dictionary<Guid, string>();
            foreach (var asset in lease.Snapshot.Assets)
            {
                if (!await store.RenewAsync(lease.Job.Id, lease.Token, TimeSpan.FromMinutes(2), cancellation))
                    throw new OperationCanceledException();
                // Preserve the validated extension, while generating all actual filesystem names ourselves.
                var path = Path.Combine(folder, asset.Id.ToString("N") + Path.GetExtension(asset.OriginalName).ToLowerInvariant());
                await using (var input = await assets.OpenReadAsync(asset.Id, cancellation))
                await using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None, 81920, true))
                    await input.CopyToAsync(output, cancellation);
                await using var verify = File.OpenRead(path);
                var hash = Convert.ToHexStringLower(await SHA256.HashDataAsync(verify, cancellation));
                if (verify.Length != asset.ByteLength || !string.Equals(hash, asset.SHA256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Eine gespeicherte Dateiversion stimmt nicht mit dem Auftrag überein.");
                paths.Add(asset.Id, path);
            }
            var inputPath = Path.Combine(folder, "input.json");
            await File.WriteAllTextAsync(inputPath, JsonSerializer.Serialize(new RenderExecutionInput(lease.Snapshot, paths)), cancellation);
            var outputPath = Path.Combine(folder, "output");
            Directory.CreateDirectory(outputPath);
            await new RenderProcessRunner().RunAsync(new(options.DotnetPath, options.WorkerPath,
                TimeSpan.FromSeconds(options.TimeoutSeconds), (long)options.MaxMemoryMiB * 1024 * 1024,
                options.AllowEvaluation, options.LicensePath, options.FontDirectory), inputPath, outputPath,
                token => store.RenewAsync(lease.Job.Id, lease.Token, TimeSpan.FromMinutes(2), token), cancellation);
            await outputs.ValidateAsync(outputPath, cancellation);
            cancellation.ThrowIfCancellationRequested();
            // Publish bytes first; downloads additionally require the atomic successful job state.
            Directory.Move(outputPath, outputs.ResultDirectory(lease.Job.Id));
            await store.FinishAsync(lease.Job.Id, lease.Token, true, cancellationToken: cancellation);
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Exportauftrag {JobId} wurde nicht abgeschlossen", lease.Job.Id);
            var message = ex switch
            {
                InvalidDataException => "Eine Auftragsdatei fehlt, wurde verändert oder die Ausgabe ist unvollständig.",
                TimeoutException => "Das Rendering hat das Zeitlimit überschritten.",
                OperationCanceledException => stoppingToken.IsCancellationRequested ? "Die Verarbeitung wurde beim Neustart unterbrochen."
                    : timeout.IsCancellationRequested ? "Das Rendering hat das Zeitlimit überschritten." : "Die Verarbeitung wurde abgebrochen.",
                _ => "Die Präsentationen konnten nicht erzeugt werden. Bitte Medien, Vorlagen, Schriftarten, Renderinglizenz und Ressourcenlimits prüfen."
            };
            await store.FinishAsync(lease.Job.Id, lease.Token, false, message, CancellationToken.None);
        }
    }
}
