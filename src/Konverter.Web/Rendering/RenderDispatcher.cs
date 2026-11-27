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
    public int MaxMemoryMiB { get; set; } = 3072;
    public bool AllowEvaluation { get; set; }
    public string? LicensePath { get; set; }
    public string? FontDirectory { get; set; }
    public string? GoogleFontCacheDirectory { get; set; }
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
            Konverter.Infrastructure.Storage.DiskSpace.RequireAvailable(folder, 512L * 1024 * 1024);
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
            var outputPath = Path.Combine(folder, "output");
            Directory.CreateDirectory(outputPath);
            var renderedTargets = new List<RenderResult>();
            // Separate processes release native caches between output profiles. Both still form one atomic job.
            foreach (var target in lease.Snapshot.Targets)
            {
                await File.WriteAllTextAsync(inputPath, JsonSerializer.Serialize(new RenderExecutionInput(
                    lease.Snapshot with { Targets = [target] }, paths)), cancellation);
                await new RenderProcessRunner().RunAsync(new(options.DotnetPath, options.WorkerPath,
                    TimeSpan.FromSeconds(options.TimeoutSeconds), (long)options.MaxMemoryMiB * 1024 * 1024,
                    options.AllowEvaluation, options.LicensePath, options.FontDirectory, options.GoogleFontCacheDirectory), inputPath, outputPath,
                    token => store.RenewAsync(lease.Job.Id, lease.Token, TimeSpan.FromMinutes(2), token), cancellation);
                var result = JsonSerializer.Deserialize<RenderExecutionResult>(await File.ReadAllTextAsync(Path.Combine(outputPath, "result.json"), cancellation));
                if (result?.Targets.Count != 1) throw new InvalidDataException("Ein Ausgabeziel fehlt.");
                renderedTargets.Add(result.Targets[0]);
            }
            await File.WriteAllTextAsync(Path.Combine(outputPath, "result.json"), JsonSerializer.Serialize(new RenderExecutionResult(renderedTargets)), cancellation);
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
                Konverter.Infrastructure.Storage.InsufficientStorageException => "Nicht genügend freier Speicherplatz für einen neuen Export. Bitte den Administrator verständigen.",
                TimeoutException => "Das Rendering hat das Zeitlimit überschritten.",
                RenderMemoryLimitException => "Das Rendering hat das konfigurierte Speicherlimit überschritten. Bitte den Administrator verständigen.",
                OperationCanceledException => stoppingToken.IsCancellationRequested ? "Die Verarbeitung wurde beim Neustart unterbrochen."
                    : timeout.IsCancellationRequested ? "Das Rendering hat das Zeitlimit überschritten." : "Die Verarbeitung wurde abgebrochen.",
                _ => "Die Präsentationen konnten nicht erzeugt werden. Bitte Medien, Vorlagen, Schriftarten, Renderinglizenz und Ressourcenlimits prüfen."
            };
            await store.FinishAsync(lease.Job.Id, lease.Token, false, message, CancellationToken.None);
        }
        finally
        {
            // Only generated files in this exact attempt directory; original assets and results are elsewhere.
            foreach (var path in Directory.EnumerateFiles(folder, "*", SearchOption.TopDirectoryOnly))
            {
                try { File.Delete(path); }
                catch (IOException ex) { logger.LogWarning(ex, "Arbeitskopie konnte nicht entfernt werden"); }
            }
        }
    }
}
