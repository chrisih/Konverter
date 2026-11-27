using System.Text.Json;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Storage;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Web.Rendering;

public sealed class RenderOutputStore(string dataPath, IDbContextFactory<AppDbContext> factory)
{
    public string AttemptDirectory(Guid id, Guid token) => Path.Combine(Path.GetFullPath(dataPath), "jobs", id.ToString("N"), token.ToString("N"));
    public string ResultDirectory(Guid id) => Path.Combine(Path.GetFullPath(dataPath), "jobs", id.ToString("N"), "results");

    public async Task<RenderExecutionResult> ValidateAsync(string directory, CancellationToken cancellationToken = default)
    {
        var manifest = Path.Combine(directory, "result.json");
        if (!File.Exists(manifest) || new FileInfo(manifest).Length > 2 * 1024 * 1024) throw new InvalidDataException("Ausgabemanifest fehlt.");
        var result = JsonSerializer.Deserialize<RenderExecutionResult>(await File.ReadAllTextAsync(manifest, cancellationToken));
        if (result?.Targets.Count != 2) throw new InvalidDataException("Ausgabeziele fehlen.");
        foreach (var target in Enum.GetValues<PresentationTarget>())
        {
            var entry = result.Targets[(int)target];
            if (entry.SlideCount is < 1 or > 1000 || entry.PreviewPaths.Count != entry.SlideCount
                || !File.Exists(Path.Combine(directory, target.ToString(), "presentation.pptx"))) throw new InvalidDataException("Ausgabe unvollständig.");
            for (var slide = 1; slide <= entry.SlideCount; slide++)
                if (!File.Exists(Path.Combine(directory, target.ToString(), $"slide-{slide:D4}.png"))) throw new InvalidDataException("Vorschau fehlt.");
        }
        return result;
    }

    public async Task<RenderExecutionResult?> GetAsync(Guid id, CancellationToken cancellationToken = default)
    {
        await using var db = await factory.CreateDbContextAsync(cancellationToken);
        if (!await db.RenderJobs.AnyAsync(j => j.Id == id && j.Status == RenderJobStatus.Succeeded, cancellationToken)) return null;
        try { return await ValidateAsync(ResultDirectory(id), cancellationToken); }
        catch (Exception ex) when (ex is IOException or JsonException or InvalidDataException) { return null; }
    }

    public async Task<Stream?> OpenAsync(Guid id, PresentationTarget target, int? slide, CancellationToken cancellationToken = default)
    {
        if (!Enum.IsDefined(target)) return null;
        var result = await GetAsync(id, cancellationToken);
        if (result is null || (slide is { } index && (index < 1 || index > result.Targets[(int)target].SlideCount))) return null;
        var path = Path.Combine(ResultDirectory(id), target.ToString(), slide is { } number ? $"slide-{number:D4}.png" : "presentation.pptx");
        try { return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read); }
        catch (FileNotFoundException) { return null; }
    }
}
