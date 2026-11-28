using System.Diagnostics;

namespace Konverter.Infrastructure.Rendering;

public sealed record RenderProcessOptions(string DotnetPath, string WorkerPath, TimeSpan Timeout, long MaxMemoryBytes,
    string? FontDirectory = null,
    string? GoogleFontCacheDirectory = null);
public sealed class RenderMemoryLimitException() : InvalidOperationException("Das Rendering hat das Speicherlimit überschritten.");

/// <summary>Runs one native conversion at a time outside the web process.</summary>
public sealed class RenderProcessRunner
{
    public async Task RunAsync(RenderProcessOptions options, string inputPath, string outputDirectory,
        Func<CancellationToken, Task<bool>> keepLease, CancellationToken cancellationToken)
    {
        if (!Path.IsPathFullyQualified(options.WorkerPath) || !File.Exists(options.WorkerPath))
            throw new InvalidOperationException("Der RenderWorker ist nicht verfügbar.");
        if (options.Timeout < TimeSpan.FromSeconds(1) || options.MaxMemoryBytes < 16 * 1024 * 1024)
            throw new ArgumentOutOfRangeException(nameof(options));
        var start = new ProcessStartInfo(options.DotnetPath)
        { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        start.ArgumentList.Add(options.WorkerPath);
        start.ArgumentList.Add("render"); start.ArgumentList.Add(inputPath); start.ArgumentList.Add(outputDirectory);
        var inherited = start.Environment.ToDictionary(pair => pair.Key, pair => pair.Value,
            OperatingSystem.IsWindows() ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
        start.Environment.Clear();
        foreach (var name in new[] { "PATH", "SystemRoot", "SystemDrive", "WINDIR", "USERPROFILE", "LOCALAPPDATA", "APPDATA", "PROGRAMDATA",
            "TEMP", "TMP", "HOME", "DOTNET_ROOT", "LD_LIBRARY_PATH", "LANG" })
            if (inherited.TryGetValue(name, out var value)) start.Environment[name] = value;
        if (options.FontDirectory is not null) start.Environment["KONVERTER_FONT_DIRECTORY"] = options.FontDirectory;
        if (options.GoogleFontCacheDirectory is not null) start.Environment["KONVERTER_GOOGLE_FONT_CACHE"] = options.GoogleFontCacheDirectory;
        Directory.CreateDirectory(outputDirectory);
        var temporaryDirectory = Path.Combine(Path.GetFullPath(outputDirectory), ".native-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temporaryDirectory);
        start.Environment["TMPDIR"] = temporaryDirectory;
        using var process = new Process { StartInfo = start };
        if (!process.Start()) throw new InvalidOperationException("Der RenderWorker konnte nicht gestartet werden.");
        // Drain both pipes; retain at most 4 KiB of stderr for server diagnostics.
        var stdout = process.StandardOutput.BaseStream.CopyToAsync(Stream.Null);
        var stderr = CaptureDiagnosticsAsync(process.StandardError);
        var watch = Stopwatch.StartNew();
        try
        {
            var heartbeat = TimeSpan.Zero;
            while (!process.HasExited)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (watch.Elapsed > options.Timeout) throw new TimeoutException("Das Rendering hat das Zeitlimit überschritten.");
                process.Refresh();
                if (ProcessMemory.WorkingSetIncludingChildren(process.Id) > options.MaxMemoryBytes) throw new RenderMemoryLimitException();
                if (watch.Elapsed >= heartbeat)
                {
                    if (!await keepLease(cancellationToken)) throw new OperationCanceledException("Der Auftrag wurde abgebrochen oder seine Reservierung ist abgelaufen.");
                    heartbeat = watch.Elapsed + TimeSpan.FromSeconds(5);
                }
                await Task.Delay(250, cancellationToken);
            }
            await process.WaitForExitAsync(cancellationToken);
            if (!await keepLease(cancellationToken)) throw new OperationCanceledException("Der Auftrag wurde abgebrochen.");
            if (process.ExitCode != 0) throw new InvalidOperationException("RenderWorker: " + await stderr);
        }
        finally
        {
            if (!process.HasExited) process.Kill(entireProcessTree: true);
            await process.WaitForExitAsync(CancellationToken.None);
            await Task.WhenAll(stdout, stderr);
            Directory.Delete(temporaryDirectory, recursive: true);
        }
    }

    private static async Task<string> CaptureDiagnosticsAsync(TextReader reader)
    {
        var result = new System.Text.StringBuilder();
        var buffer = new char[1024];
        int count;
        while ((count = await reader.ReadAsync(buffer)) > 0)
            if (result.Length < 4096) result.Append(buffer, 0, Math.Min(count, 4096 - result.Length));
        return result.ToString();
    }
}
