using System.Diagnostics;

namespace Konverter.Rendering.OpenXml;

/// <summary>No shell interpolation; bounded diagnostics and a deadline for every native child.</summary>
public static class NativeCommand
{
    public static long PeakWorkingSetBytes { get; private set; }
    public static string Run(string executable, IEnumerable<string> arguments, int timeoutSeconds = 90)
    {
        var start = new ProcessStartInfo(executable)
        { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        foreach (var argument in arguments) start.ArgumentList.Add(argument);
        using var process = Process.Start(start) ?? throw new IOException("Das Konvertierungsprogramm konnte nicht gestartet werden.");
        var stdout = CaptureAsync(process.StandardOutput);
        var stderr = CaptureAsync(process.StandardError);
        try
        {
            var watch = Stopwatch.StartNew();
            while (!process.WaitForExit(200))
            {
                PeakWorkingSetBytes = Math.Max(PeakWorkingSetBytes,
                    Konverter.Infrastructure.Rendering.ProcessMemory.WorkingSetIncludingChildren(Environment.ProcessId));
                if (watch.Elapsed.TotalSeconds > timeoutSeconds)
                    throw new TimeoutException("Das Konvertierungsprogramm hat das Zeitlimit überschritten.");
            }
            Task.WhenAll(stdout, stderr).GetAwaiter().GetResult();
            if (process.ExitCode != 0) throw new InvalidDataException($"{Path.GetFileName(executable)}: {stderr.Result}");
            return stdout.Result.Trim();
        }
        finally
        {
            if (!process.HasExited) process.Kill(entireProcessTree: true);
            process.WaitForExit();
            Task.WhenAll(stdout, stderr).GetAwaiter().GetResult();
        }
    }

    private static async Task<string> CaptureAsync(TextReader reader)
    {
        var text = new System.Text.StringBuilder();
        var buffer = new char[1024];
        int count;
        while ((count = await reader.ReadAsync(buffer)) > 0)
            if (text.Length < 65536) text.Append(buffer, 0, Math.Min(count, 65536 - text.Length));
        return text.ToString();
    }
}
