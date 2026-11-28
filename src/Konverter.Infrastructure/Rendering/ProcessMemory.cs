using System.Diagnostics;
using System.Globalization;

namespace Konverter.Infrastructure.Rendering;

public static class ProcessMemory
{
    /// <summary>Linux RSS sum includes LibreOffice/Python/Poppler children; shared pages may be counted twice.</summary>
    public static long WorkingSetIncludingChildren(int rootPid)
    {
        if (!OperatingSystem.IsLinux())
        {
            try { using var process = Process.GetProcessById(rootPid); return process.WorkingSet64; }
            catch (ArgumentException) { return 0; }
        }
        var processes = new Dictionary<int, (int Parent, long Rss)>();
        foreach (var directory in Directory.EnumerateDirectories("/proc"))
        {
            if (!int.TryParse(Path.GetFileName(directory), out var pid)) continue;
            try
            {
                var stat = File.ReadAllText(Path.Combine(directory, "stat"));
                var fields = stat[(stat.LastIndexOf(')') + 2)..].Split(' ');
                processes[pid] = (int.Parse(fields[1], CultureInfo.InvariantCulture),
                    long.Parse(fields[21], CultureInfo.InvariantCulture) * Environment.SystemPageSize);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* Process exited. */ }
        }
        var included = new HashSet<int> { rootPid };
        bool changed;
        do
        {
            changed = false;
            foreach (var pair in processes)
                if (included.Contains(pair.Value.Parent)) changed |= included.Add(pair.Key);
        } while (changed);
        return processes.Where(p => included.Contains(p.Key)).Sum(p => p.Value.Rss);
    }
}
