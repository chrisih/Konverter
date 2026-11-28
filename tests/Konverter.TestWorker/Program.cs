namespace Konverter.TestWorker;

public static class WorkerMarker
{
    public static async Task<int> Main(string[] args)
    {
        var mode = await File.ReadAllTextAsync(args[1]);
        Directory.CreateDirectory(args[2]);
        await File.WriteAllTextAsync(Path.Combine(args[2], "pid.txt"), Environment.ProcessId.ToString());
        if (mode == "hang") await Task.Delay(Timeout.InfiniteTimeSpan);
        if (mode == "child-memory")
        {
            var childInput = Path.Combine(args[2], "child-input.txt");
            await File.WriteAllTextAsync(childInput, "memory");
            var start = new System.Diagnostics.ProcessStartInfo(Environment.ProcessPath!) { UseShellExecute = false };
            start.ArgumentList.Add(typeof(WorkerMarker).Assembly.Location);
            start.ArgumentList.Add("render");
            start.ArgumentList.Add(childInput);
            start.ArgumentList.Add(Path.Combine(args[2], "child"));
            using var child = System.Diagnostics.Process.Start(start)!;
            await Task.Delay(Timeout.InfiniteTimeSpan);
        }
        if (mode == "memory")
        {
            var bytes = new byte[128 * 1024 * 1024];
            Array.Fill(bytes, (byte)1);
            await Task.Delay(Timeout.InfiniteTimeSpan);
            GC.KeepAlive(bytes);
        }
        if (mode == "error") return 1;
        if (mode == "environment" && OperatingSystem.IsWindows() && string.IsNullOrEmpty(Environment.GetEnvironmentVariable("windir"))) return 2;
        // More than a typical pipe buffer: the parent must drain both streams.
        await Console.Out.WriteAsync(new string('o', 100000));
        await Console.Error.WriteAsync(new string('e', 100000));
        return 0;
    }
}
