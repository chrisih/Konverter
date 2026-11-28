using System.Diagnostics;
using System.Runtime.InteropServices;
using Konverter.Infrastructure.Rendering;

namespace Konverter.Integration.Tests;

public sealed class RenderProcessTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-process-" + Guid.NewGuid().ToString("N"));
    private string Input => Path.Combine(_root, "input.json");
    private string Output => Path.Combine(_root, "output");
    private static RenderProcessOptions Options(int timeout = 10) => new(
        Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? Path.GetFullPath(Path.Combine(RuntimeEnvironment.GetRuntimeDirectory(), "../../..", OperatingSystem.IsWindows() ? "dotnet.exe" : "dotnet")),
        typeof(TestWorker.WorkerMarker).Assembly.Location, TimeSpan.FromSeconds(timeout), 512L * 1024 * 1024);
    public RenderProcessTests() => Directory.CreateDirectory(_root);
    public void Dispose() => Directory.Delete(_root, true);

    [Fact]
    public async Task SuccessfulProcessDrainsBothOutputPipes()
    {
        await File.WriteAllTextAsync(Input, "success");
        await new RenderProcessRunner().RunAsync(Options(), Input, Output, _ => Task.FromResult(true), CancellationToken.None);
        Assert.True(File.Exists(Path.Combine(Output, "pid.txt")));
    }

    [Fact]
    public async Task WindowsSystemEnvironmentRemainsAvailableForFontDiscovery()
    {
        await File.WriteAllTextAsync(Input, "environment");
        await new RenderProcessRunner().RunAsync(Options(), Input, Output, _ => Task.FromResult(true), CancellationToken.None);
    }

    [Fact]
    public async Task NativeFailureDoesNotBecomeSuccessfulOutput()
    {
        await File.WriteAllTextAsync(Input, "error");
        await Assert.ThrowsAsync<InvalidOperationException>(() => new RenderProcessRunner().RunAsync(Options(), Input, Output,
            _ => Task.FromResult(true), CancellationToken.None));
    }

    [Fact]
    public async Task TimeoutKillsTheWorkerBeforeReturning()
    {
        await File.WriteAllTextAsync(Input, "hang");
        await Assert.ThrowsAsync<TimeoutException>(() => new RenderProcessRunner().RunAsync(Options(1), Input, Output,
            _ => Task.FromResult(true), CancellationToken.None));
        AssertWorkerExited();
    }

    [Fact]
    public async Task LostLeaseStopsTheWorker()
    {
        await File.WriteAllTextAsync(Input, "hang");
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => new RenderProcessRunner().RunAsync(Options(), Input, Output,
            _ => Task.FromResult(false), CancellationToken.None));
        AssertWorkerExited();
    }

    [Fact]
    public async Task MemoryLimitStopsTheWorker()
    {
        await File.WriteAllTextAsync(Input, "memory");
        await Assert.ThrowsAsync<RenderMemoryLimitException>(() => new RenderProcessRunner().RunAsync(
            Options() with { MaxMemoryBytes = 64L * 1024 * 1024 }, Input, Output,
            _ => Task.FromResult(true), CancellationToken.None));
        AssertWorkerExited();
    }

    [Fact]
    public async Task LinuxMemoryLimitIncludesNativeChildren()
    {
        if (!OperatingSystem.IsLinux()) return;
        await File.WriteAllTextAsync(Input, "child-memory");
        await Assert.ThrowsAsync<RenderMemoryLimitException>(() => new RenderProcessRunner().RunAsync(
            Options() with { MaxMemoryBytes = 100L * 1024 * 1024 }, Input, Output,
            _ => Task.FromResult(true), CancellationToken.None));
        AssertWorkerExited();
        Assert.Empty(Directory.GetDirectories(Output, ".native-*"));
    }

    [Fact]
    public async Task HostShutdownStopsTheWorker()
    {
        await File.WriteAllTextAsync(Input, "hang");
        using var cancelled = new CancellationTokenSource(TimeSpan.FromSeconds(1));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => new RenderProcessRunner().RunAsync(Options(), Input, Output,
            _ => Task.FromResult(true), cancelled.Token));
        AssertWorkerExited();
    }

    private void AssertWorkerExited()
    {
        var path = Path.Combine(Output, "pid.txt");
        if (!File.Exists(path)) return; // Cancellation may happen before managed entry.
        var id = int.Parse(File.ReadAllText(path));
        try { using var process = Process.GetProcessById(id); Assert.True(process.HasExited); }
        catch (ArgumentException) { }
    }
}
