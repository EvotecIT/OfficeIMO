using System.Diagnostics;
using System.Reflection;
using System.Text.Json;

namespace OfficeIMO.RealWorldCorpus;

internal static class CorpusProcess {
    public static async Task<CorpusProcessResult> RunAsync(
        string command,
        string stage,
        string inputPath,
        long maxFileBytes,
        string? expectedSha256,
        TimeSpan timeout,
        CancellationToken cancellationToken,
        IReadOnlyList<string>? extraArguments = null,
        int? heapLimitMegabytes = null) {
        ProcessStartInfo startInfo = CreateStartInfo(command, stage, inputPath, maxFileBytes, expectedSha256, extraArguments);
        // A worker over its heap limit fails with OutOfMemoryException instead of exhausting the machine the other
        // workers and the coordinator share.
        if (heapLimitMegabytes is int limit) {
            startInfo.Environment["DOTNET_GCHeapHardLimit"] = ((long)limit * 1024L * 1024L).ToString("X", System.Globalization.CultureInfo.InvariantCulture);
        }
        // Each worker gets its own temp folder, deleted once the worker has exited, so files a killed worker left
        // behind (a save round trip's copies, an engine's spill files) don't build up over a long run.
        string temp = Path.Combine(Path.GetTempPath(), "officeimo-corpus-worker-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        foreach (string variable in new[] { "TMPDIR", "TMP", "TEMP" }) startInfo.Environment[variable] = temp;
        try {
            return await RunWorkerAsync(startInfo, timeout, cancellationToken).ConfigureAwait(false);
        } finally {
            try { Directory.Delete(temp, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    private static async Task<CorpusProcessResult> RunWorkerAsync(ProcessStartInfo startInfo, TimeSpan timeout, CancellationToken cancellationToken) {
        using var process = new Process { StartInfo = startInfo };
        var stopwatch = Stopwatch.StartNew();
        if (!process.Start()) throw new InvalidOperationException("Unable to start the corpus worker process.");

        Task<string> stdout = process.StandardOutput.ReadToEndAsync(cancellationToken);
        Task<string> stderr = process.StandardError.ReadToEndAsync(cancellationToken);
        using var timeoutSource = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutSource.CancelAfter(timeout);
        try {
            await process.WaitForExitAsync(timeoutSource.Token).ConfigureAwait(false);
            string output = await stdout.ConfigureAwait(false);
            _ = await stderr.ConfigureAwait(false);
            stopwatch.Stop();
            if (process.ExitCode != 0) {
                return CorpusProcessResult.Failed(stopwatch.ElapsedMilliseconds, "worker-exit-" + process.ExitCode);
            }
            CorpusWorkerResult? result = JsonSerializer.Deserialize<CorpusWorkerResult>(output, CorpusJson.Options);
            return result == null
                ? CorpusProcessResult.Failed(stopwatch.ElapsedMilliseconds, "worker-empty-result")
                : CorpusProcessResult.Completed(stopwatch.ElapsedMilliseconds, result);
        } catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested) {
            TryKill(process);
            await IgnoreFailure(stdout).ConfigureAwait(false);
            await IgnoreFailure(stderr).ConfigureAwait(false);
            stopwatch.Stop();
            string? lane = stderr.IsCompletedSuccessfully
                ? stderr.Result.Split('\n').Select(line => line.Trim())
                    .LastOrDefault(line => line.StartsWith(OpenXmlDifferentialProbe.LaneStartPrefix, StringComparison.Ordinal))?
                    .Substring(OpenXmlDifferentialProbe.LaneStartPrefix.Length)
                : null;
            return CorpusProcessResult.TimedOut(stopwatch.ElapsedMilliseconds, lane);
        } catch {
            TryKill(process);
            throw;
        }
    }

    private static ProcessStartInfo CreateStartInfo(string command, string stage, string inputPath,
        long maxFileBytes, string? expectedSha256, IReadOnlyList<string>? extraArguments) {
        string assemblyPath = Assembly.GetExecutingAssembly().Location;
        string processPath = Environment.ProcessPath ?? throw new InvalidOperationException("Current process path is unavailable.");
        bool hostedByDotNet = string.Equals(Path.GetFileNameWithoutExtension(processPath), "dotnet", StringComparison.OrdinalIgnoreCase);
        var startInfo = new ProcessStartInfo {
            FileName = hostedByDotNet ? processPath : processPath,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true
        };
        if (hostedByDotNet) startInfo.ArgumentList.Add(assemblyPath);
        startInfo.ArgumentList.Add(command);
        startInfo.ArgumentList.Add("--stage");
        startInfo.ArgumentList.Add(stage);
        startInfo.ArgumentList.Add("--input");
        startInfo.ArgumentList.Add(inputPath);
        startInfo.ArgumentList.Add("--max-file-bytes");
        startInfo.ArgumentList.Add(maxFileBytes.ToString(System.Globalization.CultureInfo.InvariantCulture));
        if (expectedSha256 != null) {
            startInfo.ArgumentList.Add("--expected-sha256");
            startInfo.ArgumentList.Add(expectedSha256);
        }
        if (extraArguments != null) {
            foreach (string argument in extraArguments) startInfo.ArgumentList.Add(argument);
        }
        return startInfo;
    }

    private static void TryKill(Process process) {
        try {
            if (!process.HasExited) {
                process.Kill(entireProcessTree: true);
                process.WaitForExit(5000);
            }
        } catch (InvalidOperationException) {
        } catch (System.ComponentModel.Win32Exception) {
        }
    }

    private static async Task IgnoreFailure(Task task) {
        try { await task.ConfigureAwait(false); } catch { }
    }
}

internal sealed class CorpusProcessResult {
    public bool IsTimedOut { get; private set; }
    public long DurationMilliseconds { get; private set; }
    public CorpusWorkerResult? Worker { get; private set; }
    public string? FailureCode { get; private set; }
    public string? TimedOutStage { get; private set; }

    public static CorpusProcessResult Completed(long durationMilliseconds, CorpusWorkerResult worker) => new() {
        DurationMilliseconds = durationMilliseconds,
        Worker = worker
    };

    public static CorpusProcessResult Failed(long durationMilliseconds, string failureCode) => new() {
        DurationMilliseconds = durationMilliseconds,
        FailureCode = failureCode
    };

    public static CorpusProcessResult TimedOut(long durationMilliseconds, string? stage = null) => new() {
        IsTimedOut = true,
        DurationMilliseconds = durationMilliseconds,
        TimedOutStage = stage
    };
}
