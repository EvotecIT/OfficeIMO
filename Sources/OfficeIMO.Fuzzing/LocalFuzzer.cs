using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace OfficeIMO.Fuzzing;

/// <summary>Settings for one in-process fuzzing run.</summary>
internal sealed record LocalFuzzerOptions(
    FuzzTarget Target,
    string QueueDirectory,
    IReadOnlyList<string> SeedDirectories,
    string FindingsDirectory,
    TimeSpan Duration,
    TimeSpan InputTimeout,
    int MaxLength,
    int Seed);

/// <summary>
/// Coverage-guided mutational fuzzing inside one process. Coverage comes from SharpFuzz-instrumented engine
/// assemblies, which record edges in <see cref="SharpFuzz.Common.Trace.SharedMem"/>; without instrumentation the
/// loop still runs as a mutation fuzzer. Used where libFuzzer is not available (for example on macOS).
/// </summary>
/// <remarks>
/// Unexpected exceptions are saved and fuzzing continues. A hang saves the input and exits with code 3; a process
/// crash (stack overflow) leaves the input in <c>.current-input</c>. Build/Fuzzing/Invoke-Fuzzing.ps1 restarts the
/// run for the rest of its budget in both cases.
/// </remarks>
internal sealed unsafe class LocalFuzzer {
    private const int MapSize = 1 << 16;
    public const int HangExitCode = 3;

    private readonly LocalFuzzerOptions _options;
    private readonly byte* _map;
    private readonly byte[] _virgin = new byte[MapSize];
    private readonly List<byte[]> _corpus = [];
    private readonly HashSet<string> _corpusHashes = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _findings = new(StringComparer.Ordinal);
    private readonly Random _random;
    private readonly FileStream _current;
    private readonly Thread _worker;
    private readonly AutoResetEvent _start = new(false);
    private readonly ManualResetEventSlim _done = new(false);
    private byte[] _input = [];
    private Exception? _failure;
    private long _executions;
    private long _slowestMilliseconds;
    private long _mostAllocatedBytes;
    private int _acceptedSeeds;
    private int _edges;

    public LocalFuzzer(LocalFuzzerOptions options) {
        _options = options;
        _random = new Random(options.Seed);
        _map = (byte*)NativeMemory.AllocZeroed(MapSize);
        SharpFuzz.Common.Trace.SharedMem = _map;
        Directory.CreateDirectory(options.QueueDirectory);
        Directory.CreateDirectory(options.FindingsDirectory);
        _slowestMilliseconds = ReadRecord("slowest");
        _mostAllocatedBytes = ReadRecord("most-allocated");
        _current = new FileStream(Path.Combine(options.FindingsDirectory, ".current-input"), FileMode.Create, FileAccess.Write, FileShare.Read);
        // Parsers run on a 1 MB stack, the smallest common host stack, so deep recursion shows up as a crash here.
        _worker = new Thread(WorkerLoop, 1024 * 1024) { IsBackground = true, Name = "fuzz-target" };
        _worker.Start();
    }

    public int Run() {
        var clock = Stopwatch.StartNew();
        LoadCorpus();
        var mutator = new Mutator(_random, _options.MaxLength, Mutator.BuildDictionary(_corpus));
        foreach (byte[] seed in _corpus.ToArray()) {
            if (clock.Elapsed >= _options.Duration) break;
            if (!Execute(seed, out bool _)) {
                WriteSummary(clock.Elapsed, hang: true);
                return HangExitCode;
            }
            if (_failure is null) _acceptedSeeds++;
        }
        int seeds = _corpus.Count;
        if (_corpus.Count == 0) AddToCorpus([], persist: true);
        Console.WriteLine($"[{_options.Target.Name}] seeds={seeds} accepted={_acceptedSeeds} edges={_edges} instrumented={_edges > 0}");

        TimeSpan nextStatus = TimeSpan.FromSeconds(30);
        while (clock.Elapsed < _options.Duration) {
            byte[] parent = PickParent();
            byte[] candidate = mutator.Mutate(parent, _corpus);
            if (_options.Target.RepairChecksums is { } repair && _executions % 3 != 0) candidate = repair(candidate);
            if (!Execute(candidate, out bool newCoverage)) {
                WriteSummary(clock.Elapsed, hang: true);
                return HangExitCode;
            }
            if (newCoverage) AddToCorpus(candidate, persist: true);
            if (clock.Elapsed >= nextStatus) {
                nextStatus += TimeSpan.FromSeconds(30);
                Console.WriteLine($"[{_options.Target.Name}] {clock.Elapsed:hh\\:mm\\:ss} execs={_executions} "
                    + $"exec/s={_executions / Math.Max(1, clock.Elapsed.TotalSeconds):F0} corpus={_corpus.Count} edges={_edges} findings={_findings.Count}");
            }
        }
        WriteSummary(clock.Elapsed, hang: false);
        return 0;
    }

    private void LoadCorpus() {
        // Inputs that hung or killed an earlier run of this target are saved as findings; replaying them on
        // every restart would spend the whole budget reproducing the same finding.
        var failed = new HashSet<string>(StringComparer.Ordinal);
        if (Directory.Exists(_options.FindingsDirectory)) {
            foreach (string path in Directory.EnumerateFiles(_options.FindingsDirectory, "*.bin")) {
                string name = Path.GetFileNameWithoutExtension(path);
                if (!name.StartsWith("hang-", StringComparison.Ordinal) && !name.StartsWith("crash-process-", StringComparison.Ordinal)) continue;
                int dash = name.LastIndexOf('-');
                if (dash >= 0) failed.Add(name[(dash + 1)..]);
            }
        }
        foreach (string directory in new[] { _options.QueueDirectory }.Concat(_options.SeedDirectories)) {
            if (!Directory.Exists(directory)) continue;
            foreach (string path in Directory.EnumerateFiles(directory).OrderBy(path => path, StringComparer.Ordinal)) {
                var info = new FileInfo(path);
                if (info.Name.StartsWith('.') || info.Length > _options.MaxLength) continue;
                byte[] data = File.ReadAllBytes(path);
                if (failed.Count > 0 && failed.Contains(Hash(data)[..16])) continue;
                AddToCorpus(data, persist: false);
            }
        }
    }

    private void AddToCorpus(byte[] data, bool persist) {
        string hash = Hash(data);
        if (!_corpusHashes.Add(hash)) return;
        _corpus.Add(data);
        if (persist) File.WriteAllBytes(Path.Combine(_options.QueueDirectory, hash), data);
    }

    private byte[] PickParent() {
        // Favour recent discoveries: half of the picks come from the newest fifth of the corpus.
        if (_corpus.Count > 10 && _random.Next(2) == 0) {
            int recent = Math.Max(1, _corpus.Count / 5);
            return _corpus[_corpus.Count - 1 - _random.Next(recent)];
        }
        return _corpus[_random.Next(_corpus.Count)];
    }

    /// <summary>Runs one input. Returns false when it did not finish within the timeout.</summary>
    private bool Execute(byte[] input, out bool newCoverage) {
        _current.Position = 0;
        _current.Write(input, 0, input.Length);
        _current.SetLength(input.Length);
        _current.Flush();

        new Span<byte>(_map, MapSize).Clear();
        SharpFuzz.Common.Trace.PrevLocation = 0;
        _input = input;
        _failure = null;
        _done.Reset();
        long started = Stopwatch.GetTimestamp();
        long allocated = GC.GetTotalAllocatedBytes();
        _start.Set();
        if (!_done.Wait(_options.InputTimeout)) {
            string path = Save("hang", "Timeout", input, $"Input did not finish within {_options.InputTimeout.TotalSeconds:F0}s.");
            Console.WriteLine($"[{_options.Target.Name}] HANG saved to {path}");
            newCoverage = false;
            return false;
        }
        // Both are measured before a record is written, because writing one allocates as well.
        long milliseconds = (long)Stopwatch.GetElapsedTime(started).TotalMilliseconds;
        long bytes = GC.GetTotalAllocatedBytes() - allocated;
        _executions++;
        KeepRecord("slowest", milliseconds, input, ref _slowestMilliseconds);
        KeepRecord("most-allocated", bytes, input, ref _mostAllocatedBytes);
        newCoverage = MergeCoverage();
        if (_failure is not null && !ContractExceptions.IsExpected(_failure)) RecordFinding(input, _failure);
        return true;
    }

    /// <summary>
    /// Keeps the most expensive input, because a reader can bound neither time nor memory and still not fail. The value is
    /// stored beside it, so a target that restarts after a hang or a crash doesn't replace it with a cheaper one.
    /// </summary>
    private void KeepRecord(string name, long value, byte[] input, ref long record) {
        if (value <= record) return;
        record = value;
        File.WriteAllBytes(Path.Combine(_options.FindingsDirectory, name + ".input"), input);
        File.WriteAllText(Path.Combine(_options.FindingsDirectory, name + ".value"), value.ToString(CultureInfo.InvariantCulture));
    }

    private long ReadRecord(string name) {
        string path = Path.Combine(_options.FindingsDirectory, name + ".value");
        return File.Exists(path) && long.TryParse(File.ReadAllText(path), NumberStyles.None, CultureInfo.InvariantCulture, out long value) ? value : 0;
    }

    private void WorkerLoop() {
        while (true) {
            _start.WaitOne();
            try {
                _options.Target.Run(_input);
            } catch (Exception exception) {
                _failure = exception;
            }
            _done.Set();
        }
    }

    private bool MergeCoverage() {
        bool found = false;
        for (int i = 0; i < MapSize; i++) {
            byte hits = _map[i];
            if (hits == 0) continue;
            byte bucket = hits switch {
                1 => 1, 2 => 2, 3 => 4, <= 7 => 8, <= 15 => 16, <= 31 => 32, <= 127 => 64, _ => 128
            };
            if ((bucket & ~_virgin[i]) != 0) {
                if (_virgin[i] == 0) _edges++;
                _virgin[i] |= bucket;
                found = true;
            }
        }
        return found;
    }

    private void RecordFinding(byte[] input, Exception exception) {
        string bucket = ContractExceptions.Bucket(exception);
        if (_findings.TryGetValue(bucket, out int count)) {
            _findings[bucket] = count + 1;
            return;
        }
        _findings[bucket] = 1;
        Exception unwrapped = ContractExceptions.Unwrap(exception);
        string path = Save("crash", unwrapped.GetType().Name, input, bucket + Environment.NewLine + unwrapped);
        Console.WriteLine($"[{_options.Target.Name}] NEW {bucket} -> {path}");
    }

    private string Save(string kind, string label, byte[] input, string details) {
        string name = kind + "-" + label + "-" + Hash(input)[..16];
        string path = Path.Combine(_options.FindingsDirectory, name + ".bin");
        File.WriteAllBytes(path, input);
        File.WriteAllText(Path.Combine(_options.FindingsDirectory, name + ".txt"), details);
        return path;
    }

    private void WriteSummary(TimeSpan elapsed, bool hang) {
        string path = Path.Combine(_options.FindingsDirectory, "summary-" + DateTime.UtcNow.ToString("yyyyMMddHHmmss") + ".json");
        var summary = new {
            target = _options.Target.Name,
            seconds = Math.Round(elapsed.TotalSeconds),
            executions = _executions,
            corpus = _corpus.Count,
            edges = _edges,
            acceptedSeeds = _acceptedSeeds,
            slowestMilliseconds = _slowestMilliseconds,
            mostAllocatedMegabytes = _mostAllocatedBytes / (1024 * 1024),
            endedWithHang = hang,
            findings = _findings
        };
        File.WriteAllText(path, JsonSerializer.Serialize(summary, new JsonSerializerOptions { WriteIndented = true }), Encoding.UTF8);
    }

    private static string Hash(byte[] data) => Convert.ToHexStringLower(SHA1.HashData(data));
}
