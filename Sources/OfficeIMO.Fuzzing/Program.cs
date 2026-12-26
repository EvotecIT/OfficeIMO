using OfficeIMO.Fuzzing;

return Cli.Run(args);

internal static class Cli {
    private const string Usage = """
        OfficeIMO.Fuzzing <command>
          list                                   List the fuzz targets.
          libfuzzer <target> | libfuzzer:<target>
                                                 Run under libfuzzer-dotnet (Linux, OSS-Fuzz).
          run <target> --queue <dir> --findings <dir> [--seeds <dir>]... [--seconds N]
              [--timeout-seconds N] [--max-length N] [--seed N]
                                                 In-process coverage-guided fuzzing for a time budget.
          repro <target> <file|dir>...           Run inputs once and report any defect.
          minimize <target> <input> <output> [seconds]
                                                 Shrink a defect input while it keeps failing the same way.
          instrument <assembly>...               Add coverage recording to engine assemblies in place.
          corpus <target|all> <repository> <output>
                                                 Build seed corpora from repository fixtures.
        """;

    public static unsafe int Run(string[] args) {
        // Instrumented engine assemblies record coverage through this pointer, so it must be valid before any engine
        // code runs. The libFuzzer and local engines replace it with their own coverage maps.
        SharpFuzz.Common.Trace.SharedMem = (byte*)System.Runtime.InteropServices.NativeMemory.AllocZeroed(1 << 16);
        if (args.Length == 0) return Fail(Usage);
        // libfuzzer-dotnet passes a single --target_arg, so it uses the "libfuzzer:<target>" form.
        if (args.Length == 1 && args[0].StartsWith("libfuzzer:", StringComparison.Ordinal)) {
            args = ["libfuzzer", args[0].Substring("libfuzzer:".Length)];
        }
        switch (args[0]) {
            case "list":
                foreach (FuzzTarget target in FuzzTargets.All) Console.WriteLine($"{target.Name,-20} {target.Description}");
                return 0;
            case "instrument":
                foreach (string assembly in args.Skip(1)) {
                    try {
                        SharpFuzz.Fuzzer.Instrument(assembly, _ => true, SharpFuzz.Options.Value);
                    } catch (SharpFuzz.InstrumentationException exception) when (exception.Message.Contains("already instrumented", StringComparison.OrdinalIgnoreCase)) {
                        // A repeated run keeps the assemblies from the first one.
                    }
                }
                return 0;
            case "libfuzzer":
                return RunLibFuzzer(Target(args, 1));
            case "run":
                return RunLocal(Target(args, 1), args.AsSpan(2).ToArray());
            case "repro":
                return Repro(Target(args, 1), args.Skip(2));
            case "minimize":
                if (args.Length is not (4 or 5)) return Fail(Usage);
                return Minimize(Target(args, 1), args[2], args[3],
                    TimeSpan.FromSeconds(args.Length == 5 ? double.Parse(args[4], System.Globalization.CultureInfo.InvariantCulture) : 300));
            case "corpus":
                if (args.Length != 4) return Fail(Usage);
                return BuildCorpus(args[1], args[2], args[3]);
            default:
                return Fail(Usage);
        }
    }

    private static FuzzTarget Target(string[] args, int index) {
        if (args.Length <= index) throw new ArgumentException(Usage);
        return FuzzTargets.Find(args[index]) ?? throw new ArgumentException("Unknown target '" + args[index] + "'. Use 'list'.");
    }

    private static int RunLibFuzzer(FuzzTarget target) {
        SharpFuzz.Fuzzer.LibFuzzer.Run(span => {
            byte[] input = span.ToArray();
            try {
                target.Run(input);
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                // Documented rejection of malformed input.
            }
        });
        return 0;
    }

    private static int RunLocal(FuzzTarget target, string[] options) {
        string? queue = null, findings = null;
        var seeds = new List<string>();
        double seconds = 300, timeout = 10;
        int maxLength = 1024 * 1024, seed = Environment.TickCount;
        for (int i = 0; i < options.Length; i++) {
            string value = i + 1 < options.Length ? options[i + 1] : throw new ArgumentException("Missing value for " + options[i]);
            switch (options[i]) {
                case "--queue": queue = value; break;
                case "--findings": findings = value; break;
                case "--seeds": seeds.Add(value); break;
                case "--seconds": seconds = double.Parse(value, System.Globalization.CultureInfo.InvariantCulture); break;
                case "--timeout-seconds": timeout = double.Parse(value, System.Globalization.CultureInfo.InvariantCulture); break;
                case "--max-length": maxLength = int.Parse(value, System.Globalization.CultureInfo.InvariantCulture); break;
                case "--seed": seed = int.Parse(value, System.Globalization.CultureInfo.InvariantCulture); break;
                default: return Fail("Unknown option " + options[i]);
            }
            i++;
        }
        if (queue is null || findings is null) return Fail(Usage);
        var fuzzer = new LocalFuzzer(new LocalFuzzerOptions(target, queue, seeds, findings,
            TimeSpan.FromSeconds(seconds), TimeSpan.FromSeconds(timeout), maxLength, seed));
        return fuzzer.Run();
    }

    private static int Repro(FuzzTarget target, IEnumerable<string> paths) {
        int defects = 0;
        foreach (string path in paths.SelectMany(path => Directory.Exists(path)
                     ? Directory.EnumerateFiles(path).Where(IsInputFile)
                     : [path])) {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            string outcome;
            try {
                target.Run(File.ReadAllBytes(path));
                outcome = "ok";
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                outcome = "rejected: " + ContractExceptions.Unwrap(exception).GetType().Name;
            } catch (Exception exception) {
                defects++;
                outcome = "DEFECT " + ContractExceptions.Bucket(exception) + Environment.NewLine + ContractExceptions.Unwrap(exception);
            }
            Console.WriteLine($"{Path.GetFileName(path)} [{clock.ElapsedMilliseconds} ms] {outcome}");
        }
        return defects == 0 ? 0 : 1;
    }

    private static string? DefectBucket(FuzzTarget target, byte[] input) {
        try {
            target.Run(input);
            return null;
        } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
            return null;
        } catch (Exception exception) {
            return ContractExceptions.Bucket(exception);
        }
    }

    /// <summary>Removes ever smaller chunks of the input while it still raises the same defect bucket.</summary>
    private static int Minimize(FuzzTarget target, string inputPath, string outputPath, TimeSpan budget) {
        DateTime deadline = DateTime.UtcNow + budget;
        // Removal gets half the budget, so large container inputs still reach the zeroing pass.
        DateTime removalDeadline = DateTime.UtcNow + TimeSpan.FromTicks(budget.Ticks / 2);
        byte[] current = File.ReadAllBytes(inputPath);
        string? bucket = DefectBucket(target, current);
        if (bucket is null) return Fail("The input does not raise a defect.");
        int originalLength = current.Length;
        for (int chunk = Math.Max(1, current.Length / 2); chunk >= 1 && DateTime.UtcNow < removalDeadline; chunk /= 2) {
            bool removed;
            do {
                removed = false;
                for (int start = 0; start + chunk <= current.Length && DateTime.UtcNow < removalDeadline;) {
                    byte[] candidate = new byte[current.Length - chunk];
                    Buffer.BlockCopy(current, 0, candidate, 0, start);
                    Buffer.BlockCopy(current, start + chunk, candidate, start, current.Length - start - chunk);
                    if (DefectBucket(target, candidate) == bucket) {
                        current = candidate;
                        removed = true;
                    } else {
                        start += chunk;
                    }
                }
            } while (removed);
        }
        // Container formats (compound files, ZIP) locate data by offset, so removal rarely helps; zeroing the bytes
        // the defect does not need keeps offsets intact and leaves a fixture that compresses well.
        for (int chunk = Math.Max(1, current.Length / 2); chunk >= 4 && DateTime.UtcNow < deadline; chunk /= 2) {
            for (int start = 0; start < current.Length && DateTime.UtcNow < deadline; start += chunk) {
                int length = Math.Min(chunk, current.Length - start);
                if (current.AsSpan(start, length).IndexOfAnyExcept((byte)0) < 0) continue;
                byte[] candidate = (byte[])current.Clone();
                Array.Clear(candidate, start, length);
                if (DefectBucket(target, candidate) == bucket) current = candidate;
            }
        }
        File.WriteAllBytes(outputPath, current);
        int nonZero = current.Count(value => value != 0);
        Console.WriteLine($"{bucket}: {originalLength} -> {current.Length} bytes, {nonZero} non-zero");
        return 0;
    }

    /// <summary>Findings folders also hold reports, logs and summaries; inputs are .bin files or extensionless hashes.</summary>
    private static bool IsInputFile(string path) =>
        !Path.GetFileName(path).StartsWith('.') && Path.GetExtension(path) is "" or ".bin";

    private static int BuildCorpus(string name, string repository, string output) {
        SeedGenerator.RepositoryRoot = Path.GetFullPath(repository);
        IEnumerable<FuzzTarget> targets = name == "all" ? FuzzTargets.All : [FuzzTargets.Find(name) ?? throw new ArgumentException("Unknown target " + name)];
        List<string> fixtures = new[] { "Sources", "Assets" }
            .Select(folder => Path.Combine(SeedGenerator.RepositoryRoot, folder))
            .Where(Directory.Exists)
            .SelectMany(folder => Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
            .Where(path => !path.Contains(Path.DirectorySeparatorChar + "bin" + Path.DirectorySeparatorChar, StringComparison.Ordinal)
                && !path.Contains(Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar, StringComparison.Ordinal))
            .ToList();
        foreach (FuzzTarget target in targets) {
            string directory = Path.Combine(output, target.Name);
            Directory.CreateDirectory(directory);
            var written = new HashSet<string>(StringComparer.Ordinal);
            int count = 0;
            foreach (string path in fixtures.Where(path => target.SeedExtensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase))
                         .Where(path => new FileInfo(path).Length <= target.MaxSeedBytes)
                         .OrderBy(path => new FileInfo(path).Length)
                         .Take(400)) {
                byte[] data = File.ReadAllBytes(path);
                count += Write(directory, target.ConvertSeed?.Invoke(data) ?? data, written);
            }
            if (target.GenerateSeeds is not null) {
                foreach ((_, byte[] data) in target.GenerateSeeds()) count += Write(directory, data, written);
            }
            Console.WriteLine($"{target.Name,-20} {count} seeds");
        }
        return 0;
    }

    private static int Write(string directory, byte[] data, HashSet<string> written) {
        string hash = Convert.ToHexStringLower(System.Security.Cryptography.SHA1.HashData(data));
        if (!written.Add(hash)) return 0;
        File.WriteAllBytes(Path.Combine(directory, hash), data);
        return 1;
    }

    private static int Fail(string message) {
        Console.Error.WriteLine(message);
        return 2;
    }
}
