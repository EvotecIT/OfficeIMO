using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Running;

namespace OfficeIMO.ReleaseComparison;

/// <summary>
/// <c>prepare</c> writes the shared input files, <c>validate</c> runs every workload once and prints what it read back,
/// <c>loop &lt;Class.Method&gt; &lt;count&gt;</c> runs one benchmark repeatedly for a profiler to attach to, and any other
/// arguments go to BenchmarkDotNet. Both sides read the same input files, so prepare them once.
/// </summary>
public static class Program {
    public static int Main(string[] args) {
        if (args.Length > 0 && args[0] == "prepare") {
            Fixtures.Prepare();
            Console.WriteLine("Fixtures written to " + Fixtures.Directory);
            return 0;
        }

        if (args.Length > 0 && args[0] == "validate") {
            return Validation.Run(args.Skip(1).ToArray());
        }

        if (args.Length > 0 && args[0] == "loop") {
            return Loop(args);
        }

        Fixtures.EnsurePrepared();
        BenchmarkSwitcher.FromAssembly(typeof(Program).Assembly)
            .Run(args, DefaultConfig.Instance.WithOptions(ConfigOptions.JoinSummary));
        return 0;
    }

    private static int Loop(string[] args) {
        if (args.Length < 3 || args[1].IndexOf('.') <= 0 || !int.TryParse(args[2], out int count) || count <= 0) {
            Console.Error.WriteLine("Usage: loop <Class.Method> <count>, where count is at least 1");
            return 2;
        }
        Fixtures.EnsurePrepared();
        string[] parts = args[1].Split('.');
        Type type = typeof(Program).Assembly.GetTypes().Single(candidate => candidate.Name == parts[0]);
        object instance = Activator.CreateInstance(type)!;
        System.Reflection.MethodInfo method = type.GetMethod(parts[1]) ?? throw new ArgumentException("No method " + args[1]);
        type.GetMethods().FirstOrDefault(candidate => candidate.IsDefined(typeof(BenchmarkDotNet.Attributes.GlobalSetupAttribute), false))?.Invoke(instance, null);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        long allocated = GC.GetTotalAllocatedBytes(precise: true);
        for (int index = 0; index < count; index++) method.Invoke(instance, null);
        allocated = GC.GetTotalAllocatedBytes(precise: true) - allocated;
        Console.WriteLine(args[1] + ": " + (watch.Elapsed.TotalMilliseconds / count).ToString("0.000", System.Globalization.CultureInfo.InvariantCulture) + " ms, " +
                          (allocated / (double)count / 1048576).ToString("0.00", System.Globalization.CultureInfo.InvariantCulture) + " MB per operation");
        type.GetMethods().FirstOrDefault(candidate => candidate.IsDefined(typeof(BenchmarkDotNet.Attributes.GlobalCleanupAttribute), false))?.Invoke(instance, null);
        return 0;
    }
}
