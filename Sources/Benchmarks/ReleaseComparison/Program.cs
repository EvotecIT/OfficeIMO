using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Running;

namespace OfficeIMO.ReleaseComparison;

/// <summary>
/// <c>prepare</c> writes the shared input files, <c>validate</c> runs every workload once and prints what it read back,
/// and any other arguments go to BenchmarkDotNet. Both sides read the same input files, so prepare them once.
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

        Fixtures.EnsurePrepared();
        BenchmarkSwitcher.FromAssembly(typeof(Program).Assembly)
            .Run(args, DefaultConfig.Instance.WithOptions(ConfigOptions.JoinSummary));
        return 0;
    }
}
