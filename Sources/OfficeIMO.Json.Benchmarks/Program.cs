using BenchmarkDotNet.Running;
using OfficeIMO.Json.Benchmarks;

if (args.Length > 0 && string.Equals(args[0], "--validate-workloads", StringComparison.OrdinalIgnoreCase)) {
    JsonWorkload.Validate();
    Console.WriteLine("Both libraries agree on every workload.");
    return;
}

BenchmarkSwitcher.FromAssembly(typeof(JsonWorkload).Assembly).Run(args);
