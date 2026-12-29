#if NET10_0_OR_GREATER
using BenchmarkDotNet.Filters;
using BenchmarkDotNet.Running;

namespace OfficeIMO.Excel.Benchmarks;

/// <summary>Leaves out the generated workbook lanes whose library or option doesn't support the file format.</summary>
internal static class ExcelGeneratedFormatFilter {
    internal static IFilter Instance { get; } = new SimpleFilter(ShouldRun);

    private static bool ShouldRun(BenchmarkCase benchmarkCase) {
        Type type = benchmarkCase.Descriptor.Type;
        if (type != typeof(ExcelReaderGeneratedBenchmarks) && type != typeof(ExcelReaderGeneratedWriteBenchmarks)) return true;
        var format = (ExcelFileFormat)benchmarkCase.Parameters[nameof(ExcelReaderGeneratedBenchmarks.Format)];
        return benchmarkCase.Descriptor.WorkloadMethod.Name switch {
            nameof(ExcelReaderGeneratedWriteBenchmarks.SpreadCheetah) => format == ExcelFileFormat.Xlsx,
            nameof(ExcelReaderGeneratedBenchmarks.ExcelReaderNet_ReadPrefetch)
                or nameof(ExcelReaderGeneratedWriteBenchmarks.ExcelReaderNet_Prefetch)
                or nameof(ExcelReaderGeneratedWriteBenchmarks.ExcelReaderNet_Parallel1)
                or nameof(ExcelReaderGeneratedWriteBenchmarks.ExcelReaderNet_Parallel8) => format != ExcelFileFormat.Xls,
            _ => true
        };
    }
}
#endif
