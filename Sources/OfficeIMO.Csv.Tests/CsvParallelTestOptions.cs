namespace OfficeIMO.Csv.Tests;

internal static class CsvParallelTestOptions
{
    /// <summary>Copies the save options with parallel row formatting turned on.</summary>
    public static CsvSaveOptions With(CsvSaveOptions? options, CsvWriteParallelOptions? parallel)
    {
        CsvSaveOptions copy = options?.Clone() ?? new CsvSaveOptions();
        copy.ParallelProcessing = parallel ?? new CsvWriteParallelOptions();
        return copy;
    }
}
