namespace OfficeIMO.Drawing;

internal sealed class OfficeImageExportBatchTracker {
    private readonly OfficeImageExportOptions _options;

    internal OfficeImageExportBatchTracker(OfficeImageExportOptions options) {
        _options = options ?? throw new ArgumentNullException(nameof(options));
    }

    internal int Count { get; private set; }

    internal long TotalRasterPixels { get; private set; }

    internal long TotalEncodedBytes { get; private set; }

    internal void Add(OfficeImageExportResult result) {
        ArgumentNullException.ThrowIfNull(result);
        int nextCount = checked(Count + 1);
        EnsureWithin(nameof(OfficeImageExportOptions.MaxOutputs), nextCount, _options.MaxOutputs);

        long nextPixels = TotalRasterPixels;
        if (result.Format.IsRaster()) {
            long pixels = checked((long)result.Width * result.Height);
            nextPixels = checked(TotalRasterPixels + pixels);
            EnsureWithin(nameof(OfficeImageExportOptions.MaxTotalRasterPixels), nextPixels, _options.MaxTotalRasterPixels);
        }

        long nextBytes = checked(TotalEncodedBytes + result.EncodedLength);
        EnsureWithin(nameof(OfficeImageExportOptions.MaxOutputBytes), nextBytes, _options.MaxOutputBytes);

        Count = nextCount;
        TotalRasterPixels = nextPixels;
        TotalEncodedBytes = nextBytes;
    }

    private static void EnsureWithin(string name, long actual, long maximum) {
        if (actual > maximum) throw new OfficeImageExportBatchLimitException(name, actual, maximum);
    }
}
