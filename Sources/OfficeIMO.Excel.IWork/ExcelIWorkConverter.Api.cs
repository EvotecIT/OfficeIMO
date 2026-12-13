using OfficeIMO.Core.Internal;
using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

public static partial class ExcelIWorkConverter {
    /// <summary>Converts a Numbers spreadsheet and returns the Excel model together with the typed source projection and loss report.</summary>
    /// <remarks>The result keeps the opened source package and its typed projection. Partial reconstructions are returned with their report;
    /// call <see cref="NumbersToExcelResult.ThrowIfLoss"/> to reject loss or <see cref="NumbersToExcelResult.RequireCompleteEditableReconstruction"/> to reject visual fallbacks
    /// and incomplete reconstruction. A cancellable operation token overrides the token captured at load. With no operation token, the captured token applies.</remarks>
    public static NumbersToExcelResult ToExcel(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        return ProjectNumbers(package.WithCancellation(package.GetConversionCancellation(cancellationToken)), options);
    }

    /// <summary>Converts a Numbers spreadsheet on the thread pool and returns the Excel model together with the typed source projection and loss report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<NumbersToExcelResult> ToExcelAsync(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        return Task.Run(() => package.ToExcel(options, cancellationToken), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this IWorkSourceDocument package, string path, NumbersExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        ExcelDocument.RequireDestination(path);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, path, options, cancellationToken);
        return package.SaveConverted(report, path, bytes, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this IWorkSourceDocument package, Stream stream, NumbersExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, null, options, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this IWorkSourceDocument package, string path, NumbersExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        ExcelDocument.RequireDestination(path);
        options = options?.Clone();
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, path, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await package.SaveConvertedAsync(report, path, bytes, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this IWorkSourceDocument package, Stream stream, NumbersExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        options = options?.Clone();
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, null, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, cancellationToken).ConfigureAwait(false);
    }

    private static (byte[] Bytes, OfficeConversionReport Report) ConvertForSave(IWorkSourceDocument package, string? path, NumbersExcelExportOptions? options,
        CancellationToken cancellationToken) {
        using NumbersToExcelResult result = package.ToExcel(options?.ConversionOptions, cancellationToken);
        if (options?.FailOnLoss == true) result.Report.ThrowIfLoss();
        return (path == null ? result.Value.ToBytes() : result.Value.EncodeForPath(path), result.Report);
    }
}
