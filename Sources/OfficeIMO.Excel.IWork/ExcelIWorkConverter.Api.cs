using OfficeIMO.Core.Internal;
using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

public static partial class ExcelIWorkConverter {
    /// <summary>Converts a Numbers spreadsheet to an editable Excel workbook.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="IWorkConversionReport"/>. Partial reconstructions are returned and reported;
    /// set <see cref="OfficeOutputOptions.LossPolicy"/> to <see cref="OfficeLossPolicy.Fail"/> to reject loss, or call <see cref="IWorkConversionReport.RequireCompleteEditableReconstruction"/>
    /// on the report to reject visual fallbacks and incomplete reconstruction. The typed source projection comes from the source document. Numbers worksheet names and their source sheets are listed in <see cref="IWorkConversionReport.WorksheetMappings"/>.
    /// A cancellable operation token overrides the token captured at load. With no operation token, the captured token applies.</remarks>
    public static ExcelDocument ToExcel(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        return OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            NumbersExcelConversion converted = Convert(package, effective, cancellationToken);
            report = converted.Report;
            return converted.Value;
        });
    }

    /// <summary>Converts a Numbers spreadsheet on the thread pool and returns the Excel workbook with its <see cref="IWorkConversionReport"/>.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        return Task.Run(() => {
            NumbersExcelConversion converted = Convert(package, effective, cancellationToken);
            return new OfficeConversionResult<ExcelDocument>(converted.Value, converted.Report);
        }, cancellationToken);
    }

    private static NumbersExcelConversion Convert(IWorkSourceDocument package, IWorkConversionOptions effective, CancellationToken cancellationToken) {
        NumbersExcelConversion converted = ProjectNumbers(package.WithCancellation(package.GetConversionCancellation(cancellationToken)), effective);
        return effective.ApplyLossPolicy(converted, converted.Report);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this IWorkSourceDocument package, string path, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        ExcelDocument.RequireDestination(path);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, path, effective, cancellationToken);
        return package.SaveConverted(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this IWorkSourceDocument package, Stream stream, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, null, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this IWorkSourceDocument package, string path, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        ExcelDocument.RequireDestination(path);
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, path, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await package.SaveConvertedAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this IWorkSourceDocument package, Stream stream, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, null, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    private static (byte[] Bytes, OfficeConversionReport Report) ConvertForSave(IWorkSourceDocument package, string? path, IWorkConversionOptions effective,
        CancellationToken cancellationToken) {
        using NumbersExcelConversion result = Convert(package, effective, cancellationToken);
        OfficeConversionReport report = result.Report;
        return (OfficeConversionOutput.Encode<ExcelSaveOptions>(ref report, effective, save => path == null ? result.Value.ToBytes(save) : result.Value.EncodeForPath(path, save)), report);
    }
}
