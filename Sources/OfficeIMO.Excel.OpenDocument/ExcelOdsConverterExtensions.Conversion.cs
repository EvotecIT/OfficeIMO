using OfficeIMO.Core.Internal;
using OfficeIMO.OpenDocument;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>Converts a workbook to an in-memory ODS spreadsheet; the LossPolicy option rejects loss.</summary>
    public static OdsDocument ToOds(this ExcelDocument source, ExcelOdsExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOds(options, out report, cancellationToken));

    /// <summary>Converts a workbook to an in-memory ODS spreadsheet; the LossPolicy option rejects loss and returns the completed conversion report.</summary>
    internal static OdsDocument ToOds(this ExcelDocument source, ExcelOdsExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence(options);
        OdsDocument value = result.Value;
        OfficeConversionReport evidence = result.Report;
        return OfficeConversionOutput.Complete(value, evidence, false, out report);
    }

    /// <summary>Converts a workbook to an in-memory ODS spreadsheet; the LossPolicy option rejects loss, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<OdsDocument>> ToOdsAsync(this ExcelDocument source, ExcelOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOdsExportOptions effective = ExcelOdsExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (source.ToOds(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsOds(this ExcelDocument source, string path, ExcelOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOdsExportOptions effective = ExcelOdsExportOptions.CreateEffective(options);
        using OdsDocument value = source.ToOds(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<OdfSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsOds(this ExcelDocument source, Stream stream, ExcelOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOdsExportOptions effective = ExcelOdsExportOptions.CreateEffective(options);
        using OdsDocument value = source.ToOds(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<OdfSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdsAsync(this ExcelDocument source, string path, ExcelOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOdsExportOptions effective = ExcelOdsExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using OdsDocument value = source.ToOds(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode<OdfSaveOptions>(ref converted, effective, save => value.ToBytes(save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdsAsync(this ExcelDocument source, Stream stream, ExcelOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOdsExportOptions effective = ExcelOdsExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using OdsDocument value = source.ToOds(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode<OdfSaveOptions>(ref converted, effective, save => value.ToBytes(save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts an ODS spreadsheet to an in-memory workbook; the LossPolicy option rejects loss.</summary>
    public static ExcelDocument ToExcel(this OdsDocument source, OdsExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToExcel(options, out report, cancellationToken));

    /// <summary>Converts an ODS spreadsheet to an in-memory workbook; the LossPolicy option rejects loss and returns the completed conversion report.</summary>
    internal static ExcelDocument ToExcel(this OdsDocument source, OdsExcelExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence(options);
        ExcelDocument value = result.Value;
        OfficeConversionReport evidence = result.Report;
        return OfficeConversionOutput.Complete(value, evidence, false, out report);
    }

    /// <summary>Converts an ODS spreadsheet to an in-memory workbook; the LossPolicy option rejects loss, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this OdsDocument source, OdsExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OdsExcelExportOptions effective = OdsExcelExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (source.ToExcel(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this OdsDocument source, string path, OdsExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        OdsExcelExportOptions effective = OdsExcelExportOptions.CreateEffective(options);
        using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<ExcelSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this OdsDocument source, Stream stream, OdsExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OdsExcelExportOptions effective = OdsExcelExportOptions.CreateEffective(options);
        using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<ExcelSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this OdsDocument source, string path, OdsExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        OdsExcelExportOptions effective = OdsExcelExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode<ExcelSaveOptions>(ref converted, effective, save => value.EncodeForPath(path, save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this OdsDocument source, Stream stream, OdsExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OdsExcelExportOptions effective = OdsExcelExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode<ExcelSaveOptions>(ref converted, effective, save => value.ToBytes(save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
