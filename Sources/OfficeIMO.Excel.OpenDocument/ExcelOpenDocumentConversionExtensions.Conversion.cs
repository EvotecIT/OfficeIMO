using OfficeIMO.Core.Internal;
using OfficeIMO.OpenDocument;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOpenDocumentConversionExtensions {
    /// <summary>Converts a workbook to an in-memory ODS spreadsheet; the LossPolicy option rejects loss.</summary>
    public static OdsDocument ToOpenDocument(this ExcelDocument source, ExcelOpenDocumentConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOpenDocument(options, out report, cancellationToken));

    /// <summary>Converts a workbook to an in-memory ODS spreadsheet; the LossPolicy option rejects loss and returns the completed conversion report.</summary>
    internal static OdsDocument ToOpenDocument(this ExcelDocument source, ExcelOpenDocumentConversionOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<OdsDocument> result = source.ConvertToOpenDocumentWithEvidence(options);
        OdsDocument value = result.Value;
        OfficeConversionReport evidence = result.Report;
        return OfficeConversionOutput.Complete(value, evidence, false, out report);
    }

    /// <summary>Converts a workbook to an in-memory ODS spreadsheet; the LossPolicy option rejects loss, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<OdsDocument>> ToOpenDocumentAsync(this ExcelDocument source, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (source.ToOpenDocument(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsOpenDocument(this ExcelDocument source, string path, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        using OdsDocument value = source.ToOpenDocument(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsOpenDocument(this ExcelDocument source, Stream stream, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        using OdsDocument value = source.ToOpenDocument(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOpenDocumentAsync(this ExcelDocument source, string path, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using OdsDocument value = source.ToOpenDocument(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOpenDocumentAsync(this ExcelDocument source, Stream stream, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using OdsDocument value = source.ToOpenDocument(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts an ODS spreadsheet to an in-memory workbook; the LossPolicy option rejects loss.</summary>
    public static ExcelDocument ToExcel(this OdsDocument source, ExcelOpenDocumentConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToExcel(options, out report, cancellationToken));

    /// <summary>Converts an ODS spreadsheet to an in-memory workbook; the LossPolicy option rejects loss and returns the completed conversion report.</summary>
    internal static ExcelDocument ToExcel(this OdsDocument source, ExcelOpenDocumentConversionOptions? options, out OfficeConversionReport report,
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
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this OdsDocument source, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (source.ToExcel(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this OdsDocument source, string path, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.EncodeForPath(path, new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this OdsDocument source, Stream stream, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this OdsDocument source, string path, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.EncodeForPath(path, new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this OdsDocument source, Stream stream, ExcelOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelOpenDocumentConversionOptions effective = ExcelOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument value = source.ToExcel(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
