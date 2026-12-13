using OfficeIMO.Core.Internal;
using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

public static partial class HtmlExcelConverterExtensions {
    /// <summary>Converts prepared HTML into a native workbook.</summary>
    public static ExcelDocument ToExcel(this HtmlConversionDocument document, HtmlExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToExcel(options, out report, cancellationToken));

    /// <summary>Converts prepared HTML into a native workbook and returns the completed conversion report.</summary>
    internal static ExcelDocument ToExcel(this HtmlConversionDocument document, HtmlExcelExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlExcelExportOptions effective = HtmlExcelExportOptions.CreateEffective(options);
        HtmlToExcelResult result = document.ConvertToExcelWithEvidence(effective);
        ExcelDocument value = GetWorkbookOrThrow(result);
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("Html", "Excel", result.Report.NativeDiagnostics);
        return OfficeConversionOutput.Complete(value, source, effective, out report);
    }

    /// <summary>Converts prepared HTML into a native workbook, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this HtmlConversionDocument document, HtmlExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        HtmlExcelExportOptions effective = HtmlExcelExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToExcel(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this HtmlConversionDocument document, string path, HtmlExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        HtmlExcelExportOptions effective = HtmlExcelExportOptions.CreateEffective(options);
        using ExcelDocument value = document.ToExcel(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.EncodeForPath(path, new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this HtmlConversionDocument document, Stream stream, HtmlExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlExcelExportOptions effective = HtmlExcelExportOptions.CreateEffective(options);
        using ExcelDocument value = document.ToExcel(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this HtmlConversionDocument document, string path, HtmlExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        HtmlExcelExportOptions effective = HtmlExcelExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument value = document.ToExcel(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.EncodeForPath(path, new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this HtmlConversionDocument document, Stream stream, HtmlExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlExcelExportOptions effective = HtmlExcelExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument value = document.ToExcel(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new ExcelSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
