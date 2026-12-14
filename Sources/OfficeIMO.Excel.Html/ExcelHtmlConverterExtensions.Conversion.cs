using OfficeIMO.Core.Internal;
using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

public static partial class ExcelHtmlConverterExtensions {
    /// <summary>Converts a workbook to HTML text.</summary>
    public static string ToHtml(this ExcelDocument workbook, ExcelHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => workbook.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts a workbook to HTML text and returns the completed conversion report.</summary>
    internal static string ToHtml(this ExcelDocument workbook, ExcelHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(workbook);
        cancellationToken.ThrowIfCancellationRequested();
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        HtmlTextConversionResult result = workbook.ConvertToHtmlWithEvidence(effective);
        string value = result.RequireValue();
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("Excel", "Html", result.Report.NativeDiagnostics);
        return OfficeConversionOutput.CompleteText(value, source, effective, null, out report);
    }

    /// <summary>Converts a workbook to HTML text, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this ExcelDocument workbook, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (workbook.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this ExcelDocument workbook, string path, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options, path);
        string value = workbook.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this ExcelDocument workbook, Stream stream, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        string value = workbook.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this ExcelDocument workbook, string path, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = workbook.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would, with its stylesheet handed to the current conversion sidecars.</summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(ExcelDocument workbook, Stream stream, string destinationPath,
        ExcelHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options, destinationPath);
        var (bytes, report) = await Task.Run(() => {
            string value = workbook.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlForDestinationAsync(report, stream, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this ExcelDocument workbook, Stream stream, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = workbook.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a worksheet to HTML text.</summary>
    public static string ToHtml(this ExcelSheet sheet, ExcelHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => sheet.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts a worksheet to HTML text and returns the completed conversion report.</summary>
    internal static string ToHtml(this ExcelSheet sheet, ExcelHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        cancellationToken.ThrowIfCancellationRequested();
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        HtmlTextConversionResult result = sheet.ConvertToHtmlWithEvidence(effective);
        string value = result.RequireValue();
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("Excel", "Html", result.Report.NativeDiagnostics);
        return OfficeConversionOutput.CompleteText(value, source, effective, null, out report);
    }

    /// <summary>Converts a worksheet to HTML text, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this ExcelSheet sheet, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (sheet.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this ExcelSheet sheet, string path, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options, path);
        string value = sheet.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this ExcelSheet sheet, Stream stream, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        string value = sheet.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this ExcelSheet sheet, string path, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = sheet.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this ExcelSheet sheet, Stream stream, ExcelHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ExcelHtmlExportOptions effective = ExcelHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = sheet.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

}
