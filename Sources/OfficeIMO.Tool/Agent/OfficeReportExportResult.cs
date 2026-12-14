using OfficeIMO.Reporting;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

/// <summary>A finished report export, without rows, parameter values or page content.</summary>
internal sealed record OfficeReportExportResult(string Format, int? PageCount, long LengthBytes, IReadOnlyList<string> Differences) {
    internal static async Task<OfficeReportExportResult> ExportAsync(string input, string output, OfficeReportExportOptions options,
        CancellationToken token) {
        if (!OfficeReportExport.SupportsOutput(output)) throw new NotSupportedException("Choose a destination ending in ." +
            string.Join(", .", OfficeReportExport.OutputFormats) + ".");
        ReportDocument report = OfficeReportExport.Load(input, options, token);
        OfficeConversionReport saved = await OfficeReportExport.SaveAsync(report, output, options, token).ConfigureAwait(false);
        string format = Path.GetExtension(saved.OutputPath!).TrimStart('.').ToLowerInvariant();
        bool paginated = format == "pdf" || format == "xlsx" && options.ExcelLayout == OfficeIMO.Reporting.Excel.ReportExcelLayout.Pages;
        return new(format, paginated ? report.CountPages(cancellationToken: token) : null, new FileInfo(saved.OutputPath!).Length,
            saved.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal).ToArray());
    }

    /// <summary>Explains a failure without repeating report content or full paths, which parser and file-system messages can quote.</summary>
    /// <returns>Null when only a general message is safe.</returns>
    internal static string? DescribeFailure(Exception error) => error switch {
        ReportException report => $"{report.Code} ({report.Location}): {report.Message}",
        OfficeConversionException loss => "The export would change the report: " +
            string.Join(", ", loss.Report.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal)),
        InvalidDataException or NotSupportedException or ArgumentException or FileNotFoundException or OfficePasswordException => error.Message,
        _ => null
    };

    /// <summary>Reads a Crystal format key stored as 16 raw bytes or 32 hexadecimal digits. Errors never repeat the content.</summary>
    internal static byte[] ReadFormatKey(string path) {
        using var stream = File.OpenRead(path);
        byte[] buffer = new byte[128];
        int length = stream.ReadAtLeast(buffer, buffer.Length, throwOnEndOfStream: false);
        if (length == 16) return buffer[..16];
        string text = System.Text.Encoding.ASCII.GetString(buffer, 0, length).Trim();
        if (text.Length == 32 && text.All(Uri.IsHexDigit)) return Convert.FromHexString(text);
        throw new InvalidDataException("The format key file must hold 16 bytes or 32 hexadecimal digits.");
    }
}
