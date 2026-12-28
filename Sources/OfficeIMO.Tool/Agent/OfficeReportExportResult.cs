using OfficeIMO.Reporting;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

/// <summary>A finished report export, without rows, parameter values or page content.</summary>
internal sealed record OfficeReportExportResult(string Format, int? PageCount, long LengthBytes, IReadOnlyList<string> Differences) {
    /// <summary>The output formats of the registered report routes, without a leading dot.</summary>
    internal static IReadOnlyList<string> OutputFormats { get; } = OfficeConversionCapabilityCatalog.FindBySourceExtension(".rdl")
        .Where(route => route.Id.StartsWith("report-", StringComparison.Ordinal))
        .Select(route => route.TargetExtension.TrimStart('.')).ToArray();

    internal static async Task<OfficeReportExportResult> ExportAsync(string input, string output, OfficeConversionOptions options,
        CancellationToken token, OfficeConversionExecutionInput? openedInput = null) {
        if (!OutputFormats.Contains(Path.GetExtension(output).TrimStart('.').ToLowerInvariant(), StringComparer.Ordinal))
            throw new NotSupportedException("Choose a destination ending in ." + string.Join(", .", OutputFormats) + ".");
        OfficeWorkflow.RegisterConversions();
        OfficeConversionReport saved;
        try {
            saved = await OfficeConverter.ConvertFileAsync(input, output, options, openedInput, token).ConfigureAwait(false);
        } catch (OfficeConversionException error) when (error.InnerException is IOException or UnauthorizedAccessException) {
            // Publication failures keep their own type, so the exit code and message stay those of a write failure.
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error.InnerException).Throw();
            throw;
        }
        string format = Path.GetExtension(saved.OutputPath!).TrimStart('.').ToLowerInvariant();
        bool paginated = format == "pdf" || format == "xlsx" &&
            (options.RouteOptions as OfficeReportExportOptions)?.ExcelLayout == OfficeIMO.Reporting.Excel.ReportExcelLayout.Pages;
        // Paginated outputs count the pages they wrote.
        return new(format, paginated ? (int)saved.ItemsWritten : null, new FileInfo(saved.OutputPath!).Length,
            saved.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal).ToArray());
    }

    private static string DescribeReport(ReportException report) => $"{report.Code} ({report.Location}): {report.Message}";

    /// <summary>Explains a failure without repeating report content or full paths, which parser and file-system messages can quote.</summary>
    /// <returns>Null when only a general message is safe.</returns>
    internal static string? DescribeFailure(Exception error) => error switch {
        ReportException report => DescribeReport(report),
        OfficeLimitExceededException { Owner: "reporting" } limit => $"{limit.Code} ({limit.Detail}): {limit.Message}",
        OfficeInvalidFileException { InnerException: ReportException report } => DescribeReport(report),
        NotSupportedException { InnerException: ReportException report } => DescribeReport(report),
        OfficeConversionException loss => "The export would change the report: " +
            string.Join(", ", loss.Report.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal)),
        OfficeLimitExceededException or InvalidDataException or NotSupportedException or ArgumentException or FileNotFoundException or OfficePasswordException => error.Message,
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
