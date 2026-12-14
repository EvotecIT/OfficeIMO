namespace OfficeIMO.Core.Internal;

/// <summary>Retains completed conversion evidence when a later output operation fails.</summary>
internal static class OfficeConversionFailures {
    internal static OfficeConversionException Output(OfficeConversionReport report, Exception error) {
        var diagnostics = report.Diagnostics.AsEnumerable();
        Exception cause = error;
        if (error is OfficeConversionException conversion) {
            if (!ReferenceEquals(conversion.Report, report)) {
                diagnostics = diagnostics.Concat(conversion.Report.Diagnostics.Where(item => item.Code != OfficeDiagnosticCodes.ConversionOutputFailed));
            }
            cause = Cause(conversion);
        }
        var failed = new OfficeConversionReport(report.Source, report.Target, itemsWritten: report.ItemsWritten,
            elapsed: report.Elapsed, diagnostics: diagnostics.Concat(new[] {
                new OfficeDiagnostic(OfficeDiagnosticCodes.ConversionOutputFailed, OfficeDiagnosticSeverity.Error,
                    error.Message, format: report.Target, lossKind: OfficeConversionLossKind.Failure)
            }));
        return new OfficeConversionException(error.Message, failed, cause);
    }

    /// <summary>The failure behind a conversion failure, so a step that adds its own report does not hide it one level deeper.</summary>
    internal static Exception Cause(OfficeConversionException error) => error.InnerException ?? error;

    internal static void Run(OfficeConversionReport report, Action write) {
        try { write(); }
        catch (Exception error) when (CanRetain(error)) { throw Output(report, error); }
    }

    internal static async Task RunAsync(OfficeConversionReport report, Func<Task> write) {
        try { await write().ConfigureAwait(false); }
        catch (Exception error) when (CanRetain(error)) { throw Output(report, error); }
    }

    private static bool CanRetain(Exception error) => error is not OperationCanceledException
        and not OutOfMemoryException and not StackOverflowException;
}
