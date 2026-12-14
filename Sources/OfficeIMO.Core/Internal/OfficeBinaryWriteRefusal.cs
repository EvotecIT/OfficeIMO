namespace OfficeIMO.Core.Internal;

/// <summary>
/// Turns the refusal of a binary writer that can't leave content out into the save's
/// <see cref="OfficeConversionException"/>, under every loss policy. Nothing has reached the destination when it is thrown.
/// </summary>
internal static class OfficeBinaryWriteRefusal {
    private const string UnwritableKey = "OfficeIMO.UnwritableFormat";

    /// <summary>
    /// Creates the <see cref="NotSupportedException"/> for a save the format can't produce at all: a structural capacity of the
    /// format, a source it can't be written from, or an option it can't express. Leaving content out would not help, so
    /// <see cref="Run{T}"/> lets it pass through unchanged.
    /// </summary>
    internal static NotSupportedException Unwritable(string message, Exception? innerException = null) {
        var exception = new NotSupportedException(message, innerException);
        exception.Data[UnwritableKey] = true;
        return exception;
    }

    /// <summary>Whether <paramref name="exception"/> was created by <see cref="Unwritable"/>.</summary>
    internal static bool IsUnwritable(Exception exception) => exception.Data[UnwritableKey] is true;

    /// <summary>Runs the writer. A <see cref="NotSupportedException"/> for content it can't hold becomes the refusal; one
    /// created by <see cref="Unwritable"/> passes through.</summary>
    /// <param name="format">The document's format name, such as Word.</param>
    /// <param name="target">The binary file type, such as DOC.</param>
    /// <param name="code">The diagnostic code of the refusal.</param>
    /// <param name="write">The writer call.</param>
    /// <param name="refusalSuffix">Replaces the sentence added to the refusal's message, for a writer that leaves other
    /// content out under <see cref="OfficeLossPolicy.Report"/>.</param>
    internal static T Run<T>(string format, string target, string code, Func<T> write, string? refusalSuffix = null) {
        try {
            return write();
        } catch (NotSupportedException refusal) when (!IsUnwritable(refusal)) {
            var report = new OfficeSaveReport(format);
            report.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Error, refusal.Message, format: target,
                lossKind: OfficeConversionLossKind.Failure));
            throw report.Refused(refusal.Message + (refusalSuffix
                ?? $" Nothing was written: {target} saves can't leave content out, even with LossPolicy set to Report."), refusal);
        }
    }
}
