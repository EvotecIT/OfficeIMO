namespace OfficeIMO;

/// <summary>
/// The output checks a batch makes before it converts a file, for hosts that run their own file-by-file conversions with the
/// same policy as <see cref="OfficeConverter.ConvertBatchAsync"/>.
/// </summary>
public static class OfficeBatchOutputSelection {
    internal const string OutputExists = "OutputExists";
    internal const string UpToDate = "UpToDate";

    /// <summary>
    /// Returns the skip report a batch writes when an existing output is left unchanged: with <paramref name="skipExisting"/>
    /// when the output exists, with <paramref name="skipUpToDate"/> when it is newer than the input. The output is not read.
    /// </summary>
    /// <param name="input">The input file.</param>
    /// <param name="output">The output file the input would be converted to.</param>
    /// <param name="skipExisting">Leave any existing output unchanged, as <see cref="OfficeBatchOptions.SkipExistingOutputs"/>.</param>
    /// <param name="skipUpToDate">Leave an output newer than its input unchanged, as <see cref="OfficeBatchOptions.SkipUpToDate"/>.</param>
    /// <returns>The skipped item's report, or null when the input should be converted.</returns>
    /// <exception cref="InvalidDataException">Either path traverses a symbolic link or junction.</exception>
    public static OfficeBatchItemReport? ObserveSkip(string input, string output, bool skipExisting, bool skipUpToDate) {
        if (!skipExisting && !skipUpToDate) return null;
        OfficeBatchExecutor.EnsureNoLinks(input);
        OfficeBatchExecutor.EnsureNoLinks(output);
        var destination = new FileInfo(output);
        if (!destination.Exists) return null;
        string reason;
        if (skipExisting) reason = OutputExists;
        else {
            var source = new FileInfo(input);
            // A package directory timestamp does not establish the freshness of its members.
            if (!source.Exists || destination.LastWriteTimeUtc <= source.LastWriteTimeUtc) return null;
            reason = UpToDate;
        }
        string message = reason == OutputExists ? "Existing output left unchanged."
            : "Output is newer than its source; existing bytes left unchanged.";
        return new(input, null, null, false, message,
            [new OfficeDiagnostic(OfficeDiagnosticCodes.ConversionInputSkipped, OfficeDiagnosticSeverity.Information,
                message, location: output, format: "selection")], true) { SkippedReason = reason };
    }

    /// <summary>
    /// Refuses a path that traverses a symbolic link or junction, as a batch refuses its inputs and outputs, so a link swapped
    /// in during a run cannot redirect a write. Links that only the system administrator can change, such as macOS <c>/tmp</c>,
    /// are allowed.
    /// </summary>
    /// <param name="path">The file or folder path to check.</param>
    /// <exception cref="InvalidDataException">The path traverses a symbolic link or junction.</exception>
    public static void EnsureNoLinks(string path) => OfficeBatchExecutor.EnsureNoLinks(path);
}
