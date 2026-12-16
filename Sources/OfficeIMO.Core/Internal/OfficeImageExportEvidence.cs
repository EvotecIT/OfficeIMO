namespace OfficeIMO.Drawing;

/// <summary>Freezes renderer diagnostics at the public conversion boundary without inferring severity from loss.</summary>
internal static class OfficeImageExportEvidence {
    internal static OfficeConversionReport CreateReport(string source, OfficeImageExportResult result, TimeSpan elapsed = default) =>
        new OfficeConversionReport(source, result.Format.ToString(), result.SavedPath, 1, elapsed,
            result.Diagnostics.Select(diagnostic => ProjectDiagnostic(result.Source ?? source, diagnostic)));

    internal static OfficeConversionReport CreateReport(string source, OfficeImageExportFormat format,
        IEnumerable<OfficeDiagnostic> diagnostics, int itemsWritten, TimeSpan elapsed = default, string? outputPath = null) =>
        new OfficeConversionReport(source, format.ToString(), outputPath, itemsWritten, elapsed,
            diagnostics.Select(diagnostic => ProjectDiagnostic(source, diagnostic)));

    /// <summary>Reports a saved batch: the folder, and the files as they were really named.</summary>
    internal static OfficeConversionReport CreateReport(string source, OfficeImageExportFormat format,
        OfficeImageExportBatchSaveResult saved, TimeSpan elapsed, string folderPath) =>
        CreateReport(source, format, saved.Report.Diagnostics, saved.Report.ResultCount, elapsed, Path.GetFullPath(folderPath))
            .WithOutputFiles(saved.Files.Select(file => file.Path));

    /// <summary>Names <paramref name="source"/> as the producing format of a finding that names none.</summary>
    internal static OfficeDiagnostic ProjectDiagnostic(string source, OfficeDiagnostic diagnostic) =>
        OfficeImageExportDiagnostics.WithFormat(diagnostic, source);

    /// <summary>Retains the result origin when a saved batch releases its payload and aggregates findings.</summary>
    internal static OfficeDiagnostic CaptureOrigin(OfficeDiagnostic diagnostic, string? source) =>
        OfficeImageExportDiagnostics.WithFormat(diagnostic, source);

    /// <summary>Carries source-stage evidence into an encoded result without losing its provenance.</summary>
    internal static OfficeImageExportResult AttachSourceReport(OfficeImageExportResult result, OfficeConversionReport report) =>
        result.WithDiagnostics(report.Diagnostics.Concat(result.Diagnostics).ToArray());
}
