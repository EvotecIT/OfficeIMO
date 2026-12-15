namespace OfficeIMO.Email;

/// <summary>The report of an email-to-HTML conversion, with the resource files written next to a saved HTML file.</summary>
public sealed class EmailHtmlExportReport : OfficeConversionReport {
    internal EmailHtmlExportReport(string? outputPath, string? assetsDirectory, EmailAttachmentExtractionResult? extraction,
        TimeSpan elapsed, IEnumerable<OfficeDiagnostic> diagnostics)
        : base("Email", "HTML", outputPath, 1, elapsed, diagnostics) {
        AssetsDirectory = assetsDirectory;
        Extraction = extraction;
    }

    /// <summary>The resource folder written next to the HTML file, or null when no resources were written.</summary>
    /// <remarks>Every save uses a fresh folder, so replacing the HTML never changes the resources of an earlier copy.</remarks>
    public string? AssetsDirectory { get; }

    /// <summary>Attachment provenance and hashes of the written resources, or null when no resources were written.</summary>
    public EmailAttachmentExtractionResult? Extraction { get; }
}
