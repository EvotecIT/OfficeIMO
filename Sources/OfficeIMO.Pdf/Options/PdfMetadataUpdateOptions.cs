namespace OfficeIMO.Pdf;

/// <summary>How <see cref="PdfDocument.UpdateProperties"/> writes changed document properties into a loaded PDF.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfMetadataUpdateOptions {
    /// <summary>
    /// Writes the change as an incremental revision after the existing bytes instead of rewriting the file, so earlier
    /// revisions and their signatures stay intact. The default is false.
    /// </summary>
    public bool AppendRevision { get; set; }

    /// <summary>
    /// Also writes the fields into the XMP metadata packet, creating one when the PDF has none, so the Info dictionary
    /// and XMP agree. The default is false, which updates the Info dictionary only.
    /// </summary>
    public bool SynchronizeXmp { get; set; }
}
