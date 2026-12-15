namespace OfficeIMO.Pdf;

/// <summary>The bytes and read settings of an edit that a document makes its own content.</summary>
internal interface IPdfEditOutput {
    byte[] PdfBytes { get; }
    PdfLoadOptions? EditReadOptions { get; }
}
