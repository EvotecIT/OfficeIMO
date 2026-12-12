namespace OfficeIMO.Pdf;

/// <summary>Document information written to a new PDF: title, author, subject and keywords.</summary>
/// <remarks>
/// Every conversion to PDF reads these from <see cref="PdfCreateOptions.Metadata"/>. A null value keeps what the
/// source document carries, if anything; a non-null value replaces it.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfDocumentMetadata {
    /// <summary>Document title. Null keeps the source's title.</summary>
    public string? Title { get; set; }

    /// <summary>Document author. Null keeps the source's author.</summary>
    public string? Author { get; set; }

    /// <summary>Document subject. Null keeps the source's subject.</summary>
    public string? Subject { get; set; }

    /// <summary>Document keywords. Null keeps the source's keywords.</summary>
    public string? Keywords { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public PdfDocumentMetadata Clone() => new PdfDocumentMetadata {
        Title = Title,
        Author = Author,
        Subject = Subject,
        Keywords = Keywords
    };
}
