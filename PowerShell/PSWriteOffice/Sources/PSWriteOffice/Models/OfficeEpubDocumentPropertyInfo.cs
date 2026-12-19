namespace PSWriteOffice.Models;

/// <summary>The primary metadata of an EPUB publication, named as the parameters of Set-OfficeEpubDocumentProperty.</summary>
public sealed class OfficeEpubDocumentPropertyInfo {
    internal OfficeEpubDocumentPropertyInfo(string? title, string? author, string? language) {
        Title = title;
        Author = author;
        Language = language;
    }

    /// <summary>Primary title.</summary>
    public string? Title { get; }

    /// <summary>Primary author.</summary>
    public string? Author { get; }

    /// <summary>BCP 47 language.</summary>
    public string? Language { get; }
}
