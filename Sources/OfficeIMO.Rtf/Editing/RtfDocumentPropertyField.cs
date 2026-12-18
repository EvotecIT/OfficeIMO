namespace OfficeIMO.Rtf;

/// <summary>
/// RTF document properties supported by the lossless editor.
/// </summary>
public enum RtfDocumentPropertyField {
    /// <summary>Document title.</summary>
    Title,

    /// <summary>Document subject.</summary>
    Subject,

    /// <summary>Document author.</summary>
    Author,

    /// <summary>Document manager.</summary>
    Manager,

    /// <summary>Document company.</summary>
    Company,

    /// <summary>User who last modified the document (<c>operator</c>).</summary>
    LastModifiedBy,

    /// <summary>Document category.</summary>
    Category,

    /// <summary>Document keywords.</summary>
    Keywords,

    /// <summary>Document description (<c>comment</c>).</summary>
    Description,

    /// <summary>Hyperlink base address.</summary>
    HyperlinkBase
}
