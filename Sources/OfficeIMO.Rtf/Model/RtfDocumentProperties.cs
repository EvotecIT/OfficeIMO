namespace OfficeIMO.Rtf;

/// <summary>
/// Document properties stored in the RTF <c>info</c> destination. RTF timestamps carry no time zone, so they
/// read with a zero offset and write their local date and time unchanged.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfDocumentProperties {
    /// <summary>Generator metadata stored in the ignorable RTF <c>generator</c> destination.</summary>
    public string? Generator { get; set; }

    /// <summary>Document title.</summary>
    public string? Title { get; set; }

    /// <summary>Document subject.</summary>
    public string? Subject { get; set; }

    /// <summary>Document author.</summary>
    public string? Author { get; set; }

    /// <summary>Document manager.</summary>
    public string? Manager { get; set; }

    /// <summary>Document company.</summary>
    public string? Company { get; set; }

    /// <summary>User who last modified the document, stored in the RTF <c>operator</c> destination.</summary>
    public string? LastModifiedBy { get; set; }

    /// <summary>Document category.</summary>
    public string? Category { get; set; }

    /// <summary>Document keywords.</summary>
    public string? Keywords { get; set; }

    /// <summary>Document description, stored in the RTF <c>comment</c> destination (<c>doccomm</c> is also read).</summary>
    public string? Description { get; set; }

    /// <summary>Hyperlink base address.</summary>
    public string? HyperlinkBase { get; set; }

    /// <summary>Document creation timestamp from the RTF <c>creatim</c> destination.</summary>
    public DateTimeOffset? Created { get; set; }

    /// <summary>Document modification timestamp from the RTF <c>revtim</c> destination.</summary>
    public DateTimeOffset? Modified { get; set; }

    /// <summary>Document print timestamp from the RTF <c>printim</c> destination.</summary>
    public DateTimeOffset? LastPrinted { get; set; }

    /// <summary>Document backup timestamp from the RTF <c>buptim</c> destination.</summary>
    public DateTimeOffset? BackedUp { get; set; }

    /// <summary>Total editing time in minutes.</summary>
    public int? EditingMinutes { get; set; }

    /// <summary>Page count stored in the RTF <c>nofpages</c> field.</summary>
    public int? NumberOfPages { get; set; }

    /// <summary>Word count stored in the RTF <c>nofwords</c> field.</summary>
    public int? NumberOfWords { get; set; }

    /// <summary>Character count stored in the RTF <c>nofchars</c> field.</summary>
    public int? NumberOfCharacters { get; set; }

    /// <summary>Character count including whitespace stored in the RTF <c>nofcharsws</c> field.</summary>
    public int? NumberOfCharactersWithSpaces { get; set; }

    /// <summary>Internal RTF version number stored in <c>vern</c>.</summary>
    public int? InternalVersion { get; set; }
}
