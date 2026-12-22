namespace OfficeIMO;

/// <summary>The document around HTML output: complete page or fragment, title, language, stylesheet delivery, body class and line ending.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeHtmlDocumentOptions {
    /// <summary>Whether to write a complete HTML document, the default, or only the content.</summary>
    public OfficeHtmlShell Shell { get; set; }

    /// <summary>Title of the HTML document. Null uses the source's own title, then <see cref="TitleFallback"/>.</summary>
    public string? Title { get; set; }

    /// <summary>Title used when <see cref="Title"/> is null and the source has none. Null uses the converter's own text.</summary>
    public string? TitleFallback { get; set; }

    /// <summary>BCP 47 language of the document, such as <c>en</c>. Null uses the source's language where the source has one.</summary>
    public string? Language { get; set; }

    /// <summary>How the built-in stylesheet is delivered. Defaults to <see cref="OfficeHtmlStyleDelivery.Inline"/>.</summary>
    public OfficeHtmlStyleDelivery DefaultStyles { get; set; }

    /// <summary>Address of the stylesheet to link. Required by <see cref="OfficeHtmlStyleDelivery.Link"/> and not used by the other values.</summary>
    public string? StylesheetHref { get; set; }

    /// <summary>CSS classes for the body element, added to the classes the converter writes itself.</summary>
    public string BodyClass { get; set; } = string.Empty;

    /// <summary>Line ending of the HTML document: LF, the default, CRLF or CR.</summary>
    public string NewLine { get; set; } = "\n";

    /// <summary>Where a path save writes the stylesheet for <see cref="OfficeHtmlStyleDelivery.ExternalFile"/>; set by the save.</summary>
    internal OfficeHtmlStylesheetFile? StylesheetFile { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public OfficeHtmlDocumentOptions Clone() => new() {
        Shell = Shell,
        Title = Title,
        TitleFallback = TitleFallback,
        Language = Language,
        DefaultStyles = DefaultStyles,
        StylesheetHref = StylesheetHref,
        BodyClass = BodyClass,
        NewLine = NewLine,
        StylesheetFile = StylesheetFile
    };

    /// <summary>Throws for the first invalid setting.</summary>
    public void Validate() {
        if (!Internal.OfficeRuntimeCompatibility.IsDefined(Shell)) throw new ArgumentOutOfRangeException(nameof(Shell));
        if (!Internal.OfficeRuntimeCompatibility.IsDefined(DefaultStyles)) throw new ArgumentOutOfRangeException(nameof(DefaultStyles));
        if (DefaultStyles == OfficeHtmlStyleDelivery.Link && string.IsNullOrWhiteSpace(StylesheetHref))
            throw new ArgumentException("A linked stylesheet needs an address in StylesheetHref.", nameof(StylesheetHref));
        if (DefaultStyles == OfficeHtmlStyleDelivery.ExternalFile && Shell == OfficeHtmlShell.Fragment)
            throw new ArgumentException("An HTML fragment has no head to link a stylesheet file from. Use Inline, None or Link.", nameof(DefaultStyles));
        if (Language != null && string.IsNullOrWhiteSpace(Language))
            throw new ArgumentException("The HTML language cannot be empty.", nameof(Language));
        if (BodyClass == null) throw new ArgumentNullException(nameof(BodyClass));
        if (NewLine != "\n" && NewLine != "\r\n" && NewLine != "\r")
            throw new ArgumentException("The HTML line ending must be LF, CRLF or CR.", nameof(NewLine));
    }
}
