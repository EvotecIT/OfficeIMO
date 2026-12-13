namespace OfficeIMO;

/// <summary>How HTML output delivers the built-in stylesheet.</summary>
public enum OfficeHtmlStyleDelivery {
    /// <summary>Writes the stylesheet into the HTML.</summary>
    Inline = 0,

    /// <summary>Leaves the stylesheet out; the page that shows the HTML brings its own styles.</summary>
    None = 1,

    /// <summary>Links the address in <see cref="OfficeHtmlDocumentOptions.StylesheetHref"/> instead of writing the stylesheet.</summary>
    Link = 2,

    /// <summary>Writes the stylesheet to a <c>.css</c> file beside the saved HTML file and links it. Only path saves support this.</summary>
    ExternalFile = 3
}
