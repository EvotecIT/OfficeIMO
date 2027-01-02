namespace OfficeIMO.Reporting.Html;

/// <summary>How the HTML presents the report.</summary>
public enum ReportHtmlLayout {
    /// <summary>
    /// Keeps the printed pages: size, positions, rules and pictures. The browser draws the text with its own fonts, so line
    /// breaks and widths can differ slightly from PDF.
    /// </summary>
    Pages,

    /// <summary>
    /// Reflows content and tables for reading. A grouped matrix with intact headings and blank surrounding
    /// bands also keeps its positioned pages for printing. Other layouts report any loss of page positions and breaks.
    /// </summary>
    Responsive
}
