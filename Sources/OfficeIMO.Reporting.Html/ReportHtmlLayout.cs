namespace OfficeIMO.Reporting.Html;

/// <summary>How the HTML presents the report.</summary>
public enum ReportHtmlLayout {
    /// <summary>
    /// Keeps the printed pages: size, positions, rules and pictures. The browser draws the text with its own fonts, so line
    /// breaks and widths can differ slightly from PDF.
    /// </summary>
    Pages,

    /// <summary>Reflows the content and tables for reading on any screen. Page positions and page breaks are dropped.</summary>
    Responsive
}
