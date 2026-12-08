using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>
/// Convenience APIs for column-aware text extraction at the document level.
/// </summary>
internal static class PdfReadDocumentExtensions {
    /// <summary>
    /// Extracts text for all pages using simple two-column detection per page, separating pages with a blank line.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options controlling column detection, margins and trimming.</param>
    /// <param name="cancellationToken">Cancels extraction between pages.</param>
    /// <returns>Concatenated plain text for all pages with inferred reading order.</returns>
    internal static string ExtractTextWithColumns(this PdfReadDocument doc, PdfTextLayoutOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        string[] pageTexts = PdfPageParallelReader.Read(
            doc.Pages,
            PdfPageParallelReader.ResolveDegree(doc.ReadOptions.MaxDegreeOfParallelism, doc.Pages.Count),
            (page, _) => page.ExtractTextWithColumns(options),
            cancellationToken);
        var sb = new StringBuilder();
        for (int i = 0; i < pageTexts.Length; i++) {
            if (i > 0) sb.AppendLine();
            sb.Append(pageTexts[i]);
        }
        return sb.ToString();
    }

    /// <summary>
    /// Extracts structured content for each page while preserving page boundaries and detailed table geometry.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options.</param>
    internal static IReadOnlyList<PdfStructuredPage> ExtractStructuredPages(this PdfReadDocument doc, PdfTextLayoutOptions? options = null) {
        return Array.AsReadOnly(ReadStructuredPages(doc, options));
    }

    /// <summary>
    /// Extracts detected tables grouped by page while preserving table geometry.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options.</param>
    internal static IReadOnlyList<PdfStructuredTablePage> ExtractTablesByPage(this PdfReadDocument doc, PdfTextLayoutOptions? options = null) {
        PdfStructuredPage[] structuredPages = ReadStructuredPages(doc, options);
        var pages = new List<PdfStructuredTablePage>(structuredPages.Length);
        for (int i = 0; i < structuredPages.Length; i++) {
            pages.Add(new PdfStructuredTablePage(i + 1, structuredPages[i].TablesDetailed));
        }

        return pages.AsReadOnly();
    }

    /// <summary>
    /// Extracts detected paragraphs grouped by page while preserving paragraph geometry.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options.</param>
    internal static IReadOnlyList<PdfStructuredParagraphPage> ExtractParagraphsByPage(this PdfReadDocument doc, PdfTextLayoutOptions? options = null) {
        PdfStructuredPage[] structuredPages = ReadStructuredPages(doc, options);
        var pages = new List<PdfStructuredParagraphPage>(structuredPages.Length);
        for (int i = 0; i < structuredPages.Length; i++) {
            pages.Add(new PdfStructuredParagraphPage(i + 1, structuredPages[i].Paragraphs));
        }

        return pages.AsReadOnly();
    }

    /// <summary>
    /// Extracts detected headings grouped by page while preserving heading geometry.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options.</param>
    internal static IReadOnlyList<PdfStructuredHeadingPage> ExtractHeadingsByPage(this PdfReadDocument doc, PdfTextLayoutOptions? options = null) {
        PdfStructuredPage[] structuredPages = ReadStructuredPages(doc, options);
        var pages = new List<PdfStructuredHeadingPage>(structuredPages.Length);
        for (int i = 0; i < structuredPages.Length; i++) {
            pages.Add(new PdfStructuredHeadingPage(i + 1, structuredPages[i].Headings));
        }

        return pages.AsReadOnly();
    }

    /// <summary>
    /// Extracts detected list items grouped by page while preserving marker and nesting hints.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options.</param>
    internal static IReadOnlyList<PdfStructuredListItemPage> ExtractListItemsByPage(this PdfReadDocument doc, PdfTextLayoutOptions? options = null) {
        PdfStructuredPage[] structuredPages = ReadStructuredPages(doc, options);
        var pages = new List<PdfStructuredListItemPage>(structuredPages.Length);
        for (int i = 0; i < structuredPages.Length; i++) {
            pages.Add(new PdfStructuredListItemPage(i + 1, structuredPages[i].ListNodes));
        }

        return pages.AsReadOnly();
    }

    /// <summary>
    /// Extracts simple structured content (lines, TOC rows, list items, leader rows) for the whole document.
    /// </summary>
    /// <param name="doc">Source document.</param>
    /// <param name="options">Optional layout options.</param>
    internal static (List<string> Lines, List<(string Label, int Page)> Toc, List<string> Lists, List<string[]> LeaderRows)
        ExtractStructured(this PdfReadDocument doc, PdfTextLayoutOptions? options = null) {
        var lines = new List<string>();
        var toc = new List<(string, int)>();
        var lists = new List<string>();
        var leaders = new List<string[]>();
        foreach (PdfStructuredPage s in ReadStructuredPages(doc, options)) {
            lines.AddRange(s.Lines);
            toc.AddRange(s.Toc);
            lists.AddRange(s.ListItems);
            leaders.AddRange(s.LeaderRows);
        }
        return (lines, toc, lists, leaders);
    }

    // Pages are laid out independently, so longer documents read several at once; results stay in page order.
    private static PdfStructuredPage[] ReadStructuredPages(PdfReadDocument doc, PdfTextLayoutOptions? options) =>
        PdfPageParallelReader.Read(
            doc.Pages,
            PdfPageParallelReader.ResolveDegree(doc.ReadOptions.MaxDegreeOfParallelism, doc.Pages.Count),
            (page, _) => page.ExtractStructured(options),
            System.Threading.CancellationToken.None);
}
