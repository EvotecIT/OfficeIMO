namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Gets the standard document properties from the Info dictionary through the bounded read pipeline.</summary>
    public PdfDocumentProperties Properties => GetReadSnapshot().Document.Metadata;
    /// <summary>Gets structural recovery observations from the bounded parser.</summary>
    public PdfRepairReport RepairReport => GetReadSnapshot().Document.RepairReport;

    /// <summary>Extracts page text through the document's bounded read pipeline.</summary>
    /// <param name="options">Layout options. When supplied, text follows column-aware reading order with these margins,
    /// gutters and page bands; when null, text follows the page content order.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    public string ExtractText(PdfTextLayoutOptions? options = null, CancellationToken cancellationToken = default) {
        PdfReadDocument document = GetReadSnapshot(cancellationToken: cancellationToken).Document;
        return options is null ? document.ExtractText(cancellationToken) : document.ExtractTextWithColumns(options, cancellationToken);
    }

    /// <summary>Extracts Markdown text from the bounded logical reading model.</summary>
    public string ExtractMarkdown(PdfLogicalMarkdownOptions? options = null, CancellationToken cancellationToken = default) =>
        PdfLogicalMarkdownExtensions.RenderPages(
            PdfDocumentReadEngine.ReadMarkdownPages(this, PdfLoadOptions.Resolve(ReadOptions), cancellationToken), options);

    /// <summary>Extracts structured pages with paragraphs, lists, headings and tables.</summary>
    public IReadOnlyList<PdfStructuredPage> ExtractStructuredPages(PdfTextLayoutOptions? options = null) =>
        GetReadSnapshot().Document.ExtractStructuredPages(options);

    /// <summary>Extracts detected tables grouped by page.</summary>
    public IReadOnlyList<PdfStructuredTablePage> ExtractTablesByPage(PdfTextLayoutOptions? options = null) =>
        GetReadSnapshot().Document.ExtractTablesByPage(options);

    /// <summary>Extracts paragraphs grouped by page.</summary>
    public IReadOnlyList<PdfStructuredParagraphPage> ExtractParagraphsByPage(PdfTextLayoutOptions? options = null) =>
        GetReadSnapshot().Document.ExtractParagraphsByPage(options);

    /// <summary>Extracts detected headings grouped by page.</summary>
    public IReadOnlyList<PdfStructuredHeadingPage> ExtractHeadingsByPage(PdfTextLayoutOptions? options = null) =>
        GetReadSnapshot().Document.ExtractHeadingsByPage(options);

    /// <summary>Extracts list items grouped by page.</summary>
    public IReadOnlyList<PdfStructuredListItemPage> ExtractListItemsByPage(PdfTextLayoutOptions? options = null) =>
        GetReadSnapshot().Document.ExtractListItemsByPage(options);
}
