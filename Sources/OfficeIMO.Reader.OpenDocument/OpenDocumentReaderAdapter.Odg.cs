using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static IEnumerable<ReaderChunk> ReadDrawing(OdgDocument document, string sourceName, ReaderOptions options, int maximumPages, ProjectionBudget budget, CancellationToken cancellationToken) {
        IReadOnlyList<OdgPage> pages = document.Pages;
        if (maximumPages < 1) throw new ArgumentOutOfRangeException(nameof(ReaderOpenDocumentOptions.MaxDrawingPages));
        if (pages.Count > maximumPages) throw ReaderLimit.Exceeded("OpenDocument.MaxDrawingPages", maximumPages);
        var readShared = new HashSet<XElement>();
        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OdgPage page = pages[index];
            string name = budget.Read(page.Name);
            var paragraphs = new List<string>();
            ReadDrawingPageText(document, page.Element, page.Master, Array.Empty<XElement>(), readShared, paragraphs, budget, cancellationToken);
            string text = string.Join(Environment.NewLine, paragraphs);
            yield return new ReaderChunk {
                Id = BuildId(sourceName, "page", index), Kind = ReaderInputKind.OpenDocument,
                Text = text, Markdown = options.Projection == ReaderProjection.TextAndMetadata ? null
                    : "## Page " + (index + 1).ToString(CultureInfo.InvariantCulture) + ": " + name + Environment.NewLine + Environment.NewLine + text,
                Location = new ReaderLocation { Path = sourceName, PageNumber = index + 1, BlockIndex = index, SourceBlockIndex = index, SourceBlockKind = "drawing-page", HeadingPath = name },
                Warnings = new[] { "Drawing chunks include page-shape text in paint order, including hidden layers, and the text of each master once. The rich result separately retains master stories and image resources; image OCR is not performed." }
            };
        }
    }
}
