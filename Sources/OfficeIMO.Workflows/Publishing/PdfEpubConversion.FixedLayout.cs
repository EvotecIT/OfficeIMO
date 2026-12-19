using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static EpubPublication BuildFixedLayout(PdfDocument document, PdfEpubOptions options,
        int[] selected, long maxOutputBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        EpubPublication book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = options.Title!, Language = options.Language! });
        if (options.Author != null) book.AddDublinCoreMetadata("creator", options.Author);
        PdfDocumentProperties metadata = document.Properties;
        if (!string.IsNullOrWhiteSpace(metadata.Subject)) book.AddDublinCoreMetadata("description", metadata.Subject!);
        if (!string.IsNullOrWhiteSpace(metadata.Keywords)) book.AddDublinCoreMetadata("subject", metadata.Keywords!);
        book.RenditionLayout(EpubRenditionLayout.PrePaginated);
        var renderer = new FixedPageRenderer(document, options, maxOutputBytes, diagnostics);
        var pageList = new List<EpubNavigationEntry>(selected.Length);
        var firstOccurrence = new Dictionary<int, int>();
        foreach (int sourcePage in selected) {
            int index = pageList.Count;
            string label = PageLabel(sourcePage);
            string pageId = "page-" + (index + 1).ToString(CultureInfo.InvariantCulture);
            string chapterPath = "EPUB/" + pageId + ".xhtml";
            var (image, canvas) = renderer.Render(book, sourcePage, index, "EPUB/", token);
            book.AddChapter(pageId, chapterPath, label, image.ToString(SaveOptions.DisableFormatting));
            book.SetFixedLayoutPage(pageId, canvas, token);
            ReportPageLayout(diagnostics, sourcePage, index, fixedLayout: true);
            if (!firstOccurrence.ContainsKey(sourcePage)) firstOccurrence.Add(sourcePage, pageList.Count);
            pageList.Add(new EpubNavigationEntry(label, chapterPath));

        }

        bool omitted = false;
        EpubNavigationEntry[] bookmarks = MapBookmarks(document.Inspect().Bookmarks).Select(item => item.Entry).ToArray();
        book.Navigation(bookmarks.Length == 0 ? pageList : bookmarks, pageList);
        if (omitted) diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_BOOKMARK_OMITTED", OfficeDiagnosticSeverity.Warning,
            "One or more PDF bookmarks have an unresolved or unselected destination or no title.",
            format: "PDF", lossKind: OfficeConversionLossKind.Omission));
        return book;

        IEnumerable<(int Index, EpubNavigationEntry Entry)> MapBookmarks(IReadOnlyList<PdfBookmarkItem> outline) {
            var entries = new List<(int Index, EpubNavigationEntry Entry)>();
            foreach (PdfBookmarkItem bookmark in outline) {
                token.ThrowIfCancellationRequested();
                var children = MapBookmarks(bookmark.Children).ToArray();
                if (bookmark.PageNumber is int page && firstOccurrence.TryGetValue(page, out int index) &&
                    !string.IsNullOrWhiteSpace(bookmark.Title)) {
                    entries.Add((index, new EpubNavigationEntry(bookmark.Title, pageList[index].Target,
                        children.Select(item => item.Entry).ToArray())));
                } else {
                    omitted = true;
                    entries.AddRange(children);
                }
            }
            return entries.OrderBy(item => item.Index);
        }
    }

    private static string PageLabel(int page) => "Page " + page.ToString(CultureInfo.InvariantCulture);

    private sealed class FixedPageRenderer {
        private readonly PdfDocument _document;
        private readonly List<OfficeDiagnostic> _diagnostics;
        private readonly PdfImageExportOptions _renderOptions;
        private readonly long _imageLimit;
        private readonly string _imageLimitName;
        private readonly long _entryLimit;
        // Publication limits for embedded images, which no conversion option changes.
        private const string FixedImageLimitName = "EpubImageBytes";
        private long _remaining;

        internal FixedPageRenderer(PdfDocument document, PdfEpubOptions options, long maxOutputBytes,
            List<OfficeDiagnostic> diagnostics) {
            _document = document;
            _diagnostics = diagnostics;
            var limits = new EpubPublicationLoadOptions();
            _entryLimit = limits.MaxEntryBytes;
            _remaining = _imageLimit = Math.Min(limits.MaxExpandedBytes, maxOutputBytes);
            _imageLimitName = maxOutputBytes <= limits.MaxExpandedBytes ? nameof(OfficeConversionOptions.MaxOutputBytes) : FixedImageLimitName;
            _renderOptions = new PdfImageExportOptions {
                Scale = options.RenderDpi / 96D,
                Format = OfficeImageExportFormat.Png,
                ContinueOnError = false
            };
            diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_RASTERIZED", OfficeDiagnosticSeverity.Warning,
                "Fixed layout preserves rendered pages. Page text, individual links and interactive PDF content are rasterized or omitted.",
                format: "PDF", lossKind: OfficeConversionLossKind.Approximation));
        }

        internal (XElement Image, EpubFixedLayoutPage Canvas) Render(EpubPublication book, int sourcePage,
            int index, string containerDirectory, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            if (_remaining <= 0)
                throw PdfReadLimit.RenderOutputExceeded(_imageLimitName, _imageLimit, _imageLimit + 1);
            _renderOptions.MaxOutputBytesPerPage = Math.Min(_remaining, _entryLimit);
            _renderOptions.MaxOutputBytes = _remaining;
            _renderOptions.PageSelector = OfficePageSelector.Parse(sourcePage.ToString(CultureInfo.InvariantCulture));
            PdfPageRenderResult rendered;
            try {
                rendered = _document.Render.Pages(_renderOptions, token)[0];
            } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsRenderOutput(exception)) {
                throw PdfReadLimit.RenderOutputExceeded(_remaining <= _entryLimit ? _imageLimitName : FixedImageLimitName,
                    exception.Limit, exception.Actual);
            }
            byte[] png = rendered.Bytes ?? throw new InvalidDataException($"PDF page {sourcePage} could not be rendered.");
            _remaining -= png.LongLength;

            string imageId = "pdf-epub-fixed-image-" + (index + 1).ToString(CultureInfo.InvariantCulture);
            string imageName = imageId + ".png";
            book.AddResource(imageId, containerDirectory + imageName, "image/png", png);
            var image = new XElement("img", new XAttribute("src", imageName), new XAttribute("alt", PageLabel(sourcePage)),
                new XAttribute("width", rendered.Width), new XAttribute("height", rendered.Height),
                new XAttribute("style", "display:block"));
            foreach (PdfRenderCapabilityDiagnostic finding in rendered.CapabilityDiagnostics.Where(item => item.LossKind != OfficeConversionLossKind.None)) {
                _diagnostics.Add(PageFinding(finding.Code, OfficeDiagnosticSeverity.Warning,
                    finding.Message, sourcePage, finding.LossKind));
            }
            return (image, new EpubFixedLayoutPage(rendered.Width, rendered.Height));
        }
    }

    private static void ReportPageLayout(List<OfficeDiagnostic> diagnostics, int sourcePage, int index, bool fixedLayout) {
        string occurrence = (index + 1).ToString(CultureInfo.InvariantCulture);
        diagnostics.Add(PageFinding(fixedLayout ? "PDF_EPUB_PAGE_FIXED_LAYOUT" : "PDF_EPUB_PAGE_REFLOWABLE",
            OfficeDiagnosticSeverity.Information,
            fixedLayout ? $"Selected occurrence {occurrence} was preserved as a fixed-layout page image."
                : $"Selected occurrence {occurrence} was published as reflowable content.",
            sourcePage));
    }
}
