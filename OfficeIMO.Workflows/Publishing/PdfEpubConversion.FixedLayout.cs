using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static EpubPublication BuildFixedLayout(PdfDocument document, PdfEpubOptions options,
        int[] selected, long maxOutputBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        EpubPublication book = EpubPublication.Create(options.Title!, options.Language!);
        if (options.Author != null) book.AddDublinCoreMetadata("creator", options.Author);
        PdfDocumentProperties metadata = document.Properties;
        if (!string.IsNullOrWhiteSpace(metadata.Subject)) book.AddDublinCoreMetadata("description", metadata.Subject!);
        if (!string.IsNullOrWhiteSpace(metadata.Keywords)) book.AddDublinCoreMetadata("subject", metadata.Keywords!);
        book.SetRenditionLayout(EpubRenditionLayout.PrePaginated);
        diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_RASTERIZED", OfficeDiagnosticSeverity.Warning,
            "Fixed layout preserves rendered pages. Page text, individual links and interactive PDF content are rasterized or omitted.",
            format: "PDF", lossKind: OfficeConversionLossKind.Approximation));

        var limits = new EpubPublicationLoadOptions();
        long imageLimit = Math.Min(limits.MaxExpandedBytes, maxOutputBytes);
        long remaining = imageLimit;
        var renderOptions = new PdfPageRenderOptions {
            Dpi = options.RenderDpi,
            Format = OfficeImageExportFormat.Png,
            ContinueOnError = false
        };
        var pageList = new List<EpubNavigationEntry>(selected.Length);
        var firstOccurrence = new Dictionary<int, int>();
        foreach (int sourcePage in selected) {
            token.ThrowIfCancellationRequested();
            if (remaining <= 0)
                throw PdfReadLimitException.Create(PdfReadLimitKind.RenderBytes, imageLimit, imageLimit + 1);
            renderOptions.MaxOutputBytesPerPage = Math.Min(remaining, limits.MaxEntryBytes);
            renderOptions.MaxTotalOutputBytes = remaining;
            PdfPageRenderResult rendered = document.Render.Pages(PdfPageSelection.From(sourcePage), renderOptions, token)[0];
            byte[] png = rendered.Bytes ?? throw new InvalidDataException($"PDF page {sourcePage} could not be rendered.");
            remaining -= png.LongLength;

            string occurrence = (pageList.Count + 1).ToString(CultureInfo.InvariantCulture);
            string label = "Page " + sourcePage.ToString(CultureInfo.InvariantCulture);
            string imagePath = "image-" + occurrence + ".png";
            book.AddResource("image-" + occurrence, "EPUB/" + imagePath, "image/png", png);
            string pageId = "page-" + occurrence;
            string chapterPath = "EPUB/" + pageId + ".xhtml";
            var image = new XElement("img", new XAttribute("src", imagePath), new XAttribute("alt", label),
                new XAttribute("width", rendered.Width), new XAttribute("height", rendered.Height),
                new XAttribute("style", "display:block"));
            book.AddChapter(pageId, chapterPath, label, image.ToString(SaveOptions.DisableFormatting));
            book.SetFixedLayoutPage(pageId, new EpubFixedLayoutPage(rendered.Width, rendered.Height), token);
            if (!firstOccurrence.ContainsKey(sourcePage)) firstOccurrence.Add(sourcePage, pageList.Count);
            pageList.Add(new EpubNavigationEntry(label, chapterPath));

            diagnostics.Add(PageFinding("PDF_EPUB_PAGE_FIXED_LAYOUT", OfficeDiagnosticSeverity.Information,
                "Preserved as a fixed-layout page image.", sourcePage));
            foreach (PdfRenderCapabilityDiagnostic finding in rendered.CapabilityDiagnostics.Where(item => item.LossKind != OfficeConversionLossKind.None)) {
                diagnostics.Add(PageFinding(finding.Code, OfficeDiagnosticSeverity.Warning,
                    finding.Message, sourcePage, finding.LossKind));
            }
        }

        bool omitted = false;
        EpubNavigationEntry[] bookmarks = MapBookmarks(document.Outlines).Select(item => item.Entry).ToArray();
        book.SetNavigation(bookmarks.Length == 0 ? pageList : bookmarks, pageList);
        if (omitted) diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_BOOKMARK_OMITTED", OfficeDiagnosticSeverity.Warning,
            "One or more PDF bookmarks have an unresolved or unselected destination or no title.",
            format: "PDF", lossKind: OfficeConversionLossKind.Omission));
        return book;

        IEnumerable<(int Index, EpubNavigationEntry Entry)> MapBookmarks(IReadOnlyList<PdfOutlineItem> outline) {
            var entries = new List<(int Index, EpubNavigationEntry Entry)>();
            foreach (PdfOutlineItem bookmark in outline) {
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
}
