using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static async Task<EpubPublication> BuildReflowableAsync(
        PdfDocumentReadResult snapshot, EpubManuscriptOptions manuscriptOptions,
        List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        PdfHtmlConversionResult html = snapshot.ToHtmlResult(new PdfHtmlExportOptions {
            IncludeDefaultStyles = false,
            IncludeOutlines = false,
            IncludeRunningContent = false,
            IncludeInlineEmphasis = true,
            IncludeLinkAnnotations = true,
            MaxEmbeddedImageBytes = manuscriptOptions.MaxResourceBytes
        }, token);
        diagnostics.AddRange(html.Report.Diagnostics.Where(diagnostic => diagnostic.Code != OfficeDiagnosticCodes.PdfOutlinesOmitted));

        var sourceAnchors = new Dictionary<int, string>();
        HtmlConversionDocument manuscript = HtmlConversionDocument.Parse(html.Value,
            new HtmlConversionDocumentOptions { IncludeNormalizedHtml = false }, token)
            .Edit(document => PrepareReflowNavigation(document, snapshot, sourceAnchors, diagnostics, token));
        EpubManuscriptResult imported = await EpubManuscript.ImportHtmlForWriteAsync(manuscript, manuscriptOptions, token).ConfigureAwait(false);
        diagnostics.AddRange(imported.Report.Diagnostics);
        if (!imported.Succeeded) imported.ThrowIfLoss();

        if (!string.IsNullOrWhiteSpace(snapshot.Metadata.Keywords))
            imported.Publication.AddDublinCoreMetadata("subject", snapshot.Metadata.Keywords!);
        ApplyReflowBookmarks(imported.Publication, snapshot, sourceAnchors, diagnostics, token);
        return imported.Publication;
    }

    private static void PrepareReflowNavigation(HtmlDocument document, PdfDocumentReadResult snapshot,
        Dictionary<int, string> sourceAnchors, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        // The metadata in the HTML head belongs in the book's package, without a synthetic chapter.
        document.QuerySelector("section.pdf-metadata")?.Remove();
        foreach (HtmlElement section in document.QuerySelectorAll("section.pdf-page[data-page-number]")) {
            token.ThrowIfCancellationRequested();
            if (!int.TryParse(section.GetAttribute("data-page-number"), NumberStyles.None, CultureInfo.InvariantCulture, out int page) ||
                section.GetAttribute("id") is not string id) continue;

            if (!sourceAnchors.ContainsKey(page)) sourceAnchors.Add(page, id);
            // A chapter split clones the page wrapper without its ID. Put the anchor on the first
            // content block so a heading at the top of the page carries it to the new chapter.
            if (section.ChildNodes.OfType<HtmlElement>().FirstOrDefault() is HtmlElement first && !first.HasAttribute("id")) {
                first.SetAttribute("id", id);
                section.RemoveAttribute("id");
            }
        }

        var namedPages = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (PdfNamedDestination destination in snapshot.NamedDestinations) {
            token.ThrowIfCancellationRequested();
            if (destination.PageNumber is int page && !namedPages.ContainsKey(destination.Name))
                namedPages.Add(destination.Name, page);
        }

        int omitted = 0;
        foreach (HtmlElement paragraph in document.QuerySelectorAll("p.pdf-link[data-destination-page-number], p.pdf-link[data-destination]")) {
            token.ThrowIfCancellationRequested();
            if (!int.TryParse(paragraph.GetAttribute("data-destination-page-number"), NumberStyles.None, CultureInfo.InvariantCulture, out int page) &&
                (paragraph.GetAttribute("data-destination") is not string name || !namedPages.TryGetValue(name, out page))) {
                omitted++;
                continue;
            }
            if (!sourceAnchors.TryGetValue(page, out string? id)) {
                omitted++;
                continue;
            }

            HtmlElement link = document.CreateElement("a");
            link.SetAttribute("href", "#" + id);
            foreach (HtmlNode child in paragraph.ChildNodes.ToArray()) link.AppendChild(child);
            paragraph.AppendChild(link);
        }
        if (omitted > 0) diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_LOCAL_LINK_OMITTED", OfficeDiagnosticSeverity.Warning,
            "One or more PDF links have an unresolved or unselected local destination.", null, "OfficeIMO.Workflows", OfficeConversionLossKind.Omission));
    }

    private static void ApplyReflowBookmarks(EpubPublication publication, PdfDocumentReadResult snapshot,
        IReadOnlyDictionary<int, string> sourceAnchors, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        if (snapshot.Outlines.Count == 0) return;

        var anchors = new HashSet<string>(sourceAnchors.Values, StringComparer.Ordinal);
        var pathsByAnchor = new Dictionary<string, string>(StringComparer.Ordinal);
        var manifest = publication.Manifest.ToDictionary(item => item.Id, StringComparer.Ordinal);
        foreach (EpubSpineItem position in publication.Spine) {
            token.ThrowIfCancellationRequested();
            EpubManifestItem item = manifest[position.ManifestId];
            XDocument chapter = publication.GetContentXml(item.Id);
            foreach (XAttribute id in chapter.Descendants().Attributes("id")) {
                token.ThrowIfCancellationRequested();
                if (anchors.Remove(id.Value))
                    pathsByAnchor.Add(id.Value, item.Reference.ContainerPath! + "#" + Uri.EscapeDataString(id.Value));
            }
            if (anchors.Count == 0) break;
        }

        bool omitted = false;
        EpubNavigationEntry[] bookmarks = MapBookmarks(snapshot.Outlines).ToArray();
        if (bookmarks.Length > 0) publication.SetNavigation(bookmarks);
        if (omitted) diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_BOOKMARK_OMITTED", OfficeDiagnosticSeverity.Warning,
            "One or more PDF bookmarks have an unresolved or unselected destination or no title.", null,
            "OfficeIMO.Workflows", OfficeConversionLossKind.Omission));

        IEnumerable<EpubNavigationEntry> MapBookmarks(IReadOnlyList<PdfOutlineItem> outline) {
            foreach (PdfOutlineItem bookmark in outline) {
                token.ThrowIfCancellationRequested();
                EpubNavigationEntry[] children = MapBookmarks(bookmark.Children).ToArray();
                if (bookmark.PageNumber is int page && sourceAnchors.TryGetValue(page, out string? id) &&
                    pathsByAnchor.TryGetValue(id, out string? path) && !string.IsNullOrWhiteSpace(bookmark.Title)) {
                    yield return new EpubNavigationEntry(bookmark.Title, path, children);
                } else {
                    omitted = true;
                    foreach (EpubNavigationEntry child in children) yield return child;
                }
            }
        }
    }
}
