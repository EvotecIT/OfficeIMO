using System.Globalization;
using System.Security.Cryptography;
using System.Xml.Linq;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static async Task<EpubPublication> BuildReflowableAsync(PdfDocument source,
        PdfDocumentReadResult snapshot, PdfEpubOptions options, HashSet<int> unresolved, long maxOutputBytes,
        List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        PdfDocumentReadResult textPages = unresolved.Count == 0 ? snapshot :
            snapshot.WithPages(snapshot.Pages.Where(page => !unresolved.Contains(page.PageNumber)).ToArray());
        var manuscriptOptions = new EpubManuscriptOptions {
            Title = options.Title, Creator = options.Author, Language = options.Language
        };
        // Keep image bytes out of URI parsing, including the .NET Framework URI length limit.
        var resources = new Dictionary<string, HtmlResolvedResource>(StringComparer.Ordinal);
        long resourceBytes = 0;
        manuscriptOptions.ResourceResolver = (request, cancellation) => {
            cancellation.ThrowIfCancellationRequested();
            return Task.FromResult(resources.TryGetValue(request.Uri.AbsoluteUri, out HtmlResolvedResource? asset) ? asset : null);
        };
        PdfHtmlConversionResult html = textPages.ToHtmlResult(new PdfHtmlExportOptions {
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
            IncludeOutlines = false,
            IncludeRunningContent = false,
            IncludeInlineEmphasis = true,
            IncludeLinkAnnotations = true,
            RegisterImageAsset = RegisterImage,
            MaxEmbeddedImageBytes = manuscriptOptions.MaxResourceBytes
        }, token);
        diagnostics.AddRange(html.Report.Diagnostics.Where(diagnostic => diagnostic.Code != OfficeDiagnosticCodes.PdfOutlinesOmitted));

        var anchors = new string[snapshot.Pages.Count];
        var firstOccurrence = new Dictionary<int, string>();
        HtmlConversionDocument manuscript = HtmlConversionDocument.Parse(html.Value,
            new HtmlLoadOptions { IncludeNormalizedHtml = false }, token)
            .Edit(document => {
                document.QuerySelector("section.pdf-metadata")?.Remove();
                HtmlElement[] pages = PreparePageSections(document, snapshot, unresolved, anchors, firstOccurrence, token);
                CleanReflowText(document, snapshot, pages, unresolved, token);
                var starts = new Dictionary<string, string>(StringComparer.Ordinal);
                if (snapshot.Catalog.Bookmarks.Count == 0) {
                    manuscriptOptions.ChapterHeadingLevel = 0;
                    PrepareChapterPlan(snapshot, pages, unresolved, options, starts, token);
                }
                for (int index = 0; index < pages.Length; index++) {
                    int page = snapshot.Pages[index].PageNumber;
                    if (unresolved.Contains(page)) starts.Add(anchors[index], PageLabel(page));
                    else if (index > 0 && unresolved.Contains(snapshot.Pages[index - 1].PageNumber))
                        starts.Add(anchors[index], PageLabel(page));
                    else MovePageAnchorToContent(document, pages[index], anchors[index]);
                }
                manuscriptOptions.ChapterStarts = starts;
                LinkPageDestinations(document, snapshot, firstOccurrence, diagnostics, token);
            });
        EpubManuscriptResult imported = await EpubManuscript.ImportHtmlForWriteAsync(manuscript, manuscriptOptions, token).ConfigureAwait(false);
        diagnostics.AddRange(imported.Report.Diagnostics);
        if (!imported.Succeeded) imported.ThrowIfLoss();

        EpubPublication book = imported.Publication;
        if (!string.IsNullOrWhiteSpace(snapshot.Properties.Keywords))
            book.AddDublinCoreMetadata("subject", snapshot.Properties.Keywords!);
        FinishReflowNavigation(book, source, snapshot, options, unresolved, anchors, firstOccurrence, maxOutputBytes, diagnostics, token);
        return book;

        string? RegisterImage(byte[] bytes, string mediaType) {
            token.ThrowIfCancellationRequested();
            using var hash = SHA256.Create();
            string uri = "https://officeimo.invalid/pdf-epub/" + mediaType + "/" +
                BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", string.Empty);
            if (resources.ContainsKey(uri)) return uri;
            if (resources.Count >= manuscriptOptions.MaxResourceCount ||
                bytes.LongLength > manuscriptOptions.MaxTotalResourceBytes - resourceBytes)
                return null;
            resources.Add(uri, new HtmlResolvedResource(bytes, mediaType));
            resourceBytes += bytes.LongLength;
            return uri;
        }
    }

    private static HtmlElement[] PreparePageSections(HtmlDocument document, PdfDocumentReadResult snapshot,
        HashSet<int> unresolved, string[] anchors, Dictionary<int, string> firstOccurrence, CancellationToken token) {
        var sections = new Queue<HtmlElement>(document.QuerySelectorAll("section.pdf-page[data-page-number]"));
        var result = new HtmlElement[anchors.Length];
        for (int index = 0; index < anchors.Length; index++) {
            token.ThrowIfCancellationRequested();
            int page = snapshot.Pages[index].PageNumber;
            HtmlElement section;
            if (unresolved.Contains(page)) {
                section = document.CreateElement("section");
                section.SetAttribute("id", "pdf-epub-fixed-" + (index + 1).ToString(CultureInfo.InvariantCulture));
                // Keep one readable placeholder in the manuscript until resource/link resolution is complete.
                section.TextContent = PageLabel(page);
            } else {
                section = sections.Dequeue();
                if (section.GetAttribute("data-page-number") != page.ToString(CultureInfo.InvariantCulture))
                    throw new InvalidDataException("PDF semantic export changed the selected page order.");
            }
            document.Body!.AppendChild(section);
            string anchor = section.GetAttribute("id")!;
            result[index] = section;
            anchors[index] = anchor;
            if (!firstOccurrence.ContainsKey(page)) firstOccurrence.Add(page, anchor);
        }
        return result;
    }

    private static void MovePageAnchorToContent(HtmlDocument document, HtmlElement section, string id) {
        // Put the anchor on the first content block so a split at its heading cannot strand the page target.
        if (section.ChildNodes.OfType<HtmlElement>().FirstOrDefault() is not HtmlElement first) return;
        string? existing = first.GetAttribute("id");
        if (existing == null) first.SetAttribute("id", id);
        else {
            // Keep the page target at the start of the block, ahead of its text.
            var alias = document.CreateElement("span");
            alias.SetAttribute("id", id);
            HtmlNode[] content = first.ChildNodes.ToArray();
            first.AppendChild(alias);
            foreach (HtmlNode child in content) first.AppendChild(child);
        }
        section.RemoveAttribute("id");
    }

    private static void LinkPageDestinations(HtmlDocument document, PdfDocumentReadResult snapshot,
        IReadOnlyDictionary<int, string> sourceAnchors, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        var namedPages = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (PdfNamedDestination destination in snapshot.Catalog.NamedDestinations) {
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

    private static void FinishReflowNavigation(EpubPublication publication, PdfDocument source, PdfDocumentReadResult snapshot,
        PdfEpubOptions options, HashSet<int> unresolved, string[] anchors, IReadOnlyDictionary<int, string> sourceAnchors,
        long maxOutputBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        XNamespace xhtml = "http://www.w3.org/1999/xhtml";
        var wanted = new HashSet<string>(anchors, StringComparer.Ordinal);
        var locations = new Dictionary<string, EpubManifestItem>(StringComparer.Ordinal);
        var manifest = publication.Manifest.ToDictionary(item => item.Id, StringComparer.Ordinal);
        foreach (EpubSpineItem position in publication.Spine) {
            token.ThrowIfCancellationRequested();
            EpubManifestItem item = manifest[position.ManifestId];
            XDocument chapter = publication.GetContentXml(item.Id);
            foreach (XAttribute id in chapter.Descendants().Attributes("id")) {
                token.ThrowIfCancellationRequested();
                if (wanted.Remove(id.Value)) locations.Add(id.Value, item);
            }
            if (wanted.Count == 0) break;
        }

        FixedPageRenderer? renderer = unresolved.Count == 0 ? null : new FixedPageRenderer(source, options, maxOutputBytes, diagnostics);
        var pageList = new List<EpubNavigationEntry>(anchors.Length);
        for (int index = 0; index < anchors.Length; index++) {
            token.ThrowIfCancellationRequested();
            int page = snapshot.Pages[index].PageNumber;
            string anchor = anchors[index];
            if (!locations.TryGetValue(anchor, out EpubManifestItem? chapter))
                throw new InvalidDataException($"The manuscript lost the destination for PDF page {page}.");
            string path = chapter.Reference.ContainerPath!;
            bool fixedLayout = unresolved.Contains(page);
            if (fixedLayout) {
                XDocument content = publication.GetContentXml(chapter.Id);
                XElement body = content.Root!.Element(xhtml + "body")!;
                XElement[] elements = body.Elements().ToArray();
                if (elements.Length != 1 || (string?)elements[0].Attribute("id") != anchor)
                    throw new InvalidDataException($"PDF page {page} did not receive a separate fixed-layout spine item.");
                var (image, canvas) = renderer!.Render(publication, page, index, path.Substring(0, path.LastIndexOf('/') + 1), token);
                image.Name = xhtml + "img";
                image.SetAttributeValue("id", anchor);
                elements[0].ReplaceWith(image);
                publication.SetContentXml(chapter.Id, content);
                publication.SetFixedLayoutPage(chapter.Id, canvas, token);
            }
            ReportPageLayout(diagnostics, page, index, fixedLayout);
            pageList.Add(new EpubNavigationEntry(PageLabel(page), path + "#" + Uri.EscapeDataString(anchor)));
        }

        bool omitted = false;
        EpubNavigationEntry[] bookmarks = MapBookmarks(snapshot.Catalog.Bookmarks).ToArray();
        if (bookmarks.Length > 0) publication.Navigation(bookmarks, pageList);
        else publication.SetManuscriptPageList(pageList);
        if (omitted) diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_BOOKMARK_OMITTED", OfficeDiagnosticSeverity.Warning,
            "One or more PDF bookmarks have an unresolved or unselected destination or no title.", null,
            "OfficeIMO.Workflows", OfficeConversionLossKind.Omission));

        IEnumerable<EpubNavigationEntry> MapBookmarks(IReadOnlyList<PdfBookmarkItem> outline) {
            foreach (PdfBookmarkItem bookmark in outline) {
                token.ThrowIfCancellationRequested();
                EpubNavigationEntry[] children = MapBookmarks(bookmark.Children).ToArray();
                if (bookmark.PageNumber is int page && sourceAnchors.TryGetValue(page, out string? id) &&
                    locations.TryGetValue(id, out EpubManifestItem? item) && !string.IsNullOrWhiteSpace(bookmark.Title)) {
                    yield return new EpubNavigationEntry(bookmark.Title,
                        item.Reference.ContainerPath! + "#" + Uri.EscapeDataString(id), children);
                } else {
                    omitted = true;
                    foreach (EpubNavigationEntry child in children) yield return child;
                }
            }
        }
    }
}
