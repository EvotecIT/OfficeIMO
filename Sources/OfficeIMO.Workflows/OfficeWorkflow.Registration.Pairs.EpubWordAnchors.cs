using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        // Word's structural HTML bookmarks use a tag-prefixed name. Explicit named
        // anchors keep the already-resolved EPUB hyperlink targets addressable.
        private static HtmlConversionDocument PrepareEpubWordAnchors(string html, List<OfficeDiagnostic> diagnostics,
            HtmlConversionDocumentOptions parseOptions, CancellationToken token) {
            HtmlConversionDocument document = HtmlConversionDocument.Parse(html, parseOptions, token);
            var dom = document.CreateSourceDocumentForConversion(token);
            const string noteSelector = "[role~='doc-footnote'][id], [role~='doc-endnote'][id]";
            var destinations = dom.QuerySelectorAll("a[href^='#']").ToLookup(
                link => link.GetAttribute("href")!.Substring(1), StringComparer.Ordinal);
            bool changed = false;
            foreach (IElement element in dom.QuerySelectorAll("[id]")) {
                token.ThrowIfCancellationRequested();
                string id = element.GetAttribute("id")!;
                if (!destinations.Contains(id) || element.LocalName is "a" or "p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6")
                    continue;
                if (element.Matches(noteSelector)) {
                    var noteLinks = destinations[id].Where(link => link.Closest(noteSelector) == null).ToArray();
                    if (noteLinks.Length > 0 && noteLinks.All(link => (link.GetAttribute("role") ?? "").Split(' ').Contains("doc-noteref")))
                        continue;
                    if (noteLinks.Any(link => (link.GetAttribute("role") ?? "").Split(' ').Contains("doc-noteref"))) {
                        diagnostics.Add(new OfficeDiagnostic("EPUB_DOCX_NOTE_AS_LINKED_TEXT", OfficeDiagnosticSeverity.Warning,
                            "The note was retained in the reading order because it has both regular links and note references.",
                            id, "OfficeIMO.Workflows", OfficeConversionLossKind.Approximation));
                    }
                } else if (element.LocalName == "li" && element.Closest("section.footnotes, section.endnotes") != null) {
                    // The Word importer looks up legacy notes by the list item's ID.
                    continue;
                }

                IElement anchor = dom.CreateElement("a");
                anchor.SetAttribute("id", id);
                element.RemoveAttribute("id");
                if (element.LocalName is "section" or "article" or "aside" or "nav" or "main" or "li" or "td" or "th")
                    element.InsertBefore(anchor, element.FirstChild);
                else if (element.LocalName is "tr" or "tbody" or "thead" or "tfoot" or "colgroup" or "col")
                    (element.Closest("table") ?? element).Before(anchor);
                else (element.Closest("a") ?? element).Before(anchor);
                changed = true;
            }
            return changed ? HtmlConversionDocument.Parse(dom.DocumentElement!.OuterHtml, parseOptions, token) : document;
        }
    }
}
