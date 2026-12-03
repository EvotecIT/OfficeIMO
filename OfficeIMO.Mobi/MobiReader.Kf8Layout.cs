using System.Globalization;
using System.Xml.Linq;
using AngleSharp.Dom;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi;

public static partial class MobiReader {
    private sealed partial class Projection {
        private (int Width, int Height)? _resolution;
        private bool _fixedLayout;

        private void ApplyLayoutMetadata(EpubPublication book) {
            if (!selected.IsKf8) return;
            string? layout = TextMetadata(122).FirstOrDefault()?.ToLowerInvariant();
            _fixedLayout = layout == "true";
            if (layout is "true" or "false")
                book.SetRenditionLayout(_fixedLayout ? EpubRenditionLayout.PrePaginated : EpubRenditionLayout.Reflowable);
            else if (layout != null)
                Warn("MOBI_FIXED_LAYOUT_OMITTED", "The Kindle fixed-layout declaration was not recognized.", "EXTH 122");
            if (TextMetadata(126).FirstOrDefault() is { } resolution) {
                string[] dimensions = resolution.ToLowerInvariant().Split('x');
                if (dimensions.Length == 2 && PositiveDimension(dimensions[0], out int width) &&
                    PositiveDimension(dimensions[1], out int height))
                    _resolution = (width, height);
                else
                    Warn("MOBI_RESOLUTION_OMITTED", "The Kindle original resolution is not a pair of positive pixel dimensions.", "EXTH 126");
            }

            string? orientation = TextMetadata(124).FirstOrDefault()?.ToLowerInvariant();
            if (orientation is "portrait" or "landscape" or "none")
                book.SetMetadataProperty("rendition:orientation", orientation == "none" ? "auto" : orientation);
        }

        private static bool PositiveDimension(string text, out int value) =>
            int.TryParse(text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out value) && value > 0;

        private void ApplyKindleChapter(EpubPublication book, string id, MarkupPart part, IElement? sourceHead) {
            XDocument chapter = book.GetContentXml(id);
            XElement html = chapter.Root!;
            XElement head = html.Element(EpubPublication.Html + "head")!;
            XElement body = html.Element(EpubPublication.Html + "body")!;
            // Retain html/body selector semantics when moving the projected content into EPUB.
            XElement wrapper = body.Elements().Single();
            body.ReplaceAttributes(wrapper.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration));
            body.ReplaceNodes(wrapper.Nodes());
            if (part.Body.ParentElement is { } sourceRoot) {
                ApplyKindlePresentation(sourceRoot, html, part);
                if (part.Anchor(sourceRoot) is { } rootAnchor) html.SetAttributeValue("id", rootAnchor);
            }
            head.Add(ReadChapterStyles(sourceHead, part));
            foreach (XElement stylesheet in body.Descendants(EpubPublication.Html + "style").ToArray()) {
                stylesheet.Remove();
                head.Add(stylesheet);
            }
            var canvas = _resolution ?? (_fixedLayout ? ReadChapterViewport(sourceHead) : null);
            if (canvas is { } size) {
                EpubPublication.SetXhtmlViewport(head, size.Width, size.Height);
            } else if (_fixedLayout) {
                UseReflowablePage(book, id, part.File);
            }
            if (body.Descendants(Svg + "svg").Any()) {
                var ids = EpubContentIdentifiers.Collect(html, part.File, rejectDuplicates: false, token);
                ReconcileSvgReferences(body, ids, part.File, part);
            }
            book.SetContentXml(id, chapter);
        }

        private void UseReflowablePage(EpubPublication book, string id, string location) {
            book.Spine.Single(item => item.ManifestId == id).Properties = "rendition:layout-reflowable";
            Warn("MOBI_FIXED_LAYOUT_VIEWPORT_UNAVAILABLE", "A Kindle page without a usable viewport was imported as reflowable.", location);
        }

        private static (int Width, int Height)? ReadChapterViewport(IElement? head) {
            string? content = head?.QuerySelector("meta[name=viewport i]")?.GetAttribute("content");
            if (content == null || content.Length > 512) return null;
            int width = 0, height = 0;
            foreach (string field in content.Split(new[] { ',', ';' })) {
                string[] pair = field.Split('=');
                if (pair.Length != 2) continue;
                string name = pair[0].Trim();
                if (name.Equals("width", StringComparison.OrdinalIgnoreCase)) {
                    if (width != 0 || !PositiveDimension(pair[1], out width)) return null;
                } else if (name.Equals("height", StringComparison.OrdinalIgnoreCase)) {
                    if (height != 0 || !PositiveDimension(pair[1], out height)) return null;
                }
            }
            return width > 0 && height > 0 ? (width, height) : null;
        }

        private static void SetChapterViewport(EpubPublication book, (int Width, int Height) size, string id) {
            XDocument chapter = book.GetContentXml(id);
            EpubPublication.SetXhtmlViewport(chapter.Root!.Element(EpubPublication.Html + "head")!, size.Width, size.Height);
            book.SetContentXml(id, chapter);
        }
    }
}
