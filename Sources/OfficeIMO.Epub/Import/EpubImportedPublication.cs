using OfficeIMO.Drawing;

namespace OfficeIMO.Epub;

// Keep Reader and the output adapters on the same spine, resource and navigation model.
internal static class EpubImportedPublication {
    internal const int MaximumHtmlNodes = EpubPublication.MaximumContentValidationNodes;

    internal static EpubPublication Create(string title, string language, string? identifier) =>
        EpubPublication.Create(new EpubPublicationCreateOptions { Title = title, Language = language, Identifier = identifier });

    private static readonly XNamespace Xhtml = "http://www.w3.org/1999/xhtml";
    internal static EpubDocument Open(EpubPublication publication, CancellationToken token, bool includePresentationResources = false) {
        using var package = new MemoryStream();
        var saveOptions = new EpubSaveOptions();
        publication.WriteStaged(package, saveOptions, token);
        package.Position = 0;
        EpubDocument document = EpubDocument.Load(package, new EpubLoadOptions {
            IncludeRawHtml = true,
            IncludeResourceData = true,
            ResourceDataFilter = (_, mediaType) => IsRasterMediaType(mediaType) ||
                (includePresentationResources && mediaType is "text/css" or "image/svg+xml" or "font/ttf" or "font/otf"),
            MaxResources = saveOptions.MaxEntries,
            IncludeNonLinearSpineItems = true,
            FallbackToHtmlScan = false,
            MaxChapters = saveOptions.MaxEntries,
            MaxChapterBytes = new EpubPublicationLoadOptions().MaxEntryBytes,
            MaxTotalRawHtmlBytes = saveOptions.MaxExpandedBytes,
            MaxResourceBytes = new EpubPublicationLoadOptions().MaxEntryBytes,
            MaxTotalResourceBytes = saveOptions.MaxExpandedBytes
        }, token);
        if (document.Chapters.Count != publication.Spine.Count || document.Chapters.Any(static chapter => chapter.Html == null)) {
            string? diagnostic = document.Diagnostics.FirstOrDefault(static item => item.Code.StartsWith("epub.chapter.", StringComparison.Ordinal))?.Message;
            throw new InvalidDataException(diagnostic ?? "The imported ebook could not retain all generated chapters.");
        }
        return document;
    }

    internal static void WriteHtml(EpubDocument book, Stream destination, List<OfficeDiagnostic> diagnostics,
        CancellationToken token, bool markdownAnchors = false) {
        var chapters = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (EpubChapter chapter in book.Chapters) {
            if (!chapters.ContainsKey(chapter.Path))
                chapters.Add(chapter.Path, "chapter-" + chapter.Order.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        var images = new Dictionary<string, Lazy<string>>(StringComparer.Ordinal);
        foreach (EpubResource image in book.Resources) {
            if (image.Bytes is { Length: > 0 } bytes && image.MediaType is { } mediaType &&
                IsRasterMediaType(mediaType) && !images.ContainsKey(image.Path))
                images.Add(image.Path, new Lazy<string>(() => "data:" + mediaType + ";base64," + Convert.ToBase64String(bytes)));
        }
        var reportedMarkdownNumbering = new HashSet<string>(StringComparer.Ordinal);
        var reportedMarkdownDirection = new HashSet<string>(StringComparer.Ordinal);
        var reportedMarkdownAnchorMoves = new HashSet<string>(StringComparer.Ordinal);
        using var writer = XmlWriter.Create(destination, new XmlWriterSettings {
            OmitXmlDeclaration = true, Encoding = new UTF8Encoding(false), CloseOutput = false
        });
        writer.WriteDocType("html", null, null, null);
        writer.WriteStartElement("html");
        writer.WriteAttributeString("lang", book.Language ?? "und");
        writer.WriteStartElement("head");
        writer.WriteStartElement("meta");
        writer.WriteAttributeString("charset", "utf-8");
        writer.WriteEndElement();
        writer.WriteElementString("title", book.Title);
        foreach ((string name, string value) in MetadataFields(book)) {
            token.ThrowIfCancellationRequested();
            writer.WriteStartElement("meta");
            writer.WriteAttributeString("name", name);
            writer.WriteAttributeString("content", value);
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
        writer.WriteStartElement("body");
        if (book.TableOfContents.Count > 0) {
            writer.WriteStartElement("nav");
            writer.WriteAttributeString("aria-label", "Table of contents");
            writer.WriteElementString("h2", "Contents");
            WriteNavigation(book.TableOfContents);
            writer.WriteEndElement();
        }
        foreach (EpubChapter chapter in book.Chapters) {
            token.ThrowIfCancellationRequested();
            string chapterId = chapters[chapter.Path];
            writer.WriteStartElement("section");
            if (!markdownAnchors) writer.WriteAttributeString("id", chapterId);
            XElement? body = null;
            string? rootId = null;
            if (chapter.Html is { Length: > 0 } markup) {
                using var input = XmlReader.Create(new StringReader(markup), new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Ignore, XmlResolver = null
                });
                XDocument content = XDocument.Load(input, LoadOptions.PreserveWhitespace);
                body = content.Root?.Element(Xhtml + "body");
                rootId = (string?)content.Root?.Attribute("id");
                if ((string?)body?.Attribute("lang") is { } language) writer.WriteAttributeString("lang", language);
                if ((string?)body?.Attribute("dir") is { } direction) {
                    if (markdownAnchors) Omit("EBOOK_MARKDOWN_DIRECTION_OMITTED", "Explicit text direction is omitted from Markdown.", chapter.Path);
                    else writer.WriteAttributeString("dir", direction);
                }
                XElement? head = content.Root?.Element(Xhtml + "head");
                if (content.Root?.Attribute("style") != null || body?.Attribute("style") != null ||
                    (head != null && head.Elements().Any(element => element.Name == Xhtml + "style" ||
                        element.Name == Xhtml + "link" && (string?)element.Attribute("rel") == "stylesheet")))
                    Omit("EBOOK_HTML_STYLE_OMITTED", "The static projection omits chapter stylesheets and page styles.", chapter.Path);
            }
            if (markdownAnchors) WriteAnchor(chapterId);
            if (!string.IsNullOrEmpty(rootId)) WriteAnchor(Anchor(chapterId, rootId));
            if ((string?)body?.Attribute("id") is { } bodyId) WriteAnchor(Anchor(chapterId, bodyId));
            if (body != null) {
                foreach (XNode node in body.Nodes()) WriteNode(node, chapter.Path);
            } else {
                writer.WriteElementString("p", chapter.Text);
            }
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
        writer.WriteEndElement();

        void WriteNavigation(IReadOnlyList<EpubNavigationItem> items) {
            writer.WriteStartElement("ol");
            foreach (EpubNavigationItem item in items) {
                token.ThrowIfCancellationRequested();
                writer.WriteStartElement("li");
                if (item.Target is { } target && chapters.TryGetValue(target, out string? chapterId)) {
                    writer.WriteStartElement("a");
                    writer.WriteAttributeString("href", "#" + Uri.EscapeDataString(Anchor(chapterId, item.Fragment)));
                    writer.WriteString(item.Label);
                    writer.WriteEndElement();
                } else writer.WriteString(item.Label);
                if (item.Children.Count > 0) WriteNavigation(item.Children);
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }

        void WriteNode(XNode node, string chapterPath, bool childAnchorsAlreadyWritten = false) {
            token.ThrowIfCancellationRequested();
            if (node is XText text) {
                writer.WriteString(text.Value);
                return;
            }
            if (node is not XElement element) return;
            string tag = element.Name.LocalName;
            if (element.Name.Namespace != Xhtml || !IsStaticElement(tag)) {
                Omit("EBOOK_HTML_ELEMENT_OMITTED", "An element is outside the static HTML projection.", tag);
                return;
            }
            string? markdownId = markdownAnchors && !childAnchorsAlreadyWritten ? (string?)element.Attribute("id") : null;
            // The Markdown list converter only visits list items and their contents.
            if (markdownId != null && tag != "li") WriteAnchor(Anchor(chapters[chapterPath], markdownId));
            bool writeChildAnchorsHere = markdownAnchors && !childAnchorsAlreadyWritten &&
                tag is "a" or "pre" or "code" or "table" or "dl" or "figure";
            if (writeChildAnchorsHere) {
                // Markdown flattens some containers into text or a different block structure.
                // A nested anchor also closes an open hyperlink during HTML parsing.
                foreach (XElement descendant in element.Descendants()) {
                    token.ThrowIfCancellationRequested();
                    if (descendant.Name.Namespace == Xhtml && IsStaticElement(descendant.Name.LocalName) &&
                        (string?)descendant.Attribute("id") is { } nestedId) {
                        WriteAnchor(Anchor(chapters[chapterPath], nestedId));
                        if (reportedMarkdownAnchorMoves.Add(chapterPath))
                            Omit("EBOOK_MARKDOWN_ANCHOR_RELOCATED", "A link target moved to the start of its enclosing Markdown content.",
                                chapterPath, OfficeConversionLossKind.Approximation);
                    }
                }
            }
            writer.WriteStartElement(tag);
            foreach (XAttribute attribute in element.Attributes()) {
                if (attribute.IsNamespaceDeclaration ||
                    (attribute.Name == XNamespace.Xml + "lang" && element.Attribute("lang") != null)) continue;
                string name = attribute.Name.LocalName;
                string? value = attribute.Value;
                bool listNumbering = (tag == "ol" && name is "start" or "reversed" or "type") || (tag == "li" && name == "value");
                if ((attribute.Name.Namespace != XNamespace.None && attribute.Name != XNamespace.Xml + "lang") ||
                    (!listNumbering && name is not ("id" or "lang" or "dir" or "title" or "alt" or "src" or "href" or "width" or "height" or "colspan" or "rowspan"))) {
                    Omit("EBOOK_HTML_ATTRIBUTE_OMITTED", "An attribute is outside the static HTML projection.", name);
                    continue;
                }
                if (markdownAnchors && listNumbering) {
                    string numberingValue = value.Trim();
                    if ((name is "reversed" or "value" || (name == "type" && numberingValue != "1") ||
                         numberingValue.StartsWith("-", StringComparison.Ordinal) || numberingValue.Length > 9) &&
                        reportedMarkdownNumbering.Add(chapterPath))
                        Omit("EBOOK_MARKDOWN_LIST_NUMBERING_OMITTED", "Markdown readers may change the authored list numbering.", chapterPath);
                }
                if (markdownAnchors && name == "dir" && reportedMarkdownDirection.Add(chapterPath))
                    Omit("EBOOK_MARKDOWN_DIRECTION_OMITTED", "Explicit text direction is omitted from Markdown.", chapterPath);
                if ((name == "src" && tag != "img") || (name == "href" && tag != "a")) continue;
                if (name == "id") {
                    if (markdownAnchors) continue;
                    value = Anchor(chapters[chapterPath], value);
                }
                if (name is "src" or "href") {
                    EpubReference reference = EpubReference.Resolve(chapterPath, value);
                    if (name == "src" && reference.ContainerPath is { } path && images.TryGetValue(path, out var data))
                        value = data.Value;
                    else if (name == "href" && reference.ContainerPath is { } target && chapters.TryGetValue(target, out string? destinationId))
                        value = "#" + Uri.EscapeDataString(Anchor(destinationId, reference.Fragment));
                    else if (name != "href" || !IsWebLink(value)) {
                        Omit("EBOOK_HTML_REFERENCE_OMITTED", "The reference could not be included in the standalone HTML.", value);
                        value = null;
                    }
                }
                if (value != null) writer.WriteAttributeString(name, value);
            }
            if (markdownId != null && tag == "li") WriteAnchor(Anchor(chapters[chapterPath], markdownId));
            foreach (XNode child in element.Nodes()) WriteNode(child, chapterPath, childAnchorsAlreadyWritten || writeChildAnchorsHere);
            // XML empty-element syntax is inappropriate for non-void elements in text/html.
            if (element.Name.LocalName is "img" or "br" or "hr" or "wbr") writer.WriteEndElement();
            else writer.WriteFullEndElement();
        }

        void WriteAnchor(string id) {
            writer.WriteStartElement("a");
            writer.WriteAttributeString("id", id);
            writer.WriteFullEndElement();
        }

        void Omit(string code, string message, string location, OfficeConversionLossKind loss = OfficeConversionLossKind.Omission) {
            if (diagnostics.Count < 1_000) diagnostics.Add(new OfficeDiagnostic(code,
                OfficeDiagnosticSeverity.Warning, message, location, "OfficeIMO.Epub", loss));
        }
    }

    private static bool IsStaticElement(string tag) => tag is
        "p" or "div" or "span" or "section" or "article" or "aside" or "header" or "footer" or "nav" or
        "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "a" or "br" or "hr" or "wbr" or "blockquote" or "ul" or "ol" or
        "li" or "em" or "strong" or "b" or "i" or "u" or "s" or "sub" or "sup" or "code" or "pre" or "dfn" or "cite" or
        "table" or "thead" or "tbody" or "tfoot" or "tr" or "td" or "th" or "caption" or "img" or "figure" or "figcaption" or
        "dl" or "dt" or "dd" or "q";

    private static bool IsRasterMediaType(string? mediaType) =>
        mediaType is "image/jpeg" or "image/png" or "image/gif" or "image/webp";

    internal static bool TryReadRaster(byte[] data, string? name, CancellationToken token, out OfficeImageInfo image) =>
        OfficeImageReader.TryIdentifyByContent(data, name, token, out image) &&
        image.Format is (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Gif or OfficeImageFormat.Webp) &&
        image.Width > 0 && image.Height > 0 && (long)image.Width * image.Height <= 40_000_000 &&
        OfficeImageReader.TryValidateContent(data, name, out image, token);

    internal static IEnumerable<(string Name, string Value)> MetadataFields(EpubDocument book) {
        foreach (EpubMetadataEntry item in book.Metadata) {
            if (string.IsNullOrWhiteSpace(item.Value)) continue;
            if (item.Kind == EpubMetadataKind.DublinCore)
                yield return ("dc." + item.Name, item.Value);
            else if (item.Property is "belongs-to-collection" or "group-position" or "collection-type")
                yield return ("epub." + item.Property, item.Value);
        }
    }

    private static string Anchor(string chapter, string? fragment) =>
        string.IsNullOrEmpty(fragment) ? chapter : chapter + "-" + fragment;

    internal static bool IsWebLink(string value) =>
        Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) && uri.Scheme is "http" or "https" or "mailto";
}
