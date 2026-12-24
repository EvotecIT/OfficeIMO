using AngleSharp.Dom;
using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using System.Globalization;
using System.Net;

namespace OfficeIMO.Epub;

/// <summary>Projects the selected reading order into a self-contained, static HTML document.</summary>
internal sealed partial class EpubSemanticHtml {
    private const int MaxCharacters = 64 * 1024 * 1024;
    private static readonly HashSet<string> Elements = new(
        ("a abbr address article aside b bdi bdo blockquote br caption cite code col colgroup dd del details dfn div dl dt em " +
         "figcaption figure footer h1 h2 h3 h4 h5 h6 header hr i img ins kbd li main mark nav ol p picture pre q rp rt ruby s " +
         "samp section small span strong sub summary sup table tbody td tfoot th thead time tr u ul var wbr").Split(' '),
        StringComparer.Ordinal);
    private static readonly HashSet<string> Attributes = new(
        "alt aria-label class colspan datetime dir height id lang reversed role rowspan scope start title value width".Split(' '),
        StringComparer.Ordinal);

    private readonly Dictionary<string, Chapter> _firstChapter = new(StringComparer.Ordinal);
    private readonly Dictionary<string, (byte[] Bytes, string MediaType)> _images = new(StringComparer.Ordinal);
    private readonly List<OfficeDiagnostic> _diagnostics = new();
    private readonly HashSet<(string Code, string Path)> _reported = new();
    private long _remainingAssetCharacters = MaxCharacters;

    internal static OfficeConversionResult<string> Convert(EpubDocument book, HtmlLoadOptions parseOptions, CancellationToken token) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.Epub, () => new EpubSemanticHtml().Project(book, parseOptions, token));

    private OfficeConversionResult<string> Project(EpubDocument book, HtmlLoadOptions parseOptions, CancellationToken token) {
        if (book.Chapters.Count == 0) throw new InvalidDataException("The EPUB has no readable chapters.");
        foreach (EpubDiagnostic diagnostic in book.Diagnostics) {
            var severity = diagnostic.Severity switch {
                OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                _ => OfficeDiagnosticSeverity.Information
            };
            _diagnostics.Add(new OfficeDiagnostic(diagnostic.Code, severity, diagnostic.Message, diagnostic.Path, "OfficeIMO.Epub",
                severity == OfficeDiagnosticSeverity.Error ? OfficeConversionLossKind.Failure
                : severity == OfficeDiagnosticSeverity.Warning ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.None));
        }
        if (!book.ReadSummary.IsComplete)
            Report("EPUB_EXPORT_SPINE_INCOMPLETE", "The EPUB reading order was incomplete or reconstructed.", book.OpfPath);
        if (book.Rootfiles.Count > 1)
            Report("EPUB_EXPORT_OTHER_RENDITIONS_OMITTED", "Only the selected EPUB rendition was exported.", book.OpfPath);
        if (book.Resources.Any(resource => resource.MediaType == "application/smil+xml"))
            Report("EPUB_EXPORT_MEDIA_OVERLAYS_OMITTED", "Timed narration was omitted.", book.OpfPath);
        foreach (EpubResource resource in book.Resources) {
            token.ThrowIfCancellationRequested();
            if (!resource.IsRemote && resource.Encryption == null && IsRaster(resource.MediaType) &&
                !_images.ContainsKey(resource.Path) && resource.Bytes is { Length: > 0 } data)
                _images.Add(resource.Path, (data, resource.MediaType!));
        }

        Chapter[] chapters = book.Chapters.Select(chapter => Prepare(chapter, parseOptions, token)).ToArray();
        var output = new StringBuilder("<!doctype html><html");
        if (!string.IsNullOrWhiteSpace(book.Language)) AppendAttribute(output, "lang", book.Language!);
        output.Append("><head><meta charset=\"utf-8\"><title>")
            .Append(WebUtility.HtmlEncode(book.Title ?? "Book")).Append("</title>");
        foreach (EpubMetadataEntry metadata in book.Metadata) {
            token.ThrowIfCancellationRequested();
            if (metadata.Kind == EpubMetadataKind.DublinCore) {
                output.Append("<meta");
                AppendAttribute(output, "name", "DC." + metadata.Name);
                AppendAttribute(output, "content", metadata.Value);
                output.Append('>');
            } else if (metadata.Property != "dcterms:modified") {
                Report("EPUB_EXPORT_PACKAGE_METADATA_OMITTED", "EPUB-specific metadata and refinements were omitted.", book.OpfPath);
            }
        }
        output.Append("</head><body>");
        AppendNavigation(output, book.TableOfContents, "Contents", token);
        AppendNavigation(output, book.PageList, "Pages", token);
        AppendNavigation(output, book.Landmarks, "Landmarks", token);
        foreach (Chapter chapter in chapters) {
            token.ThrowIfCancellationRequested();
            foreach (IElement element in chapter.Body.QuerySelectorAll("a[href], img")) {
                token.ThrowIfCancellationRequested();
                if (element.LocalName == "img") RewriteImage(chapter, element);
                else RewriteLink(chapter, element);
            }
            output.Append("<section");
            if (chapter.Language is { Length: > 0 } language) AppendAttribute(output, "lang", language);
            if (chapter.Direction is "ltr" or "rtl" or "auto") AppendAttribute(output, "dir", chapter.Direction);
            output.Append('>');
            string marker = "<a id=\"" + chapter.Start + "\"></a>";
            if (chapter.Body.QuerySelector("h1,h2,h3,h4,h5,h6") == null)
                output.Append("<h1>").Append(marker).Append(WebUtility.HtmlEncode(chapter.Source.Title ??
                    "Chapter " + chapter.Source.Order.ToString(CultureInfo.InvariantCulture))).Append("</h1>");
            else output.Append(marker);
            output.Append(chapter.Body.InnerHtml).Append("</section>");
            if (output.Length > MaxCharacters)
                throw new InvalidDataException("The EPUB semantic HTML projection exceeds its character limit.");
        }
        output.Append("</body></html>");
        return new OfficeConversionResult<string>(output.ToString(),
            new OfficeConversionReport("EPUB", "HTML", itemsWritten: 1, diagnostics: _diagnostics));
    }

    private Chapter Prepare(EpubChapter source, HtmlLoadOptions parseOptions, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (source.IsFixedLayout)
            Report("EPUB_EXPORT_FIXED_LAYOUT_REFLOWED", "Fixed-layout page geometry was reflowed.", source.Path);
        string? html = source.Html;
        if (string.IsNullOrWhiteSpace(html) || source.MediaType == "image/svg+xml") {
            Report("EPUB_EXPORT_CHAPTER_TEXT_FALLBACK", "Raw chapter markup was unavailable; extracted text was used.", source.Path);
            html = "<p>" + WebUtility.HtmlEncode(source.Text) + "</p>";
        }
        var document = source.MediaType == "application/xhtml+xml" && source.Html == html
            ? EpubXhtmlNamedEntities.ParseChapter(html!, parseOptions, token)
            : HtmlConversionDocument.Parse(html!, parseOptions, token);
        var dom = document.CreateSourceDocumentForConversion(token);
        if (dom.QuerySelector("link[rel~=stylesheet], style, [style]") != null)
            Report("EPUB_EXPORT_STYLES_OMITTED", "Publication styles, fonts and CSS positioning were omitted.", source.Path);

        IElement body = dom.Body ?? throw new InvalidDataException("A chapter has no readable body.");
        var chapter = new Chapter(source, body) {
            Language = body.GetAttribute("lang") ?? body.GetAttribute("xml:lang") ??
                dom.DocumentElement?.GetAttribute("lang") ?? dom.DocumentElement?.GetAttribute("xml:lang"),
            Direction = body.GetAttribute("dir") ?? dom.DocumentElement?.GetAttribute("dir")
        };
        if (!_firstChapter.ContainsKey(source.Path)) _firstChapter.Add(source.Path, chapter);
        foreach (IElement element in chapter.Body.QuerySelectorAll("*")) {
            token.ThrowIfCancellationRequested();
            if (!chapter.Body.Contains(element)) continue;
            if (element.NamespaceUri != "http://www.w3.org/1999/xhtml" || !Elements.Contains(element.LocalName)) {
                Report("EPUB_EXPORT_ELEMENT_OMITTED", $"Unsupported chapter content was omitted (including {element.LocalName}).", source.Path);
                element.Remove();
                continue;
            }
            PrepareElement(chapter, element);
        }
        if (chapter.Body.GetAttribute("id") is { Length: > 0 } bodyId && !chapter.Anchors.ContainsKey(bodyId))
            chapter.Anchors.Add(bodyId, chapter.Start);
        return chapter;
    }

    private void PrepareElement(Chapter chapter, IElement element) {
        bool isLink = element.LocalName == "a";
        bool isImage = element.LocalName == "img";
        string? id = element.GetAttribute("id") ?? element.GetAttribute("xml:id") ?? (isLink ? element.GetAttribute("name") : null);
        string? type = element.GetAttribute("epub:type");
        string? language = element.GetAttribute("lang") ?? element.GetAttribute("xml:lang");
        foreach (IAttr attribute in element.Attributes.ToArray()) {
            if ((attribute.Name == "href" && isLink) || (attribute.Name == "src" && isImage) || Attributes.Contains(attribute.Name)) continue;
            if (attribute.Name.StartsWith("on", StringComparison.OrdinalIgnoreCase) || attribute.Name == "srcset" || attribute.Name == "xml:base")
                Report("EPUB_EXPORT_ATTRIBUTE_OMITTED", "Executable, alternate resource or XML base attributes were omitted.", chapter.Source.Path);
            element.RemoveAttribute(attribute.Name);
        }
        if (!string.IsNullOrWhiteSpace(language)) element.SetAttribute("lang", language!);
        if (!string.IsNullOrWhiteSpace(id)) {
            string anchor = chapter.Start + "Anchor" + (chapter.Anchors.Count + 1).ToString(CultureInfo.InvariantCulture);
            if (!chapter.Anchors.ContainsKey(id!)) {
                chapter.Anchors.Add(id!, anchor);
                element.SetAttribute("id", anchor);
            }
            else {
                element.RemoveAttribute("id");
                Report("EPUB_EXPORT_DUPLICATE_ANCHOR", "A duplicate source anchor was omitted.", chapter.Source.Path);
            }
        } else element.RemoveAttribute("id");

        foreach (string token in (type ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            if (token is "noteref" or "footnote" or "endnote" or "backlink") {
                element.SetAttribute("role", "doc-" + token);
                break;
            }
            if (token == "rearnote") {
                element.SetAttribute("role", "doc-endnote");
                break;
            }
        }
    }

    private static void AppendAttribute(StringBuilder output, string name, string value) =>
        output.Append(' ').Append(name).Append("=\"").Append(WebUtility.HtmlEncode(value)).Append('"');

    private void Report(string code, string message, string? path) {
        if (_reported.Add((code, path ?? string.Empty)))
            _diagnostics.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning, message, path, "OfficeIMO.Epub",
                OfficeConversionLossKind.Omission));
    }

    private sealed class Chapter {
        internal Chapter(EpubChapter source, IElement body) {
            Source = source;
            Body = body;
            Start = "chapter" + source.Order.ToString(CultureInfo.InvariantCulture);
        }

        internal EpubChapter Source { get; }
        internal IElement Body { get; }
        internal string Start { get; }
        internal string? Language { get; set; }
        internal string? Direction { get; set; }
        internal Dictionary<string, string> Anchors { get; } = new(StringComparer.Ordinal);
    }
}
