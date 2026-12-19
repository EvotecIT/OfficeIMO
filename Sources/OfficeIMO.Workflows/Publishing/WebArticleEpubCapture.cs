using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Reader.Web;
using System.Globalization;
using System.Net.Http.Headers;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Workflows;

/// <summary>Captures static web articles into one reflowable EPUB chapter per source.</summary>
public static partial class WebArticleEpubCapture {
    internal const int MaximumArticles = 32;
    private const int MaximumPageBytes = 8 * 1024 * 1024;
    private const int MaximumTotalPageBytes = 16 * 1024 * 1024;
    private const int MaximumManuscriptNodes = 200_000;
    private const int MaximumUrlCharacters = 8192;
    private const int MaximumTotalReferenceCharacters = 2 * 1024 * 1024;

    /// <summary>Captures URLs, or supplied HTML snapshots, in enumeration order. Images use the same Reader Web policy as pages.</summary>
    /// <remarks>An unreadable page fails the capture. Skipped images are reported and any supplied alternative text is retained.</remarks>
    public static Task<WebArticleEpubResult> CaptureAsync(IEnumerable<WebArticleSource> sources,
        WebArticleEpubOptions? options = null, CancellationToken cancellationToken = default) =>
        CaptureAsync(sources, (options ?? new WebArticleEpubOptions()).Snapshot(), validatePackage: true, cancellationToken);

    internal static async Task<WebArticleEpubResult> CaptureAsync(IEnumerable<WebArticleSource> sources,
        WebArticleEpubOptions options, bool validatePackage, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(sources);
        token.ThrowIfCancellationRequested();
        WebArticleSource[] ordered = sources.Take(MaximumArticles + 1).ToArray();
        if (ordered.Length == 0 || ordered.Length > MaximumArticles)
            throw new ArgumentException($"Supply between 1 and {MaximumArticles} web articles.", nameof(sources));
        if (ordered.Any(source => !IsWebUri(source?.Url)))
            throw new ArgumentException("Every article needs an absolute HTTP(S) URL within the capture length limit and without user information.", nameof(sources));
        if (options.Language != null) EpubLanguageTag.Require(options.Language, nameof(options.Language));

        var diagnostics = new List<OfficeDiagnostic>();
        var articles = new List<WebArticleMetadata>();
        var starts = new Dictionary<string, string>(StringComparer.Ordinal);
        var manuscript = new StringBuilder("<!doctype html><html><head></head><body>");
        var images = new ArticleImages(options, diagnostics);
        long remainingPages = MaximumTotalPageBytes;
        int remainingReferences = MaximumTotalReferenceCharacters;
        foreach (WebArticleSource source in ordered) {
            token.ThrowIfCancellationRequested();
            long limit = Math.Min(remainingPages, Math.Min(MaximumPageBytes, options.Web.MaxResponseBytes));
            if (limit <= 0) throw new OfficeLimitExceededException("workflow", "MaxResponseBytes", null, message: "The capture reached its total HTML byte limit.");
            HtmlConversionDocument document;
            Uri responseUrl = source.Url;
            var htmlOptions = CreateHtmlOptions();
            if (source.Html != null) {
                int bytes = Encoding.UTF8.GetByteCount(source.Html);
                if (bytes > limit) throw new OfficeLimitExceededException("workflow", "MaxResponseBytes", limit, message: "Supplied article HTML exceeds the effective web input byte limit.");
                remainingPages -= bytes;
                htmlOptions.BaseUri = responseUrl;
                document = HtmlConversionDocument.Parse(source.Html, htmlOptions, token);
            } else {
                using ReaderWebDownload page = await ReaderWebTransport.DownloadCaptureAsync(
                    source.Url, limit, options.Web, options.HttpClient, token).ConfigureAwait(false);
                remainingPages -= page.Length;
                responseUrl = page.ResponseUri;
                if (!IsWebUri(responseUrl)) throw new InvalidDataException("The final web article URL exceeds the capture URL limit.");
                htmlOptions.BaseUri = responseUrl;
                Encoding? encoding = null;
                if (MediaTypeHeaderValue.TryParse(page.ContentType, out MediaTypeHeaderValue? type)) {
                    if (type.MediaType is string mediaType && !mediaType.Equals("text/html", StringComparison.OrdinalIgnoreCase) &&
                        !mediaType.Equals("application/xhtml+xml", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("The web article response is not HTML.");
                    if (!string.IsNullOrWhiteSpace(type.CharSet))
                        encoding = HtmlTextEncodingResolver.Default.ResolveHtmlTransportEncoding(page.Content, type.CharSet!);
                }
                htmlOptions.Encoding = encoding;
                document = await HtmlConversionDocument.LoadAsync(page.Content, htmlOptions, token).ConfigureAwait(false);
            }

            var dom = document.CreateSourceDocumentForConversion(token);
            Uri baseUrl = IsWebUri(document.BaseUri) ? document.BaseUri! : responseUrl;
            ArticleSelection article = SelectArticle(dom, baseUrl, responseUrl, options.Web.IncludeQueryInMetadata, token);
            remainingReferences -= article.Metadata.CanonicalUrl.AbsoluteUri.Length;
            if (remainingReferences < 0) throw new InvalidDataException("Resolved article references exceed the collection character limit.");
            string id = "web-article-" + (articles.Count + 1).ToString(CultureInfo.InvariantCulture);
            var sourceHeading = article.Content.QuerySelector("h1");
            bool hasSourceTitleHeading = sourceHeading != null &&
                string.Equals(sourceHeading.TextContent.Trim(), article.Metadata.Title, StringComparison.Ordinal);
            remainingReferences = await PrepareContentAsync(article, baseUrl, responseUrl, id, remainingReferences,
                images, token).ConfigureAwait(false);
            if (hasSourceTitleHeading && string.IsNullOrWhiteSpace(sourceHeading!.TextContent))
                sourceHeading.AppendChild(dom.CreateTextNode(article.Metadata.Title));
            articles.Add(article.Metadata);
            starts.Add(id, article.Metadata.Title);
            var attribution = new XElement("p", "Source: ",
                new XElement("a", new XAttribute("href", article.Metadata.CanonicalUrl.AbsoluteUri),
                    article.Metadata.SiteName ?? article.Metadata.CanonicalUrl.IdnHost));
            if (article.Metadata.Author is string author) attribution.Add(" · " + author);
            if (article.Metadata.PublishedDate is string date) attribution.Add(" · " + date);
            manuscript.Append("<article id=\"").Append(id).Append('"');
            if (article.Metadata.Language is string language) manuscript.Append(" lang=\"").Append(language).Append('"');
            if (article.Direction is string direction) manuscript.Append(" dir=\"").Append(direction).Append('"');
            manuscript.Append('>');
            if (!hasSourceTitleHeading) manuscript.Append(new XElement("h1", article.Metadata.Title).ToString(SaveOptions.DisableFormatting));
            manuscript.Append(KeepSelectedContainer(article.Content) ? article.Content.OuterHtml : article.Content.InnerHtml)
                .Append(attribution.ToString(SaveOptions.DisableFormatting)).Append("</article>");
        }
        manuscript.Append("</body></html>");
        // The assembled manuscript combines multiple individually bounded page DOMs.
        var manuscriptHtmlOptions = CreateHtmlOptions();
        manuscriptHtmlOptions.Limits.MaxHtmlNodes = MaximumManuscriptNodes;
        HtmlConversionDocument assembled = HtmlConversionDocument.Parse(manuscript.ToString(), manuscriptHtmlOptions, token);
        var manuscriptOptions = new EpubManuscriptOptions {
            Title = options.Title ?? (articles.Count == 1 ? articles[0].Title : "Web articles"),
            Language = options.Language ?? articles[0].Language ?? "en",
            Creator = options.Creator ?? (articles.Count == 1 ? articles[0].Author : null),
            ChapterHeadingLevel = 0,
            ChapterStarts = starts,
            MaxResourceBytes = ArticleImages.MaximumImageBytes,
            MaxTotalResourceBytes = ArticleImages.MaxTotalImageBytes,
            MaxResourceCount = ArticleImages.MaximumImages,
            ResourceResolver = (request, _) => Task.FromResult(images.Find(request.Uri))
        };
        EpubManuscriptResult imported = validatePackage
            ? await EpubManuscript.ImportHtmlAsync(assembled, manuscriptOptions, token).ConfigureAwait(false)
            : await EpubManuscript.ImportHtmlForWriteAsync(assembled, manuscriptOptions, token).ConfigureAwait(false);
        var report = new OfficeConversionReport("Web articles", "EPUB", diagnostics: diagnostics.Concat(imported.Report.Diagnostics));
        if (!imported.Succeeded) {
            imported.Publication.Dispose();
            report.ThrowIfLoss();
        }
        return new WebArticleEpubResult(imported.Publication, articles.AsReadOnly(), report);
    }

    private static HtmlLoadOptions CreateHtmlOptions() => new HtmlLoadOptions {
        IncludeNormalizedHtml = false,
        UrlPolicy = ArticleLinkPolicy.Clone(),
        ResourceUrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile()
    };

    private static bool IsWebUri(Uri? uri) => uri is { IsAbsoluteUri: true } &&
        uri.Scheme is "http" or "https" && uri.Host.Length > 0 && uri.UserInfo.Length == 0 &&
        uri.AbsoluteUri.Length <= MaximumUrlCharacters;

    private static Uri? ResolveWebUri(Uri baseUrl, string? value) =>
        !string.IsNullOrWhiteSpace(value) && value!.Length <= MaximumUrlCharacters &&
        Uri.TryCreate(baseUrl, value.Trim(), out Uri? uri) && IsWebUri(uri) ? uri : null;

    private static Uri AttributionUri(Uri uri, bool includeQuery) {
        var builder = new UriBuilder(uri) { Fragment = string.Empty };
        if (!includeQuery) builder.Query = string.Empty;
        return builder.Uri;
    }
}
