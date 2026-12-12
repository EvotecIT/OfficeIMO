using OfficeIMO.Epub;
using OfficeIMO.Reader.Web;
using System.Net.Http;

namespace OfficeIMO.Workflows;

/// <summary>A web article URL, optionally paired with already fetched HTML.</summary>
/// <param name="Url">HTTP(S) URL. For supplied HTML, use the final response URL to resolve relative references.</param>
/// <param name="Html">An optional static HTML snapshot. A null value fetches the page.</param>
public sealed record WebArticleSource(Uri Url, string? Html = null);

/// <summary>Source metadata for one captured chapter, in book order.</summary>
public sealed record WebArticleMetadata(
    string Title, string? Author, string? PublishedDate, string? Language, Uri CanonicalUrl, string? SiteName);

/// <summary>The editable EPUB, ordered chapter metadata and capture diagnostics.</summary>
public sealed record WebArticleEpubResult(
    EpubPublication Publication, IReadOnlyList<WebArticleMetadata> Articles, OfficeConversionReport Report);

/// <summary>Retrieval and publication settings for an article collection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WebArticleEpubOptions {
    /// <summary>Book title. Defaults to the article title for a single source and Web articles for a collection.</summary>
    public string? Title { get; set; }
    /// <summary>Book language as a BCP 47 tag. Defaults to the first article's language or English.</summary>
    public string? Language { get; set; }
    /// <summary>Optional creator for the collection. Source bylines are retained in each chapter.</summary>
    public string? Creator { get; set; }
    /// <summary>Reader Web limits and host policy shared by articles and their images.</summary>
    public ReaderWebOptions Web { get; set; } = new ReaderWebOptions();
    /// <summary>Optional caller-owned client. Its handler controls DNS, connections and any automatic redirects.</summary>
    /// <remarks>Use the default client for untrusted URLs. For custom clients, disable automatic redirects and avoid credentials shared across origins.</remarks>
    public HttpClient? HttpClient { get; set; }

    // An unchecked copy for options clones; Snapshot checks the values when a capture starts.
    internal WebArticleEpubOptions Copy() {
        var copy = (WebArticleEpubOptions)MemberwiseClone();
        copy.Web = Web?.Clone()!;
        return copy;
    }

    internal WebArticleEpubOptions Snapshot() {
        ArgumentNullException.ThrowIfNull(Web);
        WebArticleEpubOptions copy = Copy();
        copy.Web = Web.CloneValidated();
        return copy;
    }
}
