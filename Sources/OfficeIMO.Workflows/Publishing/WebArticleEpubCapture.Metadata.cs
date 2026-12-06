using AngleSharp.Html.Dom;
using System.Text.Json;

namespace OfficeIMO.Workflows;

public static partial class WebArticleEpubCapture {
    private sealed record StructuredArticle(string? Title = null, string? Author = null, string? Date = null,
        string? Language = null, Uri? Url = null, string? SiteName = null);

    // Read a bounded set of structured-data blocks as JSON values. Contexts and IDs are never fetched.
    private static StructuredArticle ReadStructuredMetadata(IHtmlDocument document, Uri baseUrl, CancellationToken token) {
        const int maxBlockCharacters = 256 * 1024;
        foreach (var script in document.QuerySelectorAll("script[type='application/ld+json']").Take(16)) {
            token.ThrowIfCancellationRequested();
            string json = script.TextContent;
            if (json.Length > maxBlockCharacters) continue;
            try {
                using var data = JsonDocument.Parse(json, new JsonDocumentOptions { MaxDepth = 32 });
                if (FindArticle(data.RootElement, token) is not JsonElement article) continue;
                return new StructuredArticle(FirstValue(Value(Property(article, "headline")), Value(Property(article, "name"))),
                    Names(Property(article, "author")), Value(Property(article, "datePublished")),
                    Value(Property(article, "inLanguage")),
                    ResolveWebUri(baseUrl, Value(Property(article, "url"))) ??
                    ResolveWebUri(baseUrl, Value(Property(article, "mainEntityOfPage"))) ??
                    ResolveWebUri(baseUrl, Value(Property(article, "@id"))),
                    Names(Property(article, "publisher")));
            } catch (JsonException) {
                // Invalid structured data does not prevent fallback to HTML metadata.
            }
        }
        return new StructuredArticle();
    }

    private static JsonElement? FindArticle(JsonElement element, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (element.ValueKind == JsonValueKind.Array) {
            foreach (JsonElement child in element.EnumerateArray())
                if (FindArticle(child, token) is JsonElement article) return article;
        }
        if (element.ValueKind != JsonValueKind.Object) return null;
        JsonElement type = Property(element, "@type");
        if (type.ValueKind == JsonValueKind.Array ? type.EnumerateArray().Any(IsArticleType) : IsArticleType(type)) return element;
        return FindArticle(Property(element, "@graph"), token) ?? FindArticle(Property(element, "mainEntity"), token);
    }

    private static bool IsArticleType(JsonElement type) {
        string? value = Value(type);
        if (value == null) return false;
        foreach (string prefix in new[] { "https://schema.org/", "http://schema.org/", "schema:" })
            if (value.StartsWith(prefix, StringComparison.Ordinal)) { value = value.Substring(prefix.Length); break; }
        return value is "Article" or "BlogPosting" or "NewsArticle" or "TechArticle" or "Report" or "ScholarlyArticle" or
            "AnalysisNewsArticle" or "OpinionNewsArticle" or "ReportageNewsArticle" or "ReviewNewsArticle";
    }

    private static string? Names(JsonElement entry) => entry.ValueKind switch {
        JsonValueKind.Array => FirstValue(string.Join(", ", entry.EnumerateArray().Take(32)
            .Select(Name).Where(value => !string.IsNullOrWhiteSpace(value)))),
        _ => Name(entry)
    };

    private static string? Name(JsonElement entry) =>
        entry.ValueKind == JsonValueKind.Object ? Value(Property(entry, "name")) : Value(entry);

    private static string? Value(JsonElement field) => field.ValueKind switch {
        JsonValueKind.String => field.GetString(),
        JsonValueKind.Object => Value(Property(field, "@id")),
        _ => null
    };

    private static JsonElement Property(JsonElement parent, string name) =>
        parent.ValueKind == JsonValueKind.Object && parent.TryGetProperty(name, out JsonElement value) ? value : default;
}
