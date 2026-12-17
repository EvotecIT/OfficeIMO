using OfficeIMO.Html;

namespace OfficeIMO.Mhtml;

/// <summary>Related resources, root location, subject and HTML parsing settings for <see cref="MhtmlDocument.Create(string, MhtmlCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class MhtmlCreateOptions {
    /// <summary>Resources referenced by the HTML, such as images and stylesheets, or null for none.</summary>
    public IEnumerable<MhtmlResource>? Resources { get; set; }
    /// <summary>The root part's <c>Content-Location</c>, which also becomes the base URI for relative references.</summary>
    public string? ContentLocation { get; set; }
    /// <summary>The root part's <c>Content-ID</c>.</summary>
    public string? RootContentId { get; set; }
    /// <summary>The archive's <c>Subject</c> header.</summary>
    public string? Subject { get; set; }
    /// <summary>Settings for parsing the HTML, or null for the defaults.</summary>
    public HtmlLoadOptions? HtmlOptions { get; set; }
}
