namespace OfficeIMO.Word.Html {
    /// <summary>A <c>meta</c> element added to the HTML head.</summary>
    /// <param name="Name">The <c>name</c> attribute.</param>
    /// <param name="Content">The <c>content</c> attribute.</param>
    public sealed record WordHtmlMetaTag(string Name, string Content);

    /// <summary>A <c>link</c> element added to the HTML head.</summary>
    /// <param name="Rel">The <c>rel</c> attribute.</param>
    /// <param name="Href">The <c>href</c> attribute.</param>
    public sealed record WordHtmlLinkTag(string Rel, string Href);
}
