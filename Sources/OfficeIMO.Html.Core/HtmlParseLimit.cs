namespace OfficeIMO.Html.Dom;

/// <summary>Creates the failure of HTML parsing that reaches one of its limits.</summary>
internal static class HtmlParseLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.HtmlParser, limitName, limit, actual, $"HTML {limitName} limit exceeded ({actual} > {limit}).");
}
