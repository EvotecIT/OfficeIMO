namespace OfficeIMO.Html.Dom;

/// <summary>Creates the failure of HTML parsing that reaches one of its limits.</summary>
internal static class HtmlParseLimit {
    internal static HtmlLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(HtmlLimitOwners.HtmlParser, limitName, limit, actual, $"HTML {limitName} limit exceeded ({actual} > {limit}).");
}
