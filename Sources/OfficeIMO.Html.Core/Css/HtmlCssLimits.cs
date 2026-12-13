namespace OfficeIMO.Html.Css;

/// <summary>Creates the failure of a CSS math expression that reaches a parsing limit.</summary>
internal static class HtmlCssMathLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.CssMath, limitName, limit, actual, $"CSS math {limitName} limit exceeded ({actual} > {limit}).");
}

/// <summary>Creates the failure of a CSS selector that reaches a parsing or matching limit.</summary>
internal static class HtmlCssSelectorLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.CssSelector, limitName, limit, actual, $"CSS selector {limitName} limit exceeded ({actual} > {limit}).");
}

/// <summary>Creates the failure of a style sheet that reaches a parsing limit.</summary>
internal static class HtmlCssSyntaxLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.CssSyntax, limitName, limit, actual, $"CSS syntax {limitName} limit exceeded ({actual} > {limit}).");
}

/// <summary>Creates the failure of CSS text that reaches a tokenization limit.</summary>
internal static class HtmlCssTokenLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.CssTokens, limitName, limit, actual, $"CSS {limitName} limit exceeded ({actual} > {limit}).");
}
