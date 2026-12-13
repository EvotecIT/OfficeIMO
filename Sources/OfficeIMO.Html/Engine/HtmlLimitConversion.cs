namespace OfficeIMO.Html;

/// <summary>
/// Converts limit failures of the dependency-free parser package to the shared exception, so callers of this package and
/// the ones built on it handle a single type.
/// </summary>
internal static class HtmlLimitConversion {
    /// <summary>Keeps the owner, limit and values of a parser or CSS limit.</summary>
    internal static OfficeLimitExceededException ToShared(HtmlLimitExceededException exception) =>
        new(exception.Owner, exception.LimitName, exception.Limit, exception.Actual, exception.Message, exception);

    /// <summary>Reports a parser limit as the conversion limit it was set from; other limits keep their own name.</summary>
    internal static OfficeLimitExceededException ToConversionLimit(HtmlLimitExceededException exception) {
        (string Name, string Code)? limit = exception.Owner != HtmlLimitOwners.HtmlParser ? null : exception.LimitName switch {
            nameof(Dom.HtmlParseOptions.MaxInputCharacters) =>
                (nameof(HtmlConversionLimits.MaxInputCharacters), HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded),
            nameof(Dom.HtmlParseOptions.MaxNodes) => (nameof(HtmlConversionLimits.MaxHtmlNodes), HtmlRenderDiagnosticCodes.NodeLimitExceeded),
            nameof(Dom.HtmlParseOptions.MaxDepth) =>
                (nameof(HtmlConversionLimits.MaxHtmlDepth), HtmlConversionDiagnosticCodes.HtmlDepthLimitExceeded),
            _ => null
        };
        return limit is not { } known ? ToShared(exception)
            : HtmlDomLimit.Exceeded(known.Code, "The HTML parser exceeded a shared conversion limit.", known.Name, exception.Actual, exception.Limit, exception);
    }
}
