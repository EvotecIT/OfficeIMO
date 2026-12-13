namespace OfficeIMO.Html;

/// <summary>Creates the failure of an HTML operation that reaches a document, style or layout limit.</summary>
internal static class HtmlDomLimit {
    internal static OfficeLimitExceededException Exceeded(string code, string message, string limitName, long? actual, long? limit,
        Exception? innerException = null) =>
        new(OfficeLimitOwners.Html, limitName, limit, actual, message, innerException, code, "Actual=" + actual + "; Limit=" + limit);
}
