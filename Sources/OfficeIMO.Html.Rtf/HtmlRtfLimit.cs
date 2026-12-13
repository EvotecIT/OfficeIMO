namespace OfficeIMO.Html;

/// <summary>Creates the failure of an HTML to RTF conversion that reaches one of its limits.</summary>
internal static class HtmlRtfLimit {
    internal static OfficeLimitExceededException Exceeded(string code, string message, string limitName, long? actual, long? limit, string? detail = null) =>
        new(OfficeLimitOwners.HtmlRtf, limitName, limit, actual, message, code: code, detail: detail);
}
