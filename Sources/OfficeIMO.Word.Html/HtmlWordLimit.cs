namespace OfficeIMO.Word.Html {
    /// <summary>Creates the failure of a Word and HTML conversion that reaches one of its limits.</summary>
    internal static class HtmlWordLimit {
        internal static OfficeLimitExceededException Exceeded(string code, string message, string limitName, long? actual, long? limit, string? detail = null) =>
            new(OfficeLimitOwners.HtmlWord, limitName, limit, actual, message, code: code, detail: detail);
    }
}
