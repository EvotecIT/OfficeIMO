namespace OfficeIMO.Html;

/// <summary>Creates the failure of an HTML render archive that needs more bytes than its limits allow.</summary>
internal static class HtmlRenderArchiveLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? attemptedBytes, long? maximumBytes) =>
        new(OfficeLimitOwners.HtmlRenderArchive, limitName, maximumBytes, attemptedBytes, "HTML render archive " + limitName + " requires at least " +
            attemptedBytes + " bytes, exceeding the configured limit of " +
            maximumBytes + " bytes.");
}
