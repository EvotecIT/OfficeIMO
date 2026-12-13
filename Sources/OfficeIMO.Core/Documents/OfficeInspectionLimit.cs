namespace OfficeIMO;

/// <summary>Creates the limit failure of a bounded inspection, such as content safety or text integrity.</summary>
internal static class OfficeInspectionLimit {
    internal static OfficeLimitExceededException Exceeded(string owner, string limitName, long? limit, Exception? innerException = null,
        string? location = null) =>
        new(owner, limitName, limit, message: $"{owner} inspection exceeds {limitName} ({limit})." + (location == null ? string.Empty : " " + location),
            innerException: innerException, detail: location);
}
