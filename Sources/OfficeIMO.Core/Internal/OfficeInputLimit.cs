namespace OfficeIMO.Core.Internal;

/// <summary>The failure for a source that a storage provider streams past the caller's input limit.</summary>
internal static class OfficeInputLimit {
    internal const string Name = "MaxInputBytes";

    internal static OfficeLimitExceededException Exceeded(string limitName, long maximumBytes) =>
        new("workflow", limitName, maximumBytes, message: "The input exceeds the configured size limit.");
}
