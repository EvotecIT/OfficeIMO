using OfficeIMO.Core.Internal;

namespace OfficeIMO;

/// <summary>Creates the limit failure of a bounded inspection, such as content safety or text integrity.</summary>
internal static class OfficeInspectionLimit {
    internal static OfficeLimitExceededException Exceeded(string owner, string limitName, long? limit, Exception? innerException = null,
        string? location = null) =>
        new(owner, limitName, limit, message: $"{owner} inspection exceeds {limitName} ({limit})." + (location == null ? string.Empty : " " + location),
            innerException: innerException, detail: location);

    /// <summary>
    /// Names the option a caller set for the directory-entry or stream count of a compound container. Null when another
    /// limit of the shared reader stopped it.
    /// </summary>
    internal static string? CompoundOption(OfficeCompoundStreamLimitExceededException exception, string entriesOption, string streamsOption) =>
        exception.LimitName switch {
            nameof(OfficeCompoundReadOptions.MaxDirectoryEntries) => entriesOption,
            nameof(OfficeCompoundReadOptions.MaxStreamCount) => streamsOption,
            _ => null
        };
}
