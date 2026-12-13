using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>Creates the failures that stop a read instead of being recorded as a problem with one file.</summary>
internal static class ReaderLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, Exception? innerException = null) =>
        new(OfficeLimitOwners.Reader, limitName, limit, message: "The input exceeds the reader limit " + limitName +
            (limit is long value ? " (" + value.ToString("N0", CultureInfo.InvariantCulture) + "). " : ". ") + "Raise " + limitName +
            " in the reader options to read larger inputs you trust.", innerException: innerException);

    /// <summary>An engine refused the input before reading it. The engine's own failure is the inner exception.</summary>
    internal static OfficeLimitExceededException NotAdmitted(string limitName, long? limit, long? actual, Exception innerException, string? detail = null) =>
        new(OfficeLimitOwners.ReaderAdmission, limitName, limit, actual, $"Reader admission exceeds {limitName}.", innerException, detail: detail);

    internal static bool IsTerminal(Exception exception) => exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader or OfficeLimitOwners.ReaderAdmission };
}
