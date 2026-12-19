using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>Creates reader limit failures and tells the ones that stop a whole read from problems with one document.</summary>
internal static class ReaderLimit {
    private const string DocumentCode = "reader.document-limit";

    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, Exception? innerException = null) =>
        new(OfficeLimitOwners.Reader, limitName, limit, message: "The input exceeds the reader limit " + limitName +
            (limit is long value ? " (" + value.ToString("N0", CultureInfo.InvariantCulture) + "). " : ". ") + "Raise " + limitName +
            " in the reader options to read larger inputs you trust.", innerException: innerException);

    /// <summary>One document is over a limit. A batch or folder read records it and continues with the next document.</summary>
    internal static OfficeLimitExceededException Document(string limitName, long? limit, string message, long? actual = null, Exception? innerException = null) =>
        new(OfficeLimitOwners.Reader, limitName, limit, actual, message, innerException, DocumentCode);

    /// <summary>An engine refused the input before reading it. The engine's own failure is the inner exception.</summary>
    internal static OfficeLimitExceededException NotAdmitted(string limitName, long? limit, long? actual, Exception innerException, string? detail = null) =>
        new(OfficeLimitOwners.ReaderAdmission, limitName, limit, actual, $"Reader admission exceeds {limitName}.", innerException, detail: detail);

    /// <summary>The reader itself reported the limit, so an adapter must not translate it again.</summary>
    internal static bool IsReported(Exception exception) =>
        exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader or OfficeLimitOwners.ReaderAdmission };

    /// <summary>The failure ends the whole read instead of being recorded as a problem with one document.</summary>
    internal static bool IsTerminal(Exception exception, bool includeAdmission = true) =>
        IsReported(exception) && (includeAdmission || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader }) && exception is not OfficeLimitExceededException { Code: DocumentCode };
}
