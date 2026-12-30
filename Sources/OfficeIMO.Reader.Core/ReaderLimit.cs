using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>Creates reader limit failures and tells the ones that stop a whole read from problems with one document.</summary>
internal static class ReaderLimit {
    private const string DocumentCode = "reader.document-limit";
    private const string OperationCode = "reader.operation-limit";

    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, Exception? innerException = null) =>
        new(OfficeLimitOwners.Reader, limitName, limit, message: "The input exceeds the reader limit " + limitName +
            (limit is long value ? " (" + value.ToString("N0", CultureInfo.InvariantCulture) + "). " : ". ") + "Raise " + limitName +
            " in the reader options to read larger inputs you trust.", innerException: innerException);

    /// <summary>A budget the caller set for the whole operation is used up. This is the only limit that ends a batch or folder read.</summary>
    internal static OfficeLimitExceededException Operation(string limitName, long limit) =>
        new(OfficeLimitOwners.Reader, limitName, limit, message: "The read used up " + limitName + " (" +
            limit.ToString("N0", CultureInfo.InvariantCulture) + "), which covers all inputs of one operation. Raise " + limitName +
            " in the reader options to read more.", code: OperationCode);

    /// <summary>One document is over a limit. A batch or folder read records it and continues with the next document.</summary>
    internal static OfficeLimitExceededException Document(string limitName, long? limit, string message, long? actual = null, Exception? innerException = null) =>
        new(OfficeLimitOwners.Reader, limitName, limit, actual, message, innerException, DocumentCode);

    /// <summary>An engine refused the input before reading it. The engine's own failure is the inner exception.</summary>
    internal static OfficeLimitExceededException NotAdmitted(string limitName, long? limit, long? actual, Exception innerException, string? detail = null) =>
        new(OfficeLimitOwners.ReaderAdmission, limitName, limit, actual, $"Reader admission exceeds {limitName}.", innerException, detail: detail);

    /// <summary>The reader itself reported the limit, so an adapter must not translate it again.</summary>
    internal static bool IsReported(Exception exception) =>
        exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader or OfficeLimitOwners.ReaderAdmission };

    /// <summary>The failure ends a whole batch or folder read. Every other failure belongs to the one file that caused it.</summary>
    internal static bool EndsOperation(Exception exception) => exception is OfficeLimitExceededException { Code: OperationCode };

    /// <summary>The failure ends the read of the file it happened in, instead of being recorded as a problem with one of its
    /// nested documents.</summary>
    internal static bool IsTerminal(Exception exception, bool includeAdmission = true) =>
        IsReported(exception) && (includeAdmission || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader }) && exception is not OfficeLimitExceededException { Code: DocumentCode };
}
