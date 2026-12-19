namespace OfficeIMO.Reporting;

/// <summary>Reports a limit that the caller set for a report run or inventory.</summary>
internal static class ReportLimit {
    internal const string Owner = "reporting";

    internal static OfficeLimitExceededException Exceeded(string code, string limitName, long? limit, string location, string message,
        Exception? innerException = null) => new(Owner, limitName, limit, message: message, innerException: innerException, code: code, detail: location);

    internal static OfficeLimitExceededException Work(long? limit, string location, string message, Exception? innerException = null) =>
        Exceeded("REPORT_WORK_LIMIT", nameof(ReportData.MaxWork), limit, location, message, innerException);
}
