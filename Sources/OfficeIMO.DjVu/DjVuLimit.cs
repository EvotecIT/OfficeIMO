namespace OfficeIMO.DjVu;

/// <summary>Creates the failure of a DjVu read or conversion that reaches one of its limits.</summary>
internal static class DjVuLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, long? actual = null) =>
        new(OfficeLimitOwners.DjVu, limitName, limit, actual, "DjVu input exceeds " + limitName + ".");
}
