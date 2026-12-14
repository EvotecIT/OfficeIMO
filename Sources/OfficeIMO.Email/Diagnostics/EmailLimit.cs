namespace OfficeIMO.Email;

/// <summary>Creates the failure of an email read or write that reaches one of its limits.</summary>
internal static class EmailLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.Email, limitName, limit, actual, string.Concat(limitName, " exceeded: ", actual,
            " is greater than ", limit, "."));
}
