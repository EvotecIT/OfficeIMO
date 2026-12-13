namespace OfficeIMO.Email.Store;

/// <summary>Creates the failure of a mail store operation that reaches one of its limits.</summary>
internal static class EmailStoreLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.EmailStore, limitName, limit, actual, string.Concat(limitName, " limit exceeded: ", actual,
            " > ", limit, "."));
}
