namespace OfficeIMO.Email.AddressBook;

/// <summary>Creates the failure of an offline address book read that reaches one of its limits.</summary>
internal static class OfflineAddressBookLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit, string? location = null) =>
        new(OfficeLimitOwners.OfflineAddressBook, limitName, limit, actual, string.Concat("Offline address book limit '", limitName, "' was exceeded: ",
            actual, " > ", limit, "."), detail: location);

    internal static bool Is(Exception? exception) => exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.OfflineAddressBook };
}
