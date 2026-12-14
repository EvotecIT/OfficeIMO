namespace OfficeIMO.Rtf;

/// <summary>Creates the failures of an RTF read or write that reaches one of its limits.</summary>
internal static class RtfLimit {
    internal static OfficeLimitExceededException ReadExceeded(string code, string message, string limitName, long? actual, long? limit, int position = -1) =>
        new(OfficeLimitOwners.RtfRead, limitName, limit, actual, message, code: code, position: position < 0 ? null : new OfficeTextPosition(position, 0, 0));

    internal static OfficeLimitExceededException WriteExceeded(int limit, Exception? innerException = null) =>
        new(OfficeLimitOwners.RtfWrite, nameof(RtfSaveOptions.MaxCharacters), limit, message: "The serialized RTF exceeds its character limit.", innerException: innerException);
}
