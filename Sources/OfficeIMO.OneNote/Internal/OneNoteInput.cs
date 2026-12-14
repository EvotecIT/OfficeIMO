namespace OfficeIMO.OneNote;

/// <summary>Creates the exceptions for OneNote files that cannot be read.</summary>
internal static class OneNoteInput {
    /// <summary>Reports damaged or unrecognized OneNote data.</summary>
    internal static OfficeInvalidFileException Invalid(string code, string message, long? offset = null, Exception? innerException = null) =>
        new(OfficeLimitOwners.OneNote, message, innerException, code, offset);

    /// <summary>Reports a read that reached one of the limits in <see cref="OneNoteLoadOptions"/> or
    /// <see cref="OneNoteNotebookReaderOptions"/>.</summary>
    internal static OfficeLimitExceededException Limit(string code, string limitName, long? limit, string message,
        Exception? innerException = null) =>
        new(OfficeLimitOwners.OneNote, limitName, limit, message: message, innerException: innerException, code: code);
}
