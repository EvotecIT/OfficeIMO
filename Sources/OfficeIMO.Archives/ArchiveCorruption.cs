using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Creates the exception for malformed, inconsistent or unsafe archives and compressed data. Decoders that know where
/// the problem is also give the byte offset, and name the format and the structure expected there in the message.</summary>
internal static class ArchiveCorruption {
    /// <summary>Reports <paramref name="message"/>, which says what is wrong with the data.</summary>
    internal static OfficeInvalidFileException Create(string message, Exception? innerException = null) =>
        new(OfficeLimitOwners.Archives, message, innerException);

    /// <summary>Reports <paramref name="format"/> data that lacks <paramref name="expected"/> at <paramref name="offset"/>, counted
    /// from where decoding started.</summary>
    internal static OfficeInvalidFileException Create(string format, long offset, string expected, Exception? innerException = null) =>
        new(OfficeLimitOwners.Archives, $"{format} data is invalid at byte {offset}: expected {expected}.", innerException, offset: offset);

    /// <summary>Reports a structure that is invalid at <paramref name="offset"/>, with a sentence that says what is wrong rather
    /// than what was expected.</summary>
    internal static OfficeInvalidFileException At(long offset, string message, Exception? innerException = null) =>
        new(OfficeLimitOwners.Archives, $"{message.TrimEnd('.')} (byte {offset}).", innerException, offset: offset);

    /// <summary>Moves the offset of <paramref name="error"/>, counted from a frame, to the whole input the frame starts in.</summary>
    internal static OfficeInvalidFileException Rebase(OfficeInvalidFileException error, long start) {
        if (error.Offset is not long offset) return error;
        string message = error.Message.Replace($"byte {offset}", $"byte {start + offset}");
        return new(OfficeLimitOwners.Archives, message, error.InnerException, offset: start + offset);
    }

    /// <summary>Reports malformed data found by shared parsing code, which uses <see cref="InvalidDataException"/> and attaches the
    /// byte offset through <see cref="OfficeCorruptData"/>.</summary>
    internal static OfficeInvalidFileException From(InvalidDataException error) =>
        new(OfficeLimitOwners.Archives, error.Message, error, offset: error.Data[OfficeCorruptData.OffsetKey] is long offset ? offset : null);
}
