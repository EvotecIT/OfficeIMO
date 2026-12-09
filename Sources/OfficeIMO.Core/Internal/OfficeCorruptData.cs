namespace OfficeIMO.Core.Internal;

/// <summary>Creates <see cref="InvalidDataException"/> errors that name the format and the byte offset of the bad
/// structure. <see cref="InvalidDataException"/> is sealed, so both travel in <see cref="Exception.Data"/>; archive
/// readers turn them into the offset of their public corruption exception.</summary>
internal static class OfficeCorruptData {
    internal const string FormatKey = "OfficeIMO.Format";
    internal const string OffsetKey = "OfficeIMO.Offset";

    internal static InvalidDataException At(string format, long offset, string message) {
        var error = new InvalidDataException($"{message.TrimEnd('.')} (byte {offset}).");
        error.Data[FormatKey] = format;
        error.Data[OffsetKey] = offset;
        return error;
    }
}
