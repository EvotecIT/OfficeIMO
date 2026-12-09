namespace OfficeIMO.Archives;

/// <summary>Malformed, inconsistent or unsafe archive or compressed data. Every reader, inspection and extraction in this
/// package reports corrupt input with this exception. Decoders that know where the problem is also name the format,
/// the byte offset and the structure expected there.</summary>
/// <remarks>Derives from <see cref="IOException"/>, like <see cref="ArchivePasswordException"/>.
/// Resource limits raise <see cref="OfficeInspectionResourceLimitException"/> instead.</remarks>
public sealed class ArchiveCorruptionException : IOException {
    /// <summary>Creates the exception with a description of the problem.</summary>
    /// <param name="message">What is wrong with the data.</param>
    public ArchiveCorruptionException(string message) : this(message, (Exception?)null) {
    }

    /// <summary>Creates the exception with a description of the problem and the error that caused it.</summary>
    /// <param name="message">What is wrong with the data.</param>
    /// <param name="innerException">The error that caused this one, or null.</param>
    public ArchiveCorruptionException(string message, Exception? innerException) : base(message, innerException) {
    }

    /// <summary>Creates the exception for <paramref name="format"/> data that is invalid at <paramref name="offset"/>.</summary>
    /// <param name="format">The format being decoded, for example <c>Zstandard</c>.</param>
    /// <param name="offset">Zero-based byte offset in the input, counted from where decoding started.</param>
    /// <param name="expected">What the decoder expected at that offset.</param>
    public ArchiveCorruptionException(string format, long offset, string expected)
        : this(format, offset, expected, null) {
    }

    /// <summary>Creates the exception for <paramref name="format"/> data that is invalid at <paramref name="offset"/>,
    /// with the error that caused it.</summary>
    /// <param name="format">The format being decoded, for example <c>Zstandard</c>.</param>
    /// <param name="offset">Zero-based byte offset in the input, counted from where decoding started.</param>
    /// <param name="expected">What the decoder expected at that offset.</param>
    /// <param name="innerException">The error that caused this one, or null.</param>
    public ArchiveCorruptionException(string format, long offset, string expected, Exception? innerException)
        : base($"{format} data is invalid at byte {offset}: expected {expected}.", innerException) {
        Format = format ?? throw new ArgumentNullException(nameof(format));
        Offset = offset;
        Expected = expected ?? throw new ArgumentNullException(nameof(expected));
    }

    // The message is complete as given; Expected stays null because it names what is wrong, not what was expected.
    private ArchiveCorruptionException(string format, long offset, Exception? innerException, string message)
        : base(message, innerException) {
        Format = format;
        Offset = offset;
    }

    /// <summary>Reports a structure of <paramref name="format"/> that is invalid at <paramref name="offset"/>, keeping a
    /// sentence that says what is wrong rather than what was expected.</summary>
    internal static ArchiveCorruptionException At(string format, long offset, string message, Exception? innerException = null) =>
        new(format, offset, innerException, $"{message.TrimEnd('.')} (byte {offset}).");

    /// <summary>The format being decoded, when the decoder reports it.</summary>
    public string? Format { get; }

    /// <summary>Zero-based byte offset in the input where the problem was found, when the decoder reports it.</summary>
    public long? Offset { get; }

    /// <summary>What the decoder expected at <see cref="Offset"/>, when the decoder reports it.</summary>
    public string? Expected { get; }

    /// <summary>Reports malformed data found by shared parsing code, which uses <see cref="InvalidDataException"/>, as
    /// this package's corruption exception.</summary>
    /// <remarks>Shared parsers in OfficeIMO.Core attach the format and byte offset to the exception's
    /// <see cref="Exception.Data"/> through <c>OfficeCorruptData</c>; those values are carried over.</remarks>
    internal static ArchiveCorruptionException From(InvalidDataException error) =>
        error.Data[OfficeIMO.Core.Internal.OfficeCorruptData.FormatKey] is string format
            && error.Data[OfficeIMO.Core.Internal.OfficeCorruptData.OffsetKey] is long offset
            ? new(format, offset, error, error.Message)
            : new(error.Message, error);
}

