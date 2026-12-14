namespace OfficeIMO;

/// <summary>
/// Thrown by every format when the input is not a valid file of that format: it is damaged, cut off, or a file of another
/// format. A missing or wrong password throws <see cref="OfficePasswordException"/>, a configured limit
/// <see cref="OfficeLimitExceededException"/>, and a feature the library does not support <see cref="NotSupportedException"/>.
/// </summary>
/// <remarks>Derives from <see cref="IOException"/>, like the other two, so catch these types before <see cref="IOException"/>.</remarks>
public sealed class OfficeInvalidFileException : IOException {
    /// <summary>Creates an invalid-file failure.</summary>
    /// <param name="owner">The component that read the file, such as <c>pdf</c>, <c>word</c> or <c>archives</c>.</param>
    /// <param name="message">What is wrong with the file.</param>
    /// <param name="innerException">The failure this one translates, if any.</param>
    /// <param name="code">The stable diagnostic code, when the format defines one.</param>
    /// <param name="offset">The zero-based byte offset of the problem, when the reader knows it.</param>
    /// <param name="item">The part, entry or member with the problem, when the reader knows it.</param>
    public OfficeInvalidFileException(string owner, string message, Exception? innerException = null, string? code = null,
        long? offset = null, string? item = null) : base(message, innerException) {
        ArgumentException.ThrowIfNullOrWhiteSpace(owner);
        Owner = owner;
        Code = code;
        Offset = offset;
        Item = item;
    }

    /// <summary>Gets the component that read the file. It uses the same names as <see cref="OfficeLimitExceededException.Owner"/>.</summary>
    public string Owner { get; }

    /// <summary>Gets the stable diagnostic code, or <see langword="null"/> when the format does not define one.</summary>
    public string? Code { get; }

    /// <summary>Gets the zero-based byte offset of the problem, or <see langword="null"/> when the reader does not know it.</summary>
    public long? Offset { get; }

    /// <summary>Gets the part, entry or member with the problem, or <see langword="null"/> when the reader does not know it.</summary>
    public string? Item { get; }
}
