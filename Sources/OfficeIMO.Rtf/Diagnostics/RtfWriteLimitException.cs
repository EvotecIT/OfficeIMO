namespace OfficeIMO.Rtf;

/// <summary>
/// Thrown when serialized RTF would exceed <see cref="RtfSaveOptions.MaximumCharacters"/>.
/// </summary>
public sealed class RtfWriteLimitException : InvalidOperationException {
    /// <summary>Initializes a new output-limit exception.</summary>
    /// <param name="limit">The configured maximum number of RTF characters.</param>
    /// <param name="innerException">The exception that stopped serialization, if any.</param>
    public RtfWriteLimitException(int limit, Exception? innerException = null)
        : base("The serialized RTF exceeds its character limit.", innerException) {
        Limit = limit;
    }

    /// <summary>Configured maximum number of RTF characters.</summary>
    public int Limit { get; }
}
