namespace OfficeIMO.Core.Internal;

/// <summary>Tells a file that could be read but not opened apart from a file that could not be read.</summary>
internal static class OfficeInputFailure {
    /// <summary>
    /// Whether the content of the input is the problem. The exceptions derive from <see cref="IOException"/>, but these are
    /// not I/O failures, so commands and workflows report them as unsupported input.
    /// </summary>
    public static bool Is(Exception? exception) => exception is OfficePasswordException or OfficeInvalidFileException;
}
