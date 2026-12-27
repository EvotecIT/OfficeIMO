namespace OfficeIMO;

/// <summary>
/// Another program kept the destination open for longer than the save was allowed to wait. The destination still has its old content.
/// </summary>
public sealed class OfficeFileInUseException : IOException {
    private const int SharingViolation = unchecked((int)0x80070020);

    internal OfficeFileInUseException(string path, Exception innerException)
        : base($"'{path}' is open in another program, so it was not replaced. Close that program and save again.", innerException) {
        Path = path;
        HResult = SharingViolation;
    }

    /// <summary>The full path of the file that is in use.</summary>
    public string Path { get; }
}
