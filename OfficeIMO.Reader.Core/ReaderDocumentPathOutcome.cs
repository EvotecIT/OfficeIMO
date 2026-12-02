namespace OfficeIMO.Reader;

/// <summary>A document candidate or a skipped entry observed while discovering a folder.</summary>
public readonly struct ReaderDocumentPathOutcome {
    /// <summary>The entry is available to read.</summary>
    public const string Ready = "ready";
    /// <summary>The Reader has no selected handler for the entry name.</summary>
    public const string UnsupportedFormat = "unsupported-format";
    /// <summary>The entry does not fit the remaining folder byte budget.</summary>
    public const string ByteLimit = "byte-limit";
    /// <summary>The entry length could not be measured within the folder byte budget.</summary>
    public const string Unmeasured = "unmeasured";
    /// <summary>Further selection stopped at the configured file limit.</summary>
    public const string FileLimit = "file-limit";
    /// <summary>Further traversal stopped at the configured entry limit.</summary>
    public const string TraversalLimit = "traversal-limit";
    /// <summary>The folder traversal policy skipped a reparse point.</summary>
    public const string ReparsePoint = "reparse-point";
    /// <summary>The entry could not be enumerated or inspected.</summary>
    public const string IoError = "io-error";

    internal ReaderDocumentPathOutcome(string path, string status, long? length = null, string? message = null) {
        Path = path;
        Status = status;
        Length = length;
        Message = message;
    }

    /// <summary>The observed path, or the folder path if selection or traversal stopped.</summary>
    public string Path { get; }

    /// <summary>A stable discovery status such as <see cref="Ready"/> or <see cref="UnsupportedFormat"/>.</summary>
    public string Status { get; }

    /// <summary>Source length in bytes when observed.</summary>
    public long? Length { get; }

    /// <summary>Optional detail about an unsuccessful discovery.</summary>
    public string? Message { get; }
}
