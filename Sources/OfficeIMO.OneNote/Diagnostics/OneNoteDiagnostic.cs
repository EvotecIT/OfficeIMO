namespace OfficeIMO.OneNote;

/// <summary>
/// A structured diagnostic emitted while reading or writing OneNote data.
/// </summary>
public sealed class OneNoteDiagnostic : IOfficeDiagnostic {
    internal OfficeDiagnostic ToOfficeDiagnostic() => new(Code, Severity, Message, SourcePath);

    /// <summary>Stable diagnostic identifier.</summary>
    public string Code { get; init; } = string.Empty;

    /// <summary>Diagnostic severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; init; }

    /// <summary>Human-readable diagnostic message.</summary>
    public string Message { get; init; } = string.Empty;

    /// <summary>Optional zero-based byte offset associated with the diagnostic.</summary>
    public long? Offset { get; init; }

    /// <summary>Optional source path associated with the diagnostic.</summary>
    public string? SourcePath { get; internal set; }

    internal global::OfficeIMO.OfficeConversionLossKind LossKind { get; set; }
}

/// <summary>
/// Thrown when a OneNote model cannot be written or exported, for example because it repeats a page or nests too deeply.
/// The model is invalid rather than the file, so this is an <see cref="InvalidOperationException"/>; a file that cannot be read
/// throws <see cref="OfficeInvalidFileException"/>.
/// </summary>
public sealed class OneNoteFormatException : InvalidOperationException {
    /// <summary>Creates a format exception.</summary>
    public OneNoteFormatException(string code, string message, long? offset = null, Exception? innerException = null)
        : base(message, innerException) {
        Code = string.IsNullOrWhiteSpace(code) ? "ONENOTE_FORMAT" : code;
        Offset = offset;
    }

    /// <summary>Stable error identifier.</summary>
    public string Code { get; }

    /// <summary>Optional zero-based byte offset where the failure was detected.</summary>
    public long? Offset { get; }
}
