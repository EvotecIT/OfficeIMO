namespace OfficeIMO.Email;

/// <summary>Bounds attachment export without following linked attachment paths. Embedded messages are exported as EML.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailAttachmentExtractionOptions {
    private IReadOnlyList<int>? _selectedAttachmentIndexes;

    /// <summary>Maximum operation-wide attachment visits, including skipped entries and embedded-message serialization.</summary>
    public int MaxAttachments { get; set; } = 1000;
    /// <summary>Maximum decoded or serialized bytes for one exported attachment.</summary>
    public long MaxAttachmentBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum bytes consumed across attachments, including failed attempts.</summary>
    public long MaxTotalBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum embedded-message nesting depth, up to 32; direct attachments have depth zero.</summary>
    public int MaxDepth { get; set; } = 4;
    /// <summary>Whether to visit attachments inside embedded messages as well as exporting their EML.</summary>
    public bool RecurseEmbeddedMessages { get; set; }
    /// <summary>Whether to export inline resources.</summary>
    public bool IncludeInline { get; set; } = true;
    /// <summary>Whether to export attachments marked hidden.</summary>
    public bool IncludeHidden { get; set; }
    /// <summary>Optional top-level zero-based indexes. Null selects all; an empty collection selects none. Duplicates are ignored.</summary>
    public IReadOnlyList<int>? SelectedAttachmentIndexes {
        get => _selectedAttachmentIndexes;
        set {
            int[]? selected = value?.Distinct().ToArray();
            if (selected != null && selected.Any(static index => index < 0)) throw new ArgumentOutOfRangeException(nameof(value));
            _selectedAttachmentIndexes = selected == null ? null : Array.AsReadOnly(selected);
        }
    }
    /// <summary>
    /// Whether files keep the names the message gives them, such as <c>report.pdf</c>, instead of names that start with an index
    /// and a hash. Characters that Windows, macOS or Linux does not allow become an underscore, and a name that is already taken
    /// gets a number, as in <c>report (2).pdf</c>. Names that differ only in case or in how an accented letter is encoded count as
    /// the same name on every system, so the folder can be copied to Windows or macOS.
    /// </summary>
    public bool UseOriginalNames { get; set; }
    /// <summary>Optional portable prefix for saving several messages into one directory.</summary>
    public string? FileNamePrefix { get; set; }

    internal EmailAttachmentExtractionOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachments);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachmentBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxDepth);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(MaxDepth, 32);
        return this;
    }
}

/// <summary>Outcome for one logical attachment path in the source model.</summary>
public sealed class EmailAttachmentExtractionEntry {
    internal EmailAttachmentExtractionEntry(string sourcePath, string? originalName, string? outputPath,
        long bytesWritten, string? sha256, IReadOnlyList<EmailDiagnostic> diagnostics) {
        SourcePath = sourcePath; OriginalName = originalName; OutputPath = outputPath;
        BytesWritten = bytesWritten; Sha256 = sha256; Diagnostics = diagnostics;
    }
    /// <summary>Stable zero-based attachment indexes, separated by slashes for embedded items.</summary>
    public string SourcePath { get; }
    /// <summary>Untrusted filename declared by the source.</summary>
    public string? OriginalName { get; }
    /// <summary>Committed destination, or null when skipped or failed.</summary>
    public string? OutputPath { get; }
    /// <summary>Bytes in the committed file.</summary>
    public long BytesWritten { get; }
    /// <summary>SHA-256 of the committed decoded attachment or generated embedded EML.</summary>
    public string? Sha256 { get; }
    /// <summary>Skipped content, write failures, or embedded serialization diagnostics.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
}

/// <summary>Hash and provenance manifest returned by attachment extraction.</summary>
public sealed class EmailAttachmentExtractionResult {
    internal EmailAttachmentExtractionResult(IReadOnlyList<EmailAttachmentExtractionEntry> entries, long bytesRead,
        bool truncated, IReadOnlyList<EmailDiagnostic> diagnostics) {
        Entries = entries; BytesRead = bytesRead; Truncated = truncated; Diagnostics = diagnostics;
    }
    /// <summary>Ordered outcomes, including failures and skipped attachments.</summary>
    public IReadOnlyList<EmailAttachmentExtractionEntry> Entries { get; }
    /// <summary>Bytes consumed or generated during this operation, including rejected payloads.</summary>
    public long BytesRead { get; }
    /// <summary>Whether a count, nesting, or aggregate resource limit stopped traversal.</summary>
    public bool Truncated { get; }
    /// <summary>Operation-level bounds and traversal diagnostics.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
}
