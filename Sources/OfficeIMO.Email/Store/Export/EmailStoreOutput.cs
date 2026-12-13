namespace OfficeIMO.Email.Store;

/// <summary>How an export lays out a destination directory and what it does after a failed item.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreOutput {
    /// <summary>Whether the source folder hierarchy is represented in destination directories. Defaults to true.</summary>
    public bool PreserveFolderHierarchy { get; set; } = true;

    /// <summary>Whether a tab-separated preservation manifest is written after the export. Defaults to true.</summary>
    public bool WriteManifest { get; set; } = true;

    /// <summary>Whether later items are attempted after one fails to read or write. Defaults to true.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public EmailStoreOutput Clone() => new EmailStoreOutput {
        PreserveFolderHierarchy = PreserveFolderHierarchy,
        WriteManifest = WriteManifest,
        ContinueOnError = ContinueOnError
    };
}
