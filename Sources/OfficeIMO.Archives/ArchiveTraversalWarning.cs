namespace OfficeIMO.Archives;

/// <summary>Why a member was skipped or traversal stopped.</summary>
public sealed class ArchiveTraversalWarning {
    internal ArchiveTraversalWarning(string entryPath, string message, string? code = null) {
        EntryPath = entryPath; Message = message; Code = code;
    }

    /// <summary>Stable diagnostic identifier when the member carries an inventory diagnostic; otherwise null.</summary>
    public string? Code { get; }

    /// <summary>Normalized path of the member concerned, or empty when the warning is about the whole traversal.</summary>
    public string EntryPath { get; }

    /// <summary>The reason, as readable text.</summary>
    public string Message { get; }
}
