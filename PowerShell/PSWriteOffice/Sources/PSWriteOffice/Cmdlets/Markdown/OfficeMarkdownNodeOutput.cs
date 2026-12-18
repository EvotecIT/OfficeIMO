namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Result returned by Get-OfficeMarkdownNode.</summary>
public enum OfficeMarkdownNodeOutput {
    /// <summary>A PowerShell record per node, with its depth, path, type and text.</summary>
    Record,
    /// <summary>The OfficeIMO.Markdown node itself.</summary>
    Node
}
