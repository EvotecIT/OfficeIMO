namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Result returned by Get-OfficeMarkdownTable.</summary>
public enum OfficeMarkdownTableOutput {
    /// <summary>One Markdown table block per table.</summary>
    Table,
    /// <summary>One PowerShell object per table row, named by the header row.</summary>
    Object
}
