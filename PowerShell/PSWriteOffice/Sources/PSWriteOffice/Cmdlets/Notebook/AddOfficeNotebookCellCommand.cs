using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Appends a Markdown, code, or raw cell to a live notebook.</summary>
/// <example><summary>Append a PowerShell cell and return it for further editing.</summary><code>
/// $cell = $notebook | Add-OfficeNotebookCell -Kind Code -Language PowerShell -Source 'Get-Date' -PassThru
/// </code></example>
[Cmdlet(VerbsCommon.Add, "OfficeNotebookCell")]
[OutputType(typeof(JupyterCell))]
public sealed class AddOfficeNotebookCellCommand : PSCmdlet {
    /// <summary>Live notebook to extend.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>Kind of cell to append. The cmdlet accepts only Markdown, Code, and Raw. Unknown identifies unsupported kinds read from a notebook.</summary>
    /// <enumValues><value>Markdown</value><value>Code</value><value>Raw</value></enumValues>
    [Parameter(Mandatory = true, Position = 0)]
    public JupyterCellKind Kind { get; set; }

    /// <summary>Cell text, which may be empty.</summary>
    [Parameter(Mandatory = true, Position = 1), AllowEmptyString]
    public string Source { get; set; } = string.Empty;

    /// <summary>Explicit language for a code cell.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? Language { get; set; }

    /// <summary>Return the appended cell.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Language != null && Kind != JupyterCellKind.Code)
            throw new PSArgumentException("Language applies only to code cells.", nameof(Language));
        JupyterCell cell = Kind switch {
            JupyterCellKind.Markdown => Document.AddMarkdownCell(Source),
            JupyterCellKind.Code => Language == null ? Document.AddCodeCell(Source) : Document.AddCodeCell(Source, Language),
            JupyterCellKind.Raw => Document.AddRawCell(Source),
            _ => throw new PSArgumentException("Choose Markdown, Code, or Raw.", nameof(Kind))
        };
        if (PassThru) WriteObject(cell);
    }
}
