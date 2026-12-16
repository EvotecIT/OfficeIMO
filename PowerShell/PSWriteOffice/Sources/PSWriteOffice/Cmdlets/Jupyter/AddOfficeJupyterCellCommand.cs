using System.Management.Automation;
using OfficeIMO.Jupyter;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Appends a Markdown, code, or raw cell to a live notebook.</summary>
/// <example><summary>Append a PowerShell cell and return it for further editing.</summary><code>
/// $cell = $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'Get-Date' -PassThru
/// </code></example>
/// <example>
///   <summary>Add a PowerShell code cell.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = New-OfficeJupyter ./lab.ipynb
/// try {
///     $notebook | Add-OfficeJupyterCell Code 'Get-Date' -Language PowerShell
///     $notebook | Save-OfficeJupyter
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Record source in a new notebook and save it.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeJupyterCell")]
[Alias("JupyterCell")]
[OutputType(typeof(JupyterCell))]
public sealed class AddOfficeJupyterCellCommand : OfficeCmdlet {
    /// <summary>Live notebook to extend; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.</summary>
    [Parameter(ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument? Document { get; set; }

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
        JupyterDocument document = ResolveDocument(Document);
        if (Language != null && Kind != JupyterCellKind.Code)
            throw new PSArgumentException("Language applies only to code cells.", nameof(Language));
        JupyterCell cell = Kind switch {
            JupyterCellKind.Markdown => document.AddMarkdownCell(Source),
            JupyterCellKind.Code => Language == null ? document.AddCodeCell(Source) : document.AddCodeCell(Source, Language),
            JupyterCellKind.Raw => document.AddRawCell(Source),
            _ => throw new PSArgumentException("Choose Markdown, Code, or Raw.", nameof(Kind))
        };
        if (PassThru) WriteObject(cell);
    }
}
