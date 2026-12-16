using System.Management.Automation;
using OfficeIMO.Jupyter;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Streams notebook cells in document order, optionally by position or cell kind.</summary>
/// <example><summary>Select saved outputs from all code cells.</summary><code>
/// $notebook | Get-OfficeJupyterCell -Kind Code | Get-OfficeJupyterOutput
/// </code></example>
/// <example>
///   <summary>Inspect saved outputs on code cells.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = Open-OfficeJupyter ./analysis.ipynb
/// try {
///     $notebook | Get-OfficeJupyterCell -Kind Code | Get-OfficeJupyterOutput
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Read results in notebook order while the document is open.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeJupyterCell")]
[OutputType(typeof(JupyterCell))]
public sealed class GetOfficeJupyterCellCommand : OfficeCmdlet {
    /// <summary>Live notebook containing the cells; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.</summary>
    [Parameter(ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument? Document { get; set; }

    /// <summary>Cell position, starting at 1. Omit to enumerate the notebook.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? Index { get; set; }

    /// <summary>Optional cell-kind filter.</summary>
    [Parameter]
    public JupyterCellKind? Kind { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        JupyterDocument document = ResolveDocument(Document);
        if (Index is int index) {
            JupyterCell cell = JupyterPosition.Get(document.Cells, index, nameof(Index), "cell");
            if (Kind == null || cell.Kind == Kind) WriteObject(cell);
            return;
        }

        foreach (JupyterCell cell in document.Cells) {
            if (Kind == null || cell.Kind == Kind) WriteObject(cell);
        }
    }
}
