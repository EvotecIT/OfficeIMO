using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Streams notebook cells in document order, optionally by position or cell kind.</summary>
/// <example><summary>Select saved outputs from all code cells.</summary><code>
/// $notebook | Get-OfficeNotebookCell -Kind Code | Get-OfficeNotebookOutput
/// </code></example>
[Cmdlet(VerbsCommon.Get, "OfficeNotebookCell")]
[OutputType(typeof(JupyterCell))]
public sealed class GetOfficeNotebookCellCommand : PSCmdlet {
    /// <summary>Live notebook containing the cells.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>Cell position, starting at 1. Omit to enumerate the notebook.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? Index { get; set; }

    /// <summary>Optional cell-kind filter.</summary>
    [Parameter]
    public JupyterCellKind? Kind { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Index is int index) {
            JupyterCell cell = NotebookPosition.Get(Document.Cells, index, nameof(Index), "cell");
            if (Kind == null || cell.Kind == Kind) WriteObject(cell);
            return;
        }

        foreach (JupyterCell cell in Document.Cells) {
            if (Kind == null || cell.Kind == Kind) WriteObject(cell);
        }
    }
}
