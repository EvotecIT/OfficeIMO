using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Removes a cell from a live notebook.</summary>
/// <example><summary>Preview removal of the first cell.</summary><code>
/// $notebook | Remove-OfficeNotebookCell -Index 1 -WhatIf
/// </code></example>
[Cmdlet(VerbsCommon.Remove, "OfficeNotebookCell", SupportsShouldProcess = true)]
[OutputType(typeof(JupyterDocument))]
public sealed class RemoveOfficeNotebookCellCommand : PSCmdlet {
    /// <summary>Live notebook containing the cell.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>Position of the cell to remove, starting at 1.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateRange(1, int.MaxValue)]
    public int Index { get; set; }

    /// <summary>Return the updated document.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        JupyterCell cell = NotebookPosition.Get(Document.Cells, Index, nameof(Index), "cell");
        if (!ShouldProcess(cell.Id, "Remove notebook cell")) return;
        Document.RemoveCell(Index - 1);
        if (PassThru) WriteObject(Document);
    }
}
