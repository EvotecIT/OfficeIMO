using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Moves a cell within a live notebook while keeping its identity and saved content.</summary>
/// <example><summary>Move the third cell to the beginning.</summary><code>
/// $notebook | Move-OfficeNotebookCell -Index 3 -DestinationIndex 1
/// </code></example>
[Cmdlet(VerbsCommon.Move, "OfficeNotebookCell")]
[OutputType(typeof(JupyterDocument))]
public sealed class MoveOfficeNotebookCellCommand : PSCmdlet {
    /// <summary>Live notebook containing the cell.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>Current cell position, starting at 1.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateRange(1, int.MaxValue)]
    public int Index { get; set; }

    /// <summary>Final cell position, starting at 1.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateRange(1, int.MaxValue)]
    public int DestinationIndex { get; set; }

    /// <summary>Return the updated document.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        NotebookPosition.Get(Document.Cells, Index, nameof(Index), "cell");
        NotebookPosition.Get(Document.Cells, DestinationIndex, nameof(DestinationIndex), "cell");
        Document.MoveCell(Index - 1, DestinationIndex - 1);
        if (PassThru) WriteObject(Document);
    }
}
