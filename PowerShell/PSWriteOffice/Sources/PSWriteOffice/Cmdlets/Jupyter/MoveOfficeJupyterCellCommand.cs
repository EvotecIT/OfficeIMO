using System.Management.Automation;
using OfficeIMO.Jupyter;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Moves a cell within a live notebook while keeping its identity and saved content.</summary>
/// <example><summary>Move the third cell to the beginning.</summary><code>
/// $notebook | Move-OfficeJupyterCell -Index 3 -DestinationIndex 1
/// </code></example>
/// <example>
///   <summary>Save a reordered notebook.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = Open-OfficeJupyter ./analysis.ipynb
/// try {
///     $notebook | Move-OfficeJupyterCell -Index 2 -DestinationIndex 1
///     $notebook | Save-OfficeJupyter ./reordered.ipynb
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Save the new order to a separate file.</para>
/// </example>
[Cmdlet(VerbsCommon.Move, "OfficeJupyterCell")]
[OutputType(typeof(JupyterDocument))]
public sealed class MoveOfficeJupyterCellCommand : OfficeCmdlet {
    /// <summary>Live notebook containing the cell; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.</summary>
    [Parameter(ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument? Document { get; set; }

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
        JupyterDocument document = ResolveDocument(Document);
        JupyterPosition.Get(document.Cells, Index, nameof(Index), "cell");
        JupyterPosition.Get(document.Cells, DestinationIndex, nameof(DestinationIndex), "cell");
        document.MoveCell(Index - 1, DestinationIndex - 1);
        if (PassThru) WriteObject(document);
    }
}
