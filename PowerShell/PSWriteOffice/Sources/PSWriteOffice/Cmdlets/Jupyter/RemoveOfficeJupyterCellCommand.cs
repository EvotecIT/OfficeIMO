using System.Management.Automation;
using OfficeIMO.Jupyter;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Removes a cell from a live notebook.</summary>
/// <example><summary>Preview removal of the first cell.</summary><code>
/// $notebook | Remove-OfficeJupyterCell -Index 1 -WhatIf
/// </code></example>
/// <example>
///   <summary>Save a reviewed copy.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = Open-OfficeJupyter ./analysis.ipynb
/// try {
///     $notebook | Remove-OfficeJupyterCell -Index 1 -Confirm:$false
///     $notebook | Save-OfficeJupyter ./reviewed.ipynb
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Remove an introductory cell and save the remaining cells in a new file.</para>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficeJupyterCell", SupportsShouldProcess = true)]
[OutputType(typeof(JupyterDocument))]
public sealed class RemoveOfficeJupyterCellCommand : OfficeCmdlet {
    /// <summary>Live notebook containing the cell; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.</summary>
    [Parameter(ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument? Document { get; set; }

    /// <summary>Position of the cell to remove, starting at 1.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateRange(1, int.MaxValue)]
    public int Index { get; set; }

    /// <summary>Return the updated document.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        JupyterDocument document = ResolveDocument(Document);
        JupyterCell cell = JupyterPosition.Get(document.Cells, Index, nameof(Index), "cell");
        if (!ShouldProcess(cell.Id, "Remove notebook cell")) return;
        document.RemoveCell(Index - 1);
        if (PassThru) WriteObject(document);
    }
}
