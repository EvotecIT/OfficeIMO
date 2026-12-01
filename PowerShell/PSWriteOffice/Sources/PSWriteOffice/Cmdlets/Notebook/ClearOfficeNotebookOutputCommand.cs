using System.Management.Automation;
using OfficeIMO.Notebook;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Clears a code cell's saved outputs and optionally its execution count.</summary>
/// <para>Notebook metadata, including saved widget state, is preserved. Review the notebook source and metadata before sharing.</para>
/// <example><summary>Clear code-cell outputs and execution counts and save a copy.</summary><code>
/// $notebook | Get-OfficeNotebookCell -Kind Code | Clear-OfficeNotebookOutput -ExecutionCount
/// $notebook | Save-OfficeNotebook -Path ./notebook-without-outputs.ipynb
/// </code></example>
[Cmdlet(VerbsCommon.Clear, "OfficeNotebookOutput", SupportsShouldProcess = true)]
[OutputType(typeof(NotebookCell))]
public sealed class ClearOfficeNotebookOutputCommand : PSCmdlet {
    /// <summary>Code cell containing the saved outputs.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public NotebookCell Cell { get; set; } = null!;

    /// <summary>Also clear the code cell's saved execution count.</summary>
    [Parameter]
    public SwitchParameter ExecutionCount { get; set; }

    /// <summary>Return the updated cell.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!ShouldProcess(Cell.Id, "Clear saved notebook outputs")) return;
        Cell.ClearOutputs();
        if (ExecutionCount) Cell.ExecutionCount = null;
        if (PassThru) WriteObject(Cell);
    }
}
