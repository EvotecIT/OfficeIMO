using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Clears a code cell's saved outputs and optionally its execution count.</summary>
/// <para>Notebook metadata, including saved widget state, is preserved. Review the notebook source and metadata before sharing.</para>
/// <example><summary>Clear code-cell outputs and execution counts and save a copy.</summary><code>
/// $notebook | Get-OfficeJupyterCell -Kind Code | Clear-OfficeJupyterOutput -ExecutionCount
/// $notebook | Save-OfficeJupyter -Path ./notebook-without-outputs.ipynb
/// </code></example>
[Cmdlet(VerbsCommon.Clear, "OfficeJupyterOutput", SupportsShouldProcess = true)]
[OutputType(typeof(JupyterCell))]
public sealed class ClearOfficeJupyterOutputCommand : PSCmdlet {
    /// <summary>Code cell containing the saved outputs.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterCell Cell { get; set; } = null!;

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
