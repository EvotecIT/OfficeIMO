using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Returns saved notebook outputs in cell order without running any code.</summary>
/// <example><summary>Inspect the first output from the second cell.</summary><code>
/// $notebook | Get-OfficeJupyterCell -Index 2 | Get-OfficeJupyterOutput -Index 1
/// </code></example>
/// <example>
///   <summary>Read all outputs on code cells.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = Open-OfficeJupyter ./analysis.ipynb
/// try {
///     $notebook | Get-OfficeJupyterCell -Kind Code | Get-OfficeJupyterOutput
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Inspect results previously stored in the notebook.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeJupyterOutput")]
[OutputType(typeof(JupyterOutput))]
public sealed class GetOfficeJupyterOutputCommand : PSCmdlet {
    /// <summary>Cell containing the saved results.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterCell Cell { get; set; } = null!;

    /// <summary>Saved output position, starting at 1. Omit to enumerate the available outputs.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? Index { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Index is int index) {
            WriteObject(JupyterPosition.Get(Cell.Outputs, index, nameof(Index), "output"));
            return;
        }
        foreach (JupyterOutput output in Cell.Outputs) WriteObject(output);
    }
}
