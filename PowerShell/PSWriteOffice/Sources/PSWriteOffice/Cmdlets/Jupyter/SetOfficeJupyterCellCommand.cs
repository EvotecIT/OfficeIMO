using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Updates cell text or a saved code-cell execution count without running code.</summary>
/// <para>Supply -Source, -ExecutionCount, or both. Use -ExecutionCount $null to clear the saved count.</para>
/// <example><summary>Replace the second cell's source and clear its execution count.</summary><code>
/// $notebook | Get-OfficeJupyterCell -Index 2 | Set-OfficeJupyterCell -Source 'Get-Date' -ExecutionCount $null
/// </code><para>The second cell must be a code cell.</para></example>
/// <example>
///   <summary>Record a saved execution count.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = New-OfficeJupyter ./lab.ipynb
/// try {
///     $cell = $notebook | Add-OfficeJupyterCell Code 'Get-Date' -Language PowerShell -PassThru
///     $cell | Set-OfficeJupyterCell -ExecutionCount 1
///     $notebook | Save-OfficeJupyter
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Set the count on a new PowerShell cell before saving.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeJupyterCell")]
[OutputType(typeof(JupyterCell))]
public sealed class SetOfficeJupyterCellCommand : PSCmdlet {
    /// <summary>Cell to edit. Keep its notebook open until the edit is complete.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterCell Cell { get; set; } = null!;

    /// <summary>Replacement cell text.</summary>
    [Parameter, AllowEmptyString, ValidateNotNull]
    public string? Source { get; set; }

    /// <summary>Saved execution count for a code cell. Supply $null to clear it.</summary>
    [Parameter, AllowNull]
    public int? ExecutionCount { get; set; }

    /// <summary>Return the updated cell.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool sourceBound = MyInvocation.BoundParameters.ContainsKey(nameof(Source));
        bool countBound = MyInvocation.BoundParameters.ContainsKey(nameof(ExecutionCount));
        if (!sourceBound && !countBound)
            throw new PSArgumentException("Specify -Source or -ExecutionCount.");
        if (countBound) Cell.ExecutionCount = ExecutionCount;
        if (sourceBound) Cell.Source = Source!;
        if (PassThru) WriteObject(Cell);
    }
}
