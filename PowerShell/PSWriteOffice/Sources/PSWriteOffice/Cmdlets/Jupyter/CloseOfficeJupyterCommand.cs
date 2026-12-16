using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Closes a notebook and releases its source-backed values without writing a file.</summary>
/// <example><summary>Close a notebook after saving it.</summary><code>$notebook | Close-OfficeJupyter</code></example>
[Cmdlet(VerbsCommon.Close, "OfficeJupyter")]
[OutputType(typeof(void))]
public sealed class CloseOfficeJupyterCommand : PSCmdlet {
    /// <summary>Live notebook to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
