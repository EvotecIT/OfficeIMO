using System.Management.Automation;
using OfficeIMO.Jupyter;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Attaches saved output or supplied console text to a code cell.</summary>
/// <example><summary>Record console text captured by the caller.</summary><code>
/// $cell | Add-OfficeJupyterOutput -Stream stdout -Text 'Lab result'
/// </code></example>
/// <example>
///   <summary>Save an explicit error stream.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$notebook = New-OfficeJupyter ./lab.ipynb
/// try {
///     $cell = $notebook | Add-OfficeJupyterCell Code 'Get-Date' -Language PowerShell -PassThru
///     $cell | Add-OfficeJupyterOutput -Stream stderr -Text 'No input records'
///     $notebook | Save-OfficeJupyter
/// } finally {
///     $notebook | Close-OfficeJupyter
/// }</code>
///   <para>Save stderr separately from the code source.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeJupyterOutput", DefaultParameterSetName = "Stream")]
[OutputType(typeof(JupyterCell))]
public sealed class AddOfficeJupyterOutputCommand : PSCmdlet {
    /// <summary>Code cell to extend.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterCell Cell { get; set; } = null!;

    /// <summary>Existing saved output to copy to the cell.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Saved"), ValidateNotNull]
    public JupyterOutput Output { get; set; } = null!;

    /// <summary>Console stream associated with the supplied text.</summary>
    [Parameter(ParameterSetName = "Stream"), ValidateSet("stdout", "stderr")]
    public string Stream { get; set; } = "stdout";

    /// <summary>Saved text for the stream output.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Stream"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;

    /// <summary>Return the updated cell.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var output = ParameterSetName == "Saved" ? Output : JupyterOutput.CreateStream(Stream.ToLowerInvariant(), Text);
        Cell.AddOutput(output);
        if (PassThru) WriteObject(Cell);
    }
}
