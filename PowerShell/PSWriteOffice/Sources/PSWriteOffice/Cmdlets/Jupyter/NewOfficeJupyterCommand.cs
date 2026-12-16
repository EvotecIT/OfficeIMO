using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Jupyter;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Creates a live Jupyter notebook, or saves the notebook a content block builds. Cells are never run.</summary>
/// <para>Inside the block, Add-OfficeJupyterCell and the other cell commands use the new notebook without -Document.</para>
/// <example><summary>Write a notebook in one block.</summary><code>
/// New-OfficeJupyter -Path ./lab.ipynb {
///     JupyterCell -Kind Markdown -Source '# Lab notes'
///     JupyterCell -Kind Code -Language PowerShell -Source 'Get-Date'
/// }
/// </code></example>
/// <example><summary>Compose a live notebook and save it later.</summary><code>
/// $notebook = New-OfficeJupyter
/// $notebook | Add-OfficeJupyterCell -Kind Markdown -Source '# Lab notes'
/// $notebook | Save-OfficeJupyter -Path ./lab.ipynb
/// $notebook | Close-OfficeJupyter
/// </code></example>
[Cmdlet(VerbsCommon.New, "OfficeJupyter", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(JupyterDocument), typeof(FileInfo))]
public sealed class NewOfficeJupyterCommand : OfficeNewLifecycleCmdlet<JupyterDocument> {
    /// <summary>Replace an existing file. A failed block leaves it unchanged.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Path != null) {
            try { JupyterCmdletPaths.RequireJupyterDestination(Path); }
            catch (PSArgumentException error) { InvalidArgument(error, Path); return; }
        }
        RunDocument(Path, isNew: true, Force.IsPresent,
            path => path == null ? JupyterDocument.Create() : JupyterDocument.Create(path),
            (document, path, allowLoss) => document.Save(path, new JupyterSaveOptions {
                LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail
            }));
    }
}
