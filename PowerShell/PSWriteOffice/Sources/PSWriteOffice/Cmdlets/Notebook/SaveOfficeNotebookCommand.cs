using System.Management.Automation;
using OfficeIMO.Core.Internal;
using OfficeIMO.Jupyter;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Atomically saves a live notebook as .ipynb and leaves it open for further editing.</summary>
/// <example><summary>Save a new notebook or imported source to a new destination.</summary><code>
/// $notebook | Save-OfficeNotebook -Path ./updated.ipynb -NoClobber -PassThru
/// </code></example>
/// <example><summary>Preserve malformed source fields in a separate archive.</summary><code>
/// $notebook | Save-OfficeNotebook -Path ./archive.ipynb -NoClobber -PreserveMalformedSource
/// </code></example>
[Cmdlet(VerbsData.Save, "OfficeNotebook", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeNotebookCommand : AsyncPSCmdlet {
    /// <summary>Live notebook to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>.ipynb destination. Omission uses the path associated with a native notebook at creation or open time.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Accept loss reported when normalizing the source to Jupyter notebook format. Structure validation still applies. Repair invalid fields such as malformed root metadata before saving, or use -PreserveMalformedSource to keep them in an archival copy.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <summary>Keep malformed source fields. For a separate archival copy, supply a new -Path and use -NoClobber. External Jupyter tools may reject the output.</summary>
    [Parameter]
    public SwitchParameter PreserveMalformedSource { get; set; }

    /// <summary>Refuse to replace a destination that already exists.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Return the saved file.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
        string destination = OfficePath.ResolveOutput(SessionState,
            Path ?? Document.FilePath ?? throw new PSArgumentException("Supply -Path when the notebook has no associated destination."), directory: false);
        NotebookCmdletPaths.RequireJupyterDestination(destination);
        if (!ShouldProcess(destination, "Save Jupyter notebook")) return;
        try {
            OfficePath.ValidateDestination(destination, NoClobber.IsPresent);
            var options = new JupyterSaveOptions {
                LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail,
                FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace,
                PreserveMalformedSource = PreserveMalformedSource.IsPresent
            };
            await Document.SaveAsync(destination, options, CancelToken).ConfigureAwait(false);
            if (PassThru) WriteObject(new FileInfo(destination));
        } catch (Exception error) when (error is not (OperationCanceledException or PipelineStoppedException or ActionPreferenceStopException)) {
            WriteError(OfficeError.Create(error, "notebook-save-failed", destination));
        }
    }
}
