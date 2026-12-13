using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Writes a qualified native database with strict loss protection.</summary>
/// <example>
///   <summary>Writes a qualified native database with strict loss protection.</summary>
///   <code>$database | Save-OfficeAccess -Path ./contacts.accdb</code>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeAccess", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(AccessDocument), typeof(OfficeConversionReport), typeof(AccessOperationReport))]
public sealed class SaveOfficeAccessCommand : PSCmdlet {
    /// <summary>Live database document.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public AccessDocument Document { get; set; } = null!;

    /// <summary>Destination filename.</summary>
    [Parameter(Position = 0)]
    public string? Path { get; set; }

    /// <summary>Replace an existing destination through the canonical atomic writer.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Explicitly accept reported native-save loss.</summary>
    [Parameter] public SwitchParameter AllowLoss { get; set; }

    /// <summary>Return the preflight assessment and leave the destination untouched.</summary>
    [Parameter]
    public SwitchParameter Assess { get; set; }

    /// <summary>Return the completed save report, including any permitted loss.</summary>
    [Parameter]
    public SwitchParameter AsReport { get; set; }

    /// <summary>Return the open source document.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var path = Path == null ? null : OfficeFileCommandUtilities.ResolvePath(this, Path);
        if ((Assess && (AsReport || PassThru)) || (AsReport && PassThru))
            throw new PSArgumentException("Choose only one of Assess, AsReport and PassThru.");
        var options = new AccessSaveOptions {
            LossPolicy = AllowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail,
            FileConflict = Force.IsPresent ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail
        };
        if (Assess) {
            WriteObject(path == null ? Document.AssessSave(options) : Document.AssessSave(path, options));
            return;
        }
        if (!ShouldProcess(path ?? "Associated Access destination", "Save native Access database")) return;
        var report = path == null ? Document.Save(options) : Document.Save(path, options);
        if (AsReport) WriteObject(report);
        else if (report.HasLoss) {
            foreach (var diagnostic in report.Diagnostics.Where(d => d.LossKind != OfficeConversionLossKind.None))
                WriteWarning(diagnostic.Message);
        }
        if (PassThru.IsPresent) WriteObject(Document);
    }
}
