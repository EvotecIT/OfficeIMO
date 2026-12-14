using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Writes a qualified native database with strict loss protection.</summary>
/// <example>
///   <summary>Writes a qualified native database with strict loss protection.</summary>
///   <code>$database | Save-OfficeAccess -Path ./contacts.accdb</code>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeAccess", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo), typeof(AccessOperationReport))]
public sealed class SaveOfficeAccessCommand : OfficeSaveCmdlet {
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

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Assess && (PassThru || ReportVariable != null))
            throw new PSArgumentException("Assess returns the assessment without saving, so it can't be combined with PassThru or ReportVariable.");
        var options = new AccessSaveOptions {
            LossPolicy = AllowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail,
            FileConflict = Force.IsPresent ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail
        };
        string? destination = Path ?? Document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            if (Assess) WriteObject(Document.AssessSave(options));
            else InvalidArgument(new PSArgumentException("Supply Path when the database has no associated destination."), Document);
            return;
        }
        destination = ResolveOutputPath(destination!);
        if (Assess) WriteObject(Document.AssessSave(destination, options));
        else SaveDocument(destination, "Save native Access database", () => Document.Save(destination, options));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
