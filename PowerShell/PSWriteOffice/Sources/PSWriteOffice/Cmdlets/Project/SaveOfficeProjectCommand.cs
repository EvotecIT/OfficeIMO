using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Saves a project through the qualified native codec with loss protection.</summary>
/// <example>
///   <summary>Saves a project through the qualified native codec with loss protection.</summary>
///   <code>$project | Save-OfficeProject -Path ./delivery.mpp</code>
/// </example>
/// <example>
///   <summary>Export a plan as MSPDI XML.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Office-Move.mpp
/// Save-OfficeProject -Document $project -Path .\Plans\Office-Move.xml -Format Xml -ReportVariable saveReport -AllowLoss
/// $saveReport
/// Close-OfficeProject -Document $project</code>
///   <para>Saves a copy that other planning tools can import and keeps the loss assessment for review.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeProject", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeProjectCommand : OfficeSaveCmdlet {
    /// <summary>Project to inspect or change.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Destination filename; its extension selects the format.</summary>
    [Parameter(Position = 0)]
    public string? Path { get; set; }

    /// <summary>Explicit generation or exchange format.</summary>
    [Parameter]
    public ProjectFileFormat Format { get; set; } = ProjectFileFormat.Automatic;

    /// <summary>Permit reported conversion loss. Unsupported codecs still fail. Overrides SaveOptions.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <summary>Native save options or a hashtable of their properties. Format, when given, overrides its Format.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ProjectSaveOptions)), ValidateNotNull]
    public ProjectSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string? destination = Path ?? Document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            InvalidArgument(new PSArgumentException("Supply Path when the project has no associated destination."), Document);
            return;
        }
        destination = ResolveOutputPath(destination!);
        ProjectSaveOptions options = SaveOptions?.Clone() ?? new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Fail };
        if (SaveOptions == null || MyInvocation.BoundParameters.ContainsKey(nameof(Format))) options.Format = Format;
        ApplySavePolicies(options, SaveOptions);
        SaveDocument(destination, "Save project", () => {
            try {
                return Document.Save(destination, options);
            } catch (Exception error) when (error is InvalidDataException or OfficeLimitExceededException) {
                // An inconsistent or oversized project is refused without a report, so the assessment shows what has to be corrected.
                StoreReport(Document.AssessSave(destination, options));
                throw;
            }
        });
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
