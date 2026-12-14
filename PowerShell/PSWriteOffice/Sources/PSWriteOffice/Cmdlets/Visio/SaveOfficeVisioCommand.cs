using System.Management.Automation;
using OfficeIMO.Visio;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Visio;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Saves an OfficeIMO.Visio document.</summary>
/// <example>
///   <summary>Save a loaded diagram under a new path.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$diagram = Open-OfficeVisio -Path .\ServiceMap.vsdx
/// $diagram | Save-OfficeVisio -Path .\ServiceMap-copy.vsdx -PassThru</code>
///   <para>Saves an existing OfficeIMO.Visio document to another .vsdx file.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeVisio", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeVisioCommand : OfficeSaveCmdlet {
    /// <summary>Visio document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Document")]
    public VisioDocument Document { get; set; } = null!;

    /// <summary>Optional save-as path.</summary>
    [Parameter(Position = 1)]
    [Alias("FilePath")]
    public string? Path { get; set; }

    /// <summary>Open the document after saving.</summary>
    [Parameter]
    public SwitchParameter Show { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string? destination = Path ?? Document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            InvalidArgument(new PSArgumentException("Supply Path when the document has no associated destination."), Document);
            return;
        }
        destination = ResolveOutputPath(destination!);
        SaveDocument(destination, "Save Visio document",
            () => Document.Save(destination, new VisioSaveOptions { LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }),
            () => { if (Show) OfficeShow.Open(destination); });
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}