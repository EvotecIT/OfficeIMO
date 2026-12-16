using System.Management.Automation;
using System.Security;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Saves a live presentation without closing it.</summary>
/// <para>Uses the supplied path or the document's associated destination and replaces an existing file unless NoClobber is set. Omitted Password preserves loaded encryption. SaveOptions accepts native options or a hashtable. PassThru returns the saved FileInfo.</para>
/// <example>
///   <summary>Save a live document to a new destination.</summary>
///   <code>$deck = New-OfficePowerPoint
/// Save-OfficePowerPoint -Document $deck -Path ./Review.pptx -PassThru
/// Close-OfficePowerPoint -Document $deck</code>
/// </example>
/// <example>
///   <summary>Fill a template and save it under a new name.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$deck = Open-OfficePowerPoint -Path .\Templates\Monthly-Ops.pptx
/// Update-OfficePowerPointText -Document $deck -Pattern '{{Month}}' -Replacement (Get-Date -Format 'MMMM yyyy') -SimpleMatch
/// Save-OfficePowerPoint -Document $deck -Path .\Reports\Ops-October.pptx -Show
/// Close-OfficePowerPoint -Document $deck</code>
///   <para>Opens a monthly template, replaces its placeholder token, saves the result as this month's deck and opens it.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficePowerPoint", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficePowerPointCommand : OfficeSaveCmdlet {
    /// <summary>Optional new destination; omission uses the associated path.</summary>
    [Parameter(ParameterSetName = "Document")]
    [ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Override the output password; omission preserves the document's loaded encryption.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>Native save options or a hashtable of their property names.</summary>
    [Parameter]
    [OfficeOptionsTransformation(typeof(PowerPointSaveOptions)), ValidateNotNull]
    public PowerPointSaveOptions? SaveOptions { get; set; }

    /// <summary>Explicitly accept reported native-save reductions; overrides SaveOptions when supplied.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <summary>Open the saved file in its registered default application.</summary>
    [Parameter]
    public SwitchParameter Show { get; set; }

    /// <summary>Live presentation to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Document"), ValidateNotNull]
    public PowerPointDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        PowerPointDocument document = Document;
        string? destination = Path ?? document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            InvalidArgument(new System.ArgumentException("Supply -Path when the document has no associated destination."), document, "destination-required");
            return;
        }
        destination = ResolveOutputPath(destination!);
        SaveDocument(destination, "Save PowerPoint presentation", () => document.Save(destination, PowerPointDocumentService.NativeSaveOptions(SaveOptions,
                MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss)) ? AllowLoss.IsPresent : null, Password,
                MyInvocation.BoundParameters.ContainsKey(nameof(Password)))),
            () => { if (Show) OfficeShow.Open(destination); });
    }
}
