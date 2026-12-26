using System.Management.Automation;
using System.Security.Cryptography.X509Certificates;
using System.Threading;
using OfficeIMO.Provenance;
using OfficeIMO.Security;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Security;

/// <summary>Writes a copy of a file with a Content Credential (C2PA) signed with your certificate.</summary>
/// <para>Signs JPEG, PNG, GIF, WebP, TIFF, SVG, HEIC, AVIF, MP4 and MOV files, and packages such as DOCX, XLSX, PPTX, ODT and EPUB, without another program or a network connection. The input is never changed.</para>
/// <para>ParentPath names the file this one was made from. Its credential is checked and kept in the new one. For a file that was not made from another one, DigitalSourceKind says how its content came about.</para>
/// <para>The credential states only the actions you name. No timestamp is added, so the credential stops being valid when the certificate expires. To add one, sign with <c>officeimo provenance sign --timestamp-server</c> from the OfficeIMO.Tool command line.</para>
/// <example>
///   <summary>Sign a resized picture and keep the credential of the original.</summary>
///   <code>$certificate = Get-PfxCertificate -FilePath .\signer.pfx
/// Add-OfficeDocumentProvenance -Path .\cover-small.jpg -OutputPath .\Published\cover.jpg -ParentPath .\cover.jpg -Action Resized -Certificate $certificate</code>
/// </example>
/// <example>
///   <summary>Sign a new photo.</summary>
///   <code>$certificate = Get-PfxCertificate -FilePath .\signer.pfx
/// Add-OfficeDocumentProvenance -Path .\photo.jpg -OutputPath .\Published\photo.jpg -DigitalSourceKind DigitalCapture -Certificate $certificate</code>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeDocumentProvenance", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(OfficeProvenanceSigningResult))]
public sealed class AddOfficeDocumentProvenanceCommand : OfficeCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>File to sign; a wildcard must match one file.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact path of the file to sign.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>The signed copy. It must keep the input's extension.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    [ValidateNotNullOrEmpty]
    public string OutputPath { get; set; } = string.Empty;

    /// <summary>Certificate to sign with, including access to its private key. Add the certificates between it and its root after it.</summary>
    [Parameter(Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public X509Certificate2[] Certificate { get; set; } = Array.Empty<X509Certificate2>();

    /// <summary>File this one was made from. Name the input itself to add to its own credential.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public string? ParentPath { get; set; }

    /// <summary>How the content of a new file came about. Required without ParentPath.</summary>
    [Parameter]
    public OfficeProvenanceDigitalSourceKind DigitalSourceKind { get; set; }

    /// <summary>What was done, in order. Created or Opened is added in front.</summary>
    [Parameter]
    public OfficeProvenanceActionKind[] Action { get; set; } = Array.Empty<OfficeProvenanceActionKind>();

    /// <summary>Refuse to replace an existing output file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <inheritdoc />
    protected override void EndProcessing() {
        if ((ParentPath == null) == (DigitalSourceKind == OfficeProvenanceDigitalSourceKind.Unknown)) {
            InvalidArgument(new PSArgumentException("Supply either ParentPath, for a file made from another one, or DigitalSourceKind, for a new one."), ParentPath);
        }
        bool literal = ParameterSetName == "LiteralPath";
        IReadOnlyList<string> inputs = OfficePath.ResolveInputs(this, new[] { literal ? LiteralPath : Path }, literal);
        if (inputs.Count > 1) InvalidArgument(new PSArgumentException("Path must match one file."), Path);
        IReadOnlyList<string> parents = ParentPath == null ? Array.Empty<string>() : OfficePath.ResolveInputs(this, new[] { ParentPath }, literal: true);
        if (inputs.Count == 0 || ParentPath != null && parents.Count == 0) return;
        string output = ResolveOutputPath(OutputPath);
        try { OfficePath.ValidateDestination(output, refuseExisting: NoClobber); }
        catch (Exception error) when (error is ArgumentException or IOException) {
            ItemError(error, "provenance-output-rejected", output);
            return;
        }
        if (!ShouldProcess(output, "Write a copy of '" + inputs[0] + "' signed with '" + Certificate[0].Subject + "'")) return;
        try {
            var actions = new List<OfficeProvenanceAction> {
                ParentPath == null ? new OfficeProvenanceAction(OfficeProvenanceActionKind.Created, DigitalSourceKind)
                    : new OfficeProvenanceAction(OfficeProvenanceActionKind.Opened)
            };
            actions.AddRange(Action.Select(static kind => new OfficeProvenanceAction(kind)));
            var claim = new OfficeProvenanceClaim("PSWriteOffice/" + typeof(AddOfficeDocumentProvenanceCommand).Assembly.GetName().Version?.ToString(3), actions);
            OfficeProvenanceSigningResult result = new OfficeC2paSigner(Certificate[0], Certificate.Skip(1)).Sign(
                new OfficeProvenanceSigningRequest(inputs[0], output, claim, parents.FirstOrDefault()),
                new OfficeProvenanceSigningOptions { FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace }, _stop.Token);
            if (result.Succeeded) WriteObject(result);
            else ItemError(new InvalidOperationException(string.Join(" ", result.Findings)), "provenance-signing-failed", inputs[0]);
        } catch (Exception error) when (error is not (ActionPreferenceStopException or PipelineStoppedException)) {
            ItemError(error, "provenance-signing-failed", inputs[0]);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Releases the cancellation source of this command.</summary>
    public void Dispose() => _stop.Dispose();
}
