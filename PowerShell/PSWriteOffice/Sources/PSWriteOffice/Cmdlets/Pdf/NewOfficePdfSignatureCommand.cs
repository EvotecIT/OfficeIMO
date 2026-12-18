using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Prepare external PDF signature using native byte-range and signature-placeholder operations.</summary>
/// <para>Confirmation precedes loading, native mutation and output creation. This command does not obtain certificates or private keys.</para>
/// <example>
///   <summary>Prepare a signature field</summary>
///   <code>New-OfficePdfSignature -Path .\Contracts\MSA-Contoso.pdf -OutputPath .\Contracts\MSA-Contoso-Prepared.pdf -FieldName 'Approval'</code>
///   <para>Writes a copy with an empty signature field and reserved space for an external signer.</para>
/// </example>
/// <example>
///   <summary>Hand the digest to an external signer</summary>
///   <code>$params = @{
///     Path       = '.\Contracts\MSA-Contoso.pdf'
///     OutputPath = '.\Contracts\MSA-Contoso-Prepared.pdf'
///     FieldName  = 'CfoApproval'
///     SubFilter  = 'CadesDetached'
///     Name       = 'Jordan Smith'
///     Reason     = 'Approved for signature'
///     Location   = 'Warsaw'
///     PassThru   = $true
/// }
/// $preparation = New-OfficePdfSignature @params
/// $preparation.ComputeSha256Digest()</code>
///   <para>Prepares a CAdES signature with signer details and returns the preparation whose byte range and digest go to the HSM or signing service.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficePdfSignature", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo), typeof(PdfExternalSignaturePreparation))]
public sealed partial class NewOfficePdfSignatureCommand : PSCmdlet, IDisposable {
    private readonly List<string> _inputs = new();
    private readonly CancellationTokenSource _stop = new();
    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName.StartsWith("LiteralPath", StringComparison.Ordinal);
        _inputs.AddRange(OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal));
    }
    /// <inheritdoc />
    protected override void EndProcessing() {
        var read = PdfCommandUtilities.CreateReadOptions(LoadOptions, Password, IgnorePermissionRestrictions.IsPresent);
        if (OfficeSwitch.Get(MyInvocation.BoundParameters, nameof(IgnorePermissionRestrictions)) is bool ignore)
            read = PdfCommandUtilities.WithPermissionPolicy(read, ignore ? PdfPermissionPolicy.IgnoreRestrictions : PdfPermissionPolicy.Enforce);
        foreach (var item in PdfFileCommandInputs.Resolve(this, null, _inputs.ToArray(), OutputPath, OutputDirectory, NoClobber.IsPresent)) {
            if (!ShouldProcess(item.Output, "Prepare external PDF signature")) continue;
            using var document = PdfDocument.Load(item.Input, read, _stop.Token);
            var options = new PdfExternalSignatureOptions { FieldName = FieldName!, Filter = Filter!, SubFilter = SubFilter,
                Name = Name, Reason = Reason, Location = Location, ContactInfo = ContactInfo, ReservedSignatureContentsBytes = ReservedSize };
            var preparation = document.Security.PrepareExternalSignature(options, _stop.Token);
            _stop.Token.ThrowIfCancellationRequested();
            PdfCommandUtilities.EnsureDirectory(item.Output);
            OfficeFile.Write(item.Output, stream => stream.Write(preparation.PreparedPdf, 0, preparation.PreparedPdf.Length), NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace);
            WriteObject(PassThru ? preparation : new FileInfo(item.Output));
        }
    }
    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
    /// <summary>Releases the command-owned cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
