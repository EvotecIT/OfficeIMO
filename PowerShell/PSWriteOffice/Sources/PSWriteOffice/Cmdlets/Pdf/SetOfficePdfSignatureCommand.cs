using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Complete external PDF signature using native byte-range and signature-placeholder operations.</summary>
/// <para>Confirmation precedes loading, native mutation and output creation. This command does not obtain certificates or private keys.</para>
/// <example>
///   <summary>Insert the signature bytes</summary>
///   <code>Set-OfficePdfSignature -Path .\Contracts\MSA-Contoso-Prepared.pdf -SignaturePath .\Contracts\MSA-Contoso.p7s -OutputPath .\Contracts\MSA-Contoso-Signed.pdf</code>
///   <para>Writes the CMS signature returned by the signer into the prepared placeholder.</para>
/// </example>
/// <example>
///   <summary>Sign and verify in one step</summary>
///   <code>$report = Set-OfficePdfSignature -Path .\Contracts\MSA-Contoso-Prepared.pdf -SignaturePath .\Contracts\MSA-Contoso.p7s -OutputPath .\Contracts\MSA-Contoso-Signed.pdf -PassThru
/// $report.Signatures
/// $report.Findings</code>
///   <para>Injects the signature and checks the returned validation report before the contract is sent.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePdfSignature", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo), typeof(PdfSignatureValidationReport))]
public sealed partial class SetOfficePdfSignatureCommand : PSCmdlet, IDisposable {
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
            if (!ShouldProcess(item.Output, "Complete external PDF signature")) continue;
            using var document = PdfDocument.Load(item.Input, read, _stop.Token);
            byte[] signature = File.ReadAllBytes(OfficePath.ResolveOutput(SessionState, SignaturePath!, false));
            document.Security.CompleteExternalSignature(signature);
            document.Save(item.Output, new PdfSaveOptions { FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace }, _stop.Token);
            WriteObject(PassThru ? document.Security.ValidateSignatures() : new FileInfo(item.Output));
        }
    }
    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
    /// <summary>Releases the command-owned cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
