using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Removes native annotations selected by identity, page and subtype.</summary>
/// <para>Native confirmation runs before loading or editing a file. Live inputs stay caller-owned; a replacement document is adopted by the enclosing content block or returned for explicit assignment. PassThru returns native edit reports.</para>
/// <example>
///   <summary>Remove review comments</summary>
///   <code>Remove-OfficePdfAnnotation -Path .\Reviewed.pdf -OutputPath .\Clean.pdf -Subtype Text</code>
///   <para>Writes a copy without sticky-note (Text) annotations.</para>
/// </example>
/// <example>
///   <summary>Clean a page and report what changed</summary>
///   <code>$result = Remove-OfficePdfAnnotation -Path .\Contracts\MSA-Contoso.pdf -OutputPath .\Contracts\MSA-Contoso-Clean.pdf -Page 1 -PassThru
/// $result.AffectedAnnotationCount</code>
///   <para>Removes all annotations from the cover page of a contract and returns the edit result for the change log.</para>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficePdfAnnotation", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo), typeof(PdfDocument), typeof(PdfAnnotationEditResult))]
public sealed partial class RemoveOfficePdfAnnotationCommand : PSCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<string> _inputs = new();

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName.StartsWith("Document", StringComparison.Ordinal)) {
            var source = Document ?? OfficeDocumentContext.Find<PdfDocument>() ?? throw new PSArgumentException("Provide Document or use an Open-/New-OfficePdf content block.");
            if (!ShouldProcess("PDF document", "Remove PDF annotations")) return;
            var reports = Edit(source);
            if (PassThru) {
                foreach (var report in reports) WriteObject(report);
            }
            return;
        }
        bool literal = ParameterSetName.StartsWith("LiteralPath", StringComparison.Ordinal);
        _inputs.AddRange(OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal));
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_inputs.Count == 0) return;
        var read = PdfCommandUtilities.CreateReadOptions(LoadOptions, Password, IgnorePermissionRestrictions.IsPresent);
        if (OfficeSwitch.Get(MyInvocation.BoundParameters, nameof(IgnorePermissionRestrictions)) is bool ignore)
            read = PdfCommandUtilities.WithPermissionPolicy(read, ignore ? PdfPermissionPolicy.IgnoreRestrictions : PdfPermissionPolicy.Enforce);
        foreach (var item in PdfFileCommandInputs.Resolve(this, null, _inputs.ToArray(), OutputPath, OutputDirectory, NoClobber.IsPresent)) {
            if (!ShouldProcess(item.Output, "Remove PDF annotations")) continue;
            using var source = PdfDocument.Load(item.Input, read, _stop.Token);
            var reports = Edit(source);
            source.Save(item.Output, new PdfSaveOptions { FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace }, _stop.Token);
            if (PassThru) { foreach (var report in reports) WriteObject(report); }
            else WriteObject(new FileInfo(item.Output));
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
    private IReadOnlyList<PdfAnnotationEditResult> Edit(PdfDocument source) {
        var options = new PdfAnnotationRemovalOptions { ObjectNumber = ObjectNumber, PageNumber = Page,
            Subtype = Subtype, RemoveMatchingPopups = !KeepPopups.IsPresent };
        return new[] { source.Annotations.Remove(options, _stop.Token) };
    }
    /// <summary>Releases the command-owned cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
