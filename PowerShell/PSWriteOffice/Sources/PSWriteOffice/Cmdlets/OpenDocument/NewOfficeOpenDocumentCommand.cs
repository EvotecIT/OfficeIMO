using System.Management.Automation;
using OfficeIMO.OpenDocument;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates an ODT, ODS, ODP or ODG model, returning it live or saving a completed content block.</summary>
/// <para>Kind is inferred from Path when omitted. Without a block no file is written. A block publishes only after success; an existing destination requires Force.</para>
/// <example><summary>Create a text report and save the completed block.</summary>
/// <code>New-OfficeOpenDocument -Path ./Report.odt {
///     Add-OfficeOpenDocumentHeading -Text 'Service report' -Level 1
///     Add-OfficeOpenDocumentParagraph -Text 'All services are available.'
/// }</code></example>
/// <example><summary>Create a live drawing and save it explicitly.</summary>
/// <code>$drawing = New-OfficeOpenDocument -Path ./Overview.odg
/// $page = $drawing.AddPage('Overview')
/// Save-OfficeOpenDocument -Document $drawing</code></example>
[Cmdlet(VerbsCommon.New, "OfficeOpenDocument", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(OdfDocument), typeof(FileInfo))]
public sealed class NewOfficeOpenDocumentCommand : OfficeNewLifecycleCmdlet<OdfDocument> {
    /// <summary>Document kind; required when no destination extension is supplied.</summary>
    [Parameter]
    public OdfDocumentKind? Kind { get; set; }

    /// <summary>Allow a completed content block to replace an existing destination.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        OdfDocumentKind? kind = Kind;
        if (Path != null) {
            string destination = ResolveOutputPath(Path);
            if (!kind.HasValue) {
                kind = System.IO.Path.GetExtension(destination).ToLowerInvariant() switch {
                    ".odt" => OdfDocumentKind.Text,
                    ".ods" => OdfDocumentKind.Spreadsheet,
                    ".odp" => OdfDocumentKind.Presentation,
                    ".odg" => OdfDocumentKind.Graphics,
                    _ => throw new PSArgumentException("Path must use .odt, .ods, .odp or .odg, or supply the matching Kind.", nameof(Path))
                };
            }
            OpenDocumentCommandUtilities.ValidateOpenDocumentExtension(destination, kind.Value, nameof(Path));
        }
        if (!kind.HasValue) {
            InvalidArgument(new PSArgumentException("Supply Kind or a Path with an OpenDocument extension.", nameof(Kind)), Kind);
            return;
        }
        RunDocument(Path, isNew: true, force: Force.IsPresent,
            path => CreateDocument(kind.Value, path),
            (document, path, allowLoss) => {
                return document.Save(path, new OdfSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail });
            });
    }

    private static OdfDocument CreateDocument(OdfDocumentKind kind, string? path) => kind switch {
        OdfDocumentKind.Spreadsheet => path == null ? OdsDocument.Create() : OdsDocument.Create(path),
        OdfDocumentKind.Presentation => path == null ? OdpDocument.Create() : OdpDocument.Create(path),
        OdfDocumentKind.Graphics => path == null ? OdgDocument.Create() : OdgDocument.Create(path),
        _ => path == null ? OdtDocument.Create() : OdtDocument.Create(path)
    };

    /// <inheritdoc />
    protected override void InvokeContent(OdfDocument document) {
        using (OpenDocumentDslContext.Enter(document)) Content!.InvokeReturnAsIs();
    }
}
