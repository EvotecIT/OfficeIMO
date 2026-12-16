using PSWriteOffice.Services;
using System.Management.Automation;
using System.Security;
using OfficeIMO.OpenDocument;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Loads a native ODT, ODS, ODP, or ODG document.</summary>
/// <example>
///   <summary>Open an OpenDocument file</summary>
///   <code>$doc = Open-OfficeOpenDocument -Path .\Report.odt</code>
///   <para>Returns the text, spreadsheet, presentation or drawing document.</para>
/// </example>
/// <example>
///   <summary>Append action items to the minutes</summary>
///   <code>Open-OfficeOpenDocument -Path .\Minutes.odt {
///     OpenDocumentHeading 'Action items' -Level 2
///     OpenDocumentParagraph 'Anna: renew the support contract by 15 November.'
///     OpenDocumentParagraph 'Tomasz: schedule the failover test.'
/// }</code>
///   <para>Adds a section to an existing .odt file and saves it when the block ends.</para>
/// </example>
/// <example>
///   <summary>Open an encrypted file from an untrusted source</summary>
///   <code>$password = Read-Host -Prompt 'Spreadsheet password' -AsSecureString
/// $doc = Open-OfficeOpenDocument -Path .\Uploads\Budget.ods -Password $password -LoadOptions @{ MaxInputBytes = 50MB }</code>
///   <para>Prompts for the password and caps the package size before reading.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeOpenDocument", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(OdfDocument), typeof(OdtDocument), typeof(OdsDocument), typeof(OdpDocument), typeof(OdgDocument))]
public sealed class OpenOfficeOpenDocumentCommand : OfficeLifecycleCmdlet<OdfDocument>
{
    /// <summary>An optional authoring block; omission returns the live document.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 1)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Emit the FileInfo after a completed authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Open the saved document after a completed authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Path to an ODT, ODS, ODP, or ODG file.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;
    /// <summary>Exact source path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;


    /// <summary>Password used to decrypt an encrypted OpenDocument package.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>Load options, or a hashtable of their properties: package, entry, XML and key-derivation limits. -Password overrides the options' password.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(OdfLoadOptions)), ValidateNotNull]
    public OdfLoadOptions? LoadOptions { get; set; }

    /// <summary>Accept content the editing block's save reports as lost.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath"))
            RunDocument(path, false, false, source => OdfDocument.Load(source!, BuildOptions()),
                (document, destination, allowLoss) => {
                    return document.Save(destination, new OdfSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail });
                });
    }
    /// <inheritdoc />
    protected override void InvokeContent(OdfDocument document) {
        using (PSWriteOffice.Services.OpenDocument.OpenDocumentDslContext.Enter(document)) Content!.InvokeReturnAsIs();
    }

    private OdfLoadOptions BuildOptions() {
        OdfLoadOptions options = LoadOptions == null ? new OdfLoadOptions() : PSWriteOffice.Services.Pdf.PdfCommandUtilities.CopyOptions(LoadOptions);
        if (Password != null) options.Password = Password.ToPlainText();
        return options;
    }
}
