using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Opens PDF documents, or edits each one in a content block and saves it back when the block ends.</summary>
/// <para>Without a block the live documents are returned and nothing is written. With a block each input is saved in place, atomically; to keep
/// the original, copy it first or open it without a block and use Save-OfficePdf -Path. Opening preserves the existing theme and security settings.</para>
/// <example><summary>Edit a literal file in place.</summary>
/// <code>Get-Item -LiteralPath './Review[final].pdf' | Open-OfficePdf -PassThru {
///     Remove-OfficePdfPage -Page last
///     Set-OfficePdfDocumentProperty -Title 'Reviewed report'
/// }</code></example>
/// <example><summary>Open matching documents for inspection.</summary>
/// <code>$documents = Open-OfficePdf -Path './Reports/*.pdf'
/// try { $documents | ForEach-Object { $_.Read().Text } }
/// finally { $documents | Close-OfficePdf }</code></example>
/// <example><summary>Open a file from outside with the untrusted limits and save the edit elsewhere.</summary>
/// <code>$document = Open-OfficePdf -Path ./upload.pdf -Untrusted
/// $document = Set-OfficePdfDocumentProperty -Document $document -Title 'Checked upload' -PassThru
/// Save-OfficePdf -Document $document -Path ./checked.pdf
/// Close-OfficePdf -Document $document</code></example>
[Cmdlet(VerbsCommon.Open, "OfficePdf", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(PdfDocument), typeof(FileInfo))]
public sealed class OpenOfficePdfCommand : OfficeLifecycleCmdlet<PdfDocument> {
    /// <summary>An optional editing block; omission returns the live documents.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 0)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved file after a completed editing block.</summary>
    [Parameter]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Accept content the editing block's save reports as lost.</summary>
    [Parameter]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Open the saved file after a completed editing block.</summary>
    [Parameter]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>One or more PDF files, with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal PDF files; accepts FileInfo.FullName and provider PSPath from the pipeline.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Source password as a SecureString, credential, or warned plaintext value.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>After authentication, explicitly ignore owner-imposed usage restrictions.</summary>
    [Parameter]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }

    /// <summary>Load options or a hashtable of their properties: parsing, resource limits and authentication.</summary>
    [Parameter]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }

    /// <summary>Use the engine's untrusted limits, for files from outside. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Untrusted.IsPresent && LoadOptions != null) {
            InvalidArgument(new PSArgumentException("Use either -Untrusted or -LoadOptions."), LoadOptions);
            return;
        }
        bool literal = ParameterSetName == "LiteralPath";
        var options = PdfCommandUtilities.CreateReadOptions(Untrusted.IsPresent ? PdfLoadOptions.UntrustedDefaults : LoadOptions,
            Password, IgnorePermissionRestrictions.IsPresent);
        foreach (string path in literal ? LiteralPath : Path) {
            foreach (string input in OfficePath.ResolveInput(SessionState, path, literal)) {
                RunDocument(input, isNew: false, force: false,
                    source => PdfDocument.Load(source!, options),
                    (document, stage, allowLoss) => document.Save(stage,
                        new PdfSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
            }
        }
    }
}
