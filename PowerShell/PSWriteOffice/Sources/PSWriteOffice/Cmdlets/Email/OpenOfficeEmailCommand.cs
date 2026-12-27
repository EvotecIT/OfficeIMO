using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Reads an EML, EMLX, MSG, OFT or TNEF message, or edits it in a content block that saves it back.</summary>
/// <example>
///   <summary>Read a message without retaining attachment payloads and keep the read diagnostics.</summary>
///   <code>$message = Open-OfficeEmail -Path .\Message.msg -LoadOptions @{ IncludeAttachmentContent = $false; MaxAttachmentBytes = 25MB } -ReportVariable report
/// $report.Diagnostics</code>
/// </example>
/// <example>
///   <summary>Change a message and save it when the block completes.</summary>
///   <code>Open-OfficeEmail -Path .\Notice.eml { $_.Subject = 'Maintenance moved to Saturday' }</code>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeEmail", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(EmailDocument), typeof(FileInfo))]
public sealed class OpenOfficeEmailCommand : OfficeLifecycleCmdlet<EmailDocument>
{
    private readonly List<OfficeConversionReport?> _reports = new();

    /// <summary>Path to an EML, EMLX, MSG, OFT, TNEF, or winmail.dat file.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Block that edits the message, available as $_. The file is saved when the block completes; without a block the message is returned.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 0)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved FileInfo after the block completes.</summary>
    [Parameter]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Accept reductions reported when the block's changes are saved.</summary>
    [Parameter]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Format detection, compound-file, MIME, attachment and size limits, or a hashtable of their properties.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(EmailLoadOptions)), ValidateNotNull]
    public EmailLoadOptions? LoadOptions { get; set; }

    /// <summary>Name of a variable that receives the read report with its diagnostics, without the dollar sign. Several messages store an array in pipeline order.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ReportVariable { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath", allowDirectory: false))
            RunDocument(path, false, false, source => Load(source!),
                (document, destination, _) => {
                    var options = new EmailSaveOptions();
                    OfficeSwitch.ApplyLossPolicy(MyInvocation.BoundParameters, options);
                    return document.Save(destination, options);
                }, saveRefusesLoss: true);
    }

    private EmailDocument Load(string path) {
        EmailLoadOptions options = LoadOptions?.Clone() ?? new EmailLoadOptions();
        OfficeConversionReport? report = null;
        options.OnReport = delivered => report = delivered;
        EmailDocument document = EmailDocument.Load(path, options);
        this.WriteLoadWarnings(path, report);
        if (ReportVariable != null) {
            _reports.Add(report);
            SessionState.PSVariable.Set(ReportVariable, _reports.Count == 1 ? report : _reports.ToArray());
        }
        return document;
    }

    /// <inheritdoc />
    protected override void InvokeContent(EmailDocument document) =>
        Content!.InvokeWithContext(null, new List<PSVariable> { new PSVariable("_", document) });
}
