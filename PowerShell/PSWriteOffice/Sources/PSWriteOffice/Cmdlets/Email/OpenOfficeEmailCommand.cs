using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Reads a native EML, EMLX, MSG, or TNEF artifact with bounded diagnostics.</summary>
/// <example>
///   <summary>Read a message without retaining attachment payloads.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailLoadOptions -NoAttachmentContent -MaxAttachmentBytes 25MB
/// Open-OfficeEmail -Path .\Message.msg -LoadOptions $options -AsResult</code>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeEmail", DefaultParameterSetName = "Path")]
[OutputType(typeof(EmailDocument), typeof(EmailLoadReport))]
public sealed class OpenOfficeEmailCommand : PSCmdlet
{
    /// <summary>Path to an EML, EMLX, MSG, TNEF, or winmail.dat file.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;


    /// <summary>Optional format detection, compound-file, MIME, attachment, and size limits.</summary>
    [Parameter]
    public EmailLoadOptions? LoadOptions { get; set; }

    /// <summary>Return the load report with diagnostics and consumed byte count instead of the message.</summary>
    [Parameter]
    public SwitchParameter AsResult { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath", allowDirectory: false)) ReadPath(path);
    }
    private void ReadPath(string inputPath) {
        EmailLoadOptions options = LoadOptions?.Clone() ?? new EmailLoadOptions();
        EmailLoadReport? report = null;
        options.OnReport = delivered => report = (EmailLoadReport)delivered;
        EmailDocument document = EmailDocument.Load(inputPath, options);
        WriteObject(AsResult.IsPresent ? report : document);
    }
}
