using System.Management.Automation;
using OfficeIMO.Confluence;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Confluence;

/// <summary>Downloads a Confluence page attachment to a file.</summary>
/// <example>
/// <summary>Download an attachment.</summary>
/// <prefix>PS&gt; </prefix>
/// <code>Export-OfficeConfluenceAttachment -Session $session -PageId 12345 -AttachmentId att678 -OutputPath .\Downloads\Runbook.pdf</code>
/// <para>Streams the attachment to the file, replacing an earlier download only once the new one is complete.</para>
/// </example>
/// <example>
///   <summary>Keep an earlier download.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Export-OfficeConfluenceAttachment -Session $session -PageId 12345 -AttachmentId att678 -OutputPath ./Plan.pdf -NoClobber -PassThru</code>
///   <para>Returns the downloaded file and refuses to overwrite an existing plan.</para>
/// </example>
[Cmdlet(VerbsData.Export, "OfficeConfluenceAttachment", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficeConfluenceAttachmentCommand : AsyncPSCmdlet
{
    /// <summary>Configured Confluence session.</summary>
    [Parameter(Mandatory = true)]
    public ConfluenceSession Session { get; set; } = null!;

    /// <summary>Page identifier.</summary>
    [Parameter(Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public string PageId { get; set; } = string.Empty;

    /// <summary>Attachment identifier to download.</summary>
    [Parameter(Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public string AttachmentId { get; set; } = string.Empty;

    /// <summary>Destination file. An existing file is replaced unless <see cref="NoClobber"/> is set.</summary>
    [Parameter(Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public string OutputPath { get; set; } = string.Empty;

    /// <summary>Fail instead of replacing an existing destination file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Return the written file.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync()
    {
        string path = OfficeFileCommandUtilities.ResolvePath(this, OutputPath);
        if (!ShouldProcess(path, "Download Confluence attachment")) return;
        using var client = Session.CreateClient();
        string written = await OfficeFile.WriteAsync(path,
            (stream, cancellationToken) => client.DownloadAttachmentAsync(PageId, AttachmentId, stream, cancellationToken),
            NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace, CancelToken).ConfigureAwait(false);
        if (PassThru.IsPresent) WriteObject(new FileInfo(written));
    }
}
