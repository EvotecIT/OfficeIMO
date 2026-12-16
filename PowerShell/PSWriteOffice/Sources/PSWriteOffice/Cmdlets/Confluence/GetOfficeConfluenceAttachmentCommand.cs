using System.Management.Automation;
using OfficeIMO.Confluence;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Confluence;

/// <summary>Lists Confluence page attachments.</summary>
/// <example>
/// <summary>List all attachments for a page.</summary>
/// <prefix>PS&gt; </prefix>
/// <code>Get-OfficeConfluenceAttachment -Session $session -PageId 12345</code>
/// <para>Follows attachment cursors and streams attachment metadata.</para>
/// </example>
/// <example>
///   <summary>Download the latest report.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$attachment = Get-OfficeConfluenceAttachment -Session $session -PageId 12345 | Where-Object FileName -eq 'Capacity.xlsx'
/// Export-OfficeConfluenceAttachment -Session $session -PageId 12345 -AttachmentId $attachment.Id -OutputPath .\Downloads\Capacity.xlsx</code>
///   <para>Finds the workbook attached to the page and saves it locally, replacing an older download.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeConfluenceAttachment")]
[OutputType(typeof(ConfluenceAttachment), typeof(ConfluenceAttachmentBatch))]
public sealed class GetOfficeConfluenceAttachmentCommand : AsyncPSCmdlet
{
    /// <summary>Configured Confluence session.</summary>
    [Parameter(Mandatory = true)]
    public ConfluenceSession Session { get; set; } = null!;

    /// <summary>Page identifier.</summary>
    [Parameter(Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public string PageId { get; set; } = string.Empty;

    /// <summary>Optional cursor at which to resume attachment listing.</summary>
    [Parameter]
    public string? Cursor { get; set; }

    /// <summary>Maximum attachments requested per listing batch.</summary>
    [Parameter]
    [ValidateRange(1, 250)]
    public int Limit { get; set; } = 50;

    /// <summary>Return attachment batches rather than individual metadata objects.</summary>
    [Parameter]
    public SwitchParameter AsBatch { get; set; }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync()
    {
        using var client = Session.CreateClient();
        var cursor = Cursor;
        var observed = new HashSet<string>(StringComparer.Ordinal);
        if (cursor != null)
        {
            observed.Add(cursor);
        }

        do
        {
            var requestedCursor = cursor;
            var batch = await client.GetAttachmentsAsync(PageId, requestedCursor, Limit, CancelToken).ConfigureAwait(false);
            if (AsBatch.IsPresent)
            {
                WriteObject(batch);
            }
            else
            {
                foreach (var attachment in batch.Attachments)
                {
                    WriteObject(attachment);
                }
            }

            cursor = batch.NextCursor;
            if (cursor != null &&
                (string.Equals(cursor, requestedCursor, StringComparison.Ordinal) || !observed.Add(cursor)))
            {
                throw new InvalidOperationException("Confluence returned a repeated attachment cursor and cannot make progress.");
            }
        }
        while (cursor != null);
    }
}
