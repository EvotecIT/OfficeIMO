using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds one list item, from -Text or from PdfText runs.</summary>
/// <example><summary>Build a checklist from list items.</summary><code>New-OfficePdf -Path .\Checklist.pdf {
///     PdfList {
///         PdfListItem 'Backups verified'
///         PdfListItem 'Monitoring silenced'
///     }
/// }</code></example>
/// <example>
///   <summary>List ticket owners with styled text.</summary>
///   <code>$tickets = @(
///     [pscustomobject]@{ Id = 'INC-1042'; Title = 'VPN drops every 30 minutes'; Priority = 'High' }
///     [pscustomobject]@{ Id = 'INC-1051'; Title = 'Shared mailbox not syncing'; Priority = 'Medium' }
/// )
/// New-OfficePdf -Path .\Reports\Open-Tickets.pdf {
///     PdfHeading 'Open tickets'
///     PdfList {
///         foreach ($ticket in $tickets) {
///             PdfListItem {
///                 PdfText "$($ticket.Id) " -Bold
///                 PdfText "$($ticket.Title) - "
///                 PdfText $ticket.Priority -Color Warning
///             }
///         }
///     }
/// }</code>
///   <para>Builds one item per open ticket from PdfText runs, with the ticket number in bold and the priority in a theme color.</para>
/// </example>
[Cmdlet("Add", "OfficePdfListItem", DefaultParameterSetName = "Text")]
[OutputType(typeof(void))]
[Alias("PdfListItem") ]
public sealed class AddOfficePdfListItemCommand : OfficeCmdlet {
    /// <summary>Item text.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true, Position = 0)]
    public string? Text { get; set; }
    /// <summary>Block of text-run commands that make up the item.</summary>
    [Parameter(ParameterSetName = "Content", Mandatory = true, Position = 0)]
    public ScriptBlock? Content { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var items = OfficeDocumentContext.Find<List<PdfListItem>>() ?? throw new PSInvalidOperationException("Use PdfListItem inside PdfList.");
        if (Content == null) items.Add(new PdfListItem(Text!));
        else {
            var runs = new List<PdfTextRun>();
            using (OfficeDocumentContext.Push(runs)) Content.InvokeReturnAsIs();
            items.Add(new PdfListItem(runs));
        }
    }
}
