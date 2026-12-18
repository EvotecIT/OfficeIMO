using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a bulleted or numbered list built from PdfListItem children.</summary>
/// <example><summary>Add a list of actions.</summary><code>New-OfficePdf -Path .\Actions.pdf {
///     PdfList {
///         PdfListItem 'Confirm the service owner'
///         PdfListItem 'Publish the summary'
///         PdfListItem 'Schedule the review'
///     }
/// }</code></example>
/// <example>
///   <summary>List items from strings.</summary>
///   <code>New-OfficePdf -Path .\Reports\Patch-Window.pdf {
///     PdfHeading 'Patch window steps'
///     PdfList -Numbered -Items 'Drain node 1', 'Patch and reboot', 'Return node to the pool', 'Repeat for node 2'
/// }</code>
///   <para>-Items is the one-line form for plain items.</para>
/// </example>
[Cmdlet("Add", "OfficePdfList", DefaultParameterSetName = "Context")]
[OutputType(typeof(PdfDocument))]
[Alias("PdfList") ]
public sealed class AddOfficePdfListCommand : OfficeCmdlet {
    /// <summary>Block of list-item commands.</summary>
    [Parameter(ParameterSetName = "Context", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Document", Mandatory = true, Position = 0)]
    public ScriptBlock? Content { get; set; }
    /// <summary>Number the items instead of using bullets.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Items")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "DocumentItems")]
    public SwitchParameter Numbered { get; set; }
    /// <summary>First number of a numbered list; 1 by default.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Items")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "DocumentItems")]
    public int? StartNumber { get; set; }
    /// <summary>Horizontal alignment.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Items")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "DocumentItems")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>List items as plain text.</summary>
    [Parameter(ParameterSetName = "Items", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "DocumentItems", Mandatory = true, Position = 0)]
    public string[]? Items { get; set; }
    /// <summary>Live PDF document; omission uses the enclosing PDF content block.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    [Parameter(ParameterSetName = "DocumentItems", Mandatory = true, ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }
    /// <summary>Document set only; inside a block the document is returned by New-OfficePdf.</summary>
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "DocumentItems")]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var items = new List<PdfListItem>();
        if (Content != null) { using (OfficeDocumentContext.Push(items)) Content.InvokeReturnAsIs(); }
        else foreach (string item in Items!) items.Add(new PdfListItem(item));
        var document = PdfCommandUtilities.ComposeContent(this, Document, Document == null ? "Context" : "Document", "Document",
            content => { if (Numbered) content.NumberedList(items, Alignment ?? OfficeAlignment.Left, startNumber: StartNumber ?? 1); else content.List(items, Alignment ?? OfficeAlignment.Left); });
        if (PassThru && document != null) WriteObject(document);
    }
}
