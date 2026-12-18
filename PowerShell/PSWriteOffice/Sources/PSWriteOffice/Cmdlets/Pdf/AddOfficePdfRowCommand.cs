using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a row of side-by-side PdfColumn blocks.</summary>
/// <example><summary>Lay out content in two columns.</summary><code>New-OfficePdf -Path .\TwoColumns.pdf {
///     PdfRow {
///         PdfColumn { PdfParagraph 'Left column' }
///         PdfColumn { PdfParagraph 'Right column' }
///     }
/// }</code></example>
/// <example>
///   <summary>Show a KPI strip.</summary>
///   <code>$services = @(
///     [pscustomobject]@{ Service = 'Identity'; Owner = 'Platform'; Availability = 99.98; Incidents = 0; Status = 'Healthy' }
///     [pscustomobject]@{ Service = 'Mail'; Owner = 'Messaging'; Availability = 99.71; Incidents = 2; Status = 'Watch' }
///     [pscustomobject]@{ Service = 'File shares'; Owner = 'Infrastructure'; Availability = 99.95; Incidents = 1; Status = 'Healthy' }
///     [pscustomobject]@{ Service = 'VPN'; Owner = 'Network'; Availability = 98.90; Incidents = 4; Status = 'At risk' }
/// )
/// New-OfficePdf -Path .\Reports\Ops-Dashboard.pdf {
///     PdfHeading 'Operations dashboard'
///     PdfRow -Gap 12pt -ColumnSeparatorColor TextMuted -KeepWithNext {
///         PdfColumn {
///             PdfHeading '99.6%' -Level 2
///             PdfParagraph 'Average availability'
///         }
///         PdfColumn {
///             PdfHeading '7' -Level 2
///             PdfParagraph 'Incidents'
///         }
///         PdfColumn {
///             PdfHeading '1' -Level 2 -Color Danger
///             PdfParagraph 'Service at risk'
///         }
///     }
///     PdfTable -InputObject $services
/// }</code>
///   <para>Builds three KPI columns separated by thin lines and keeps the row with the table that follows.</para>
/// </example>
[Cmdlet("Add", "OfficePdfRow", DefaultParameterSetName = "Context")]
[OutputType(typeof(PdfDocument))]
[Alias("PdfRow") ]
public sealed class AddOfficePdfRowCommand : OfficeCmdlet {
    /// <summary>Block of Add-OfficePdfColumn commands.</summary>
    [Parameter(ParameterSetName = "Context", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Document", Mandatory = true, Position = 0)]
    public ScriptBlock? Content { get; set; }
    /// <summary>Space between columns.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeLengthTransformation]
    public OfficeLength? Gap { get; set; }
    /// <summary>Space before the row.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeLengthTransformation]
    public OfficeLength? SpacingBefore { get; set; }
    /// <summary>Space after the row.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeLengthTransformation]
    public OfficeLength? SpacingAfter { get; set; }
    /// <summary>Keep the row on one page.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter KeepTogether { get; set; }
    /// <summary>Keep the row on the same page as the content after it.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter KeepWithNext { get; set; }
    /// <summary>Color of the rule drawn between columns.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? ColumnSeparatorColor { get; set; }
    /// <summary>Width of the rule drawn between columns; 0.5pt by default.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeLengthTransformation]
    public OfficeLength? ColumnSeparatorWidth { get; set; }
    /// <summary>Live PDF document; omission uses the enclosing PDF content block.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }
    /// <summary>Document set only; inside a block the document is returned by New-OfficePdf.</summary>
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var columns = new List<PdfColumnContent>();
        using (OfficeDocumentContext.Push(columns)) Content!.InvokeReturnAsIs();
        var document = PdfCommandUtilities.ComposeContent(this, Document, Document == null ? "Context" : "Document", "Document", content => content.Row(row => {
            if (Gap.HasValue) row.Gap(Gap.Value);
            row.Style(new PdfRowStyle {
                SpacingBefore = SpacingBefore ?? OfficeLength.Zero,
                SpacingAfter = SpacingAfter ?? OfficeLength.Zero,
                KeepTogether = KeepTogether,
                KeepWithNext = KeepWithNext,
                ColumnSeparatorColor = ColumnSeparatorColor,
                ColumnSeparatorWidth = ColumnSeparatorWidth ?? OfficeLength.Points(0.5)
            });
            foreach (var column in columns) row.Column(column.Width, column.Apply);
        }));
        if (PassThru && document != null) WriteObject(document);
    }
}
