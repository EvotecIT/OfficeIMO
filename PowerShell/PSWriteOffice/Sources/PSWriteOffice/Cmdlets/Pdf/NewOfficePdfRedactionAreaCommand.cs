using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates a redaction area for Remove-OfficePdfContent and Get-OfficePdfRedactionPlan -Area.</summary>
/// <example><summary>Describe an area to redact.</summary><code>$area = New-OfficePdfRedactionArea -Page 1 -X 2cm -Y 3cm -Width 8cm -Height 2cm -Label 'Signature'
/// Remove-OfficePdfContent -Path .\Contracts\Signed.pdf -OutputPath .\Contracts\Signed-Redacted.pdf -Area $area</code></example>
/// <example>
///   <summary>Review areas from a layout file.</summary>
///   <code>$areas = Import-Csv -Path .\Redaction\Statement-Areas.csv | ForEach-Object {
///     New-OfficePdfRedactionArea -Page $_.Page -X $_.X -Y $_.Y -Width $_.Width -Height $_.Height -Label $_.Label
/// }
/// Get-OfficePdfRedactionPlan -Path .\Statements\Statement-2026-09.pdf -Area $areas
/// Remove-OfficePdfContent -Path .\Statements\Statement-2026-09.pdf -OutputPath .\Statements\Statement-2026-09-Redacted.pdf -Area $areas</code>
///   <para>Build the areas from a CSV of coordinates, review the plan, then apply it.</para>
/// </example>
[Cmdlet("New", "OfficePdfRedactionArea", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfRedactionArea))]
public sealed class NewOfficePdfRedactionAreaCommand : OfficeCmdlet {
    /// <summary>One-based page of the area.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true, Position = 0)]
    public int Page { get; set; }
    /// <summary>X coordinate of the area's left edge in native PDF page space. When the page box does not start at 0, add its left offset.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength X { get; set; }
    /// <summary>Y coordinate of the area's bottom edge in native PDF page space. When the page box does not start at 0, add its bottom offset.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength Y { get; set; }
    /// <summary>Area width.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength Width { get; set; }
    /// <summary>Area height.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength Height { get; set; }
    /// <summary>Label that identifies the area in redaction plans and results. It is not drawn on the page.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? Label { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => WriteObject(new PdfRedactionArea(Page, X.ToPoints(), Y.ToPoints(), Width.ToPoints(), Height.ToPoints(), Label));
}
