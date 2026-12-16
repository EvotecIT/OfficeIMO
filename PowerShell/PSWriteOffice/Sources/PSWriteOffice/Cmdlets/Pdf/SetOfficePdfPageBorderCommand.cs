using OfficeIMO;
using OfficeIMO.Drawing;
using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Sets or clears the generated PDF page border decoration.</summary>
/// <example>
///   <summary>Add a subtle page border.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Examples\Documents\PdfPageBorder.pdf {
///     Set-OfficePdfPageBorder -StrokeColor '#CBD5E1' -StrokeWidth 0.75 -Inset 24 -Opacity 0.8
///     Add-OfficePdfHeading -Text 'Bordered report'
/// }</code>
///   <para>Decorates generated pages with an OfficeIMO.Pdf page border.</para>
/// </example>
/// <example>
///   <summary>Design a certificate.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Certificates\Ada-Lovelace.pdf {
///     Set-OfficePdfPageSetup -PageSize A4 -Orientation Landscape
///     Set-OfficePdfPageBorder -StrokeColor Accent1 -StrokeWidth 2pt -Inset 1.2cm -StrokeDashStyle Dash
///     PdfSpacer 4cm
///     PdfHeading 'Certificate of completion' -Alignment Center
///     PdfParagraph 'Ada Lovelace completed Secure Operations Training on 24 October 2026.' -Alignment Center
/// }</code>
///   <para>Uses a dashed accent-colored border around a centered certificate.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePdfPageBorder", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(void))]
public sealed class SetOfficePdfPageBorderCommand : PSCmdlet
{
    private const string ParameterSetContext = "Border";

    /// <summary>Border color. Named colors and hexadecimal values are accepted.</summary>
    [Parameter(ParameterSetName = ParameterSetContext)]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? StrokeColor { get; set; }

    /// <summary>Border stroke width in PDF points.</summary>
    [Parameter(ParameterSetName = ParameterSetContext)]
    [OfficeLengthTransformation]
    public OfficeLength? StrokeWidth { get; set; }

    /// <summary>Distance from the page edge to the border path in PDF points.</summary>
    [Parameter(ParameterSetName = ParameterSetContext)]
    [OfficeLengthTransformation]
    public OfficeLength? Inset { get; set; }

    /// <summary>Border opacity from 0 through 1.</summary>
    [Parameter(ParameterSetName = ParameterSetContext)]
    public double? Opacity { get; set; }

    /// <summary>Border dash style.</summary>
    [Parameter(ParameterSetName = ParameterSetContext)]
    public OfficeStrokeDashStyle StrokeDashStyle { get; set; } = OfficeStrokeDashStyle.Solid;

    /// <summary>Clear the generated PDF page border decoration.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Clear")]
    public SwitchParameter Clear { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        PdfDslContext.Require(this).ConfigurePage( page =>
        {
            if (Clear.IsPresent) page.PageBorder(null);
            else page.PageBorder(StrokeColor, StrokeWidth, Inset, Opacity, StrokeDashStyle);
        });

    }
}
