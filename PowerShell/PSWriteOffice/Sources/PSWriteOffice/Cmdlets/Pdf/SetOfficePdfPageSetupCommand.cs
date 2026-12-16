using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Sets physical dimensions, orientation and margins in the enclosing PDF composition.</summary>
/// <example>
///   <summary>Use A4 with wider margins.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\A4.pdf {
///     Set-OfficePdfPageSetup -PageSize A4 -Margin 2.5cm
///     PdfParagraph 'A4 page with 2.5 cm margins.'
/// }</code>
///   <para>Sets the page size and an even margin for every page.</para>
/// </example>
/// <example>
///   <summary>Print a wide table in landscape.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$servers = Import-Csv -Path .\Data\Servers.csv
/// New-OfficePdf -Path .\Reports\Server-Inventory.pdf {
///     Set-OfficePdfPageSetup -PageSize Letter -Orientation Landscape -Margin 0.5in -MarginLeft 1in
///     PdfHeading 'Server inventory'
///     PdfTable -InputObject $servers
/// }</code>
///   <para>Switches to US Letter landscape with a narrow binding margin so a wide inventory table fits.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePdfPageSetup", DefaultParameterSetName = "Context")]
[OutputType(typeof(void))]
public sealed class SetOfficePdfPageSetupCommand : PSCmdlet {
    /// <summary>Named paper size or physical page dimensions.</summary>
    [Parameter(ParameterSetName = "Context"), OfficePageSizeTransformation(typeof(OfficePageSize))]
    [ArgumentCompleter(typeof(OfficePdfPageSizeArgumentCompleter))]
    public OfficePageSize? PageSize { get; set; }
    /// <summary>Custom page width.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }
    /// <summary>Custom page height.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }
    /// <summary>Page orientation.</summary>
    [Parameter]
    public OfficePageOrientation Orientation { get; set; }
    /// <summary>Uniform margin.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Margin { get; set; }
    /// <summary>Left margin.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? MarginLeft { get; set; }
    /// <summary>Top margin.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? MarginTop { get; set; }
    /// <summary>Right margin.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? MarginRight { get; set; }
    /// <summary>Bottom margin.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? MarginBottom { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var orientationBound = MyInvocation.BoundParameters.ContainsKey(nameof(Orientation));
        PdfDslContext.Require(this).ConfigurePage(page => {
            if (PageSize.HasValue) page.Size(PageSize.Value.Width, PageSize.Value.Height);
            if (Width.HasValue || Height.HasValue)
                page.Size(Width ?? page.PageSetup.Size.Width, Height ?? page.PageSetup.Size.Height);
            if (orientationBound) page.Orientation(Orientation);
            if (Margin.HasValue) page.Margin(Margin.Value);
            if (MarginLeft.HasValue) page.PageSetup.Margins.Left = MarginLeft.Value;
            if (MarginTop.HasValue) page.PageSetup.Margins.Top = MarginTop.Value;
            if (MarginRight.HasValue) page.PageSetup.Margins.Right = MarginRight.Value;
            if (MarginBottom.HasValue) page.PageSetup.Margins.Bottom = MarginBottom.Value;
        });
    }
}
