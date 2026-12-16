using System.Management.Automation;
using OfficeIMO.ChartForgeX;
using PSWriteOffice.Services.Visuals;

namespace PSWriteOffice.Cmdlets.Visuals;

/// <summary>Converts a ChartForgeX visual artifact into a reusable OfficeIMO representation.</summary>
/// <example>
///   <summary>Prepare one chart for multiple Office outputs.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$officeVisual = $artifact | ConvertTo-OfficeVisual -Width 420 -SvgPolicy RasterizeWhenNeeded</code>
///   <para>Creates one fidelity report and placement payload that can be reused in Word, Excel, PowerPoint, and PDF.</para>
/// </example>
/// <example>
///   <summary>Reuse one visual in Word and PowerPoint.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$logo = Get-Item -Path .\Brand\Logo.svg | ConvertTo-OfficeVisual -Width 4cm -AltText 'Northwind logo'
/// New-OfficeWord -Path .\Reports\Brand-Update.docx {
///     WordImage -InputObject $logo
///     WordHeading 'Brand update'
///     WordParagraph 'The refreshed logo is used in every template from 1 November.'
/// }
/// New-OfficePowerPoint -Path .\Decks\Brand-Update.pptx {
///     PowerPointSlide -Title 'Our new logo' {
///         PowerPointImage -InputObject $logo
///     }
/// }</code>
///   <para>Converts the logo once and places the same visual in a Word brief and on a slide.</para>
/// </example>
[Cmdlet(VerbsData.ConvertTo, "OfficeVisual", DefaultParameterSetName = "Visual")]
[OutputType(typeof(OfficeVisualConversionResult))]
public sealed class ConvertToOfficeVisualCommand : OfficeVisualCommandBase
{
    /// <summary>Accessible description for the visual or placed image.</summary>
    [Parameter]
    public string? AltText { get; set; }

    /// <inheritdoc />
    protected override string? VisualAlternativeText => AltText;

    /// <inheritdoc />
    protected override string AlternativeTextParameterName => nameof(AltText);

    /// <summary>ChartForgeX VisualArtifact, OfficeVisualSource, prepared conversion, or portable SVG file path.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true)]
    public object InputObject { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => WriteObject(ResolveVisual(InputObject));
}
