using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Visio;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Adds a page to a Visio document and optionally executes nested DSL content.</summary>
/// <example>
///   <summary>Add a second diagram page.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\Workbook.vsdx {
///     VisioPage -Name 'Architecture' -Width 11in -Height 8.5in {
///         VisioShape -Key api -Text 'API' -Left 2in -Top 1in
///     }
/// }</code>
///   <para>Adds a named page and executes the nested shape DSL inside that page scope.</para>
/// </example>
/// <example>
///   <summary>Draw one page per site.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$devices = Import-OfficeCsv -Path .\Data\Network-Devices.csv
/// New-OfficeVisio -Path .\Diagrams\Sites.vsdx -PageName 'Index' {
///     VisioTextBox 'One page per site' -Left 1.25in -Top 0.5in -Width 6in
///     foreach ($site in $devices | Group-Object Site) {
///         VisioPage $site.Name -Width 11in -Height 8.5in {
///             $left = 0.5
///             foreach ($device in $site.Group) {
///                 VisioShape -Key $device.Name -Text "$($device.Name)`n$($device.Role)" -Left "$($left)in" -Top 4in
///                 $left += 2.5
///             }
///         }
///     }
/// }</code>
///   <para>Reads the site list and draws each site's devices on its own page.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeVisioPage", DefaultParameterSetName = "Document")]
[OutputType(typeof(VisioPage))]
[Alias("VisioPage") ]
public sealed class AddOfficeVisioPageCommand : PSWriteOffice.Cmdlets.OfficeMutationCmdlet {
    /// <summary>Target Visio document. Optional inside <c>New-OfficeVisio</c>.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public VisioDocument? Document { get; set; }

    /// <summary>Page name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Name { get; set; } = string.Empty;

    /// <summary>Page width.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength Width { get; set; } = OfficeLength.Millimeters(210);

    /// <summary>Page height.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength Height { get; set; } = OfficeLength.Millimeters(297);

    /// <summary>Measurement unit displayed by Visio, independent of geometry input units.</summary>
    [Parameter]
    public VisioMeasurementUnit DisplayUnit { get; set; } = VisioMeasurementUnit.Inches;

    /// <summary>Nested DSL content executed within this page scope.</summary>
    [Parameter(Position = 1)]
    public ScriptBlock? Content { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var context = VisioDslContext.Current;
        var document = Document ?? (context ?? VisioDslContext.Require(this)).Document;
        var page = document.AddPage(Name, Width, Height);
        page.DefaultUnit = DisplayUnit;
        page.ScaleMeasurementUnit = DisplayUnit;

        if (Content != null) {
            if (context != null) {
                using (context.Push(page)) {
                    Content.InvokeReturnAsIs();
                }
            } else {
                using (var scoped = VisioDslContext.Enter(document))
                using (scoped.Push(page)) {
                    Content.InvokeReturnAsIs();
                }
            }
        }

        WritePassThru(page);
    }
}
