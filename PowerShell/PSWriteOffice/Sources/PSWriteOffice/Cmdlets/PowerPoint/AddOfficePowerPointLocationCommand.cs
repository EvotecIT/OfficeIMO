using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a named location to a coverage slide.</summary>
/// <example>
///   <summary>Pin a location on a map.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>PowerPointSlide -Title 'Regional coverage' {
///     PowerPointLocation 'Dublin' -MapLeft 0.45 -MapTop 0.3 -Detail 'Primary operations'
/// }</code>
///   <para>Adds a location, which gives the slide the Coverage layout; the map position is a fraction of the map area.</para>
/// </example>
/// <example>
///   <summary>Show data centers from an inventory.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$sites = Import-OfficeExcel -Path .\Inventory\Sites.xlsx -Sheet 'Data centers'
/// New-OfficePowerPoint -Path .\Inventory\Coverage.pptx {
///     PowerPointSlide -Title 'Where we run' -Subtitle 'Data centers and roles'
///     PowerPointSlide -Title 'Data centers' {
///         foreach ($site in $sites) {
///             PowerPointLocation $site.City -MapLeft $site.MapLeft -MapTop $site.MapTop -Detail $site.Role
///         }
///     }
/// }</code>
///   <para>Pins every data center from a worksheet with its role as the detail text.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointLocation", DefaultParameterSetName = "Location")]
[OutputType(typeof(void))]
[Alias("PowerPointLocation") ]
public sealed class AddOfficePowerPointLocationCommand : OfficeCmdlet {
    /// <summary>Gets or sets the location name.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Location")]
    public string Name { get; set; } = string.Empty;
    /// <summary>Gets or sets the horizontal fraction of the map.</summary>
    [Parameter(Mandatory = true), ValidateRange(0D, 1D)]
    public double MapLeft { get; set; }
    /// <summary>Gets or sets the vertical fraction of the map.</summary>
    [Parameter(Mandatory = true), ValidateRange(0D, 1D)]
    public double MapTop { get; set; }
    /// <summary>Gets or sets the location detail.</summary>
    [Parameter]
    public string? Detail { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        try { PowerPointContentScope.Add(new PowerPointLayoutLocation(Name, MapLeft, MapTop, Detail)); }
        catch (ArgumentException error) { InvalidArgument(error, Name); }
    }
}
