using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a narrative card or logo tile to the current designed slide.</summary>
/// <example>
///   <summary>Show three cards.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>PowerPointSlide -Title 'Current signals' {
///     PowerPointCard 'Availability' -Text 'All regions healthy'
///     PowerPointCard 'Capacity' -Text 'Storage at 71%'
///     PowerPointCard 'Risk' -Text 'One vendor dependency on watch'
/// }</code>
///   <para>Adds cards to a slide, which gives it the Cards layout.</para>
/// </example>
/// <example>
///   <summary>Describe service capabilities.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePowerPoint -Path .\Sales\Managed-Services.pptx -Theme Modern {
///     PowerPointSlide -Title 'Managed services' -Subtitle 'What we run for you'
///     PowerPointSlide -Title 'Capabilities' {
///         PowerPointCard 'Identity' -Text 'Directory and access management' -Items 'Single sign-on', 'MFA', 'Access reviews'
///         PowerPointCard 'Endpoints' -Text 'Devices that stay compliant' -Items 'Windows and macOS', 'Patching', 'Encryption'
///         PowerPointCard 'Monitoring' -Text 'Around-the-clock operations' -Items '24x7 desk', 'Alerting', 'Monthly reports'
///     }
/// }</code>
///   <para>Builds a capabilities slide whose cards carry a short description and a few points each.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointCard", DefaultParameterSetName = "Card")]
[OutputType(typeof(void))]
[Alias("PowerPointCard") ]
public sealed class AddOfficePowerPointCardCommand : OfficeCmdlet {
    /// <summary>Gets or sets the title.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Card")]
    public string Title { get; set; } = string.Empty;
    /// <summary>Gets or sets the text.</summary>
    [Parameter]
    public string? Text { get; set; }
    /// <summary>Gets or sets the items.</summary>
    [Parameter]
    public string[]? Items { get; set; }
    /// <summary>Gets or sets the image.</summary>
    [Parameter]
    public string? Image { get; set; }
    /// <summary>Gets or sets the color.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try { PowerPointContentScope.Add(new PowerPointLayoutCard(Title, Text, Items, Image == null ? null : SessionState.Path.GetUnresolvedProviderPathFromPSPath(Image), Color)); }
        catch (ArgumentException error) { InvalidArgument(error, this); }
    }
}
