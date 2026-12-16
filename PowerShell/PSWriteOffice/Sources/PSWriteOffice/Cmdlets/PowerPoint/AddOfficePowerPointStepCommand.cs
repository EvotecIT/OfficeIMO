using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a process step to the current designed slide.</summary>
/// <example>
///   <summary>Show a three-step process.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>PowerPointSlide -Title 'Operating rhythm' {
///     PowerPointStep 'Collect' 'Gather health signals'
///     PowerPointStep 'Review' 'Confirm decisions with owners'
///     PowerPointStep 'Act' 'Track actions to closure'
/// }</code>
///   <para>Adds steps to a slide, which gives it the Process layout.</para>
/// </example>
/// <example>
///   <summary>Lay out a migration timeline.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePowerPoint -Path .\Projects\Mail-Migration.pptx {
///     PowerPointSlide -Title 'Mail migration' -Subtitle 'Plan for November'
///     PowerPointSlide -Title 'Five-week plan' {
///         PowerPointStep 'Pilot' 'IT and two volunteer teams' -Number 'Week 1'
///         PowerPointStep 'Wave 1' 'Head office, 400 mailboxes' -Number 'Week 2'
///         PowerPointStep 'Wave 2' 'Regional offices, 650 mailboxes' -Number 'Week 3'
///         PowerPointStep 'Shared mailboxes' 'Rooms and team mailboxes' -Number 'Week 4'
///         PowerPointStep 'Decommission' 'Retire the old mail servers' -Number 'Week 5'
///     }
/// }</code>
///   <para>Shows the migration as numbered weeks with what happens in each.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointStep", DefaultParameterSetName = "Step")]
[OutputType(typeof(void))]
[Alias("PowerPointStep") ]
public sealed class AddOfficePowerPointStepCommand : OfficeCmdlet {
    /// <summary>Gets or sets the title.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Step")]
    public string Title { get; set; } = string.Empty;
    /// <summary>Gets or sets the text.</summary>
    [Parameter(Position = 1)]
    public string? Text { get; set; }
    /// <summary>Gets or sets the number.</summary>
    [Parameter]
    public string? Number { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try { PowerPointContentScope.Add(new PowerPointLayoutStep(Title, Text, Number)); }
        catch (ArgumentException error) { InvalidArgument(error, this); }
    }
}
