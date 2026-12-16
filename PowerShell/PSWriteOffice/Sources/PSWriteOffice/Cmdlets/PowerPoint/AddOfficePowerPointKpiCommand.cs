using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a metric to the current designed slide.</summary>
/// <example>
///   <summary>Show two metrics</summary>
///   <code>PowerPointSlide -Title 'Service health' {
///     PowerPointKpi '99.95%' 'Availability'
///     PowerPointKpi '182 ms' 'Median latency'
/// }</code>
///   <para>Adds metrics to a slide, which gives it the Kpi layout.</para>
/// </example>
/// <example>
///   <summary>Report support metrics with change indicators</summary>
///   <code>$tickets = Import-Csv -Path .\Data\Tickets-October.csv
/// $closed = @($tickets | Where-Object Status -eq 'Closed')
/// $breached = @($tickets | Where-Object SlaBreached -eq 'True')
/// New-OfficePowerPoint -Path .\Reports\Support-October.pptx {
///     PowerPointSlide -Title 'Support review' -Subtitle 'October 2026'
///     PowerPointSlide -Title 'October at a glance' {
///         PowerPointKpi $tickets.Count 'Tickets opened' -Change '+6% vs September' -Trend Up -GoodDirection Down
///         PowerPointKpi $closed.Count 'Tickets closed' -Change '+11%' -Trend Up
///         PowerPointKpi '4.6 / 5' 'Satisfaction' -Change '+0.1' -Trend Up
///         PowerPointKpi $breached.Count 'SLA breaches' -Change '+3' -Trend Up -GoodDirection Down
///     }
/// }</code>
///   <para>Calculates this month's support metrics from ticket data and shows them with changes, marking the worsening one with the warning color.</para>
/// </example>
/// <example>
///   <summary>Show a computed change</summary>
///   <code>PowerPointSlide -Title 'This week' {
///     PowerPointKpi '99.95%' 'Availability' -Delta 0.02 -DeltaUnit pt
///     PowerPointKpi '182 ms' 'Median response' -Delta -14 -DeltaUnit ms -GoodDirection Down
/// }</code>
///   <para>Passes the numeric change; the change text and the arrow follow from it, and -GoodDirection decides the colour.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointKpi", DefaultParameterSetName = "Value")]
[OutputType(typeof(void))]
[Alias("PowerPointKpi") ]
public sealed class AddOfficePowerPointKpiCommand : OfficeCmdlet {
    /// <summary>Gets or sets the value.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Value { get; set; } = string.Empty;
    /// <summary>Gets or sets the label.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    public string Label { get; set; } = string.Empty;
    /// <summary>Gets or sets the change.</summary>
    [Parameter(ParameterSetName = "Value")]
    public string? Change { get; set; }
    /// <summary>Gets or sets an explicit change direction.</summary>
    [Parameter(ParameterSetName = "Value")]
    public PowerPointKpiTrend? Trend { get; set; }
    /// <summary>Gets or sets which direction counts as an improvement.</summary>
    [Parameter]
    public PowerPointKpiDirection GoodDirection { get; set; } = PowerPointKpiDirection.Up;
    /// <summary>Gets or sets the numeric change; percentages are fractional values.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Delta")]
    public double Delta { get; set; }
    /// <summary>Gets or sets the change unit, such as %, pt or ms.</summary>
    [Parameter(ParameterSetName = "Delta")]
    public string? DeltaUnit { get; set; }
    /// <summary>Gets or sets the color.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            var metric = ParameterSetName == "Delta"
                ? PowerPointLayoutKpi.FromDelta(Value, Label, Delta, DeltaUnit, GoodDirection, Color)
                : new PowerPointLayoutKpi(Value, Label, Change, Color) { Trend = Trend, GoodDirection = GoodDirection };
            PowerPointContentScope.Add(metric);
        }
        catch (ArgumentException error) { InvalidArgument(error, this); }
    }
}
