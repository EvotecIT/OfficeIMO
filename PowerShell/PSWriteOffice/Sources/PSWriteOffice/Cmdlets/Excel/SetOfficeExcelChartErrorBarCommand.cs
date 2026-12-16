using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Adds, replaces or removes series error bars.</summary>
/// <example>
/// <summary>Show a 5 percent margin</summary>
/// <code>New-OfficeExcel -Path .\Reports\Latency.xlsx {
///     ExcelSheet 'Latency' {
///         ExcelChart -InputObject (Import-OfficeCsv -Path .\Data\Latency.csv) -Category Day -Value Milliseconds -Type Column -Address A1 -PassThru | Set-OfficeExcelChartErrorBar -Index 1 -ValueType Percentage -Value 5
///     }
/// }</code>
/// <para>Adds plus and minus error bars of 5 percent of each value to the first series.</para>
/// </example>
/// <example>
/// <summary>Use measured spreads from cells</summary>
/// <code>New-OfficeExcel -Path .\Reports\Latency.xlsx {
///     ExcelSheet 'Latency' {
///         $chart = ExcelChart -InputObject (Import-OfficeCsv -Path .\Data\Latency.csv) -Category Day -Value Milliseconds -Type Line -Address E1 -PassThru
///         Set-OfficeExcelChartErrorBar -Chart $chart -Name Milliseconds -ValueType Custom -PlusRange 'C2:C8' -MinusRange 'D2:D8' -LineColor '#7F7F7F'
///     }
/// }</code>
/// <para>Draws error bars whose plus and minus lengths come from columns C and D.</para>
/// </example>
/// <example>
/// <summary>Remove error bars</summary>
/// <code>$chart | Set-OfficeExcelChartErrorBar -Index 1 -Remove</code>
/// <para>Removes every error bar of the first series.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeExcelChartErrorBar", DefaultParameterSetName = "Index")]
[OutputType(typeof(ExcelChart))]
public sealed class SetOfficeExcelChartErrorBarCommand : PSCmdlet {
    /// <summary>Chart to update.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true)]
    public ExcelChart Chart { get; set; } = null!;

    /// <summary>One-based series index.</summary>
    [Parameter(ParameterSetName = "Index", Mandatory = true)]
    [ValidateRange(1, int.MaxValue)]
    public int Index { get; set; }

    /// <summary>Series name.</summary>
    [Parameter(ParameterSetName = "Name", Mandatory = true)]
    public string Name { get; set; } = null!;

    /// <summary>Matches the series name using ordinal case sensitivity. Omission ignores case.</summary>
    [Parameter(ParameterSetName = "Name")]
    public SwitchParameter CaseSensitive { get; set; }

    /// <summary>How the bar length is measured: a fixed value, a percentage of each point, standard deviations, the standard error or cell ranges.</summary>
    [Parameter()]
    public OfficeChartErrorBarValueType ValueType { get; set; } = OfficeChartErrorBarValueType.Fixed;

    /// <summary>Fixed amount, percentage or number of standard deviations. Ignored for standard error and custom bars.</summary>
    [Parameter()]
    public double Value { get; set; } = 1D;

    /// <summary>Which sides of each point the bars extend to.</summary>
    [Parameter()]
    public OfficeChartErrorBarType Type { get; set; } = OfficeChartErrorBarType.Both;

    /// <summary>Bar direction. X bars apply to scatter and bubble charts only.</summary>
    [Parameter()]
    public OfficeChartErrorBarDirection Direction { get; set; } = OfficeChartErrorBarDirection.Y;

    /// <summary>Cell range holding the plus lengths of custom bars.</summary>
    [Parameter()]
    public string? PlusRange { get; set; }

    /// <summary>Cell range holding the minus lengths of custom bars.</summary>
    [Parameter()]
    public string? MinusRange { get; set; }

    /// <summary>Draws the bars without end caps.</summary>
    [Parameter()]
    public SwitchParameter NoEndCap { get; set; }

    /// <summary>Bar line color. Named colors and hexadecimal values are accepted.</summary>
    [Parameter()]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? LineColor { get; set; }

    /// <summary>Physical line width; numbers are interpreted as points.</summary>
    [Parameter()]
    [OfficeLengthTransformation]
    public OfficeLength? LineWidth { get; set; }

    /// <summary>Removes the series error bars instead of setting them; with Direction, only bars in that direction.</summary>
    [Parameter()]
    public SwitchParameter Remove { get; set; }

    /// <summary>Emits the native result after the operation.</summary>
    [Parameter()]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        OfficeChartErrorBarDirection? removeDirection = MyInvocation.BoundParameters.ContainsKey(nameof(Direction)) ? Direction : null;
        if (Remove) {
            IReadOnlyList<OfficeChartErrorBars> kept = removeDirection == null ? Array.Empty<OfficeChartErrorBars>()
                : (Name != null ? Chart.GetSeriesErrorBars(Name, !CaseSensitive) : Chart.GetSeriesErrorBars(Index - 1))
                    .Where(bars => bars.Direction != removeDirection.Value).ToArray();
            SetBars(null);
            foreach (OfficeChartErrorBars bars in kept) SetBars(bars);
        } else {
            SetBars(new OfficeChartErrorBars(ValueType, Value, Type, Direction, !NoEndCap, PlusRange, MinusRange, LineColor, LineWidth));
        }
        if (PassThru) WriteObject(Chart);
    }

    private void SetBars(OfficeChartErrorBars? bars) {
        if (Name != null) Chart.SetSeriesErrorBars(Name, bars, !CaseSensitive);
        else Chart.SetSeriesErrorBars(Index - 1, bars);
    }
}
