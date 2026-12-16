using PSWriteOffice.Foundation;
using System.Collections;
using System.Globalization;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Adds a chart to a Word document.</summary>
/// <para>Creates a Word chart from object data using one category property and one or more numeric series properties.</para>
/// <example>
///   <summary>Add pie and line charts to a report.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$rows = @(
///     [pscustomobject]@{ Region = 'North America'; Revenue = 125000; Profit = 42000 }
///     [pscustomobject]@{ Region = 'EMEA'; Revenue = 98000; Profit = 31000 }
///     [pscustomobject]@{ Region = 'APAC'; Revenue = 143000; Profit = 52000 }
/// )
/// New-OfficeWord -Path .\RegionalReport.docx {
///     Add-OfficeWordParagraph -Text 'Regional revenue'
///     Add-OfficeWordChart -Type Pie -InputObject $rows -Category Region -Value Revenue -Title 'Revenue mix' -FitToPageWidth -WidthFraction 0.75
///     Add-OfficeWordChart -Type Bar -InputObject $rows -Category Region -Value Revenue, Profit -Legend -CategoryAxisTitle 'Region' -ValueAxisTitle 'Amount' -ShowValue
/// }</code>
///   <para>Creates a report with a pie chart and a multi-series bar chart from PowerShell objects.</para>
/// </example>
/// <example>
///   <summary>Add a line chart to an open document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$trend = @(
///     [pscustomobject]@{ Month = 'Jan'; Sales = 10; Profit = 4 }
///     [pscustomobject]@{ Month = 'Feb'; Sales = 12; Profit = 5 }
///     [pscustomobject]@{ Month = 'Mar'; Sales = 15; Profit = 7 }
/// )
/// $doc = New-OfficeWord -Path .\Trend.docx
/// Add-OfficeWordChart -Document $doc -Type Line -InputObject $trend -Category Month -Value Sales, Profit -Legend -Title 'Quarter trend'
/// Save-OfficeWord -Document $doc</code>
///   <para>Creates a multi-series line chart on the document and shows a legend.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeWordChart", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(WordChart))]
[Alias("WordChart") ]
public sealed class AddOfficeWordChartCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";
    private const string ParameterSetParagraph = "Paragraph";

    private readonly List<object> _input = new();

    private static readonly string[] DefaultSeriesPalette =
    {
        "#1f77b4",
        "#ff7f0e",
        "#2ca02c",
        "#d62728",
        "#9467bd",
        "#8c564b"
    };

    /// <summary>Target document that will receive the chart.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetDocument)]
    public WordDocument? Document { get; set; }

    /// <summary>Target paragraph used as the chart anchor.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetParagraph)]
    public WordParagraph? Paragraph { get; set; }

    /// <summary>Chart type to create; clustered columns by default.</summary>
    [Parameter]
    [OfficeChartTypeTransformation]
    public OfficeChartType Type { get; set; } = OfficeChartType.ColumnClustered;

    /// <summary>Source objects used to build chart data.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true)]
    [Alias("Data")]
    public object[] InputObject { get; set; } = Array.Empty<object>();

    /// <summary>Property name used for category labels.</summary>
    [Parameter(Mandatory = true)]
    public string Category { get; set; } = string.Empty;

    /// <summary>Property names used as numeric series.</summary>
    [Parameter(Mandatory = true)]
    public string[] Value { get; set; } = Array.Empty<string>();

    /// <summary>Chart width; numbers mean points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeIMO.OfficeLength Width { get; set; } = OfficeIMO.OfficeLength.Pixels(600);

    /// <summary>Chart height; numbers mean points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeIMO.OfficeLength Height { get; set; } = OfficeIMO.OfficeLength.Pixels(360);

    /// <summary>Optional chart title.</summary>
    [Parameter]
    public string? Title { get; set; }

    /// <summary>Color values applied to the series in order.</summary>
    [Parameter]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor[] SeriesColor { get; set; } = Array.Empty<OfficeColor>();

    /// <summary>Add a legend to the chart.</summary>
    [Parameter]
    public SwitchParameter Legend { get; set; }

    /// <summary>Legend position when <c>-Legend</c> is used.</summary>
    [Parameter]
    public OfficeChartLegendPosition LegendPosition { get; set; } = OfficeChartLegendPosition.Right;

    /// <summary>Optional category axis title for charts with axes.</summary>
    [Parameter]
    public string? CategoryAxisTitle { get; set; }

    /// <summary>Optional value axis title for charts with axes.</summary>
    [Parameter]
    public string? ValueAxisTitle { get; set; }

    /// <summary>Show each point's value as a data label.</summary>
    [Parameter]
    public SwitchParameter ShowValue { get; set; }

    /// <summary>Show each point's category name as a data label.</summary>
    [Parameter]
    public SwitchParameter ShowCategoryName { get; set; }

    /// <summary>Show the series name as a data label.</summary>
    [Parameter]
    public SwitchParameter ShowSeriesName { get; set; }

    /// <summary>Show each point's share of the total as a data label (pie and doughnut charts).</summary>
    [Parameter]
    public SwitchParameter ShowPercent { get; set; }

    /// <summary>Data label position relative to its point.</summary>
    [Parameter]
    public OfficeChartDataLabelPosition? DataLabelPosition { get; set; }

    /// <summary>Number format for data label values, for example <c>0.0%</c>.</summary>
    [Parameter]
    public string? DataLabelNumberFormat { get; set; }

    /// <summary>Separator placed between data label parts.</summary>
    [Parameter]
    public string? DataLabelSeparator { get; set; }

    /// <summary>Scale the chart width to the page content width.</summary>
    [Parameter]
    public SwitchParameter FitToPageWidth { get; set; }

    /// <summary>Fraction of the page content width to use when <c>-FitToPageWidth</c> is specified.</summary>
    [Parameter]
    public double WidthFraction { get; set; } = 1.0;

    /// <summary>Emit the created chart.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (InputObject != null) _input.AddRange(InputObject);
    }

    /// <inheritdoc />
    protected override void EndProcessing()
    {
        InputObject = _input.ToArray();
        if (InputObject == null || InputObject.Length == 0)
        {
            throw new PSArgumentException("Provide at least one data item.", nameof(InputObject));
        }

        if (Value == null || Value.Length == 0)
        {
            throw new PSArgumentException("Provide at least one -Value.", nameof(Value));
        }

        if (Type == OfficeChartType.Pie && Value.Length > 1)
        {
            throw new PSArgumentException("Pie charts support only one series property.", nameof(Value));
        }

        if (Width <= OfficeIMO.OfficeLength.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(Width), "Width must be greater than 0.");
        }

        if (Height <= OfficeIMO.OfficeLength.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(Height), "Height must be greater than 0.");
        }

        if (FitToPageWidth.IsPresent && (WidthFraction <= 0 || WidthFraction > 1))
        {
            throw new ArgumentOutOfRangeException(nameof(WidthFraction), "WidthFraction must be between 0 and 1 when FitToPageWidth is used.");
        }

        var items = InputObject.Where(item => item != null).ToArray();
        if (items.Length == 0)
        {
            throw new PSArgumentException("Chart data items cannot all be null.", nameof(InputObject));
        }

        var chart = CreateChart(BuildData(items));
        ApplyFormatting(chart);

        if (PassThru.IsPresent)
        {
            WriteObject(chart);
        }
    }

    private WordChart CreateChart(OfficeChartData data)
    {
        var options = new WordChartOptions { Title = Title, Width = Width, Height = Height };

        if (Paragraph != null)
        {
            return Paragraph.AddChart(Type, data, options);
        }

        if (Document != null)
        {
            return Document.AddChart(Type, data, options);
        }

        var context = WordDslContext.Require(this);
        if (context.CurrentParagraph != null)
        {
            return context.CurrentParagraph.AddChart(Type, data, options);
        }

        var paragraph = context.RequireParagraphHost().AddParagraph();
        return paragraph.AddChart(Type, data, options);
    }

    private OfficeChartData BuildData(IReadOnlyList<object> items)
    {
        OfficeChartData source = PSWriteOffice.Services.OfficeChartDataBuilder.Build(items.ToArray(), Category, Value, Type);
        var series = source.Series.Select((item, index) => new OfficeSeries(item.Name, item.Values) {
            XValues = item.XValues,
            Color = ResolveSeriesColor(index)
        }).ToArray();
        return new OfficeChartData(source.Categories, series);
    }

    private void ApplyFormatting(WordChart chart)
    {
        if (FitToPageWidth.IsPresent)
        {
            chart.WidthToPageContent(WidthFraction,Height);
        }

        // Office 2016 chart types keep their own axes, labels and legend.
        if (IsOffice2016Chart(Type))
        {
            return;
        }

        if (!IsRadial(Type))
        {
            if (!string.IsNullOrWhiteSpace(CategoryAxisTitle))
            {
                chart.CategoryAxisTitle(CategoryAxisTitle!);
            }

            if (!string.IsNullOrWhiteSpace(ValueAxisTitle))
            {
                chart.ValueAxisTitle(ValueAxisTitle!);
            }
        }

        if (ShowValue.IsPresent || ShowCategoryName.IsPresent || ShowSeriesName.IsPresent || ShowPercent.IsPresent ||
            DataLabelPosition.HasValue || DataLabelNumberFormat != null || DataLabelSeparator != null)
        {
            chart.DataLabels(new OfficeChartDataLabelTemplate {
                ShowValue = ShowValue.IsPresent ? true : null,
                ShowCategoryName = ShowCategoryName.IsPresent ? true : null,
                ShowSeriesName = ShowSeriesName.IsPresent ? true : null,
                ShowPercent = ShowPercent.IsPresent ? true : null,
                Position = DataLabelPosition,
                NumberFormat = DataLabelNumberFormat,
                Separator = DataLabelSeparator
            });
        }

        if (Legend.IsPresent || Value.Length > 1)
        {
            chart.Legend(LegendPosition);
        }
    }

    private static bool IsOffice2016Chart(OfficeChartType type) => type is OfficeChartType.Funnel or OfficeChartType.Waterfall or
        OfficeChartType.BoxWhisker or OfficeChartType.Treemap or OfficeChartType.Sunburst or OfficeChartType.Histogram or
        OfficeChartType.Pareto;

    private static bool IsRadial(OfficeChartType type) => type.ToString().IndexOf("Pie", StringComparison.Ordinal) >= 0 ||
        type.ToString().StartsWith("Doughnut", StringComparison.Ordinal);

    private OfficeColor ResolveSeriesColor(int index) => index < SeriesColor.Length
        ? SeriesColor[index] : OfficeColor.Parse(DefaultSeriesPalette[index % DefaultSeriesPalette.Length]);
}
