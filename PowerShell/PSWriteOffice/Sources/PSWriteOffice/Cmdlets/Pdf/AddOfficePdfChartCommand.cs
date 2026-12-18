using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a themed chart from data.</summary>
/// <example><summary>Chart rows of data.</summary><code>$sales = @(
///     [pscustomobject]@{ Region = 'North'; Q1 = 1.42; Q2 = 1.55; Q3 = 1.71 }
///     [pscustomobject]@{ Region = 'South'; Q1 = 0.98; Q2 = 1.04; Q3 = 1.12 }
///     [pscustomobject]@{ Region = 'East'; Q1 = 1.21; Q2 = 1.18; Q3 = 1.36 }
///     [pscustomobject]@{ Region = 'West'; Q1 = 1.65; Q2 = 1.79; Q3 = 1.88 }
/// )
/// New-OfficePdf -Path .\Sales.pdf {
///     PdfChart -InputObject $sales -Category Region -Value Q3 -Title 'Q3 revenue by region (USD m)'
/// }</code></example>
/// <example>
///   <summary>Compare quarters under the numbers.</summary>
///   <code>$sales = @(
///     [pscustomobject]@{ Region = 'North'; Q1 = 1.42; Q2 = 1.55; Q3 = 1.71 }
///     [pscustomobject]@{ Region = 'South'; Q1 = 0.98; Q2 = 1.04; Q3 = 1.12 }
///     [pscustomobject]@{ Region = 'East'; Q1 = 1.21; Q2 = 1.18; Q3 = 1.36 }
///     [pscustomobject]@{ Region = 'West'; Q1 = 1.65; Q2 = 1.79; Q3 = 1.88 }
/// )
/// New-OfficePdf -Path .\Reports\Q3-Sales.pdf -Theme Boardroom {
///     PdfHeading 'Revenue by region'
///     PdfTable -InputObject $sales
///     PdfChart -InputObject $sales -Category Region -Value Q1, Q2, Q3 -Type Line -Title 'Quarterly trend (USD m)' -Height 7cm -AltText 'Revenue rises in every region except East in Q2.'
/// }</code>
///   <para>Follows the table with a multi-series line chart of the same data, sized and described for screen readers.</para>
/// </example>
[Cmdlet("Add", "OfficePdfChart", DefaultParameterSetName = "Context")]
[Alias("PdfChart") ]
[OutputType(typeof(PdfDocument))]
public sealed class AddOfficePdfChartCommand : OfficeCmdlet {
    /// <summary>Rows to chart, from the pipeline or as an array.</summary>
    [Parameter(ParameterSetName = "Context", Mandatory = true, ValueFromPipeline = true)]
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public object[]? InputObject { get; set; }
    /// <summary>Property of the input objects that holds the category labels.</summary>
    [Parameter(ParameterSetName = "Context", Mandatory = true)]
    [Parameter(ParameterSetName = "Document", Mandatory = true)]
    public string? Category { get; set; }
    /// <summary>Properties of the input objects that hold the series values, one series each.</summary>
    [Parameter(ParameterSetName = "Context", Mandatory = true)]
    [Parameter(ParameterSetName = "Document", Mandatory = true)]
    public string[]? Value { get; set; }
    /// <summary>Chart type.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeChartTypeTransformation]
    public OfficeChartType Type { get; set; }
    /// <summary>Chart title. No title is drawn when it is omitted.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public string? Title { get; set; }
    /// <summary>Chart width.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }
    /// <summary>Chart height.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }
    /// <summary>Horizontal alignment of the chart on the page.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>Alternative text for screen readers and tagged PDF output.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public string? AltText { get; set; }
    /// <summary>Live PDF document; omission uses the enclosing PDF content block.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }
    /// <summary>Document set only; inside a block the document is returned by New-OfficePdf.</summary>
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter PassThru { get; set; }

    private readonly List<object> _rows = new();
    private bool _collectRows;

    /// <inheritdoc />
    protected override void BeginProcessing() =>
        _collectRows = MyInvocation.ExpectingInput && !MyInvocation.BoundParameters.ContainsKey(nameof(InputObject));

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (_collectRows) {
            _rows.AddRange(InputObject ?? Array.Empty<object>());
            return;
        }
        ComposeChart(InputObject!);
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_collectRows && _rows.Count > 0) ComposeChart(_rows.ToArray());
    }

    private void ComposeChart(object[] rows) {
        var data = PSWriteOffice.Services.OfficeChartDataBuilder.Build(rows, Category!, Value!, Type);
        var snapshot = new OfficeChartSnapshot(Type, data) {
            Name = Title ?? "Chart",
            Title = Title,
            Width = Width ?? OfficeLength.Points(450),
            Height = Height ?? OfficeLength.Points(270)
        };
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        var document = PdfCommandUtilities.ComposeContent(this, Document, ParameterSetName, "Document",
            content => content.Drawing(drawing, Alignment, style: new PdfDrawingStyle { AltText = AltText }));
        if (PassThru && document != null) WriteObject(document);
    }
}
