using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public class PowerPointChartFormatting {
        [Fact]
        public void CanFormatChartElements() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.Title("Sales Trend")
                        .TitleTextStyle(fontSize: OfficeLength.Points(18), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .Legend(OfficeChartLegendPosition.Right)
                        .LegendTextStyle(fontSize: OfficeLength.Points(9), italic: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri")
                        .DataLabels(showValue: true)
                        .DataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd)
                        .DataLabelNumberFormat("#,##0.0", sourceLinked: false)
                        .CategoryAxisTitle("Quarter")
                        .ValueAxisTitle("Revenue");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    string? titleText = chart
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Sales Trend", titleText);

                    A.RunProperties? titleRunProps = chart
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Equal(1800, titleRunProps?.FontSize?.Value);
                    Assert.True(titleRunProps?.Bold?.Value);
                    Assert.Equal("Calibri", titleRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", titleRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.LegendPositionValues? legendPosition = chart.GetFirstChild<C.Legend>()?.LegendPosition?.Val?.Value;
                    Assert.Equal(C.LegendPositionValues.Right, legendPosition);

                    A.DefaultRunProperties? legendRunProps = chart
                        .GetFirstChild<C.Legend>()?
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(900, legendRunProps?.FontSize?.Value);
                    Assert.True(legendRunProps?.Italic?.Value);
                    Assert.Equal("Calibri", legendRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("404040", legendRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.BarChart barChart = chart.PlotArea!.GetFirstChild<C.BarChart>()!;
                    C.DataLabels? dataLabels = barChart.GetFirstChild<C.DataLabels>();
                    bool? showValue = dataLabels?.GetFirstChild<C.ShowValue>()?.Val?.Value;
                    Assert.True(showValue);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, dataLabels?.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("#,##0.0", dataLabels?.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.False(dataLabels?.GetFirstChild<C.NumberingFormat>()?.SourceLinked?.Value);
                    var labelChildren = dataLabels!.ChildElements.ToList();
                    int positionIndex = labelChildren.FindIndex(child => child is C.DataLabelPosition);
                    int numberFormatIndex = labelChildren.FindIndex(child => child is C.NumberingFormat);
                    int showValueIndex = labelChildren.FindIndex(child => child is C.ShowValue);
                    Assert.True(numberFormatIndex < positionIndex);
                    Assert.True(positionIndex < showValueIndex);

                    string? categoryTitle = chart.PlotArea!
                        .GetFirstChild<C.CategoryAxis>()?
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Quarter", categoryTitle);

                    string? valueTitle = chart.PlotArea!
                        .GetFirstChild<C.ValueAxis>()?
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Revenue", valueTitle);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ChartLevelDataLabelPositionValidatesAfterLabelFlags() {
            string filePath = CreateTempFilePath(".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChartData data = new(
                        new[] { "Direct", "Partner", "Online" },
                        new[] { new PowerPointChartSeries("Share", new[] { 42d, 27d, 31d }) });
                    PowerPointChart chart = slide.AddDoughnutChart(data);
                    chart.DataLabels(showPercent: true)
                        .DataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd);

                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.DoughnutChart>()!
                        .GetFirstChild<C.DataLabels>()!;

                    var labelChildren = labels.ChildElements.ToList();
                    int positionIndex = labelChildren.FindIndex(child => child is C.DataLabelPosition);
                    int showPercentIndex = labelChildren.FindIndex(child => child is C.ShowPercent);
                    Assert.True(positionIndex < showPercentIndex);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void DoughnutBestFitDataLabelPositionIsOmittedForPowerPointCompatibility() {
            string filePath = CreateTempFilePath(".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChartData data = new(
                        new[] { "Direct", "Partner", "Online" },
                        new[] { new PowerPointChartSeries("Share", new[] { 42d, 27d, 31d }) });
                    PowerPointChart chart = slide.AddDoughnutChart(data);
                    chart.DataLabels(showPercent: true)
                        .DataLabelPosition(OfficeChartDataLabelPosition.OutsideEnd)
                        .DataLabelPosition(OfficeChartDataLabelPosition.BestFit);

                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.DoughnutChart>()!
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.Null(labels.GetFirstChild<C.DataLabelPosition>());
                    Assert.True(labels.GetFirstChild<C.ShowPercent>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearChartTitleAndLegendTextStyle() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.Title("Sales Trend")
                        .TitleTextStyle(fontSize: OfficeLength.Points(18), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .Legend(OfficeChartLegendPosition.Right)
                        .LegendTextStyle(fontSize: OfficeLength.Points(9), italic: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri")
                        .ClearTitleTextStyle()
                        .ClearLegendTextStyle();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    string? titleText = chart
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Sales Trend", titleText);

                    A.RunProperties? titleRunProps = chart
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Null(titleRunProps?.FontSize?.Value);
                    Assert.Null(titleRunProps?.Bold?.Value);
                    Assert.Null(titleRunProps?.GetFirstChild<A.LatinFont>());
                    Assert.Null(titleRunProps?.GetFirstChild<A.SolidFill>());

                    C.Legend? legend = chart.GetFirstChild<C.Legend>();
                    Assert.NotNull(legend);
                    Assert.Equal(C.LegendPositionValues.Right, legend!.LegendPosition?.Val?.Value);

                    A.DefaultRunProperties? legendRunProps = legend
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Null(legendRunProps?.FontSize?.Value);
                    Assert.Null(legendRunProps?.Italic?.Value);
                    Assert.Null(legendRunProps?.GetFirstChild<A.LatinFont>());
                    Assert.Null(legendRunProps?.GetFirstChild<A.SolidFill>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleChartAndPlotArea() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.ChartAreaStyle(fillColor: OfficeColor.Parse("F2F2F2"), lineColor: OfficeColor.Parse("404040"), lineWidth: OfficeLength.Points(1.25))
                        .PlotAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("00B0F0"), lineWidth: OfficeLength.Points(0.5));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.ChartSpace chartSpace = chartPart.ChartSpace;

                    C.ShapeProperties? chartProps = chartSpace.GetFirstChild<C.ShapeProperties>();
                    Assert.NotNull(chartProps);
                    A.SolidFill? chartFill = chartProps!.GetFirstChild<A.SolidFill>();
                    A.Outline? chartOutline = chartProps.GetFirstChild<A.Outline>();
                    Assert.Equal("F2F2F2", chartFill?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal("404040", chartOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(1.25d * 12700d), chartOutline?.Width?.Value);

                    C.PlotArea plotArea = chartSpace.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                    C.ShapeProperties? plotProps = plotArea.GetFirstChild<C.ShapeProperties>();
                    Assert.NotNull(plotProps);
                    A.SolidFill? plotFill = plotProps!.GetFirstChild<A.SolidFill>();
                    A.Outline? plotOutline = plotProps.GetFirstChild<A.Outline>();
                    Assert.Equal("FFFFFF", plotFill?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal("00B0F0", plotOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.5d * 12700d), plotOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleDataLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.DataLabels(showValue: true)
                        .DataLabelTextStyle(fontSize: OfficeLength.Points(9), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .DataLabelShapeStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("1F4E79"), lineWidth: OfficeLength.Points(0.5))
                        .DataLabelLeaderLines(showLeaderLines: true, lineColor: OfficeColor.Parse("1F4E79"), lineWidth: OfficeLength.Points(0.5))
                        .DataLabelSeparator(" | ");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.BarChart>()!
                        .GetFirstChild<C.DataLabels>()!;

                    A.DefaultRunProperties? runProps = labels.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(900, runProps?.FontSize?.Value);
                    Assert.True(runProps?.Bold?.Value);
                    Assert.Equal("Calibri", runProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", runProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ChartShapeProperties? shapeProps = labels.GetFirstChild<C.ChartShapeProperties>();
                    Assert.NotNull(shapeProps);
                    Assert.Equal("FFFFFF", shapeProps!.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    A.Outline? outline = shapeProps.GetFirstChild<A.Outline>();
                    Assert.Equal("1F4E79", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.5d * 12700d), outline?.Width?.Value);

                    Assert.Equal(" | ", labels.GetFirstChild<C.Separator>()?.Text);
                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);

                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("1F4E79", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.5d * 12700d), leaderLineOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanApplyChartDataLabelTemplate() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var template = new OfficeChartDataLabelTemplate {
                    ShowValue = true,
                    ShowCategoryName = true,
                    Position = OfficeChartDataLabelPosition.OutsideEnd,
                    NumberFormat = "0.0",
                    Separator = " - ",
                    SourceLinked = false,
                    ShowLeaderLines = true,
                    LeaderLineColor = OfficeColor.Parse("C00000"),
                    LeaderLineWidth = OfficeLength.Points(0.75),
                    FontSize = OfficeLength.Points(9),
                    Bold = true,
                    FontFamily = "Calibri",
                    TextColor = OfficeColor.Parse("1F4E79"),
                    FillColor = OfficeColor.Parse("FFFFFF"),
                    LineColor = OfficeColor.Parse("1F4E79"),
                    LineWidth = OfficeLength.Points(0.5)
                };

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart();
                    chart.DataLabelTemplate(template);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.True(labels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.0", labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.False(labels.GetFirstChild<C.NumberingFormat>()?.SourceLinked?.Value);
                    Assert.Equal(" - ", labels.GetFirstChild<C.Separator>()?.Text);
                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);

                    A.DefaultRunProperties? runProps = labels.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(900, runProps?.FontSize?.Value);
                    Assert.True(runProps?.Bold?.Value);
                    Assert.Equal("Calibri", runProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", runProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ChartShapeProperties? shapeProps = labels.GetFirstChild<C.ChartShapeProperties>();
                    Assert.Equal("FFFFFF", shapeProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    A.Outline? outline = shapeProps?.GetFirstChild<A.Outline>();
                    Assert.Equal("1F4E79", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.5d * 12700d), outline?.Width?.Value);

                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), leaderLineOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearChartLevelDataLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart();
                    chart.DataLabels(showValue: true)
                        .DataLabelTemplate(new OfficeChartDataLabelTemplate {
                            ShowValue = true,
                            ShowCategoryName = true,
                            Position = OfficeChartDataLabelPosition.OutsideEnd,
                            Separator = " - ",
                            TextColor = OfficeColor.Parse("1F4E79")
                        })
                        .ClearDataLabels();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.PieChart pieChart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!;
                    Assert.Null(pieChart.GetFirstChild<C.DataLabels>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanConfigureChartDataLabelCallouts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "North", "South", "West" },
                    new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart(data);
                    chart.DataLabelCallouts(enabled: true, lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(0.75));
                    chart.SetSeriesDataLabelForPoint(0, 1, showValue: true); // Takes the shape of the labels around it.
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.False(labels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.False(labels.GetFirstChild<C.ShowSeriesName>()?.Val?.Value);
                    Assert.False(labels.GetFirstChild<C.ShowPercent>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);

                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), leaderLineOutline?.Width?.Value);
                    Assert.Contains("prst=\"wedgeRectCallout\"", labels.GetFirstChild<C.DLblsExtensionList>()!.OuterXml);
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    presentation.Slides[0].Charts.Single().DataLabelCallouts(enabled: false);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false))
                    Assert.DoesNotContain("wedgeRectCallout", document.PresentationPart!.SlideParts.First().ChartParts.First().ChartSpace.OuterXml);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ALabelForOnePointLeavesTheOtherPointsWithoutLabels(bool leaderLines) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointChart chart = presentation.AddSlide().AddPieChart(new PowerPointChartData(
                new[] { "North", "South", "West" }, new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) }));
            if (leaderLines) chart.SetSeriesDataLabelTemplateForPoint(0, 1, new OfficeChartDataLabelTemplate { ShowValue = true, ShowLeaderLines = true });
            else chart.SetSeriesDataLabelForPoint(0, 1, showValue: true);

            using PresentationDocument document = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            Assert.Empty(new OpenXmlValidator().Validate(document));
            C.DataLabels labels = document.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!.Descendants<C.DataLabels>().Single(item => item.Parent is C.PieChartSeries);
            // Office shows the content whose flag is left out.
            Assert.All(ContentFlags(labels), flag => Assert.False(flag!.Val!.Value));
            C.DataLabel label = labels.Elements<C.DataLabel>().Single();
            Assert.All(ContentFlags(label), flag => Assert.Equal(flag is C.ShowValue, flag!.Val!.Value));

            static C.BooleanType?[] ContentFlags(DocumentFormat.OpenXml.OpenXmlElement owner) => new C.BooleanType?[] {
                owner.GetFirstChild<C.ShowLegendKey>(), owner.GetFirstChild<C.ShowValue>(), owner.GetFirstChild<C.ShowCategoryName>(),
                owner.GetFirstChild<C.ShowSeriesName>(), owner.GetFirstChild<C.ShowPercent>(), owner.GetFirstChild<C.ShowBubbleSize>() };
        }

        // North has a label for one point and follows the chart. South shows its name, whatever the chart shows.
        [Theory]
        [InlineData("point,values", "showVal")]
        [InlineData("values,point", "showVal")]
        [InlineData("point,values,categories", "showCatName")]
        [InlineData("values,point,categories", "showCatName")]
        [InlineData("point,values,off", "")]
        [InlineData("point,values,off,categories", "showCatName")]
        [InlineData("point,values,clear", "")]
        [InlineData("values,point,clear,values", "showVal")]
        [InlineData("point,bars,dashes", "showCatName")]
        [InlineData("point,callouts", "showVal", true)]
        [InlineData("callouts,point", "showVal", true)]
        [InlineData("point,callouts,no callouts", "")]
        public void LabelsForTheWholeChartReachTheSeriesThatFollowIt(string calls, string shown, bool callouts = false) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointChart chart = presentation.AddSlide().AddChart(new PowerPointChartData(new[] { "Q1", "Q2" }, new[] {
                    new PowerPointChartSeries("North", new[] { 4d, 6d }), new PowerPointChartSeries("South", new[] { 5d, 3d }) }))
                .SetSeriesDataLabels(1, showValue: false, showSeriesName: true);
            foreach (string call in calls.Split(',')) {
                _ = call switch {
                    "point" => chart.SetSeriesDataLabelForPoint(0, 1, showValue: false, showLegendKey: true),
                    "values" => chart.DataLabels(showValue: true),
                    "categories" => chart.DataLabels(showValue: false, showCategoryName: true),
                    "off" => chart.DataLabels(showValue: false),
                    "clear" => chart.ClearDataLabels(),
                    "bars" => chart.DataLabelTemplate(new OfficeChartDataLabelTemplate { Separator = " | ", Position = OfficeChartDataLabelPosition.Center }),
                    "dashes" => chart.DataLabelTemplate(new OfficeChartDataLabelTemplate { ShowCategoryName = true, Separator = " - ", Position = OfficeChartDataLabelPosition.InsideEnd }),
                    _ => chart.DataLabelCallouts(call == "callouts")
                };
            }

            using PresentationDocument document = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            Assert.Empty(new OpenXmlValidator().Validate(document));
            C.DataLabels[] labels = document.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!
                .Descendants<C.BarChartSeries>().Select(series => series.GetFirstChild<C.DataLabels>()!).ToArray();
            static string Shown(DocumentFormat.OpenXml.OpenXmlElement owner) => string.Join(",", owner.ChildElements
                .Where(child => child.LocalName is "showLegendKey" or "showVal" or "showCatName" or "showSerName" or "showPercent" && child.GetAttribute("val", "").Value is "1" or "true")
                .Select(child => child.LocalName));
            C.DataLabel point = Assert.Single(labels[0].Elements<C.DataLabel>());
            Assert.Equal(shown, Shown(labels[0]));
            Assert.Equal("showLegendKey", Shown(point));
            Assert.False(point.GetFirstChild<C.ShowValue>()!.Val!.Value);
            Assert.Equal("showSerName", Shown(labels[1]));
            C.DataLabels? group = labels[0].Ancestors<C.BarChart>().Single().GetFirstChild<C.DataLabels>();
            Assert.Equal(group?.GetFirstChild<C.Separator>()?.Text, labels[0].GetFirstChild<C.Separator>()?.Text);
            Assert.Equal(group?.GetFirstChild<C.DataLabelPosition>()?.Val?.InnerText, labels[0].GetFirstChild<C.DataLabelPosition>()?.Val?.InnerText);
            Assert.All(new DocumentFormat.OpenXml.OpenXmlElement[] { point, labels[0] }, owner =>
                Assert.Equal(callouts, owner.ChildElements.Where(child => child.LocalName == "extLst").Any(list => list.InnerXml.Contains("wedgeRectCallout"))));
        }

        [Fact]
        public void ClearingTheLabelsOfTheChartRemovesItsSettingsFromTheSeries() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddChart(new PowerPointChartData(new[] { "Q1", "Q2" }, new[] { new PowerPointChartSeries("North", new[] { 4d, 6d }) }))
                .SetSeriesDataLabelForPoint(0, 1, showValue: false, showLegendKey: true)
                .DataLabelNumberFormat("0.0").ClearDataLabels()
                .DataLabelNumberFormat("0.00").DataLabels(showValue: true);

            using PresentationDocument document = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            C.DataLabels labels = document.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!
                .Descendants<C.BarChartSeries>().Single().GetFirstChild<C.DataLabels>()!;
            Assert.Equal("0.00", labels.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
            Assert.True(labels.GetFirstChild<C.ShowValue>()!.Val!.Value);
            Assert.Single(labels.Elements<C.DataLabel>());
        }

        [Fact]
        public void ClearingTheLabelsOfTheChartKeepsTheNumberFormatOfASeries() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddChart(new PowerPointChartData(new[] { "Q1", "Q2" }, new[] {
                    new PowerPointChartSeries("North", new[] { 4d, 6d }), new PowerPointChartSeries("South", new[] { 5d, 3d }) }))
                .DataLabels(showValue: true)
                .SetSeriesDataLabelTemplate(0, new OfficeChartDataLabelTemplate { ShowValue = true, NumberFormat = "0.00" })
                .SetSeriesDataLabelTemplate(1, new OfficeChartDataLabelTemplate { ShowValue = true })
                .ClearDataLabels();

            using PresentationDocument document = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            C.DataLabels?[] labels = document.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!
                .Descendants<C.BarChartSeries>().Select(series => series.GetFirstChild<C.DataLabels>()).ToArray();
            Assert.Equal("0.00", labels[0]!.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
            Assert.False(labels[0]!.GetFirstChild<C.ShowValue>()!.Val!.Value);
            Assert.Null(labels[1]);
        }

        // North follows the chart, with a blue outline for its first point. South shows names, Total shows values like the chart
        // will, both with their own look, and neither followed the chart before the call.
        [Fact]
        public void CalloutsForTheWholeChartReachOnlyWhatFollowedItBefore() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddChart(new PowerPointChartData(new[] { "Q1", "Q2" }, new[] { new PowerPointChartSeries("North", new[] { 4d, 6d }),
                    new PowerPointChartSeries("South", new[] { 5d, 3d }), new PowerPointChartSeries("Total", new[] { 9d, 9d }) }))
                .DataLabels(showValue: false, showCategoryName: true)
                .SetSeriesDataLabelTemplateForPoint(0, 0, new OfficeChartDataLabelTemplate { ShowValue = true, LineColor = OfficeColor.Parse("0000FF") })
                .SetSeriesDataLabelForPoint(0, 1, showValue: true)
                .SetSeriesDataLabelTemplate(1, new OfficeChartDataLabelTemplate { ShowSeriesName = true, ShowCategoryName = false, Position = OfficeChartDataLabelPosition.Center })
                .SetSeriesDataLabelTemplate(2, new OfficeChartDataLabelTemplate { ShowValue = true, ShowCategoryName = false, Position = OfficeChartDataLabelPosition.Center })
                .DataLabelCallouts(lineColor: OfficeColor.Parse("C00000"));

            using PresentationDocument document = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            Assert.Empty(new OpenXmlValidator().Validate(document));
            C.DataLabels[] labels = document.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!
                .Descendants<C.BarChartSeries>().Select(series => series.GetFirstChild<C.DataLabels>()!).ToArray();
            static string? Line(DocumentFormat.OpenXml.OpenXmlElement owner) => owner.GetFirstChild<C.ChartShapeProperties>()?
                .GetFirstChild<A.Outline>()?.Descendants<A.RgbColorModelHex>().Single().Val!.Value;
            Assert.Equal("C00000", Line(labels[0]));
            Assert.Equal(C.DataLabelPositionValues.OutsideEnd, labels[0].GetFirstChild<C.DataLabelPosition>()!.Val!.Value);
            Assert.Equal(new[] { "0000FF", "C00000" }, labels[0].Elements<C.DataLabel>().Select(Line));
            Assert.All(labels[0].Elements<C.DataLabel>(), point => Assert.Contains("wedgeRectCallout", point.OuterXml));
            Assert.All(labels.Skip(1), own => {
                Assert.DoesNotContain("wedgeRectCallout", own.OuterXml);
                Assert.Null(Line(own));
                Assert.Equal(C.DataLabelPositionValues.Center, own.GetFirstChild<C.DataLabelPosition>()!.Val!.Value);
            });
        }

        [Fact]
        public void CalloutsForTheWholeChartKeepTheOutlineOfASeries() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddChart(new PowerPointChartData(new[] { "Q1", "Q2" }, new[] {
                    new PowerPointChartSeries("North", new[] { 4d, 6d }), new PowerPointChartSeries("South", new[] { 5d, 3d }) }))
                .DataLabels(showValue: true)
                .SetSeriesDataLabels(0, showValue: true)
                .SetSeriesDataLabelTemplate(1, new OfficeChartDataLabelTemplate { ShowValue = true, LineColor = OfficeColor.Parse("0000FF") })
                .DataLabelCallouts(lineColor: OfficeColor.Parse("C00000"))
                .SetSeriesDataLabels(0, showValue: true)
                .DataLabelCallouts(lineColor: OfficeColor.Parse("00B050"));

            using PresentationDocument document = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            C.DataLabels[] labels = document.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!
                .Descendants<C.BarChartSeries>().Select(series => series.GetFirstChild<C.DataLabels>()!).ToArray();
            Assert.All(labels, label => Assert.Contains("wedgeRectCallout", label.OuterXml));
            Assert.Equal(new[] { "00B050", "0000FF" }, labels.Select(label => label.GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!.Descendants<A.RgbColorModelHex>().Single().Val!.Value));
        }

        [Fact]
        public void CanApplySeriesDataLabelTemplate() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "North", "South", "West" },
                    new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) });
                var template = new OfficeChartDataLabelTemplate {
                    ShowValue = true,
                    ShowCategoryName = true,
                    Position = OfficeChartDataLabelPosition.OutsideEnd,
                    NumberFormat = "0.0",
                    Separator = " - ",
                    SourceLinked = false,
                    ShowLeaderLines = true,
                    LeaderLineColor = OfficeColor.Parse("C00000"),
                    LeaderLineWidth = OfficeLength.Points(0.75),
                    FontSize = OfficeLength.Points(9),
                    Bold = true,
                    FontFamily = "Calibri",
                    TextColor = OfficeColor.Parse("1F4E79"),
                    FillColor = OfficeColor.Parse("FFFFFF"),
                    LineColor = OfficeColor.Parse("1F4E79"),
                    LineWidth = OfficeLength.Points(0.5)
                };

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart(data);
                    chart.SetSeriesDataLabelTemplate(0, template);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .Elements<C.PieChartSeries>()
                        .Single()
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.True(labels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.0", labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.False(labels.GetFirstChild<C.NumberingFormat>()?.SourceLinked?.Value);
                    Assert.Equal(" - ", labels.GetFirstChild<C.Separator>()?.Text);
                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);

                    A.DefaultRunProperties? runProps = labels.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(900, runProps?.FontSize?.Value);
                    Assert.True(runProps?.Bold?.Value);
                    Assert.Equal("Calibri", runProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", runProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ChartShapeProperties? shapeProps = labels.GetFirstChild<C.ChartShapeProperties>();
                    Assert.Equal("FFFFFF", shapeProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    A.Outline? outline = shapeProps?.GetFirstChild<A.Outline>();
                    Assert.Equal("1F4E79", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.5d * 12700d), outline?.Width?.Value);

                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), leaderLineOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearSeriesLevelDataLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "Jan", "Feb", "Mar" },
                    new[] {
                        new PowerPointChartSeries("Revenue", new[] { 10d, 12d, 14d }),
                        new PowerPointChartSeries("Forecast", new[] { 11d, 13d, 15d })
                    });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddLineChart(data);
                    chart.DataLabels(showValue: true)
                        .SetSeriesDataLabelTemplate("Forecast", new OfficeChartDataLabelTemplate {
                            ShowValue = true,
                            ShowCategoryName = true,
                            Position = OfficeChartDataLabelPosition.Top,
                            Separator = " / ",
                            TextColor = OfficeColor.Parse("C00000"),
                            FontFamily = "Calibri",
                            FontSize = OfficeLength.Points(11),
                            Bold = true
                        })
                        .ClearSeriesDataLabels("Forecast");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.LineChart lineChart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.LineChart>()!;
                    Assert.NotNull(lineChart.GetFirstChild<C.DataLabels>());

                    C.LineChartSeries[] series = lineChart.Elements<C.LineChartSeries>().ToArray();
                    Assert.Equal(2, series.Length);
                    Assert.Null(series[0].GetFirstChild<C.DataLabels>());
                    Assert.Null(series[1].GetFirstChild<C.DataLabels>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleSeriesDataLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "Jan", "Feb", "Mar" },
                    new[] {
                        new PowerPointChartSeries("Revenue", new[] { 10d, 12d, 14d }),
                        new PowerPointChartSeries("Forecast", new[] { 11d, 13d, 15d })
                    });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddLineChart(data);
                    chart.DataLabels(showValue: true)
                        .SetSeriesDataLabelTextStyle("Forecast", fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("C00000"), fontFamily: "Calibri")
                        .SetSeriesDataLabelShapeStyle(1, fillColor: OfficeColor.Parse("FFF2CC"), lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(0.75))
                        .SetSeriesDataLabelLeaderLines("Forecast", showLeaderLines: true, lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(0.75))
                        .SetSeriesDataLabelSeparator(1, " / ");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.LineChartSeries[] series = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.LineChart>()!
                        .Elements<C.LineChartSeries>()
                        .ToArray();

                    Assert.Equal(2, series.Length);
                    Assert.Null(series[0].GetFirstChild<C.DataLabels>());

                    C.DataLabels labels = series[1].GetFirstChild<C.DataLabels>()!;
                    var children = series[1].ChildElements.ToList();
                    Assert.True(children.IndexOf(labels) < children.IndexOf(series[1].GetFirstChild<C.CategoryAxisData>()!));

                    A.DefaultRunProperties? runProps = labels.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(1100, runProps?.FontSize?.Value);
                    Assert.True(runProps?.Bold?.Value);
                    Assert.Equal("Calibri", runProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("C00000", runProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ChartShapeProperties? shapeProps = labels.GetFirstChild<C.ChartShapeProperties>();
                    Assert.NotNull(shapeProps);
                    Assert.Equal("FFF2CC", shapeProps!.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    A.Outline? outline = shapeProps.GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), outline?.Width?.Value);

                    Assert.Equal(" / ", labels.GetFirstChild<C.Separator>()?.Text);
                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);

                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), leaderLineOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanConfigureSeriesDataLabelsAndCallouts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "Jan", "Feb", "Mar" },
                    new[] {
                        new PowerPointChartSeries("Revenue", new[] { 10d, 12d, 14d }),
                        new PowerPointChartSeries("Forecast", new[] { 11d, 13d, 15d })
                    });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddLineChart(data);
                    chart.SetSeriesDataLabels("Forecast", showValue: true, showCategoryName: true, position: OfficeChartDataLabelPosition.Top,
                            numberFormat: "0.0", sourceLinked: false)
                        .SetSeriesDataLabelCallouts(0, enabled: true, lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(0.75));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.LineChartSeries[] series = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.LineChart>()!
                        .Elements<C.LineChartSeries>()
                        .ToArray();

                    Assert.Equal(2, series.Length);

                    C.DataLabels revenueLabels = series[0].GetFirstChild<C.DataLabels>()!;
                    Assert.True(revenueLabels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.False(revenueLabels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, revenueLabels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.True(revenueLabels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);
                    A.Outline? revenueLeaderOutline = revenueLabels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", revenueLeaderOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), revenueLeaderOutline?.Width?.Value);

                    C.DataLabels forecastLabels = series[1].GetFirstChild<C.DataLabels>()!;
                    Assert.True(forecastLabels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.True(forecastLabels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.False(forecastLabels.GetFirstChild<C.ShowSeriesName>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.Top, forecastLabels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.0", forecastLabels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.False(forecastLabels.GetFirstChild<C.NumberingFormat>()?.SourceLinked?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanConfigurePointLevelDataLabelOverrides() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "North", "South", "West" },
                    new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart(data);
                    chart.SetSeriesDataLabels(0, showValue: true, position: OfficeChartDataLabelPosition.BestFit, numberFormat: "0.0", sourceLinked: false)
                        .SetSeriesDataLabelSeparator(0, " - ")
                        .SetSeriesDataLabelLeaderLines(0, showLeaderLines: true, lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(0.75))
                        .SetSeriesDataLabelCalloutsForPoint(0, 1, enabled: true)
                        .SetSeriesDataLabelForPoint(0, 1, showValue: true, showCategoryName: true, position: OfficeChartDataLabelPosition.OutsideEnd,
                            numberFormat: "0.00", sourceLinked: false)
                        .SetSeriesDataLabelSeparatorForPoint(0, 1, " | ")
                        .SetSeriesDataLabelTextStyleForPoint(0, 1, fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("C00000"), fontFamily: "Calibri")
                        .SetSeriesDataLabelShapeStyleForPoint(0, 1, fillColor: OfficeColor.Parse("FFF2CC"), lineColor: OfficeColor.Parse("C00000"), lineWidth: OfficeLength.Points(0.75));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .Elements<C.PieChartSeries>()
                        .Single()
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.BestFit, labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.0", labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.Equal(" - ", labels.GetFirstChild<C.Separator>()?.Text);
                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);

                    C.DataLabel? pointLabel = labels.Elements<C.DataLabel>()
                        .FirstOrDefault(item => item.GetFirstChild<C.Index>()?.Val?.Value == 1U);
                    Assert.NotNull(pointLabel);
                    Assert.True(pointLabel!.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.True(pointLabel.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, pointLabel.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.00", pointLabel.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.Equal(" | ", pointLabel.GetFirstChild<C.Separator>()?.Text);

                    A.DefaultRunProperties? runProps = pointLabel.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(1100, runProps?.FontSize?.Value);
                    Assert.True(runProps?.Bold?.Value);
                    Assert.Equal("Calibri", runProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("C00000", runProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ChartShapeProperties? shapeProps = pointLabel.GetFirstChild<C.ChartShapeProperties>();
                    Assert.Equal("FFF2CC", shapeProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    A.Outline? outline = shapeProps?.GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), outline?.Width?.Value);

                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), leaderLineOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void PointLevelCalloutsEnableLeaderLinesWithoutSeriesSetup() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "North", "South", "West" },
                    new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart(data);
                    chart.SetSeriesDataLabelCalloutsForPoint(0, 1, enabled: true);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .Elements<C.PieChartSeries>()
                        .Single()
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);
                    Assert.NotNull(labels.GetFirstChild<C.LeaderLines>());

                    C.DataLabel pointLabel = labels.Elements<C.DataLabel>()
                        .Single(item => item.GetFirstChild<C.Index>()?.Val?.Value == 1U);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd,
                        pointLabel.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanApplyPointLevelDataLabelTemplate() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "North", "South", "West" },
                    new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) });
                var template = new OfficeChartDataLabelTemplate {
                    ShowValue = true,
                    ShowCategoryName = true,
                    Position = OfficeChartDataLabelPosition.OutsideEnd,
                    NumberFormat = "0.00",
                    Separator = " | ",
                    SourceLinked = false,
                    ShowLeaderLines = true,
                    LeaderLineColor = OfficeColor.Parse("C00000"),
                    LeaderLineWidth = OfficeLength.Points(0.75),
                    FontSize = OfficeLength.Points(11),
                    Bold = true,
                    FontFamily = "Calibri",
                    TextColor = OfficeColor.Parse("C00000"),
                    FillColor = OfficeColor.Parse("FFF2CC"),
                    LineColor = OfficeColor.Parse("C00000"),
                    LineWidth = OfficeLength.Points(0.75)
                };

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart(data);
                    chart.SetSeriesDataLabelTemplateForPoint(0, 1, template);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .Elements<C.PieChartSeries>()
                        .Single()
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowLeaderLines>()?.Val?.Value);
                    A.Outline? leaderLineOutline = labels.GetFirstChild<C.LeaderLines>()?
                        .GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", leaderLineOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), leaderLineOutline?.Width?.Value);

                    C.DataLabel? pointLabel = labels.Elements<C.DataLabel>()
                        .FirstOrDefault(item => item.GetFirstChild<C.Index>()?.Val?.Value == 1U);
                    Assert.NotNull(pointLabel);
                    Assert.True(pointLabel!.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.True(pointLabel.GetFirstChild<C.ShowCategoryName>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.OutsideEnd, pointLabel.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.00", pointLabel.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.False(pointLabel.GetFirstChild<C.NumberingFormat>()?.SourceLinked?.Value);
                    Assert.Equal(" | ", pointLabel.GetFirstChild<C.Separator>()?.Text);

                    A.DefaultRunProperties? runProps = pointLabel.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(1100, runProps?.FontSize?.Value);
                    Assert.True(runProps?.Bold?.Value);
                    Assert.Equal("Calibri", runProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("C00000", runProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ChartShapeProperties? shapeProps = pointLabel.GetFirstChild<C.ChartShapeProperties>();
                    Assert.Equal("FFF2CC", shapeProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    A.Outline? outline = shapeProps?.GetFirstChild<A.Outline>();
                    Assert.Equal("C00000", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(0.75d * 12700d), outline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearPointLevelDataLabelOverrides() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "North", "South", "West" },
                    new[] { new PowerPointChartSeries("Sales", new[] { 42d, 31d, 27d }) });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddPieChart(data);
                    chart.SetSeriesDataLabels(0, showValue: true, position: OfficeChartDataLabelPosition.BestFit, numberFormat: "0.0", sourceLinked: false)
                        .SetSeriesDataLabelTemplateForPoint(0, 1, new OfficeChartDataLabelTemplate {
                            ShowValue = true,
                            ShowCategoryName = true,
                            Position = OfficeChartDataLabelPosition.OutsideEnd,
                            NumberFormat = "0.00",
                            Separator = " | ",
                            FontSize = OfficeLength.Points(11),
                            Bold = true,
                            FontFamily = "Calibri",
                            TextColor = OfficeColor.Parse("C00000"),
                            FillColor = OfficeColor.Parse("FFF2CC"),
                            LineColor = OfficeColor.Parse("C00000"),
                            LineWidth = OfficeLength.Points(0.75)
                        })
                        .ClearSeriesDataLabelForPoint(0, 1);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.DataLabels labels = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.PieChart>()!
                        .Elements<C.PieChartSeries>()
                        .Single()
                        .GetFirstChild<C.DataLabels>()!;

                    Assert.True(labels.GetFirstChild<C.ShowValue>()?.Val?.Value);
                    Assert.Equal(C.DataLabelPositionValues.BestFit, labels.GetFirstChild<C.DataLabelPosition>()?.Val?.Value);
                    Assert.Equal("0.0", labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value);
                    Assert.False(labels.Elements<C.DataLabel>().Any());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanAddSeriesTrendlineToLineChart() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointChartData(
                    new[] { "Jan", "Feb", "Mar" },
                    new[] { new PowerPointChartSeries("Revenue", new[] { 12d, 18d, 15d }) });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddLineChart(data);
                    chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Polynomial, order: 2,
                            displayEquation: true, displayRSquared: true, color: OfficeColor.Parse("ED7D31"), width: OfficeLength.Points(1.5), intercept: 10) { Forward = 1.5, Backward = 0.5 })
                        .SetSeriesMarker(0, OfficeChartMarkerShape.Circle, size: OfficeLength.Points(7), fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("ED7D31"));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.LineChartSeries series = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.LineChart>()!
                        .Elements<C.LineChartSeries>()
                        .Single();

                    C.Marker? marker = series.GetFirstChild<C.Marker>();
                    C.Trendline? trendline = series.GetFirstChild<C.Trendline>();
                    Assert.NotNull(marker);
                    Assert.NotNull(trendline);
                    var children = series.ChildElements.ToList();
                    Assert.True(children.IndexOf(marker!) < children.IndexOf(trendline!));

                    Assert.Equal(C.TrendlineValues.Polynomial, trendline!.GetFirstChild<C.TrendlineType>()?.Val?.Value);
                    Assert.Equal((byte)2, trendline.GetFirstChild<C.PolynomialOrder>()?.Val?.Value);
                    Assert.Equal(1.5d, trendline.GetFirstChild<C.Forward>()?.Val?.Value);
                    Assert.Equal(0.5d, trendline.GetFirstChild<C.Backward>()?.Val?.Value);
                    Assert.Equal(10d, trendline.GetFirstChild<C.Intercept>()?.Val?.Value);
                    Assert.True(trendline.GetFirstChild<C.DisplayEquation>()?.Val?.Value);
                    Assert.True(trendline.GetFirstChild<C.DisplayRSquaredValue>()?.Val?.Value);

                    A.Outline? outline = trendline.GetFirstChild<C.ChartShapeProperties>()?.GetFirstChild<A.Outline>();
                    Assert.Equal("ED7D31", outline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal((int)Math.Round(1.5d * 12700d), outline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearSeriesTrendlineByName() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                var data = new PowerPointScatterChartData(new[] {
                    new PowerPointScatterChartSeries("Revenue", new[] { 1d, 2d, 3d }, new[] { 10d, 15d, 12d })
                });

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart(data);
                    chart.SetSeriesTrendline("Revenue", new OfficeChartTrendline(OfficeChartTrendlineType.Linear, color: OfficeColor.Parse("5B9BD5"), width: OfficeLength.Points(2)))
                        .SetSeriesTrendline("Revenue", null);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator();
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.ScatterChartSeries series = chartPart.ChartSpace.GetFirstChild<C.Chart>()!
                        .GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.ScatterChart>()!
                        .Elements<C.ScatterChartSeries>()
                        .Single();

                    Assert.Null(series.GetFirstChild<C.Trendline>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        private static string CreateTempFilePath(string extension) {
            string path = Path.GetTempFileName();
            File.Delete(path);
            return Path.ChangeExtension(path, extension);
        }
    }
}
