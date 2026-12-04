using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public class PowerPointChartAxisFormatTests {
        [Fact]
        public void CanSetAxisNumberFormats() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisNumberFormat("0")
                        .ValueAxisNumberFormat("#,##0.00");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    C.NumberingFormat? categoryFormat = chart.PlotArea!
                        .GetFirstChild<C.CategoryAxis>()?
                        .GetFirstChild<C.NumberingFormat>();
                    Assert.NotNull(categoryFormat);
                    Assert.Equal("0", categoryFormat!.FormatCode!.Value);
                    Assert.False(categoryFormat.SourceLinked!.Value);

                    C.NumberingFormat? valueFormat = chart.PlotArea!
                        .GetFirstChild<C.ValueAxis>()?
                        .GetFirstChild<C.NumberingFormat>();
                    Assert.NotNull(valueFormat);
                    Assert.Equal("#,##0.00", valueFormat!.FormatCode!.Value);
                    Assert.False(valueFormat.SourceLinked!.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleAxisTitles() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisTitle("Quarter")
                        .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .ValueAxisTitle("Revenue")
                        .ValueAxisTitleTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("C55A11"), fontFamily: "Arial");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    A.RunProperties? categoryRunProps = chart.PlotArea!
                        .GetFirstChild<C.CategoryAxis>()?
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Equal(1100, categoryRunProps?.FontSize?.Value);
                    Assert.True(categoryRunProps?.Bold?.Value);
                    Assert.Equal("Calibri", categoryRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", categoryRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    A.RunProperties? valueRunProps = chart.PlotArea!
                        .GetFirstChild<C.ValueAxis>()?
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Equal(1000, valueRunProps?.FontSize?.Value);
                    Assert.True(valueRunProps?.Italic?.Value);
                    Assert.Equal("Arial", valueRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("C55A11", valueRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearAxisTitleStyles() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisTitle("Quarter")
                        .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .ValueAxisTitle("Revenue")
                        .ValueAxisTitleTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("C55A11"), fontFamily: "Arial")
                        .ClearCategoryAxisTitleTextStyle()
                        .ClearValueAxisTitleTextStyle();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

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

                    A.RunProperties? categoryRunProps = chart.PlotArea!
                        .GetFirstChild<C.CategoryAxis>()?
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Null(categoryRunProps?.FontSize?.Value);
                    Assert.Null(categoryRunProps?.Bold?.Value);
                    Assert.Null(categoryRunProps?.GetFirstChild<A.LatinFont>());
                    Assert.Null(categoryRunProps?.GetFirstChild<A.SolidFill>());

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

                    A.RunProperties? valueRunProps = chart.PlotArea!
                        .GetFirstChild<C.ValueAxis>()?
                        .GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Null(valueRunProps?.FontSize?.Value);
                    Assert.Null(valueRunProps?.Italic?.Value);
                    Assert.Null(valueRunProps?.GetFirstChild<A.LatinFont>());
                    Assert.Null(valueRunProps?.GetFirstChild<A.SolidFill>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleAxisLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisLabelTextStyle(fontSize: OfficeLength.Points(9), bold: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri")
                        .ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Arial");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    A.DefaultRunProperties? categoryRunProps = chart.PlotArea!
                        .GetFirstChild<C.CategoryAxis>()?
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(900, categoryRunProps?.FontSize?.Value);
                    Assert.True(categoryRunProps?.Bold?.Value);
                    Assert.Equal("Calibri", categoryRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("404040", categoryRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    A.DefaultRunProperties? valueRunProps = chart.PlotArea!
                        .GetFirstChild<C.ValueAxis>()?
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(1000, valueRunProps?.FontSize?.Value);
                    Assert.True(valueRunProps?.Italic?.Value);
                    Assert.Equal("Arial", valueRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", valueRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearAxisLabelStyles() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisLabelTextStyle(fontSize: OfficeLength.Points(9), bold: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri")
                        .ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Arial")
                        .ClearCategoryAxisLabelTextStyle()
                        .ClearValueAxisLabelTextStyle();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    A.DefaultRunProperties? categoryRunProps = chart.PlotArea!
                        .GetFirstChild<C.CategoryAxis>()?
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal((int)(OfficeTheme.Default.ChartStyle.AxisFontSize.ToPoints() * 100D), categoryRunProps?.FontSize?.Value);
                    Assert.Null(categoryRunProps?.Bold?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisFont.Family, categoryRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisTextColor.Resolve(OfficeTheme.Default).ToRgbHex(),
                        categoryRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    A.DefaultRunProperties? valueRunProps = chart.PlotArea!
                        .GetFirstChild<C.ValueAxis>()?
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal((int)(OfficeTheme.Default.ChartStyle.AxisFontSize.ToPoints() * 100D), valueRunProps?.FontSize?.Value);
                    Assert.Null(valueRunProps?.Italic?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisFont.Family, valueRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisTextColor.Resolve(OfficeTheme.Default).ToRgbHex(),
                        valueRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetAxisLabelRotationAndTickPositions() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisLabelRotation(45)
                        .CategoryAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.High)
                        .ValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.Low);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.PlotArea plotArea = chart.PlotArea!;

                    C.CategoryAxis categoryAxis = plotArea.GetFirstChild<C.CategoryAxis>()!;
                    int? rotation = categoryAxis.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.BodyProperties>()?
                        .Rotation?.Value;
                    Assert.Equal(2700000, rotation);
                    Assert.Equal(C.TickLabelPositionValues.High, categoryAxis.GetFirstChild<C.TickLabelPosition>()?.Val?.Value);

                    C.ValueAxis valueAxis = plotArea.GetFirstChild<C.ValueAxis>()!;
                    Assert.Equal(C.TickLabelPositionValues.Low, valueAxis.GetFirstChild<C.TickLabelPosition>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetAxisGridlines() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("D9D9D9"), lineWidth: OfficeLength.Points(0.5))
                        .ValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.PlotArea plotArea = chart.PlotArea!;

                    C.CategoryAxis categoryAxis = plotArea.GetFirstChild<C.CategoryAxis>()!;
                    C.MajorGridlines? categoryMajor = categoryAxis.GetFirstChild<C.MajorGridlines>();
                    Assert.NotNull(categoryMajor);
                    Assert.Null(categoryAxis.GetFirstChild<C.MinorGridlines>());

                    C.ValueAxis valueAxis = plotArea.GetFirstChild<C.ValueAxis>()!;
                    C.MajorGridlines? major = valueAxis.GetFirstChild<C.MajorGridlines>();
                    C.MinorGridlines? minor = valueAxis.GetFirstChild<C.MinorGridlines>();
                    Assert.NotNull(major);
                    Assert.NotNull(minor);

                    A.Outline? majorOutline = major!.GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C0C0C0", majorOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal(9525, majorOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetAxisScaleAndCrossing() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisReverseOrder()
                        .ValueAxisScale(minimum: 0, maximum: 100, majorUnit: 25, minorUnit: 5, reverseOrder: true)
                        .ValueAxisCrossing(OfficeChartAxisCrossingPosition.Maximum)
                        .CategoryAxisCrossing(OfficeChartAxisCrossingPosition.Minimum);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.PlotArea plotArea = chart.PlotArea!;

                    C.CategoryAxis categoryAxis = plotArea.GetFirstChild<C.CategoryAxis>()!;
                    C.Scaling? categoryScaling = categoryAxis.GetFirstChild<C.Scaling>();
                    Assert.Equal(C.OrientationValues.MaxMin, categoryScaling?.GetFirstChild<C.Orientation>()?.Val?.Value);
                    Assert.Equal(C.CrossesValues.Minimum, categoryAxis.GetFirstChild<C.Crosses>()?.Val?.Value);

                    C.ValueAxis valueAxis = plotArea.GetFirstChild<C.ValueAxis>()!;
                    C.Scaling? valueScaling = valueAxis.GetFirstChild<C.Scaling>();
                    Assert.Equal(0d, (double?)valueScaling?.GetFirstChild<C.MinAxisValue>()?.Val?.Value);
                    Assert.Equal(100d, (double?)valueScaling?.GetFirstChild<C.MaxAxisValue>()?.Val?.Value);
                    Assert.Equal(C.OrientationValues.MaxMin, valueScaling?.GetFirstChild<C.Orientation>()?.Val?.Value);
                    Assert.Equal(25d, (double?)valueAxis.GetFirstChild<C.MajorUnit>()?.Val?.Value);
                    Assert.Equal(5d, (double?)valueAxis.GetFirstChild<C.MinorUnit>()?.Val?.Value);
                    Assert.Equal(C.CrossesValues.Maximum, valueAxis.GetFirstChild<C.Crosses>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetValueAxisCrossingAtValue() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.ValueAxisCrossing(OfficeChartAxisCrossingPosition.AutoZero, crossesAt: 2.5);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis valueAxis = chart.PlotArea!.GetFirstChild<C.ValueAxis>()!;

                    Assert.Equal(2.5d, (double?)valueAxis.GetFirstChild<C.CrossesAt>()?.Val?.Value);
                    Assert.Null(valueAxis.GetFirstChild<C.Crosses>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleScatterAxisLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisLabelTextStyle(fontSize: OfficeLength.Points(9), bold: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri")
                        .ScatterYAxisLabelTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Arial");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();
                    Assert.Equal(2, axes.Length);

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    A.DefaultRunProperties? xAxisRunProps = xAxis
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(900, xAxisRunProps?.FontSize?.Value);
                    Assert.True(xAxisRunProps?.Bold?.Value);
                    Assert.Equal("Calibri", xAxisRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("404040", xAxisRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    A.DefaultRunProperties? yAxisRunProps = yAxis
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal(1000, yAxisRunProps?.FontSize?.Value);
                    Assert.True(yAxisRunProps?.Italic?.Value);
                    Assert.Equal("Arial", yAxisRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal("1F4E79", yAxisRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanStyleAndClearScatterAxisText() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisTitle("Month")
                        .ScatterYAxisTitle("Revenue")
                        .ScatterXAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .ScatterYAxisTitleTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("C55A11"), fontFamily: "Arial")
                        .ScatterXAxisLabelTextStyle(fontSize: OfficeLength.Points(9), bold: true, color: OfficeColor.Parse("404040"), fontFamily: "Calibri")
                        .ScatterYAxisLabelTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Arial")
                        .ClearScatterXAxisTitleTextStyle()
                        .ClearScatterYAxisTitleTextStyle()
                        .ClearScatterXAxisLabelTextStyle()
                        .ClearScatterYAxisLabelTextStyle();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();
                    Assert.Equal(2, axes.Length);

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);

                    string? xAxisTitle = xAxis.GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Month", xAxisTitle);

                    A.RunProperties? xAxisTitleRunProps = xAxis.GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Null(xAxisTitleRunProps?.FontSize?.Value);
                    Assert.Null(xAxisTitleRunProps?.Bold?.Value);
                    Assert.Null(xAxisTitleRunProps?.GetFirstChild<A.LatinFont>());
                    Assert.Null(xAxisTitleRunProps?.GetFirstChild<A.SolidFill>());

                    string? yAxisTitle = yAxis.GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Revenue", yAxisTitle);

                    A.RunProperties? yAxisTitleRunProps = yAxis.GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.RunProperties>();
                    Assert.Null(yAxisTitleRunProps?.FontSize?.Value);
                    Assert.Null(yAxisTitleRunProps?.Italic?.Value);
                    Assert.Null(yAxisTitleRunProps?.GetFirstChild<A.LatinFont>());
                    Assert.Null(yAxisTitleRunProps?.GetFirstChild<A.SolidFill>());

                    A.DefaultRunProperties? xAxisLabelRunProps = xAxis
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal((int)(OfficeTheme.Default.ChartStyle.AxisFontSize.ToPoints() * 100D), xAxisLabelRunProps?.FontSize?.Value);
                    Assert.Null(xAxisLabelRunProps?.Bold?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisFont.Family, xAxisLabelRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisTextColor.Resolve(OfficeTheme.Default).ToRgbHex(),
                        xAxisLabelRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);

                    A.DefaultRunProperties? yAxisLabelRunProps = yAxis
                        .GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.ParagraphProperties>()?
                        .GetFirstChild<A.DefaultRunProperties>();
                    Assert.Equal((int)(OfficeTheme.Default.ChartStyle.AxisFontSize.ToPoints() * 100D), yAxisLabelRunProps?.FontSize?.Value);
                    Assert.Null(yAxisLabelRunProps?.Italic?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisFont.Family, yAxisLabelRunProps?.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
                    Assert.Equal(OfficeTheme.Default.ChartStyle.AxisTextColor.Resolve(OfficeTheme.Default).ToRgbHex(),
                        yAxisLabelRunProps?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetValueAxisCrossBetweenAndDisplayUnits() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.ValueAxisCrossBetween(OfficeChartAxisCrossBetween.Between)
                        .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands USD", showLabel: true);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis valueAxis = chart.PlotArea!.GetFirstChild<C.ValueAxis>()!;

                    Assert.Equal(C.CrossBetweenValues.Between, valueAxis.GetFirstChild<C.CrossBetween>()?.Val?.Value);

                    C.DisplayUnits? displayUnits = valueAxis.GetFirstChild<C.DisplayUnits>();
                    Assert.NotNull(displayUnits);
                    Assert.Equal(C.BuiltInUnitValues.Thousands, displayUnits!.GetFirstChild<C.BuiltInUnit>()?.Val?.Value);

                    C.DisplayUnitsLabel? displayLabel = displayUnits.GetFirstChild<C.DisplayUnitsLabel>();
                    Assert.NotNull(displayLabel);
                    Assert.Equal("Thousands USD", displayLabel!.GetFirstChild<C.ChartText>()?.InnerText);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearValueAxisDisplayUnits() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands USD", showLabel: true)
                        .ClearValueAxisDisplayUnits();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis valueAxis = chart.PlotArea!.GetFirstChild<C.ValueAxis>()!;
                    Assert.Null(valueAxis.GetFirstChild<C.DisplayUnits>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetScatterAxisGridlines() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("D9D9D9"), lineWidth: OfficeLength.Points(0.5))
                        .ScatterYAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    Assert.NotNull(xAxis.GetFirstChild<C.MajorGridlines>());
                    Assert.Null(xAxis.GetFirstChild<C.MinorGridlines>());

                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    C.MajorGridlines? yMajor = yAxis.GetFirstChild<C.MajorGridlines>();
                    C.MinorGridlines? yMinor = yAxis.GetFirstChild<C.MinorGridlines>();
                    Assert.NotNull(yMajor);
                    Assert.NotNull(yMinor);

                    A.Outline? yMajorOutline = yMajor!.GetFirstChild<C.ChartShapeProperties>()?
                        .GetFirstChild<A.Outline>();
                    Assert.Equal("C0C0C0", yMajorOutline?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value);
                    Assert.Equal(9525, yMajorOutline?.Width?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearAxisGridlines() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.CategoryAxisGridlines(showMajor: true, lineColor: OfficeColor.Parse("D9D9D9"), lineWidth: OfficeLength.Points(0.5))
                        .ValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                        .ClearCategoryAxisGridlines()
                        .ClearValueAxisGridlines();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.CategoryAxis categoryAxis = chart.PlotArea!.GetFirstChild<C.CategoryAxis>()!;
                    C.ValueAxis valueAxis = chart.PlotArea.GetFirstChild<C.ValueAxis>()!;

                    Assert.Null(categoryAxis.GetFirstChild<C.MajorGridlines>());
                    Assert.Null(categoryAxis.GetFirstChild<C.MinorGridlines>());
                    Assert.Null(valueAxis.GetFirstChild<C.MajorGridlines>());
                    Assert.Null(valueAxis.GetFirstChild<C.MinorGridlines>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetScatterAxisLabelRotationAndTickPositions() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisLabelRotation(45)
                        .ScatterYAxisLabelRotation(-30)
                        .ScatterXAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.Low)
                        .ScatterYAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.High);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();
                    Assert.Equal(2, axes.Length);

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    Assert.Equal(2700000, xAxis.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.BodyProperties>()?
                        .Rotation?.Value);
                    Assert.Equal(C.TickLabelPositionValues.Low, xAxis.GetFirstChild<C.TickLabelPosition>()?.Val?.Value);

                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    Assert.Equal(-1800000, yAxis.GetFirstChild<C.TextProperties>()?
                        .GetFirstChild<A.BodyProperties>()?
                        .Rotation?.Value);
                    Assert.Equal(C.TickLabelPositionValues.High, yAxis.GetFirstChild<C.TickLabelPosition>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetScatterAxisDisplayUnits() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisDisplayUnits(OfficeChartDisplayUnit.Hundreds, "Hundreds X", showLabel: true)
                        .ScatterYAxisDisplayUnits(1000d, "Thousands Y", showLabel: true);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    C.DisplayUnits? xDisplayUnits = xAxis.GetFirstChild<C.DisplayUnits>();
                    Assert.NotNull(xDisplayUnits);
                    Assert.Equal(C.BuiltInUnitValues.Hundreds, xDisplayUnits!.GetFirstChild<C.BuiltInUnit>()?.Val?.Value);
                    Assert.Equal("Hundreds X", xDisplayUnits.GetFirstChild<C.DisplayUnitsLabel>()?.GetFirstChild<C.ChartText>()?.InnerText);

                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    C.DisplayUnits? yDisplayUnits = yAxis.GetFirstChild<C.DisplayUnits>();
                    Assert.NotNull(yDisplayUnits);
                    Assert.Equal(1000d, (double?)yDisplayUnits!.GetFirstChild<C.CustomDisplayUnit>()?.Val?.Value);
                    Assert.Equal("Thousands Y", yDisplayUnits.GetFirstChild<C.DisplayUnitsLabel>()?.GetFirstChild<C.ChartText>()?.InnerText);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearScatterAxisDisplayUnits() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisDisplayUnits(OfficeChartDisplayUnit.Hundreds, "Hundreds X", showLabel: true)
                        .ScatterYAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands Y", showLabel: true)
                        .ClearScatterXAxisDisplayUnits()
                        .ClearScatterYAxisDisplayUnits();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();

                    Assert.Null(axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom)
                        .GetFirstChild<C.DisplayUnits>());
                    Assert.Null(axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left)
                        .GetFirstChild<C.DisplayUnits>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetScatterAxisTitlesAndFormats() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisTitle("Month")
                        .ScatterYAxisTitle("Revenue")
                        .ScatterXAxisNumberFormat("0.0")
                        .ScatterYAxisNumberFormat("#,##0.00");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;

                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();
                    Assert.Equal(2, axes.Length);

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);

                    string? xAxisTitle = xAxis.GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Month", xAxisTitle);

                    string? yAxisTitle = yAxis.GetFirstChild<C.Title>()?
                        .GetFirstChild<C.ChartText>()?
                        .GetFirstChild<C.RichText>()?
                        .GetFirstChild<A.Paragraph>()?
                        .GetFirstChild<A.Run>()?
                        .GetFirstChild<A.Text>()?
                        .Text;
                    Assert.Equal("Revenue", yAxisTitle);

                    C.NumberingFormat? xAxisFormat = xAxis.GetFirstChild<C.NumberingFormat>();
                    Assert.NotNull(xAxisFormat);
                    Assert.Equal("0.0", xAxisFormat!.FormatCode!.Value);
                    Assert.False(xAxisFormat.SourceLinked!.Value);

                    C.NumberingFormat? yAxisFormat = yAxis.GetFirstChild<C.NumberingFormat>();
                    Assert.NotNull(yAxisFormat);
                    Assert.Equal("#,##0.00", yAxisFormat!.FormatCode!.Value);
                    Assert.False(yAxisFormat.SourceLinked!.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ScatterAxisTitlesAndFormats_AreIgnoredForNonScatterCharts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddChart();
                    chart.ScatterXAxisTitle("Ignored X")
                        .ScatterYAxisTitle("Ignored Y")
                        .ScatterXAxisNumberFormat("0.0")
                        .ScatterYAxisNumberFormat("#,##0.00");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.PlotArea plotArea = chart.PlotArea!;

                    Assert.Null(plotArea.GetFirstChild<C.CategoryAxis>()?.GetFirstChild<C.Title>());

                    C.ValueAxis valueAxis = plotArea.GetFirstChild<C.ValueAxis>()!;
                    Assert.Null(valueAxis.GetFirstChild<C.Title>());
                    C.NumberingFormat? valueAxisFormat = valueAxis.GetFirstChild<C.NumberingFormat>();
                    Assert.False(valueAxisFormat?.FormatCode?.Value == "#,##0.00" && valueAxisFormat.SourceLinked?.Value == false);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetScatterAxisScale() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisScale(minimum: 1, maximum: 10, majorUnit: 1, logScale: true)
                        .ScatterYAxisScale(minimum: 0, maximum: 6, majorUnit: 1);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.PlotArea plotArea = chart.PlotArea!;

                    C.ValueAxis xAxis = plotArea.Elements<C.ValueAxis>()
                        .Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    C.Scaling? xScaling = xAxis.GetFirstChild<C.Scaling>();
                    Assert.Equal(1d, (double?)xScaling?.GetFirstChild<C.MinAxisValue>()?.Val?.Value);
                    Assert.Equal(10d, (double?)xScaling?.GetFirstChild<C.MaxAxisValue>()?.Val?.Value);
                    Assert.Equal(10d, (double?)xScaling?.GetFirstChild<C.LogBase>()?.Val?.Value);
                    Assert.Equal(1d, (double?)xAxis.GetFirstChild<C.MajorUnit>()?.Val?.Value);

                    C.ValueAxis yAxis = plotArea.Elements<C.ValueAxis>()
                        .Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    C.Scaling? yScaling = yAxis.GetFirstChild<C.Scaling>();
                    Assert.Equal(0d, (double?)yScaling?.GetFirstChild<C.MinAxisValue>()?.Val?.Value);
                    Assert.Equal(6d, (double?)yScaling?.GetFirstChild<C.MaxAxisValue>()?.Val?.Value);
                    Assert.Equal(1d, (double?)yAxis.GetFirstChild<C.MajorUnit>()?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ScatterAxisScale_RejectsNonFiniteValues() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();

                    Assert.Throws<ArgumentOutOfRangeException>(() =>
                        chart.ScatterXAxisScale(minimum: double.PositiveInfinity));
                    Assert.Throws<ArgumentOutOfRangeException>(() =>
                        chart.ScatterXAxisScale(majorUnit: double.NaN));
                    Assert.Throws<ArgumentOutOfRangeException>(() =>
                        chart.ScatterYAxisScale(minorUnit: double.PositiveInfinity));
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ScatterAxisScale_RejectsContradictorySequentialBounds() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisScale(maximum: 5);

                    Assert.Throws<ArgumentException>(() =>
                        chart.ScatterXAxisScale(minimum: 10));
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ScatterXAxisCrossing_RejectsNonPositiveOnLogScale() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisScale(minimum: 1, maximum: 10, logScale: true);

                    Assert.Throws<ArgumentOutOfRangeException>(() =>
                        chart.ScatterXAxisCrossing(OfficeChartAxisCrossingPosition.AutoZero, crossesAt: 0));
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetScatterYAxisCrossing() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterYAxisCrossing(crossesAt: 2d);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.PlotArea plotArea = chart.PlotArea!;

                    C.ValueAxis yAxis = plotArea.Elements<C.ValueAxis>()
                        .Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    Assert.Equal(2d, (double?)yAxis.GetFirstChild<C.CrossesAt>()?.Val?.Value);
                    Assert.Null(yAxis.GetFirstChild<C.Crosses>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanClearScatterAxisGridlines() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart chart = slide.AddScatterChart();
                    chart.ScatterXAxisGridlines(showMajor: true, lineColor: OfficeColor.Parse("D9D9D9"), lineWidth: OfficeLength.Points(0.5))
                        .ScatterYAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                        .ClearScatterXAxisGridlines()
                        .ClearScatterYAxisGridlines();
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    ChartPart chartPart = document.PresentationPart!.SlideParts.First().ChartParts.First();
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(chartPart.ChartSpace));

                    C.Chart chart = chartPart.ChartSpace.GetFirstChild<C.Chart>()!;
                    C.ValueAxis[] axes = chart.PlotArea!
                        .Elements<C.ValueAxis>()
                        .ToArray();

                    C.ValueAxis xAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom);
                    Assert.Null(xAxis.GetFirstChild<C.MajorGridlines>());
                    Assert.Null(xAxis.GetFirstChild<C.MinorGridlines>());

                    C.ValueAxis yAxis = axes.Single(axis => axis.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
                    Assert.Null(yAxis.GetFirstChild<C.MajorGridlines>());
                    Assert.Null(yAxis.GetFirstChild<C.MinorGridlines>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CombinedAxisMutationsValidateChartParts() {
            string filePath = CreateTempFilePath(".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide barSlide = presentation.AddSlide();
                    PowerPointChart barChart = barSlide.AddChart();
                    barChart.Title("Axis Stress")
                        .CategoryAxisTitle("Quarter")
                        .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .CategoryAxisNumberFormat("0")
                        .CategoryAxisLabelRotation(35)
                        .CategoryAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.High)
                        .CategoryAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("D9D9D9"), lineWidth: OfficeLength.Points(0.5))
                        .CategoryAxisReverseOrder()
                        .CategoryAxisCrossing(OfficeChartAxisCrossingPosition.Minimum)
                        .ValueAxisTitle("Revenue")
                        .ValueAxisTitleTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("C55A11"), fontFamily: "Arial")
                        .ValueAxisNumberFormat("#,##0.00")
                        .ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(10), color: OfficeColor.Parse("404040"), fontFamily: "Aptos")
                        .ValueAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                        .ValueAxisScale(minimum: 0, maximum: 100, majorUnit: 25, minorUnit: 5)
                        .ValueAxisCrossing(OfficeChartAxisCrossingPosition.Maximum)
                        .ValueAxisCrossBetween(OfficeChartAxisCrossBetween.Between)
                        .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands USD", showLabel: true);

                    PowerPointSlide scatterSlide = presentation.AddSlide();
                    PowerPointChart scatterChart = scatterSlide.AddScatterChart();
                    scatterChart.ScatterXAxisTitle("Month")
                        .ScatterXAxisTitleTextStyle(fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("1F4E79"), fontFamily: "Calibri")
                        .ScatterXAxisNumberFormat("0.0")
                        .ScatterXAxisLabelTextStyle(fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("404040"), fontFamily: "Aptos")
                        .ScatterXAxisLabelRotation(45)
                        .ScatterXAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.Low)
                        .ScatterXAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("D9D9D9"), lineWidth: OfficeLength.Points(0.5))
                        .ScatterXAxisScale(minimum: 1, maximum: 10, majorUnit: 1)
                        .ScatterXAxisCrossing(OfficeChartAxisCrossingPosition.AutoZero, crossesAt: 2d)
                        .ScatterXAxisDisplayUnits(OfficeChartDisplayUnit.Hundreds, "Hundreds X", showLabel: true)
                        .ScatterYAxisTitle("Revenue")
                        .ScatterYAxisTitleTextStyle(fontSize: OfficeLength.Points(10), italic: true, color: OfficeColor.Parse("C55A11"), fontFamily: "Arial")
                        .ScatterYAxisNumberFormat("#,##0.00")
                        .ScatterYAxisLabelTextStyle(fontSize: OfficeLength.Points(10), color: OfficeColor.Parse("1F4E79"), fontFamily: "Aptos")
                        .ScatterYAxisLabelRotation(-30)
                        .ScatterYAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.High)
                        .ScatterYAxisGridlines(showMajor: true, showMinor: true, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                        .ScatterYAxisScale(minimum: 0, maximum: 6, majorUnit: 1)
                        .ScatterYAxisCrossing(crossesAt: 3d)
                        .ScatterYAxisDisplayUnits(1000d, "Thousands Y", showLabel: true);

                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    OpenXmlValidator validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    ChartPart[] chartParts = document.PresentationPart!.SlideParts
                        .SelectMany(slidePart => slidePart.ChartParts)
                        .ToArray();

                    Assert.Equal(2, chartParts.Length);
                    foreach (ChartPart chartPart in chartParts) {
                        Assert.Empty(validator.Validate(chartPart.ChartSpace));
                    }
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
