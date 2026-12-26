using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

/// <summary>Charts written with the formatting Excel, Word and PowerPoint apply by default.</summary>
public sealed class PowerPointChartOfficeDefaultsTests {
    private const string Accent1Line = "<c:spPr><a:ln w=\"28575\" cap=\"rnd\"><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>";
    private const string ExcelChartArea = "<c:spPr><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill><a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/></a:schemeClr></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>";
    private const string SeriesLabels = "<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>" +
        "<c:txPr><a:bodyPr rot=\"0\" spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" lIns=\"38100\" tIns=\"19050\" rIns=\"38100\" bIns=\"19050\" anchor=\"ctr\" anchorCtr=\"1\"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"900\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\" baseline=\"0\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"75000\"/><a:lumOff val=\"25000\"/></a:schemeClr></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>" +
        "<c:dLblPos val=\"outEnd\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/>" +
        "<c:extLst><c:ext uri=\"{CE6537A1-D6FC-4f65-9D91-7224C49458BB}\" xmlns:c15=\"http://schemas.microsoft.com/office/drawing/2012/chart\"><c15:showLeaderLines val=\"1\"/><c15:leaderLines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill></a:ln></c:spPr></c15:leaderLines></c:ext></c:extLst></c:dLbls>";

    [Fact]
    public void LineSeriesWithRoundCapsAreDrawnWithRoundCaps() {
        string svg = RenderSvg(CategoryChart("lineChart", "<c:grouping val=\"standard\"/>", Accent1Line + "<c:marker><c:symbol val=\"none\"/></c:marker>"),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains("stroke-linecap=\"round\"", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void PieWithOfficeChartAreaOutlineIsDrawn() {
        string plot = "<c:pieChart><c:varyColors val=\"1\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>" + SeriesName() + Categories() + Values() +
            "</c:ser><c:firstSliceAng val=\"0\"/></c:pieChart>";

        RenderSvg(ChartSpace(plot, ExcelChartArea), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
    }

    [Fact]
    public void ScatterAxisTitlesOfSeveralLinesAreDrawnInStrictMode() {
        const string title = "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Speed</a:t></a:r></a:p><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>per hour</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";

        string svg = RenderSvg(ScatterChart(title), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains("Speed", svg, StringComparison.Ordinal);
        Assert.Contains("per hour", svg, StringComparison.Ordinal);
    }

    // The renderer cannot express these, but they never kept a scatter chart out of a strict export.
    [Theory]
    [InlineData("<c:roundedCorners val=\"0\"/>", "<c:roundedCorners val=\"1\"/>")]
    [InlineData("<c:crossAx val=\"2\"/>", "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"1400\"/></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr><c:crossAx val=\"2\"/>")]
    public void ScatterFormattingThatCannotBeDrawnIsReportedInStrictMode(string plain, string formatted) {
        RenderSvg(ScatterChart(string.Empty).Replace(plain, formatted), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // Office leaves the choice of a date axis to c:auto, which can differ between the two category axes of a chart.
    [Fact]
    public void AutomaticDatesOnOneOfTwoOrdinaryAxesAreDrawnInStrictMode() {
        string dates = "<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$3</c:f><c:numCache><c:formatCode>m/d/yyyy</c:formatCode><c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>45352</c:v></c:pt><c:pt idx=\"1\"><c:v>45355</c:v></c:pt></c:numCache></c:numRef></c:cat>";
        string chart = CategoryChart("lineChart", "<c:grouping val=\"standard\"/>", string.Empty).Replace(Categories(), dates);
        string Pick(string start, string end) => chart.Substring(chart.IndexOf(start, StringComparison.Ordinal), chart.IndexOf(end, StringComparison.Ordinal) + end.Length - chart.IndexOf(start, StringComparison.Ordinal));
        string Secondary(string xml) => xml.Replace("Id val=\"1\"", "Id val=\"3\"").Replace("Id val=\"2\"", "Id val=\"4\"").Replace("crossAx val=\"1\"", "crossAx val=\"3\"").Replace("crossAx val=\"2\"", "crossAx val=\"4\"");
        string group = Pick("<c:lineChart>", "</c:lineChart>"), axes = Pick("<c:catAx>", "</c:valAx>");
        string both = chart.Replace(group, group + Secondary(group).Replace("idx val=\"0\"/><c:order val=\"0\"", "idx val=\"1\"/><c:order val=\"1\""))
            .Replace(axes, axes + Secondary(axes).Replace("delete val=\"0\"/><c:axPos val=\"b\"", "delete val=\"1\"/><c:axPos val=\"b\"").Replace("axPos val=\"l\"", "axPos val=\"r\"").Replace("auto val=\"1\"", "auto val=\"0\""));

        // The points after the last date have no place on the axis, which keeps the days between the two dates.
        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);
        AssertDrawn(diagnostics);
        Assert.Contains("3/2/2024", svg, StringComparison.Ordinal);
        Assert.DoesNotContain("Category 3", svg, StringComparison.Ordinal);

        RenderSvg(both, OfficeChartFidelity.Strict, out diagnostics);
        AssertDrawn(diagnostics);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Message.Contains("primary category axis"));
    }

    // PowerPoint labels a missing point drawn as zero with General, and General numbers from 1E11 on in scientific notation.
    [Theory]
    [InlineData("0.00", "0.3", "0.6", "0.60", "0")]
    [InlineData("General", "123456789012", "99999999999", "99999999999", "1.23457E+11")]
    public void LinkedDataLabelsShowLargeAndMissingPointsLikeOffice(string format, string first, string last, string expected, string other) {
        string source = "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>" + format + "</c:formatCode><c:ptCount val=\"3\"/><c:pt idx=\"0\"><c:v>" + first +
            "</c:v></c:pt><c:pt idx=\"2\"><c:v>" + last + "</c:v></c:pt></c:numCache></c:numRef></c:val>";
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty).Replace(Values(), source)
            .Replace("<c:plotVisOnly val=\"1\"/>", "<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"zero\"/>").Replace("<c:cat>",
            "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls><c:cat>");
        int axis = chart.IndexOf("<c:valAx>", StringComparison.Ordinal);
        chart = chart.Substring(0, axis) + System.Text.RegularExpressions.Regex.Replace(chart.Substring(axis), "<c:numFmt [^>]*/>", "<c:numFmt formatCode=\"0.000\" sourceLinked=\"0\"/>");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);
        AssertDrawn(diagnostics);
        Assert.Contains(">" + expected + "<", svg, StringComparison.Ordinal);
        Assert.Contains(">" + other + "<", svg, StringComparison.Ordinal);
    }

    // PowerPoint takes the format of point 0 wherever it is stored, and General when the points have none, whatever the axis stores.
    [Theory]
    [InlineData("<c:formatCode>0.00</c:formatCode>", " formatCode=\"0%\"", "20%")]
    [InlineData("", "", "0.2")]
    public void LinkedValueAxesFollowTheFirstPoint(string common, string first, string expected) {
        string source = "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache>" + common + "<c:ptCount val=\"2\"/><c:pt idx=\"1\"><c:v>0.4</c:v></c:pt><c:pt idx=\"0\"" + first +
            "><c:v>0.3</c:v></c:pt></c:numCache></c:numRef></c:val>";
        string chart = CategoryChart("lineChart", "<c:grouping val=\"standard\"/>", string.Empty).Replace(Values(), source);
        int axis = chart.IndexOf("<c:valAx>", StringComparison.Ordinal);
        chart = chart.Substring(0, axis) + System.Text.RegularExpressions.Regex.Replace(chart.Substring(axis), "<c:numFmt [^>]*/>", "<c:numFmt formatCode=\"0.000\" sourceLinked=\"1\"/>");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);
        AssertDrawn(diagnostics);
        Assert.Contains(">" + expected + "<", svg, StringComparison.Ordinal);
    }

    // Titles that name the heading font of the theme for only some of their text were always drawn in it.
    [Fact]
    public void ScatterTitlesThatPartlyNameTheHeadingFontAreDrawnInStrictMode() {
        const string title = "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Speed </a:t></a:r><a:r><a:rPr lang=\"en-US\"><a:latin typeface=\"+mj-lt\"/></a:rPr><a:t>per hour</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";
        string chart = ScatterChart(string.Empty).Replace("<c:autoTitleDeleted val=\"1\"/>", title + "<c:autoTitleDeleted val=\"0\"/>");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, headingFont: "Cambria");

        AssertDrawn(diagnostics);
        Assert.Contains("Speed per hour", svg, StringComparison.Ordinal);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void AxisTitlesThatOnlyDifferInAutomaticFormattingAreDrawnInStrictMode() {
        static string Title(string text, string paragraph) => "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>" + paragraph + "<a:r><a:rPr lang=\"en-US\"/><a:t>" + text + "</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty)
            .Replace("<c:axPos val=\"b\"/>", "<c:axPos val=\"b\"/>" + Title("Region", string.Empty))
            .Replace("<c:axPos val=\"l\"/>", "<c:axPos val=\"l\"/>" + Title("Revenue", "<a:pPr><a:defRPr/></a:pPr>"));

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains("Region", svg, StringComparison.Ordinal);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void EmptyTitleRunsDoNotChangeTheTitleFont() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty)
            .Replace("<c:autoTitleDeleted val=\"1\"/>", "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"><a:latin typeface=\"Georgia\"/></a:rPr><a:t>Sales</a:t></a:r><a:r><a:t></a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title><c:autoTitleDeleted val=\"0\"/>")
            .Replace("</c:chartSpace>", "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr><a:latin typeface=\"Georgia\"/></a:defRPr></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr></c:chartSpace>");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">Sales<", svg, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("#,##0;[Red]#,##0", "4")]
    [InlineData("#,##0;-#,##0;\\-", ">-<")]
    [InlineData("\\$#,##0;[Red]\\(\\$#,##0\\);\\-", "$4")]
    [InlineData("[$€-413] #,##0", "€ 4")]
    [InlineData("0\";kg\";(0);\"-\"", ">2;kg<")]
    [InlineData("[>=45000]yyyy-mm-dd;\"early\"", ">early<")]
    public void OfficeAxisNumberFormatsAreDrawn(string format, string expectedText) {
        string svg = RenderSvg(CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty, format),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Contains(expectedText, svg, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("[>3]\"high\";\"low\"", ">high<")]
    [InlineData("0.0E+00", ">4.0E+00<")]
    [InlineData("m/d/yyyy", ">1/4/1900<")]
    public void ConditionalScientificAndDateAxisFormatsAreDrawn(string format, string expectedText) {
        string svg = RenderSvg(CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty, format),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Contains(expectedText, svg, StringComparison.Ordinal);
    }

    [Fact]
    public void FractionDataLabelFormatIsDrawn() {
        string labels = SeriesLabels.Replace("<c:dLbls>", "<c:dLbls><c:numFmt formatCode=\"# ?/?\" sourceLinked=\"0\"/>");
        string svg = RenderSvg(CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
                "<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></c:spPr><c:invertIfNegative val=\"0\"/>" + labels),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">4 2/7<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void InvalidAxisNumberFormatIsDrawnAsGeneralWithADiagnostic() {
        string svg = RenderSvg(CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty, "#,##0\"x"),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Message.IndexOf("drawn as General", StringComparison.Ordinal) >= 0);
        Assert.Contains(">4<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void ErrorBarsTrendlineForecastAndTrendlineLegendEntryAreDrawn() {
        string series = "<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></c:spPr><c:invertIfNegative val=\"0\"/>" +
            "<c:trendline><c:spPr><a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"accent2\"/></a:solidFill></a:ln></c:spPr>" +
            "<c:trendlineType val=\"linear\"/><c:forward val=\"1\"/><c:dispRSqr val=\"1\"/><c:dispEq val=\"0\"/></c:trendline>" +
            "<c:errBars><c:errBarType val=\"both\"/><c:errValType val=\"fixedVal\"/><c:noEndCap val=\"0\"/><c:val val=\"0.5\"/></c:errBars>";
        string svg = RenderSvg(CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", series),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Contains(">Linear (Revenue)<", svg, StringComparison.Ordinal);
        Assert.Contains("R² = ", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void BestFitPieLabelsThatDoNotFitMoveOutsideWithLeaderLines() {
        string labels = SeriesLabels.Replace("<c:dLblPos val=\"outEnd\"/>", "<c:dLblPos val=\"bestFit\"/>")
            .Replace("<c:showCatName val=\"0\"/>", "<c:showCatName val=\"1\"/>")
            .Replace("<c:extLst>", "<c:showLeaderLines val=\"1\"/><c:extLst>");
        string values = "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"4\"/>" +
            "<c:pt idx=\"0\"><c:v>80</c:v></c:pt><c:pt idx=\"1\"><c:v>1</c:v></c:pt><c:pt idx=\"2\"><c:v>1</c:v></c:pt><c:pt idx=\"3\"><c:v>18</c:v></c:pt></c:numCache></c:numRef></c:val>";
        string plot = "<c:pieChart><c:varyColors val=\"1\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>" + SeriesName() + labels + Categories() + values +
            "</c:ser><c:firstSliceAng val=\"0\"/></c:pieChart>";

        string svg = RenderSvg(ChartSpace(plot, ExcelChartArea), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Contains("South", svg, StringComparison.Ordinal);
        Assert.Contains("East", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void SeriesDataLabelsAreDrawnAndDeletedPointLabelsStayHidden() {
        string labels = SeriesLabels.Replace("<c:dLbls>", "<c:dLbls><c:dLbl><c:idx val=\"2\"/><c:delete val=\"1\"/></c:dLbl>");
        string svg = RenderSvg(CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
                "<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></c:spPr><c:invertIfNegative val=\"0\"/>" + labels),
            OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">4.3<", svg, StringComparison.Ordinal);
        Assert.Contains(">4.5<", svg, StringComparison.Ordinal);
        // The value axis has its own 3.5; the deleted label of the 3.5 column would be a second one.
        Assert.Equal(2, svg.Split(new[] { ">3.5<" }, StringSplitOptions.None).Length);
    }

    [Fact]
    public void BestEffortDrawsAChartThatStrictSkipsAndReportsTheApproximation() {
        string gradient = "<c:spPr><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"112233\"/></a:gs>" +
            "<a:gs pos=\"100000\"><a:srgbClr val=\"445566\"/></a:gs></a:gsLst></a:gradFill></c:spPr><c:invertIfNegative val=\"0\"/>";
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", gradient);

        RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> strict);
        string svg = RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> bestEffort);

        Assert.Contains(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart &&
            diagnostic.Message.IndexOf("series fill, line or effect", StringComparison.Ordinal) >= 0);
        AssertDrawn(bestEffort);
        OfficeDiagnostic approximation = Assert.Single(bestEffort, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.EndsWith("it is drawn in its plain series colour.", approximation.Message, StringComparison.Ordinal);
        Assert.Equal(OfficeConversionLossKind.Approximation, approximation.LossKind);
        Assert.Contains(">North<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfExportHonoursBestEffortChartFidelity() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
            "<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill><a:ln cmpd=\"dbl\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill></a:ln></c:spPr>");
        using MemoryStream stream = CreateDeck(chart);
        using PowerPointDocument presentation = PowerPointDocument.Load(stream);

        PdfDocumentConversionResult strict = presentation.ConvertToPdfWithEvidence();
        PdfDocumentConversionResult bestEffort = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort }
        });

        Assert.Contains(strict.Warnings, warning => warning.Code == "unsupported-chart");
        Assert.DoesNotContain(bestEffort.Warnings, warning => warning.Code == "unsupported-chart");
        Assert.Contains(bestEffort.Warnings, warning => warning.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void StrictSkipsAChartWhoseSurfacesCannotBeDrawnAndBestEffortReportsThem() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty)
            .Replace("<c:roundedCorners val=\"0\"/>", "<c:roundedCorners val=\"1\"/>");

        RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> strict);
        RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> bestEffort);

        Assert.Contains(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart);
        AssertDrawn(bestEffort);
        Assert.Contains(bestEffort, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Message == "The rounded chart frame is drawn with square corners.");
    }

    [Fact]
    public void SingleChartImageHonoursTheChartFidelity() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty)
            .Replace("<c:roundedCorners val=\"0\"/>", "<c:roundedCorners val=\"1\"/>");
        using MemoryStream stream = CreateDeck(chart);
        using PowerPointDocument presentation = PowerPointDocument.Load(stream);
        PowerPointChart native = presentation.Slides[0].Charts.Single();

        Assert.Throws<NotSupportedException>(() => native.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }));
        OfficeImageExportResult image = native.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort }
        });

        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Message == "The rounded chart frame is drawn with square corners.");
    }

    [Fact]
    public void SeriesThatTurnsOffLegendKeysIsDrawnInStrict() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
                "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbls>")
            .Replace("<c:gapWidth", "<c:dLbls><c:showLegendKey val=\"1\"/><c:showVal val=\"1\"/></c:dLbls><c:gapWidth");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">4.3<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void LabelsTakenOnlyFromACellRangeAreReported() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
            "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/>" +
            "<c:extLst><c:ext uri=\"{CE6537A1-D6FC-4f65-9D91-7224C49458BB}\" xmlns:c15=\"http://schemas.microsoft.com/office/drawing/2012/chart\">" +
            "<c15:showDataLabelsRange val=\"1\"/></c:ext></c:extLst></c:dLbls>");

        RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> strict);
        RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> bestEffort);

        Assert.Contains(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart);
        Assert.Contains(bestEffort, diagnostic => diagnostic.Message == "Data labels taken from cell ranges are left out of the label text.");
    }

    [Fact]
    public void CustomTrendlineDashIsReported() {
        string chart = CategoryChart("lineChart", "<c:grouping val=\"standard\"/>", Accent1Line + "<c:marker><c:symbol val=\"none\"/></c:marker>" +
                "<c:trendline><c:spPr><a:ln><a:solidFill><a:srgbClr val=\"C00000\"/></a:solidFill><a:custDash><a:ds d=\"300000\" sp=\"100000\"/></a:custDash></a:ln></c:spPr>" +
                "<c:trendlineType val=\"linear\"/><c:dispRSqr val=\"0\"/><c:dispEq val=\"0\"/></c:trendline>")
            .Replace("<c:legendPos val=\"b\"/>", "<c:legendPos val=\"b\"/><c:legendEntry><c:idx val=\"1\"/><c:delete val=\"1\"/></c:legendEntry>");

        RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> strict);
        RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> bestEffort);

        Assert.Contains(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart &&
            diagnostic.Message.IndexOf("trendline dash", StringComparison.Ordinal) >= 0);
        Assert.Contains(bestEffort, diagnostic => diagnostic.Message == "A trendline dash pattern the renderer cannot draw is drawn solid.");
    }

    [Fact]
    public void LinkedScatterXAxisUsesTheXValueFormat() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointChart chart = slide.AddChart(OfficeChartType.Scatter, new OfficeChartData(new[] { "0.25", "0.5" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 4d }) { XValues = new[] { .25d, .5d } }
        }));
        C.ChartSpace space = PowerPointPackageFixture.ReadChartSpace(chart);
        // The chart's external data relationship is missing, so it uses the cached number format.
        space.GetFirstChild<C.ExternalData>()?.Remove();
        space.AddChild(new C.ExternalData { Id = "rIdMissing" }, true);
        // Hidden cells are not left out, so the chart needs its workbook only for the linked format.
        C.PlotVisibleOnly? visibleOnly = space.Descendants<C.PlotVisibleOnly>().FirstOrDefault();
        if (visibleOnly != null) visibleOnly.Val = false;
        foreach (C.FormatCode code in space.Descendants<C.XValues>().SelectMany(values => values.Descendants<C.FormatCode>())) code.Text = "0%";
        foreach (C.FormatCode code in space.Descendants<C.YValues>().SelectMany(values => values.Descendants<C.FormatCode>())) code.Text = "General";
        C.ValueAxis xAxis = space.Descendants<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Bottom);
        xAxis.RemoveAllChildren<C.NumberingFormat>();
        xAxis.AddChild(new C.NumberingFormat { FormatCode = "General", SourceLinked = true }, true);
        PowerPointPackageFixture.WriteChartSpace(chart, space);
        var owner = chart.ChartPartRef;
        var workbook = owner.RelatedPart(PowerPointChartPart.PackageRelationshipType);
        owner.RemoveRelationshipIfUnused(owner.RelationshipIdOf(workbook, PowerPointChartPart.PackageRelationshipType)!, default,
            deleteDetachedGraph: true);

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("0%", snapshot.Layout.HorizontalAxisNumberFormat);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ChartSourceVisibilityIgnoresWorksheetRowsInsideExtensions(bool hideDataRow) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "First", "Second" }, new[] { new OfficeSeries("Values", new[] { 2D, 4D }) }));
        EditWorksheet(chart, (worksheet, x) => {
            worksheet.Add(new XElement(x + "extLst", new XElement(x + "ext",
                new XAttribute("uri", "{AAC0C1A8-CA2B-44C5-8AE8-3EA77D6FF202}"),
                new XElement(x + "row", new XAttribute("r", "3"), new XAttribute("hidden", "1")))));
            if (hideDataRow) worksheet.Element(x + "sheetData")!.Elements(x + "row").Last().SetAttributeValue("hidden", "1");
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(hideDataRow ? new[] { "First" } : new[] { "First", "Second" }, snapshot.Data.Categories);
        Assert.Equal(hideDataRow ? new[] { 2D } : new[] { 2D, 4D }, Assert.Single(snapshot.Data.Series).Values);
    }

    [Fact]
    public void SeriesLabelPositionOverridesTheGroupPositionBeforeItIsChecked() {
        string seriesLabels = "<c:dLbls><c:dLblPos val=\"outEnd\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbls>";
        string plot = "<c:pieChart><c:varyColors val=\"1\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>" + SeriesName() + seriesLabels +
            Categories() + Values() + "</c:ser><c:dLbls><c:dLblPos val=\"inEnd\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbls>" +
            "<c:firstSliceAng val=\"0\"/></c:pieChart>";

        string svg = RenderSvg(ChartSpace(plot, ExcelChartArea), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">4.3<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void PointLabelDeletedOnTheChartGroupStaysHidden() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", string.Empty)
            .Replace("<c:gapWidth", "<c:dLbls><c:dLbl><c:idx val=\"0\"/><c:delete val=\"1\"/></c:dLbl><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbls><c:gapWidth");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">2.5<", svg, StringComparison.Ordinal);
        Assert.DoesNotContain(">4.3<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void BestEffortDrawsAPointWithMixedCustomTextAsAStandardLabel() {
        string labels = SeriesLabels.Replace("<c:dLbls>", "<c:dLbls><c:dLbl><c:idx val=\"1\"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>" +
            "<a:r><a:rPr lang=\"en-US\" b=\"1\"/><a:t>Bold</a:t></a:r><a:r><a:rPr lang=\"en-US\" b=\"0\"/><a:t> plain</a:t></a:r></a:p></c:rich></c:tx>" +
            "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbl>");
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", labels);

        string svg = RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Message == "A data label with its own text or position is drawn as a standard label.");
        Assert.Contains(">2.5<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void PointLabelKeepsTheFormatOfAHiddenGroup() {
        string seriesLabels = "<c:dLbls><c:dLbl><c:idx val=\"0\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbl>" +
            "<c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/></c:dLbls>";
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>", seriesLabels)
            .Replace("<c:gapWidth", "<c:dLbls><c:numFmt formatCode=\"0.00\" sourceLinked=\"0\"/><c:dLblPos val=\"outEnd\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/></c:dLbls><c:gapWidth");

        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains(">4.30<", svg, StringComparison.Ordinal);
        Assert.DoesNotContain(">2.50<", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void SeriesLabelTextKeepsTheGroupColourWhenItOnlySetsTheSize() {
        string seriesLabels = "<c:dLbls>" + TextProperties("<a:defRPr sz=\"1200\"/>") + "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbls>";
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
                "<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></c:spPr><c:invertIfNegative val=\"0\"/>" + seriesLabels)
            .Replace("<c:gapWidth", "<c:dLbls>" + TextProperties("<a:defRPr><a:solidFill><a:srgbClr val=\"C00000\"/></a:solidFill></a:defRPr>") +
                "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/></c:dLbls><c:gapWidth")
            .Replace("</c:chart>" + ExcelChartArea, "</c:chart>" + ExcelChartArea +
                TextProperties("<a:defRPr><a:solidFill><a:srgbClr val=\"0070C0\"/></a:solidFill></a:defRPr>"));

        string svg = RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.Contains("c00000", svg.ToLowerInvariant(), StringComparison.Ordinal);
    }

    [Fact]
    public void MovingAverageLongerThanDrawingMlAllowsIsNotDrawn() {
        string chart = CategoryChart("lineChart", "<c:grouping val=\"standard\"/>", Accent1Line + "<c:marker><c:symbol val=\"none\"/></c:marker>" +
            "<c:trendline><c:trendlineType val=\"movingAvg\"/><c:period val=\"300\"/><c:dispRSqr val=\"0\"/><c:dispEq val=\"0\"/></c:trendline>");

        RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> strict);
        RenderSvg(chart, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> bestEffort);

        Assert.Contains(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart &&
            diagnostic.Message.IndexOf("trendline type", StringComparison.Ordinal) >= 0);
        AssertDrawn(bestEffort);
        Assert.Contains(bestEffort, diagnostic => diagnostic.Message == "A trendline the renderer cannot fit is left out.");
    }

    [Fact]
    public void TrendlineWithoutALineOrLegendEntryDrawsOnlyItsEquation() {
        string series = Accent1Line + "<c:marker><c:symbol val=\"none\"/></c:marker>";
        string trendline = "<c:trendline><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:trendlineType val=\"linear\"/><c:dispRSqr val=\"0\"/><c:dispEq val=\"1\"/></c:trendline>";
        string Chart(string formatting) => CategoryChart("lineChart", "<c:grouping val=\"standard\"/>", formatting)
            .Replace("<c:legendPos val=\"b\"/>", "<c:legendPos val=\"b\"/><c:legendEntry><c:idx val=\"1\"/><c:delete val=\"1\"/></c:legendEntry>");

        string without = RenderSvg(Chart(series), OfficeChartFidelity.Strict, out _);
        string svg = RenderSvg(Chart(series + trendline), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Contains("y = ", svg, StringComparison.Ordinal);
        Assert.Equal(CountPaths(without), CountPaths(svg));
    }

    [Fact]
    public void ErrorBarsOnALogarithmicAxisAreDrawn() {
        string chart = CategoryChart("barChart", "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>",
            "<c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></c:spPr><c:invertIfNegative val=\"0\"/>" +
            "<c:errBars><c:errBarType val=\"both\"/><c:errValType val=\"fixedVal\"/><c:noEndCap val=\"0\"/><c:val val=\"1\"/></c:errBars>");
        int valueAxis = chart.IndexOf("<c:valAx>", StringComparison.Ordinal);
        chart = chart.Substring(0, valueAxis) + chart.Substring(valueAxis)
            .Replace("<c:scaling><c:orientation val=\"minMax\"/></c:scaling>", "<c:scaling><c:logBase val=\"10\"/><c:orientation val=\"minMax\"/></c:scaling>");

        RenderSvg(chart, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> strict);

        AssertDrawn(strict);
        Assert.DoesNotContain(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Fact]
    public void BubbleErrorBarsAreDrawnAndBubbleTrendlinesAreReported() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointChart chart = slide.AddChart(OfficeChartType.Bubble, new OfficeChartData(new[] { "A", "B" }, new[] {
            OfficeSeries.CreateBubble("Values", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 6d })
        }));
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.BubbleChartSeries series = markup.Descendants<C.BubbleChartSeries>().Single();
        series.InsertBefore(new C.Trendline(new C.TrendlineType { Val = C.TrendlineValues.Linear }), series.GetFirstChild<C.XValues>());
        series.InsertBefore(new C.ErrorBars(new C.ErrorDirection { Val = C.ErrorBarDirectionValues.Y },
            new C.ErrorBarType { Val = C.ErrorBarValues.Both }, new C.ErrorBarValueType { Val = C.ErrorValues.StandardError },
            new C.NoEndCap { Val = false }), series.GetFirstChild<C.XValues>());

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        IReadOnlyList<OfficeDiagnostic> Render(OfficeChartFidelity fidelity) => slide.ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = { Fidelity = fidelity }
        }).Diagnostics;

        Assert.Contains(Render(OfficeChartFidelity.Strict), diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart &&
            diagnostic.Message.IndexOf("Trendlines on bubble charts", StringComparison.Ordinal) >= 0);
        IReadOnlyList<OfficeDiagnostic> bestEffort = Render(OfficeChartFidelity.BestEffort);
        AssertDrawn(bestEffort);
        Assert.Contains(bestEffort, diagnostic => diagnostic.Message == "Trendlines on bubble charts are left out.");
        Assert.DoesNotContain(bestEffort, diagnostic => diagnostic.Message.IndexOf("Error bars", StringComparison.Ordinal) >= 0);

        series.RemoveAllChildren<C.Trendline>();
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        IReadOnlyList<OfficeDiagnostic> strict = Render(OfficeChartFidelity.Strict);
        AssertDrawn(strict);
        Assert.DoesNotContain(strict, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    private static int CountPaths(string svg) => System.Text.RegularExpressions.Regex.Matches(svg, "<path").Count;

    private static string TextProperties(string runProperties) =>
        "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>" + runProperties + "</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>";

    // Office lists X, Y and size, each in the format of its cell unless the label has its own, to the right of the bubble.
    [Theory]
    [InlineData("<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>", "", "2.0; 30%; $4.00")]
    [InlineData("<c:numFmt formatCode=\"0.000\" sourceLinked=\"0\"/>", "", "2.000; 0.300; 4.000")]
    [InlineData("", "<c:separator> | </c:separator>", "2.0 | 30% | $4.00")]
    public void BubbleLabelsShowTheirPartsInStrictMode(string format, string separator, string expected) {
        string svg = RenderSvg(BubbleChart("Bubbles", format, separator), OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        AssertDrawn(diagnostics);
        // The label may take several lines.
        Assert.Contains(expected, string.Join(" ", System.Text.RegularExpressions.Regex.Matches(svg, ">([^<>]+)</text>")
            .Cast<System.Text.RegularExpressions.Match>().Select(line => line.Groups[1].Value)), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeChartType.Bubble, "1", "3")]
    [InlineData(OfficeChartType.ColumnClustered, "2", "2")]
    [InlineData(OfficeChartType.Line, "2", "2")]
    [InlineData(OfficeChartType.Scatter, "2", "2")]
    public void HiddenSeriesDoNotDecideTheLabels(OfficeChartType type, string firstHiddenColumn, string lastHiddenColumn) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(type, new OfficeChartData(new[] { "1", "2" }, new[] {
            CreateSeries(type, "Hidden", 3D, 4D), CreateSeries(type, "Drawn", 4D, 3D)
        }));
        C.ChartSpace space = PowerPointPackageFixture.ReadChartSpace(chart);
        DocumentFormat.OpenXml.OpenXmlCompositeElement[] series = NativeSeries(space);
        foreach (var item in series) item.RemoveAllChildren<C.DataLabels>();
        series[0].AddChild(new C.DataLabels(type == OfficeChartType.Bubble ? new C.ShowBubbleSize { Val = true } : new C.ShowSeriesName { Val = true }), true);
        series[1].AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
        PowerPointPackageFixture.WriteChartSpace(chart, space);
        // Bubble labels are drawn with the settings of each series.
        Assert.Equal(type == OfficeChartType.Bubble, chart.TryGetOfficeSnapshot(out _));

        EditWorksheet(chart, (worksheet, x) => worksheet.Element(x + "sheetData")!.AddBeforeSelf(new XElement(x + "cols",
            new XElement(x + "col", new XAttribute("min", firstHiddenColumn), new XAttribute("max", lastHiddenColumn),
                new XAttribute("width", "9"), new XAttribute("hidden", "1")))));

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("Drawn", Assert.Single(snapshot.Data.Series).Name);
        Assert.True(snapshot.Layout.ShowDataLabelValues);
        Assert.False(snapshot.Layout.ShowDataLabelBubbleSizes);
        Assert.False(snapshot.Layout.ShowDataLabelSeriesNames);
        Assert.Null(snapshot.Layout.DataLabelSeriesIndexes);
    }

    [Theory]
    [InlineData(OfficeChartType.Bubble)]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    [InlineData(OfficeChartType.Pie)]
    public void PointsKeepTheirLabelsAndColoursWhenAnEarlierRowIsHidden(OfficeChartType type) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(type, new OfficeChartData(new[] { "1", "2", "3" }, new[] {
            CreateSeries(type, "Series", 3D, 4D, 5D)
        }));
        C.ChartSpace space = PowerPointPackageFixture.ReadChartSpace(chart);
        var series = NativeSeries(space).Single();
        series.RemoveAllChildren<C.DataLabels>();
        var point = new C.DataPoint(new C.Index { Val = 1U }, new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })));
        if (type == OfficeChartType.Pie) point.AddChild(new C.Explosion { Val = 20U }, true);
        series.AddChild(point, true);
        series.AddChild(new C.DataLabels(new C.DataLabel(new C.Index { Val = 1U }, new C.Delete { Val = true }), new C.ShowValue { Val = true }), true);
        // Bubbles with text for X are counted, and the legend shows the text.
        if (type == OfficeChartType.Bubble) UseTextForX(series);
        PowerPointPackageFixture.WriteChartSpace(chart, space);
        EditWorksheet(chart, (worksheet, x) => worksheet.Element(x + "sheetData")!.Elements(x + "row").ElementAt(1).SetAttributeValue("hidden", "1"));

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        OfficeSeries drawn = Assert.Single(snapshot.Data.Series);
        Assert.Equal(new[] { 4D, 5D }, drawn.Values);
        Assert.Equal(new[] { "2", "3" }, snapshot.Data.Categories);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), drawn.PointColors![0]);
        Assert.NotEqual(OfficeColor.FromRgb(255, 0, 0), drawn.PointColors[1]);
        Assert.Equal(new[] { 0 }, snapshot.Layout.HiddenDataLabelPointIndexes![0]);
        if (type == OfficeChartType.Pie) Assert.Equal(new[] { 20, 0 }, drawn.PointExplosions);
    }

    [Fact]
    public void CountedBubblesKeepTheirLabelsWhenTheirNamesAreHidden() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.Bubble, new OfficeChartData(new[] { "1", "2", "3" }, new[] {
            CreateSeries(OfficeChartType.Bubble, "Series", 3D, 4D, 5D)
        }));
        C.ChartSpace space = PowerPointPackageFixture.ReadChartSpace(chart);
        var series = NativeSeries(space).Single();
        UseTextForX(series);
        series.RemoveAllChildren<C.DataLabels>();
        series.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
        PowerPointPackageFixture.WriteChartSpace(chart, space);
        EditWorksheet(chart, (worksheet, x) => worksheet.Element(x + "sheetData")!.AddBeforeSelf(new XElement(x + "cols",
            new XElement(x + "col", new XAttribute("min", "1"), new XAttribute("max", "1"), new XAttribute("width", "9"), new XAttribute("hidden", "1")))));

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { 1D, 2D, 3D }, Assert.Single(snapshot.Data.Series).XValues);
        Assert.True(snapshot.Layout.ShowDataLabelValues);
    }

    private static void UseTextForX(DocumentFormat.OpenXml.OpenXmlCompositeElement series) {
        C.XValues source = series.Elements<C.XValues>().Single();
        string formula = source.Descendants<C.Formula>().Single().Text;
        source.RemoveAllChildren();
        source.Append(new C.StringReference(new C.Formula(formula), new C.StringCache(new C.PointCount { Val = 3U },
            new C.StringPoint(new C.NumericValue("1")) { Index = 0U }, new C.StringPoint(new C.NumericValue("2")) { Index = 1U },
            new C.StringPoint(new C.NumericValue("3")) { Index = 2U })));
    }

    private static OfficeSeries CreateSeries(OfficeChartType type, string name, params double[] values) => type == OfficeChartType.Bubble
        ? OfficeSeries.CreateBubble(name, values.Select((_, index) => index + 1D).ToArray(), values, values)
        : new OfficeSeries(name, values);

    private static DocumentFormat.OpenXml.OpenXmlCompositeElement[] NativeSeries(C.ChartSpace space) =>
        space.Descendants<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Where(item => item.LocalName == "ser").ToArray();

    private static void EditWorksheet(PowerPointChart chart, Action<XElement, XNamespace> edit) {
        IOfficeChartEmbeddedPackage workbook = OfficeOpenXmlChartWriter.GetSharedEmbeddedWorkbook(chart.SharedChartPart)!;
        using Stream input = workbook.OpenRead();
        using OfficeOpcEditablePackage edited = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
        const string worksheetName = "/xl/worksheets/sheet1.xml";
        XElement worksheet = XElement.Parse(Encoding.UTF8.GetString(edited.ReadPartBytes(worksheetName)));
        edit(worksheet, "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        byte[] xml = Encoding.UTF8.GetBytes(worksheet.ToString(System.Xml.Linq.SaveOptions.DisableFormatting));
        edited.ReplacePart(worksheetName, xml, xml.Length);
        using var output = new MemoryStream();
        edited.Save(output);
        workbook.Replace(output.ToArray());
    }

    [Fact]
    public void LongBubbleLabelsWrapWithoutLosingText() {
        const string name = "alpha bravo charlie delta echo foxtrot golf hotel india juliett kilo lima";
        string chart = BubbleChart(name, string.Empty, string.Empty).Replace("showSerName val=\"0\"", "showSerName val=\"1\"")
            .Replace("<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/></c:legend>", string.Empty);
        string svg = RenderSvg(chart, OfficeChartFidelity.Strict, out _);

        Assert.DoesNotContain(name + ";", svg, StringComparison.Ordinal);
        Assert.Contains(name + "; 2.0; 30%; $4.00", string.Join(" ", System.Text.RegularExpressions.Regex.Matches(svg, ">([^<>]+)</text>")
            .Cast<System.Text.RegularExpressions.Match>().Select(line => line.Groups[1].Value)), StringComparison.Ordinal);
    }

    private static string BubbleChart(string name, string labelFormat, string separator) {
        string Source(string role, string column, string code, string first, string second) => "<c:" + role + "><c:numRef><c:f>Sheet1!$" + column + "$2:$" + column + "$3</c:f><c:numCache><c:formatCode>" + code +
            "</c:formatCode><c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>" + first + "</c:v></c:pt><c:pt idx=\"1\"><c:v>" + second + "</c:v></c:pt></c:numCache></c:numRef></c:" + role + ">";
        string labels = "<c:dLbls>" + labelFormat + "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"1\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"1\"/>" + separator + "</c:dLbls>";
        string series = "<c:bubbleChart><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>" + name + "</c:v></c:pt></c:strCache></c:strRef></c:tx>" +
            "<c:spPr><a:solidFill><a:srgbClr val=\"336699\"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val=\"0\"/>" + labels +
            Source("xVal", "A", "0.0", "2", "6") + Source("yVal", "B", "0%", "0.3", "0.6") + Source("bubbleSize", "C", "\"$\"0.00".Replace("\"", "&quot;"), "4", "9") +
            "<c:bubble3D val=\"0\"/></c:ser><c:bubbleScale val=\"100\"/><c:axId val=\"1\"/><c:axId val=\"2\"/></c:bubbleChart>";
        string scatter = ScatterChart(string.Empty);
        int start = scatter.IndexOf("<c:scatterChart>", StringComparison.Ordinal), end = scatter.IndexOf("</c:scatterChart>", StringComparison.Ordinal) + "</c:scatterChart>".Length;
        return scatter.Substring(0, start) + series + scatter.Substring(end).Replace(ExcelChartArea, string.Empty).Replace("<c:axPos val=\"l\"/>",
            "<c:axPos val=\"l\"/><c:majorGridlines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"D9D9D9\"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>");
    }

    private static void AssertDrawn(IReadOnlyList<OfficeDiagnostic> diagnostics) =>
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart);

    private static string RenderSvg(string chartXml, OfficeChartFidelity fidelity, out IReadOnlyList<OfficeDiagnostic> diagnostics, string? headingFont = null) {
        using MemoryStream stream = CreateDeck(chartXml, headingFont);
        using PowerPointDocument presentation = PowerPointDocument.Load(stream);
        OfficeImageExportResult image = presentation.Slides[0].ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = { Fidelity = fidelity }
        });
        diagnostics = image.Diagnostics;
        return Encoding.UTF8.GetString(image.Bytes);
    }

    private static MemoryStream CreateDeck(string chartXml, string? headingFont = null) {
        var stream = new MemoryStream();
        using (PowerPointDocument deck = PowerPointDocument.Create(stream, new PowerPointCreateOptions())) {
            if (headingFont != null) deck.SetThemeLatinFonts(headingFont, "Calibri");
            PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank, 0);
            slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "a" }, new[] { new OfficeSeries("Value", new[] { 1d }) }));
            deck.Save();
        }
        stream.Position = 0;
        using (PresentationDocument package = PresentationDocument.Open(stream, true)) {
            SlidePart slidePart = package.PresentationPart!.SlideParts.First();
            P.GraphicFrame frame = slidePart.Slide!.Descendants<P.GraphicFrame>().First();
            frame.Transform = new P.Transform(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 5486400, Cy = 3200400 });
            using (Stream part = slidePart.ChartParts.First().GetStream(FileMode.Create))
            using (var writer = new StreamWriter(part, new UTF8Encoding(false))) writer.Write(chartXml);
            slidePart.Slide.Save();
        }
        stream.Position = 0;
        return stream;
    }

    private static string CategoryChart(string group, string groupHeader, string seriesFormatting, string valueFormat = "General") =>
        ChartSpace("<c:" + group + ">" + groupHeader + "<c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>" + SeriesName() +
            seriesFormatting + Categories() + Values() + (group == "lineChart" ? "<c:smooth val=\"0\"/>" : string.Empty) + "</c:ser>" +
            (group == "lineChart" ? "<c:marker val=\"1\"/>" : "<c:gapWidth val=\"219\"/>") +
            "<c:axId val=\"1\"/><c:axId val=\"2\"/></c:" + group + ">" +
            "<c:catAx><c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"2\"/><c:crosses val=\"autoZero\"/><c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/></c:catAx>" +
            "<c:valAx><c:axId val=\"2\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:numFmt formatCode=\"" +
            System.Security.SecurityElement.Escape(valueFormat) + "\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"1\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"between\"/></c:valAx>",
            ExcelChartArea);

    private static string ScatterChart(string horizontalTitle) {
        string Axis(int id, int other, string position, string title) => "<c:valAx><c:axId val=\"" + id + "\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"" + position +
            "\"/>" + title + "<c:numFmt formatCode=\"General\" sourceLinked=\"0\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"" + other + "\"/><c:crosses val=\"autoZero\"/></c:valAx>";
        return ChartSpace("<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>" + SeriesName() +
            Values().Replace("c:val>", "c:xVal>") + Values().Replace("c:val>", "c:yVal>") + "<c:smooth val=\"0\"/></c:ser><c:axId val=\"1\"/><c:axId val=\"2\"/></c:scatterChart>" +
            Axis(1, 2, "b", horizontalTitle) + Axis(2, 1, "l", string.Empty), ExcelChartArea);
    }

    private static string ChartSpace(string plotArea, string chartArea) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
        "<c:roundedCorners val=\"0\"/><c:chart><c:autoTitleDeleted val=\"1\"/><c:plotArea><c:layout/>" + plotArea + "</c:plotArea>" +
        "<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/></c:legend><c:plotVisOnly val=\"1\"/></c:chart>" + chartArea + "</c:chartSpace>";

    private static string SeriesName() =>
        "<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>";

    private static string Categories() =>
        "<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache><c:ptCount val=\"4\"/><c:pt idx=\"0\"><c:v>North</c:v></c:pt><c:pt idx=\"1\"><c:v>South</c:v></c:pt><c:pt idx=\"2\"><c:v>East</c:v></c:pt><c:pt idx=\"3\"><c:v>West</c:v></c:pt></c:strCache></c:strRef></c:cat>";

    private static string Values() =>
        "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"4\"/><c:pt idx=\"0\"><c:v>4.3</c:v></c:pt><c:pt idx=\"1\"><c:v>2.5</c:v></c:pt><c:pt idx=\"2\"><c:v>3.5</c:v></c:pt><c:pt idx=\"3\"><c:v>4.5</c:v></c:pt></c:numCache></c:numRef></c:val>";
}
