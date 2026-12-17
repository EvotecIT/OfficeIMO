using OfficeIMO.Rtf;
using OfficeIMO.Html;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public partial class RtfHtmlConverterTests {
    [Fact]
    public void Html_ToRtfDocument_Parses_Lists_And_Tables() {
        const string html = "<ul><li>Allergy</li><li><strong>Medication</strong></li></ul><table><tr><th>Name</th><th>Value</th></tr><tr><td>Pulse</td><td>72</td></tr></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        Assert.Equal(RtfListKind.Bullet, document.Paragraphs[0].ListKind);
        Assert.Equal("Allergy", document.Paragraphs[0].ToPlainText());
        Assert.Equal(RtfListKind.Bullet, document.Paragraphs[1].ListKind);
        Assert.Contains(document.Paragraphs[1].Runs, run => run.Text == "Medication" && run.Bold);

        RtfTable table = Assert.IsType<RtfTable>(document.Blocks[2]);
        Assert.Equal(2, table.Rows.Count);
        Assert.Equal("Name", table.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
        Assert.Equal("72", table.Rows[1].Cells[1].Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void Html_ToRtfDocument_Parses_Table_Header_And_Cell_Styles() {
        const string html = "<table><thead><tr><th style=\"background-color:#f2f2f2;width:25%;vertical-align:middle\">Name</th><th style=\"text-align:right;width:72pt\">Value</th></tr></thead><tbody><tr><td style=\"background:#fff2cc;vertical-align:bottom\">Pulse</td><td>72</td></tr></tbody></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        Assert.True(table.Rows[0].RepeatHeader);
        RtfTableCell firstHeader = table.Rows[0].Cells[0];
        Assert.Equal(1, firstHeader.BackgroundColorIndex);
        Assert.Equal(1250, firstHeader.PreferredWidthValue);
        Assert.Equal(RtfTableWidthUnit.Percent, firstHeader.PreferredWidthUnit);
        Assert.Equal(OfficeTextVerticalAlignment.Center, firstHeader.VerticalAlignment);
        Assert.Equal(OfficeAlignment.Center, firstHeader.Paragraphs[0].Alignment);
        Assert.Contains(firstHeader.Paragraphs[0].Runs, run => run.Text == "Name" && run.Bold);

        RtfTableCell secondHeader = table.Rows[0].Cells[1];
        Assert.Equal(1440, secondHeader.PreferredWidthValue);
        Assert.Equal(RtfTableWidthUnit.Twips, secondHeader.PreferredWidthUnit);
        Assert.Equal(OfficeAlignment.Right, secondHeader.Paragraphs[0].Alignment);

        RtfTableCell pulseCell = table.Rows[1].Cells[0];
        Assert.Equal(2, pulseCell.BackgroundColorIndex);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, pulseCell.VerticalAlignment);

        string rtf = document.ToRtf();
        Assert.Contains(@"\trhdr", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clftsWidth2\clwWidth1250", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clftsWidth3\clwWidth1440", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvertalc", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvertalb", rtf, StringComparison.Ordinal);

        RtfTable roundTripTable = Assert.IsType<RtfTable>(Assert.Single(RtfDocument.Parse(rtf).Blocks));
        Assert.True(roundTripTable.Rows[0].RepeatHeader);
        Assert.Equal(RtfTableWidthUnit.Percent, roundTripTable.Rows[0].Cells[0].PreferredWidthUnit);
        Assert.Equal(1250, roundTripTable.Rows[0].Cells[0].PreferredWidthValue);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, roundTripTable.Rows[1].Cells[0].VerticalAlignment);
    }

    [Fact]
    public void RtfDocument_ToHtml_Renders_Table_Header_And_Cell_Styles() {
        RtfDocument document = RtfDocument.Create();
        int headerBackground = document.AddColor(242, 242, 242);
        int bodyBackground = document.AddColor(255, 242, 204);
        RtfTable table = document.AddTable(2, 2);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].Cells[0]
            .BackgroundColor(headerBackground)
            .PreferredWidth(RtfTableWidth.Percent(25));
        table.Rows[0].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Center;
        table.Rows[0].Cells[0].AddParagraph("Name");
        table.Rows[0].Cells[1]
            .PreferredWidth(RtfTableWidth.Length(OfficeLength.Points(72)))
            .AddParagraph("Value");
        table.Rows[1].Cells[0].BackgroundColor(bodyBackground);
        table.Rows[1].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        table.Rows[1].Cells[0].AddParagraph("Pulse");
        table.Rows[1].Cells[1].AddParagraph("72");

        string html = document.ToHtml(RtfHtmlTestOptions.CreateRoundTripFragment());

        Assert.Equal("<table><thead><tr><th style=\"background-color:#F2F2F2;width:25%;vertical-align:middle;\"><p>Name</p></th><th style=\"width:72pt;\"><p>Value</p></th></tr></thead><tbody><tr><td style=\"background-color:#FFF2CC;vertical-align:bottom;\"><p>Pulse</p></td><td><p>72</p></td></tr></tbody></table>", RtfHtmlTableTestMarkup.WithoutRowMetadata(html));
    }

    [Fact]
    public void RtfDocument_ToHtml_Reports_Diagnostic_When_Image_Embedding_Is_Disabled() {
        RtfDocument document = RtfDocument.Create();
        document.AddImage(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        var options = new RtfHtmlExportOptions {
            ImageExportMode = OfficeImageExportMode.None
        };

        RtfToHtmlResult result = document.ConvertToHtmlWithEvidence(options);
        string html = result.Value;

        Assert.DoesNotContain("<img", html, StringComparison.Ordinal);
        HtmlRtfConversionDiagnostic diagnostic = Assert.Single(result.RtfDiagnostics);
        Assert.Equal("RtfHtmlImageEmbeddingDisabled", diagnostic.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
        Assert.Equal(OfficeImageFormat.Png.ToString(), diagnostic.Source);
    }

    [Fact]
    public void RtfDocument_ToHtml_Reports_Diagnostic_For_Unsupported_Image_Format() {
        RtfDocument document = RtfDocument.Create();
        document.AddImage(new byte[] { 0x01, 0x02, 0x03 }, options: new RtfImageOptions { Format = OfficeImageFormat.Emf });
        RtfHtmlExportOptions options = RtfHtmlExportOptions.CreateRoundTripProfile();

        RtfToHtmlResult result = document.ConvertToHtmlWithEvidence(options);
        string html = result.Value;

        Assert.DoesNotContain("<img", html, StringComparison.Ordinal);
        HtmlRtfConversionDiagnostic diagnostic = Assert.Single(result.RtfDiagnostics);
        Assert.Equal("RtfHtmlImageFormatUnsupported", diagnostic.Code);
        Assert.Equal(OfficeImageFormat.Emf.ToString(), diagnostic.Source);
    }

    [Fact]
    public void Html_ToRtfDocument_Parses_Table_Colspan_And_Rowspan() {
        const string html = "<table><tr><th colspan=\"2\">Panel</th><th rowspan=\"2\">Flag</th></tr><tr><td>Pulse</td><td>72</td></tr></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        Assert.Equal(RtfTableCellMerge.First, table.Rows[0].Cells[0].HorizontalMerge);
        Assert.Equal(RtfTableCellMerge.Continue, table.Rows[0].Cells[1].HorizontalMerge);
        Assert.Equal(RtfTableCellMerge.First, table.Rows[0].Cells[2].VerticalMerge);
        Assert.Equal(RtfTableCellMerge.Continue, table.Rows[1].Cells[2].VerticalMerge);
        Assert.Equal("Panel", table.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
        Assert.Equal("Flag", table.Rows[0].Cells[2].Paragraphs[0].ToPlainText());

        string rtf = document.ToRtf();
        Assert.Contains(@"\clmgf", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clmrg", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvmgf", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvmrg", rtf, StringComparison.Ordinal);

        RtfTable roundTripTable = Assert.IsType<RtfTable>(Assert.Single(RtfDocument.Parse(rtf).Blocks));
        Assert.Equal(RtfTableCellMerge.First, roundTripTable.Rows[0].Cells[0].HorizontalMerge);
        Assert.Equal(RtfTableCellMerge.Continue, roundTripTable.Rows[0].Cells[1].HorizontalMerge);
        Assert.Equal(RtfTableCellMerge.First, roundTripTable.Rows[0].Cells[2].VerticalMerge);
        Assert.Equal(RtfTableCellMerge.Continue, roundTripTable.Rows[1].Cells[2].VerticalMerge);
    }

    [Fact]
    public void RtfDocument_ToHtml_Renders_Table_Colspan_And_Rowspan() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 3);
        table.Rows[0].Cells[0].HorizontalMerge = RtfTableCellMerge.First;
        table.Rows[0].Cells[0].AddParagraph("Panel");
        table.Rows[0].Cells[1].HorizontalMerge = RtfTableCellMerge.Continue;
        table.Rows[0].Cells[2].VerticalMerge = RtfTableCellMerge.First;
        table.Rows[0].Cells[2].AddParagraph("Flag");
        table.Rows[1].Cells[0].AddParagraph("Pulse");
        table.Rows[1].Cells[1].AddParagraph("72");
        table.Rows[1].Cells[2].VerticalMerge = RtfTableCellMerge.Continue;

        string html = document.ToHtml(RtfHtmlTestOptions.CreateRoundTripFragment());

        Assert.Equal("<table><tbody><tr><td colspan=\"2\"><p>Panel</p></td><td rowspan=\"2\"><p>Flag</p></td></tr><tr><td><p>Pulse</p></td><td><p>72</p></td></tr></tbody></table>", RtfHtmlTableTestMarkup.WithoutRowMetadata(html));
    }

    [Fact]
    public void Html_ToRtfDocument_Parses_Table_Cell_Borders_And_Padding() {
        const string html = "<table><tr><td style=\"padding:6pt 9pt 3pt 12pt;border:1pt solid #0c2238;border-bottom:2pt dashed red\">Value</td></tr></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        RtfTableCell cell = table.Rows[0].Cells[0];
        Assert.Equal(120, cell.PaddingTopTwips);
        Assert.Equal(240, cell.PaddingLeftTwips);
        Assert.Equal(60, cell.PaddingBottomTwips);
        Assert.Equal(180, cell.PaddingRightTwips);
        Assert.Equal(RtfTableCellBorderStyle.Single, cell.TopBorder.Style);
        Assert.Equal(OfficeLength.Points(1), cell.TopBorder.Width);
        Assert.Equal(1, cell.TopBorder.ColorIndex);
        Assert.Equal(RtfTableCellBorderStyle.Dashed, cell.BottomBorder.Style);
        Assert.Equal(OfficeLength.Points(2), cell.BottomBorder.Width);
        Assert.Equal(2, cell.BottomBorder.ColorIndex);

        string rtf = document.ToRtf();
        Assert.Contains(@"\clpadt120\clpadft3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clpadl240\clpadfl3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clbrdrt\brdrs\brdrw20\brdrcf1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clbrdrb\brdrdash\brdrw40\brdrcf2", rtf, StringComparison.Ordinal);

        RtfTable roundTripTable = Assert.IsType<RtfTable>(Assert.Single(RtfDocument.Parse(rtf).Blocks));
        RtfTableCell readCell = roundTripTable.Rows[0].Cells[0];
        Assert.Equal(120, readCell.PaddingTopTwips);
        Assert.Equal(RtfTableCellBorderStyle.Single, readCell.TopBorder.Style);
        Assert.Equal(RtfTableCellBorderStyle.Dashed, readCell.BottomBorder.Style);
    }

    [Fact]
    public void RtfDocument_ToHtml_Renders_Table_Cell_Borders_And_Padding() {
        RtfDocument document = RtfDocument.Create();
        int dark = document.AddColor(12, 34, 56);
        int red = document.AddColor(255, 0, 0);
        RtfTable table = document.AddTable(1, 1);
        RtfTableCell cell = table.Rows[0].Cells[0];
        cell.Padding(top: OfficeLength.Points(6), left: OfficeLength.Points(12), bottom: OfficeLength.Points(3), right: OfficeLength.Points(9));
        cell.TopBorder.Style = RtfTableCellBorderStyle.Single;
        cell.TopBorder.Width = OfficeLength.Points(1);
        cell.TopBorder.ColorIndex = dark;
        cell.LeftBorder.Style = RtfTableCellBorderStyle.Single;
        cell.LeftBorder.Width = OfficeLength.Points(1);
        cell.LeftBorder.ColorIndex = dark;
        cell.BottomBorder.Style = RtfTableCellBorderStyle.Dashed;
        cell.BottomBorder.Width = OfficeLength.Points(2);
        cell.BottomBorder.ColorIndex = red;
        cell.RightBorder.Style = RtfTableCellBorderStyle.Double;
        cell.RightBorder.Width = OfficeLength.Points(1);
        cell.RightBorder.ColorIndex = dark;
        cell.AddParagraph("Value");

        string html = document.ToHtml(RtfHtmlTestOptions.CreateRoundTripFragment());

        Assert.Equal("<table><tbody><tr><td style=\"padding-top:6pt;padding-left:12pt;padding-bottom:3pt;padding-right:9pt;border-top:1pt solid #0C2238;border-left:1pt solid #0C2238;border-bottom:2pt dashed #FF0000;border-right:1pt double #0C2238;\"><p>Value</p></td></tr></tbody></table>", RtfHtmlTableTestMarkup.WithoutRowMetadata(html));
    }

    [Theory]
    [InlineData("<td style=\"text-align:start\">Cell</td>", OfficeAlignment.Left)]
    [InlineData("<td dir=\"rtl\" style=\"text-align:start\">Cell</td>", OfficeAlignment.Right)]
    [InlineData("<td dir=\"rtl\" style=\"text-align:end\">Cell</td>", OfficeAlignment.Left)]
    public void Html_ToRtfDocument_Resolves_Logical_Cell_Alignment(string cellHtml, OfficeAlignment expected) {
        RtfDocument document = HtmlConversionDocument.Parse("<table><tr>" + cellHtml + "</tr></table>").ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        Assert.Equal(expected, table.Rows[0].Cells[0].Paragraphs[0].Alignment);
    }

    [Fact]
    public void Html_ToRtfDocument_Parses_Legacy_Table_Cell_Attributes() {
        const string html = "<table><tr><td align=\"right\" valign=\"middle\" bgcolor=\"#fff2cc\" width=\"30%\" nowrap>Result</td></tr></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        RtfTableCell cell = table.Rows[0].Cells[0];
        Assert.Equal(OfficeAlignment.Right, cell.Paragraphs[0].Alignment);
        Assert.Equal(OfficeTextVerticalAlignment.Center, cell.VerticalAlignment);
        Assert.Equal(1, cell.BackgroundColorIndex);
        Assert.Equal(1500, cell.PreferredWidthValue);
        Assert.Equal(RtfTableWidthUnit.Percent, cell.PreferredWidthUnit);
        Assert.True(cell.NoWrap);

        string rtf = document.ToRtf();
        Assert.Contains(@"\clftsWidth2\clwWidth1500", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clNoWrap", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvertalc", rtf, StringComparison.Ordinal);

        RtfTable roundTripTable = Assert.IsType<RtfTable>(Assert.Single(RtfDocument.Parse(rtf).Blocks));
        Assert.True(roundTripTable.Rows[0].Cells[0].NoWrap);
        Assert.Equal(OfficeTextVerticalAlignment.Center, roundTripTable.Rows[0].Cells[0].VerticalAlignment);
    }

    [Fact]
    public void RtfDocument_ToHtml_Renders_Table_Cell_Nowrap_Style() {
        RtfDocument document = RtfDocument.Create();
        int background = document.AddColor(255, 242, 204);
        RtfTable table = document.AddTable(1, 1);
        RtfTableCell cell = table.Rows[0].Cells[0];
        cell.BackgroundColor(background)
            .PreferredWidth(RtfTableWidth.Percent(30))
            .NoWrap();
        cell.VerticalAlignment = OfficeTextVerticalAlignment.Center;
        cell.AddParagraph("Result");

        string html = document.ToHtml(RtfHtmlTestOptions.CreateRoundTripFragment());

        Assert.Equal("<table><tbody><tr><td style=\"background-color:#FFF2CC;width:30%;vertical-align:middle;white-space:nowrap;--officeimo-rtf-cell-nowrap:true;\"><p>Result</p></td></tr></tbody></table>", RtfHtmlTableTestMarkup.WithoutRowMetadata(html));
    }

    [Fact]
    public void Html_ToRtfDocument_Parses_Table_Row_Attributes_And_Styles() {
        const string html = "<table><tr align=\"center\" bgcolor=\"#f2f2f2\" width=\"80%\" height=\"24pt\" style=\"padding:3pt 4pt 5pt 6pt\"><td>Result</td></tr></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfTable table = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        RtfTableRow row = table.Rows[0];
        Assert.Equal(OfficeHorizontalAlignment.Center, row.Alignment);
        Assert.Equal(1, row.BackgroundColorIndex);
        Assert.Equal(4000, row.PreferredWidthValue);
        Assert.Equal(RtfTableWidthUnit.Percent, row.PreferredWidthUnit);
        Assert.Equal(480, row.HeightTwips);
        Assert.Equal(60, row.PaddingTopTwips);
        Assert.Equal(120, row.PaddingLeftTwips);
        Assert.Equal(100, row.PaddingBottomTwips);
        Assert.Equal(80, row.PaddingRightTwips);

        string rtf = document.ToRtf();
        Assert.Contains(@"\trrh480", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trftsWidth2\trwWidth4000", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trcbpat1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trpaddt60\trpaddft3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trqc", rtf, StringComparison.Ordinal);

        RtfTable roundTripTable = Assert.IsType<RtfTable>(Assert.Single(RtfDocument.Parse(rtf).Blocks));
        Assert.Equal(OfficeHorizontalAlignment.Center, roundTripTable.Rows[0].Alignment);
        Assert.Equal(480, roundTripTable.Rows[0].HeightTwips);
        Assert.Equal(4000, roundTripTable.Rows[0].PreferredWidthValue);
    }

    [Fact]
    public void RtfDocument_ToHtml_Renders_Table_Row_Styles() {
        RtfDocument document = RtfDocument.Create();
        int background = document.AddColor(242, 242, 242);
        RtfTable table = document.AddTable(1, 1);
        RtfTableRow row = table.Rows[0];
        row.Alignment(OfficeHorizontalAlignment.Right)
            .BackgroundColor(background)
            .Padding(top: OfficeLength.Points(3), left: OfficeLength.Points(6), bottom: OfficeLength.Points(5), right: OfficeLength.Points(4));
        row.PreferredWidth = RtfTableWidth.Percent(80);
        row.HeightTwips = 480;
        row.Cells[0].AddParagraph("Result");

        string html = document.ToHtml(RtfHtmlTestOptions.CreateRoundTripFragment());

        Assert.Equal("<table><tbody><tr style=\"background-color:#F2F2F2;text-align:right;width:80%;height:24pt;padding-top:3pt;padding-left:6pt;padding-bottom:5pt;padding-right:4pt;\"><td><p>Result</p></td></tr></tbody></table>", RtfHtmlTableTestMarkup.WithoutRowMetadata(html));
    }

    [Fact]
    public void Html_ToRtfDocument_Parses_Image_Dimensions() {
        const string html = "<p><img src=\"data:image/png;base64,iVBORw==\" alt=\"Chart\" width=\"96\" height=\"48\" style=\"width:120pt;height:60pt\"></p>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfParagraph paragraph = Assert.Single(document.Paragraphs);
        RtfImage image = Assert.Single(paragraph.Inlines.OfType<RtfImage>());
        Assert.Equal(OfficeImageFormat.Png, image.Format);
        Assert.Equal("Chart", image.AltText);
        Assert.Equal(96, image.SourceWidth);
        Assert.Equal(48, image.SourceHeight);
        Assert.Equal(2400, image.DesiredWidthTwips);
        Assert.Equal(1200, image.DesiredHeightTwips);

        string rtf = document.ToRtf();
        Assert.Contains(@"\picw96\pich48\picwgoal2400\pichgoal1200", rtf, StringComparison.Ordinal);

        RtfImage roundTripImage = Assert.IsType<RtfImage>(Assert.Single(RtfDocument.Parse(rtf).Blocks));
        Assert.Equal(96, roundTripImage.SourceWidth);
        Assert.Equal(48, roundTripImage.SourceHeight);
        Assert.Equal(2400, roundTripImage.DesiredWidthTwips);
        Assert.Equal(1200, roundTripImage.DesiredHeightTwips);
    }

    [Fact]
    public void HtmlImageEmbeddedDpiPreventsUnnecessaryFitting() {
        byte[] photo = OfficePngWriter.Encode(new OfficeRasterImage(1200, 1200, OfficeColor.White),
            new OfficePngEncodeOptions { WritePhysicalResolution = true, DpiX = 300, DpiY = 300 });
        var result = HtmlConversionDocument.Parse("<img src='data:image/png;base64," + Convert.ToBase64String(photo) + "'>").ConvertToRtfWithEvidence();
        RtfImage image = Assert.Single(result.RequireValue().Paragraphs.SelectMany(p => p.Inlines).OfType<RtfImage>());
        Assert.Null(image.DesiredWidthTwips);
        Assert.Null(image.DesiredHeightTwips);
        Assert.DoesNotContain(result.RtfDiagnostics, d => d.Code == "HtmlRtfImageFittedToPage");
    }

    [Fact]
    public void Html_ToRtfDocument_Fits_Unstyled_Large_Image_Within_Page_Text_Area() {
        byte[] photo = OfficePngWriter.Encode(new OfficeRasterImage(960, 640, OfficeColor.White));
        byte[] icon = OfficePngWriter.Encode(new OfficeRasterImage(16, 11, OfficeColor.White));
        string html = "<p><img src=\"data:image/png;base64," + Convert.ToBase64String(photo)
            + "\" alt=\"Photo\"></p><p><img src=\"data:image/png;base64," + Convert.ToBase64String(icon)
            + "\" alt=\"Icon\"></p>";

        HtmlToRtfResult result = HtmlConversionDocument.Parse(html).ConvertToRtfWithEvidence();
        RtfImage large = Assert.Single(result.RequireValue().Paragraphs[0].Inlines.OfType<RtfImage>());
        RtfImage small = Assert.Single(result.RequireValue().Paragraphs[1].Inlines.OfType<RtfImage>());

        Assert.Equal(960, large.SourceWidth);
        Assert.Equal(640, large.SourceHeight);
        Assert.Equal(8640, large.DesiredWidthTwips);
        Assert.Equal(5760, large.DesiredHeightTwips);
        Assert.Null(small.DesiredWidthTwips);
        Assert.Null(small.DesiredHeightTwips);
        Assert.Contains(result.RtfDiagnostics, diagnostic => diagnostic.Code == "HtmlRtfImageFittedToPage");
        RtfImage reopened = Assert.IsType<RtfImage>(RtfDocument.Parse(result.RequireValue().ToRtf()).Blocks[0]);
        Assert.Equal(large.DesiredWidthTwips, reopened.DesiredWidthTwips);
        Assert.Equal(large.DesiredHeightTwips, reopened.DesiredHeightTwips);
    }

    [Fact]
    public void Html_ToRtfDocument_Uses_Shared_Image_Source_Resolution() {
        const string html = "<p><img src=\"https://example.test/chart.png\" data-src=\"data:image/jpeg;base64,/9g=\" alt=\"Chart\"></p>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfImage image = Assert.Single(Assert.Single(document.Paragraphs).Inlines.OfType<RtfImage>());
        Assert.Equal(OfficeImageFormat.Jpeg, image.Format);
        Assert.Equal("Chart", image.AltText);
    }

    [Fact]
    public void RtfDocument_ToHtml_Renders_Image_Dimensions() {
        RtfDocument document = RtfDocument.Create();
        RtfImage image = document.AddImage(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        image.AltText = "Chart";
        image.SourceWidth = 96;
        image.SourceHeight = 48;
        image.DesiredWidthTwips = 1440;
        image.DesiredHeightTwips = 720;

        string html = document.ToHtml(RtfHtmlExportOptions.CreateRoundTripProfile());

        AngleSharp.Dom.IElement rendered = Assert.Single(new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelectorAll("img"));
        Assert.Equal("Chart", rendered.GetAttribute("alt"));
        Assert.Equal("96", rendered.GetAttribute("width"));
        Assert.Equal("48", rendered.GetAttribute("height"));
        Assert.Equal("width:72pt;height:36pt;", rendered.GetAttribute("style"));

        RtfImage roundTripImage = Assert.Single(HtmlConversionDocument.Parse(html).ToRtf().Paragraphs[0].Inlines.OfType<RtfImage>());
        Assert.Equal(96, roundTripImage.SourceWidth);
        Assert.Equal(48, roundTripImage.SourceHeight);
        Assert.Equal(1440, roundTripImage.DesiredWidthTwips);
        Assert.Equal(720, roundTripImage.DesiredHeightTwips);
    }
}
