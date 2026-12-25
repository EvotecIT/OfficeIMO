using Xunit;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Tests;

public sealed class OpenDocumentTextOutsideBlocksTests {
    private const string Box = "svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"8cm\" svg:height=\"2cm\"";

    [Fact]
    public void Spreadsheet_ShapesHeadersAndTextFormatsMoveToExcel() {
        byte[] file = Flat("spreadsheet",
            "<number:text-style style:name=\"N1\"><number:text>Ref </number:text><number:text-content/></number:text-style>" +
            "<style:style style:name=\"ce1\" style:family=\"table-cell\" style:data-style-name=\"N1\"/>",
            "<style:header><style:region-left><text:p>R&amp;D Data <text:page-number>1</text:page-number> <text:sheet-name>Data</text:sheet-name> <text:date text:fixed=\"true\">May 1</text:date></text:p></style:region-left></style:header>" +
            "<style:footer><text:p>" + new string('x', 300) + "</text:p></style:footer>",
            "<table:table table:name=\"Data\"><table:shapes><draw:custom-shape " + Box + "><text:p>First</text:p><text:p>Second</text:p></draw:custom-shape></table:shapes>" +
            "<table:table-row><table:table-cell table:style-name=\"ce1\" office:value-type=\"string\"><text:p>Alpha</text:p><draw:rect svg:x=\"0.5cm\" svg:y=\"0.2cm\" svg:width=\"4cm\" svg:height=\"1cm\"><text:p>Inside</text:p></draw:rect></table:table-cell></table:table-row></table:table>");
        OfficeConversionReport? report = null;
        using ExcelDocument workbook = OdsDocument.Load(new MemoryStream(file)).ToExcel(new OdsExcelExportOptions { OnReport = value => report = value });

        ExcelSheet sheet = workbook.Sheets[0];
        Assert.Equal(new[] { "First\nSecond", "Inside" }, sheet.Shapes.Select(shape => shape.Text));
        ExcelShape inside = sheet.Shapes[1];
        Assert.Equal((0.5D, 0.2D), (Math.Round(inside.OffsetX.ToCentimeters(), 2), Math.Round(inside.OffsetY.ToCentimeters(), 2)));
        Assert.Equal("R&&D Data &P &A May 1", sheet.PageSetup.Header.Left.Text);
        Assert.Equal("Ref Alpha", sheet.Cell(1, 1).GetFormattedText());
        // The page number became an Excel code, so nothing is reported as lost.
        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Location == "source-text-fields");
        // Excel accepts 255 characters, so the footer is left out and reported.
        Assert.Equal(string.Empty, sheet.PageSetup.Footer.Center.Text ?? string.Empty);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Message.Contains("255", StringComparison.Ordinal));
    }

    [Fact]
    public void Spreadsheet_PageVariantsKeepTheCommonFooterOrShowNone() {
        byte[] file = Flat("spreadsheet", string.Empty,
            "<style:header-left><text:p>Even</text:p></style:header-left><style:footer-first><text:p/></style:footer-first><style:footer-left style:display=\"false\"/><style:footer><text:p>Common</text:p></style:footer>",
            "<table:table table:name=\"Data\"><table:table-row><table:table-cell/></table:table-row></table:table>");
        using ExcelDocument workbook = OdsDocument.Load(new MemoryStream(file)).ToExcel();

        ExcelSheetPageSetup setup = workbook.Sheets[0].PageSetup;
        Assert.Equal(("Even", "Common", "Common"), (setup.EvenPageHeader.Center.Text, setup.EvenPageFooter.Center.Text, setup.Footer.Center.Text));
        // An empty footer for the first page means that it has none.
        Assert.True(setup.DifferentFirstPage);
        Assert.Equal(string.Empty, setup.FirstPageFooter.Center.Text ?? string.Empty);
    }

    [Fact]
    public void Drawing_DrawsTheTextOfATableAndOfALinkedShape() {
        byte[] file = Flat("drawing", "<style:style style:name=\"grow\" style:family=\"graphic\"><style:graphic-properties draw:auto-grow-height=\"true\" draw:auto-grow-width=\"false\" draw:textarea-vertical-align=\"top\"/></style:style>", string.Empty,
            "<draw:page draw:name=\"p\" draw:master-page-name=\"Standard\"><draw:frame " + Box + "><table:table><table:table-row>" +
            "<table:table-cell><text:p>Cellword</text:p><office:annotation><text:p>Commentword</text:p></office:annotation></table:table-cell><table:table-cell><text:p>Nextword</text:p></table:table-cell></table:table-row></table:table></draw:frame>" +
            // Seven equal shares of this width add up to a little more than the width.
            "<draw:frame " + Box + "><table:table><table:table-row>" + string.Concat(Enumerable.Repeat("<table:table-cell><text:p>7th</text:p></table:table-cell>", 7)) + "</table:table-row></table:table></draw:frame>" +
            "<draw:a><draw:frame svg:x=\"2cm\" svg:y=\"9cm\" svg:width=\"8cm\" svg:height=\"0.1cm\" draw:style-name=\"grow\"><draw:text-box><text:p>Growingword</text:p></draw:text-box></draw:frame></draw:a>" +
            "<draw:a><draw:rect " + Box + "><text:p>Linkedword</text:p></draw:rect></draw:a><draw:frame " + Box + "><draw:object><math:math><math:mfrac><math:mrow><math:mi>a</math:mi><math:mo>+</math:mo><math:mi>b</math:mi></math:mrow><math:mn>2</math:mn></math:mfrac></math:math></draw:object></draw:frame></draw:page>");
        string svg = OfficeDrawingSvgExporter.ToSvg(OdgDocument.Load(new MemoryStream(file)).Pages[0].ToDrawing());

        foreach (string word in new[] { "Cellword", "Nextword", "Linkedword", "Growingword", "(a+b)/2", "7th" }) Assert.Contains(word, svg);
        Assert.DoesNotContain("Commentword", svg);
    }

    private static byte[] Flat(string kind, string styles, string headers, string body) {
        return Encoding.UTF8.GetBytes("<office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
            "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" " +
            "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " +
            "xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:math=\"http://www.w3.org/1998/Math/MathML\" office:version=\"1.3\" " +
            "office:mimetype=\"application/vnd.oasis.opendocument." + (kind == "drawing" ? "graphics" : kind) + "\"><office:automatic-styles>" + styles +
            "<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"29.7cm\"/></style:page-layout></office:automatic-styles>" +
            "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">" + headers + "</style:master-page></office:master-styles>" +
            "<office:body><office:" + kind + ">" + body + "</office:" + kind + "></office:body></office:document>");
    }
}
