using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelExportCultureTests {
    private static readonly CultureInfo German = CultureInfo.GetCultureInfo("de-DE");

    private static ExcelDocument CreateValues() {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Values");
        sheet.Cell(1, 1).Value(1.5);
        sheet.Cell(2, 1).Value(-1234567.891).NumberFormat("#,##0.00");
        sheet.Cell(3, 1).Value(new DateTime(2026, 3, 5)).NumberFormat("d mmmm yyyy");
        sheet.Cell(4, 1).Value(new DateTime(2026, 3, 5)).NumberFormat("[$-409]d mmmm yyyy");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(24));
        return document;
    }

    private static string PdfText(ExcelDocument document, CultureInfo? culture, bool insets = false) =>
        PdfReadDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            Culture = culture, IncludeSheetHeadings = false, HeaderRowCount = 0,
            WorksheetCellInsets = insets ? (_, _, _) => (1D, 0D, 1D, 0D) : null
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })).ExtractText();

    [Fact]
    public void PdfCellsFollowTheCultureAndStayInvariantWithoutOne() {
        using ExcelDocument document = CreateValues();

        string german = PdfText(document, German);
        Assert.Contains("1,5", german);
        Assert.Contains("-1.234.567,89", german);
        Assert.Contains("5 März 2026", german);
        Assert.Contains("5 March 2026", german);

        string invariant = PdfText(document, null);
        Assert.Contains("1.5", invariant);
        Assert.Contains("-1,234,567.89", invariant);
        Assert.DoesNotContain("März", invariant);
    }

    [Theory]
    [InlineData("fr-FR", "1 234 567,89")]
    [InlineData("sv-SE", "-12,5")]
    [InlineData("en-IN", "12,34,567.89")]
    public void PdfCellsUseTheSeparatorsGroupsAndSignOfTheCulture(string culture, string expected) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Values");
        sheet.Cell(1, 1).Value(1234567.89).NumberFormat("#,##0.00");
        sheet.Cell(2, 1).Value(-12.5).NumberFormat("0.0");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(24));
        string text = PdfText(document, CultureInfo.GetCultureInfo(culture))
            .Replace('\u202F', ' ').Replace('\u00A0', ' ').Replace('\u2212', '-');
        Assert.Contains(expected, text);
    }

    [Fact]
    public void PdfFillsAColumnWithHashesByTheWidthOfTheLocalizedText() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Dates");
        // "May" fits this column with any font; its Finnish form "toukokuu" does not. Without cell insets the
        // choice needs the workbook font, which not every machine has.
        sheet.Cell(1, 1).Value(new DateTime(2026, 5, 1)).NumberFormat("mmmm");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(5));

        Assert.Contains("May", PdfText(document, null, insets: true));
        string finnish = PdfText(document, CultureInfo.GetCultureInfo("fi-FI"), insets: true);
        Assert.Contains("##", finnish);
        Assert.DoesNotContain("touko", finnish);
    }

    [Fact]
    public void PdfShowsATimeOfDayStoredAsTextLikeItsFraction() {
        using var source = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Dates");
            sheet.Cell(1, 1).Value(0d).NumberFormat("yyyy-mm-dd hh:mm");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(35));
            created.Save(source);
        }
        source.Position = 0;
        using (var package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(source, true)) {
            var cell = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
            cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.Date;
            cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("12:00:00");
        }
        source.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(source);
        string text = PdfText(document, CultureInfo.InvariantCulture);
        Assert.Contains("1900-01-00", text);
        Assert.Contains("12:00", text);
    }

    [Fact]
    public void PdfWritesDatesOutsideTheCalendarOfTheCultureInvariantly() {
        var culture = new CultureInfo("ar-SA");
        culture.DateTimeFormat.Calendar = new UmAlQuraCalendar();
        using var source = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Dates");
            sheet.Cell(1, 1).Value(0d).NumberFormat("yyyy-mm-dd");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(35));
            created.Save(source);
        }
        source.Position = 0;
        using (var package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(source, true)) {
            var cell = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
            cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.Date;
            cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("2100-01-02T00:00:00");
        }
        source.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(source);
        Assert.Contains("2100", PdfText(document, culture));
    }

    [Fact]
    public void HeaderDatesOutsideTheCalendarOfTheCultureAreWrittenInvariantly() {
        var culture = new CultureInfo("ar-SA");
        culture.DateTimeFormat.Calendar = new UmAlQuraCalendar();
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.Cell(row, 1).Value("Row " + row.ToString(CultureInfo.InvariantCulture));
        sheet.PageSetup.Header.Left.Text = "&D";
        sheet.AddManualRowPageBreak(2, save: false);

        string svg = System.Text.Encoding.UTF8.GetString(sheet.ToImages(new ExcelImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Scope = ExcelImageExportScope.Range, Range = "A1:P4",
            PageBreaks = ExcelImageExportPageBreaks.Manual, Culture = culture, HeaderFooterDateTime = new DateTime(2100, 1, 2)
        })[1].Bytes);

        Assert.Contains(">01/02/2100<", svg);
    }

    [Fact]
    public void FractionsOfASecondUseTheDecimalSeparatorOfTheCulture() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Times");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(30));
        double time = 75.25 / 86400D;
        sheet.Cell(1, 1).Value(time).NumberFormat("mm:ss.00");
        sheet.Cell(2, 1).Value(time).NumberFormat("[s].00\" s.0\"");

        string german = PdfText(document, German), invariant = PdfText(document, null);

        Assert.Contains("01:15,25", german);
        Assert.Contains("75,25 s.0", german);
        Assert.Contains("01:15.25", invariant);
        Assert.Contains("75.25 s.0", invariant);
    }

    [Fact]
    public void HtmlKeepsTheInvariantValueOfACellWithAConditionalFill() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Values");
        sheet.Cell(1, 1).Value(1234).NumberFormat("0.0\"  x\"");
        string plain = ValueAttribute(document);
        sheet.Range("A1:A1").ConditionalFormat().Formula("A1>0", fillColor: OfficeColor.Parse("#FFFF00"));
        Assert.Equal(plain, ValueAttribute(document));

        static string ValueAttribute(ExcelDocument document) => System.Text.RegularExpressions.Regex.Match(
            document.ToHtml(new ExcelHtmlExportOptions { Culture = German }), "data-officeimo-value=\"([^\"]*)\"").Groups[1].Value;
    }

    [Fact]
    public void HtmlShowsLocalizedValuesAndImportsTheSameTypedValues() {
        using ExcelDocument document = CreateValues();
        document.Sheets[0].AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Rate", new[] { 1.25, 3.75 }) }),
            new ExcelChartOptions { Row = 6, Column = 1 });

        string html = document.ToHtml(new ExcelHtmlExportOptions { Culture = German });
        Assert.Contains(">1,5<", html);
        Assert.Contains("-1.234.567,89", html);
        Assert.Contains("5 März 2026", System.Net.WebUtility.HtmlDecode(html));
        Assert.Contains(">1,25</td>", html);

        using ExcelDocument restored = HtmlConversionDocument.Parse(html).ToExcel();
        ExcelSheet sheet = restored.Sheets[0];
        Assert.Equal(1.5, sheet.Cell(1, 1).GetValue<double>());
        Assert.Equal(-1234567.891, sheet.Cell(2, 1).GetValue<double>());
        Assert.Equal(new DateTime(2026, 3, 5), sheet.Cell(3, 1).GetValue<DateTime>());
        Assert.True(restored.Sheets.SelectMany(item => item.Charts).Single().TryGetSnapshot(out ExcelChartInfo chart));
        Assert.Equal(new[] { 1.25, 3.75 }, chart.SourceData.Series[0].Values);

        string invariant = document.ToHtml();
        Assert.Contains(">1.5<", invariant);
        Assert.Contains(">1.25</td>", invariant);
        Assert.Equal(invariant, document.ToHtml(new ExcelHtmlExportOptions()));
    }

    [Fact]
    public void ImagesDrawLocalizedCellsWithoutChangingConditionalFormatting() {
        using ExcelDocument document = CreateValues();
        ExcelSheet sheet = document.Sheets[0];
        sheet.Range("A1:A4").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "1.5", fillColor: OfficeColor.Parse("C6EFCE"));
        ExcelRange range = sheet.Range("A1:A4");

        ExcelRangeVisualInfo invariant = range.CreateVisualSnapshot(new ExcelImageExportOptions());
        ExcelRangeVisualInfo german = range.CreateVisualSnapshot(new ExcelImageExportOptions { Culture = German });

        Assert.Equal(new[] { "1.5", "-1,234,567.89", "5 March 2026", "5 March 2026" }, invariant.Cells.Select(cell => cell.Text));
        Assert.Equal(new[] { "1,5", "-1.234.567,89", "5 März 2026", "5 March 2026" }, german.Cells.Select(cell => cell.Text));
        Assert.Equal(invariant.Cells.Select(cell => cell.Style.FillColorArgb), german.Cells.Select(cell => cell.Style.FillColorArgb));
        Assert.Equal("FFC6EFCE", german.Cells[0].Style.FillColorArgb);
    }

    [Fact]
    public void ChartAxesAndDataLabelsFollowTheCulture() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Charts").AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Rate", new[] { 0.35, 0.85 }) }),
            new ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320) });
        chart.DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, NumberFormat = "0.00" });

        string Svg(CultureInfo? culture) => Encoding.UTF8.GetString(chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Culture = culture
        }).Bytes);

        string german = Svg(German);
        Assert.Contains(">0,35<", german);
        Assert.DoesNotMatch(@">\d+\.\d+<", german);
        string invariant = Svg(null);
        Assert.Contains(">0.35<", invariant);
        Assert.DoesNotMatch(@">\d+,\d+<", invariant);

        // The same labels, drawn by the PDF exporter.
        Assert.Contains("0,35", PdfText(document, German));
        Assert.Contains("0.35", PdfText(document, null));
    }
}
