using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

[CollectionDefinition(OfficeSaveComRoundTrip.CollectionName, DisableParallelization = true)]
public sealed class ExcelOfficeSaveComCollection {
}

/// <summary>
/// Opens OfficeIMO workbooks in desktop Excel without repair, saves them through Excel and reloads Excel's copy.
/// Set OFFICEIMO_RUN_OFFICE_SAVE_COM_VALIDATION=1 to run; OFFICEIMO_OFFICE_SAVE_COM_OUTPUT overrides the output folder.
/// </summary>
[Collection(OfficeSaveComRoundTrip.CollectionName)]
public sealed class ExcelOfficeSaveComValidationTests {
    [OfficeSaveComFact]
    [Trait("Category", "MicrosoftOfficeInteroperability")]
    public void OfficeImoWorkbooks_OpenWithoutRepairAndSaveInDesktopExcel() {
        string directory = OfficeSaveComRoundTrip.ResolveOutputDirectory("Excel");
        var cases = new List<OfficeSaveComCase> {
            Case("values-styles", CreateValuesAndStyles(OfficeSaveComRoundTrip.FreshPath(directory, "values-styles.xlsx"))),
            Case("data-features", CreateDataFeatures(OfficeSaveComRoundTrip.FreshPath(directory, "data-features.xlsx"))),
            Case("annotations-media", CreateAnnotationsAndMedia(OfficeSaveComRoundTrip.FreshPath(directory, "annotations-media.xlsx"))),
            Case("charts", CreateCharts(OfficeSaveComRoundTrip.FreshPath(directory, "charts.xlsx"))),
            Case("print-protection", CreatePrintAndProtection(OfficeSaveComRoundTrip.FreshPath(directory, "print-protection.xlsx"))),
            Case("outline-sparklines-pivot", CreateOutlineSparklinesAndPivot(OfficeSaveComRoundTrip.FreshPath(directory, "outline-sparklines-pivot.xlsx"))),
            Case("load-edit-save", CreateLoadEditSave(directory)),
            CreateDamagedCalibration(directory)
        };

        IReadOnlyList<OfficeSaveComResult> results = OfficeSaveComRoundTrip.RunExcel(cases, SheetCount);
        string summary = OfficeSaveComRoundTrip.WriteSummary(directory, "Excel", results);
        OfficeSaveComRoundTrip.DeleteDocuments(results);
        OfficeSaveComRoundTrip.AssertResults(results, summary);
    }

    private static OfficeSaveComCase Case(string name, string path) => new(name, path, SheetCount(path));

    private static int SheetCount(string path) {
        using ExcelDocument document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        return document.Sheets.Count;
    }

    private static string CreateValuesAndStyles(string path) {
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet sheet = document.AddSheet("Values");
        sheet.Cell(1, 1).Value("Kind");
        sheet.Cell(1, 2).Value("Value");
        sheet.Cell(2, 1).Value("Text");
        sheet.Cell(2, 2).Value("Repeated text");
        sheet.Cell(3, 1).Value("Repeated");
        sheet.Cell(3, 2).Value("Repeated text");
        sheet.Cell(4, 1).Value("Rich text");
        sheet.Cell(4, 2).RichText(new ExcelRichTextRun("Bold") { Bold = true }, new ExcelRichTextRun(" and italic") { Italic = true });
        sheet.Cell(5, 1).Value("Integer");
        sheet.Cell(5, 2).Value(42);
        sheet.Cell(6, 1).Value("Double");
        sheet.Cell(6, 2).Value(Math.PI).NumberFormat("0.000");
        sheet.Cell(7, 1).Value("Decimal");
        sheet.Cell(7, 2).Value(1234.5m).NumberFormat("#,##0.00 [$EUR]");
        sheet.Cell(8, 1).Value("Date");
        sheet.Cell(8, 2).Value(new DateTime(2026, 3, 14)).NumberFormat("yyyy-mm-dd");
        sheet.Cell(9, 1).Value("Date and time");
        sheet.Cell(9, 2).Value(new DateTime(2026, 3, 14, 15, 9, 26)).NumberFormat("yyyy-mm-dd hh:mm:ss");
        sheet.Cell(10, 1).Value("Duration");
        sheet.Cell(10, 2).Value(TimeSpan.FromMinutes(95)).NumberFormat("[h]:mm");
        sheet.Cell(11, 1).Value("Boolean");
        sheet.Cell(11, 2).Value(true);
        sheet.Cell(12, 1).Value("Percent");
        sheet.Cell(12, 2).Value(0.375).NumberFormat("0.0%");
        sheet.Cell(13, 1).Value("Formula");
        sheet.Cell(13, 2).Formula("SUM(B5:B7)");
        sheet.Cell(14, 1).Value("Text formula");
        sheet.Cell(14, 2).Formula("CONCATENATE(A2,\" / \",B2)");
        sheet.Cell(15, 1).Value("Cross-sheet");
        sheet.Cell(15, 2).Formula("Lookup!B2*2");

        sheet.Range("A1:B1").Bold().FillColor(OfficeColor.Parse("1F4E79")).Color(OfficeColor.White);
        sheet.Range("A1:B15").Border(ExcelBorderStyle.Thin, OfficeColor.Parse("A6A6A6"));
        sheet.Range("A2:A15").Italic().FontFamily("Calibri").FontSize(OfficeLength.Points(10));
        sheet.Range("B2:B15").HorizontalAlignment(ExcelHorizontalAlignment.Right).VerticalAlignment(ExcelVerticalAlignment.Center);
        sheet.Cell(2, 2).Underline().Strikethrough();
        sheet.Range("D1:F1").Merge();
        sheet.Cell(1, 4).Value("Merged heading").HorizontalAlignment(ExcelHorizontalAlignment.Center);
        sheet.Range("D2:D4").Merge();
        sheet.Cell(2, 4).Value("A long label that wraps inside a vertically merged block").WrapText();
        sheet.Cell(6, 4).Value("Rotated").TextRotation(45);
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(18));
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(24));
        sheet.ColumnWidth(4, ExcelColumnWidth.Characters(30));
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(24)));
        sheet.RowHeight(2, ExcelColumnWidth.Length(OfficeLength.Points(36)));

        ExcelSheet lookup = document.AddSheet("Lookup");
        lookup.Cell(1, 1).Value("Key");
        lookup.Cell(1, 2).Value("Amount");
        lookup.Cell(2, 1).Value("Repeated text");
        lookup.Cell(2, 2).Value(21.5);
        document.Save();
        return path;
    }

    private static string CreateDataFeatures(string path) {
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet sheet = document.AddSheet("Orders");
        string[] regions = { "North", "South", "East", "West" };
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Product");
        sheet.Cell(1, 3).Value("Amount");
        sheet.Cell(1, 4).Value("Ordered");
        sheet.Cell(1, 5).Value("Status");
        for (int row = 2; row <= 21; row++) {
            sheet.Cell(row, 1).Value(regions[row % regions.Length]);
            sheet.Cell(row, 2).Value("Product " + (char)('A' + row % 5));
            sheet.Cell(row, 3).Value(row * 37.5);
            sheet.Cell(row, 4).Value(new DateTime(2026, 1, 1).AddDays(row * 3)).NumberFormat("yyyy-mm-dd");
            sheet.Cell(row, 5).Value(row % 3 == 0 ? "Closed" : "Open");
        }

        sheet.AddTable("A1:E21", true, "Orders", ExcelTableStyle.TableStyleMedium9);
        sheet.View.Freeze(topRows: 1, leftColumns: 1);
        sheet.Range("C2:C21").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "500");
        sheet.Range("C2:C21").ConditionalFormat().DataBar(OfficeColor.Parse("5B9BD5"));
        sheet.Range("C2:C21").ConditionalFormat().ColorScale(OfficeColor.Parse("F8696B"), OfficeColor.Parse("63BE7B"));
        sheet.Range("E2:E21").Validation().List(new[] { "Open", "Closed", "Pending" });
        sheet.Range("C2:C21").Validation().Decimal(ExcelDataValidationOperator.GreaterThanOrEqual, 0);
        sheet.Range("D2:D21").Validation().Date(ExcelDataValidationOperator.GreaterThan, new DateTime(2025, 12, 31));

        ExcelSheet filtered = document.AddSheet("Filtered");
        filtered.Cell(1, 1).Value("Name");
        filtered.Cell(1, 2).Value("Score");
        for (int row = 2; row <= 8; row++) {
            filtered.Cell(row, 1).Value("Person " + row);
            filtered.Cell(row, 2).Value(row * 11);
        }
        filtered.Range("A1:B8").AutoFilter().Column(1).GreaterThanOrEqual(30);
        filtered.Range("B2:B8").Validation().WholeNumber(ExcelDataValidationOperator.Between, 0, 100);
        filtered.Range("A2:A8").Validation().TextLength(ExcelDataValidationOperator.LessThanOrEqual, 20);
        filtered.Range("A2:A8").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.Equal, "\"Person 2\"");
        document.SetNamedRange("Scores", "'Filtered'!$B$2:$B$8", save: false);
        filtered.SetNamedRange("LocalFirst", "$A$2", save: false);
        document.SetNamedFormula("ScoreTotal", "SUM(Scores)", save: false);
        filtered.Cell(10, 1).Value("Total");
        filtered.Cell(10, 2).Formula("ScoreTotal");
        document.Save();
        return path;
    }

    private static string CreateAnnotationsAndMedia(string path) {
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet sheet = document.AddSheet("Notes");
        sheet.Cell(1, 1).Value("Item");
        sheet.Cell(2, 1).Value("Reviewed");
        sheet.Cell(3, 1).Value("Threaded");
        sheet.SetComment(2, 1, "Checked against the source system.", "OfficeIMO", "OI");
        sheet.SetCommentRichText(1, 1, new[] {
            new ExcelRichTextRun("Note: ") { Bold = true },
            new ExcelRichTextRun("rich text in a legacy note.")
        });
        sheet.AddThreadedComment("A3", "Please confirm the figures.", "Reviewer");
        sheet.SetHyperlink("B1", "https://officeimo.net/", "OfficeIMO website");
        sheet.SetHyperlink(2, 2, "mailto:info@example.com", "Send mail", true, "Opens the mail client");
        sheet.SetInternalLink(3, 2, "'Details'!A1", "Go to details");
        sheet.AddImage(5, 1, Png(OfficeColor.Parse("1F4E79")), new ExcelImageOptions { ContentType = "image/png" }).AltText("Blue square");
        sheet.AddImage("D5:F10", Png(OfficeColor.Parse("C00000")), new ExcelImageOptions { ContentType = "image/png" }).AltText("Red block");

        ExcelSheet details = document.AddSheet("Details");
        details.Cell(1, 1).Value("Details");
        details.SetInternalLink(2, 1, "'Notes'!A1", "Back to notes");
        document.Save();
        return path;
    }

    private static string CreateCharts(string path) {
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet sheet = document.AddSheet("Sales");
        sheet.Cell(1, 1).Value("Quarter");
        sheet.Cell(1, 2).Value("Revenue");
        sheet.Cell(1, 3).Value("Cost");
        string[] quarters = { "Q1", "Q2", "Q3", "Q4" };
        for (int index = 0; index < quarters.Length; index++) {
            sheet.Cell(index + 2, 1).Value(quarters[index]);
            sheet.Cell(index + 2, 2).Value(100 + index * 25);
            sheet.Cell(index + 2, 3).Value(70 + index * 10);
        }

        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C5",
            new ExcelChartOptions { Row = 2, Column = 6, Title = "Revenue and cost" });
        sheet.AddChart(OfficeChartType.Line, "A1:C5",
            new ExcelChartOptions { Row = 20, Column = 6, Title = "Trend" });
        sheet.AddChart(OfficeChartType.Pie, "A1:B5",
            new ExcelChartOptions { Row = 38, Column = 6, Title = "Revenue share" });
        var combo = new OfficeChartData(quarters, new[] {
            new OfficeSeries("Units", new[] { 10d, 14d, 19d, 23d }) {
                ChartType = OfficeChartType.ColumnClustered,
                AxisGroup = OfficeChartAxisGroup.Primary
            },
            new OfficeSeries("Margin", new[] { 0.21d, 0.24d, 0.26d, 0.3d }) {
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        sheet.AddChart(OfficeChartType.ColumnClustered, combo,
            new ExcelChartOptions { Row = 56, Column = 6, Title = "Units and margin" });
        sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Revenue vs cost", "Sales!$C$2:$C$5", "Sales!$B$2:$B$5") }),
            new ExcelChartOptions { Row = 2, Column = 16, Title = "Revenue vs cost" });
        document.Save();
        return path;
    }

    private static string CreatePrintAndProtection(string path) {
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet report = document.AddSheet("Report");
        for (int row = 1; row <= 60; row++) {
            report.Cell(row, 1).Value(row == 1 ? "Line" : "Line " + row);
            report.Cell(row, 2).Value(row == 1 ? (object)"Amount" : row * 3.25);
        }
        report.PageSetup.Orientation = OfficePageOrientation.Landscape;
        report.PageSetup.PaperSize = ExcelPaperSize.A4;
        report.PageSetup.FitToWidth = 1;
        report.PageSetup.FitToHeight = 0;
        report.PageSetup.PrintArea = "A1:B60";
        report.PageSetup.PrintTitles(1, 1);
        report.PageSetup.Margins(OfficeLength.Inches(0.5), OfficeLength.Inches(0.5), OfficeLength.Inches(0.75), OfficeLength.Inches(0.75),
            OfficeLength.Inches(0.3), OfficeLength.Inches(0.3));
        report.PageSetup.PrintGridLines = true;
        report.PageSetup.HorizontalCentered = true;
        report.PageSetup.Header.Left.Text = "&A";
        report.PageSetup.Header.Center.Text = "Quarterly report";
        report.PageSetup.Header.Right.Text = "Page &P of &N";
        report.PageSetup.Footer.Left.Text = "Generated &D &T";
        report.PageSetup.Footer.Right.Image(Png(OfficeColor.Parse("1F4E79")), contentType: "image/png",
            width: OfficeLength.Points(48), height: OfficeLength.Points(16));
        report.AddManualRowPageBreak(30);
        report.Protect(new ExcelSheetProtectionOptions { AllowFormatColumns = true, Password = "officeimo" });

        ExcelSheet second = document.AddSheet("Second");
        second.Cell(1, 1).Value("Second sheet");
        second.PageSetup.Orientation = OfficePageOrientation.Portrait;
        second.PageSetup.DifferentFirstPage = true;
        second.PageSetup.FirstPageHeader.Center.Text = "Cover page";
        second.PageSetup.Header.Center.Text = "Following pages";
        ExcelSheet third = document.AddSheet("Third");
        third.Cell(1, 1).Value("Third sheet");
        document.ProtectWorkbook(new ExcelWorkbookProtectionOptions { ProtectStructure = true, Password = "officeimo" });
        document.Save();
        return path;
    }

    private static string CreateOutlineSparklinesAndPivot(string path) {
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet sheet = document.AddSheet("Trends");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Jan");
        sheet.Cell(1, 3).Value("Feb");
        sheet.Cell(1, 4).Value("Mar");
        sheet.Cell(1, 5).Value("Trend");
        string[] regions = { "North", "South", "East", "West" };
        for (int row = 2; row <= 5; row++) {
            sheet.Cell(row, 1).Value(regions[row - 2]);
            for (int column = 2; column <= 4; column++) sheet.Cell(row, column).Value((row * 7 + column * 5) % 23 - 4);
        }
        sheet.AddSparklines("B2:D5", "E2:E5", ExcelSparklineType.Line, displayMarkers: true, displayHighLow: true);
        sheet.GroupRows(3, 4);
        sheet.GroupColumns(2, 3, collapsed: false);

        ExcelSheet source = document.AddSheet("Source");
        source.Cell(1, 1).Value("Region");
        source.Cell(1, 2).Value("Date");
        source.Cell(1, 3).Value("Sales");
        for (int index = 0; index < 8; index++) {
            source.Cell(index + 2, 1).Value(regions[index % regions.Length]);
            source.Cell(index + 2, 2).Value(new DateTime(2026, index + 1, 1)).NumberFormat("yyyy-mm-dd");
            source.Cell(index + 2, 3).Value((index + 1) * 100d);
        }
        source.AddPivotTable("A1:C9", "E2", new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Total Sales") }
        });
        document.Save();
        return path;
    }

    private static string CreateLoadEditSave(string directory) {
        string original = CreateValuesAndStyles(OfficeSaveComRoundTrip.FreshPath(directory, "load-edit-source.xlsx"));
        string edited = OfficeSaveComRoundTrip.FreshPath(directory, "load-edit-save.xlsx");
        File.Copy(original, edited, overwrite: true);
        File.Delete(original);
        using (ExcelDocument document = ExcelDocument.Load(edited)) {
            ExcelSheet values = document.Sheets[0];
            values.Cell(2, 2).Value("Edited text");
            values.Cell(16, 1).Value("Added after load");
            values.Cell(16, 2).Formula("B5*2");
            values.Range("A16:B16").Bold();
            values.SetComment(16, 1, "Added while editing.");
            ExcelSheet added = document.AddSheet("Added");
            added.Cell(1, 1).Value("Name");
            added.Cell(1, 2).Value("Total");
            added.Cell(2, 1).Value("Alpha");
            added.Cell(2, 2).Value(3);
            added.Cell(3, 1).Value("Beta");
            added.Cell(3, 2).Value(5);
            added.AddTable("A1:B3", true, "AddedTable", ExcelTableStyle.TableStyleLight9);
            added.AddChart(OfficeChartType.BarClustered, "A1:B3", new ExcelChartOptions { Row = 2, Column = 4, Title = "Added" });
            document.Save();
        }
        return edited;
    }

    /// <summary>
    /// A known-good workbook whose second cell repeats the first cell's reference. Excel ignores unknown elements,
    /// so a duplicate cell is used: Excel needs to repair it, and with alerts off it refuses to open the file.
    /// </summary>
    private static OfficeSaveComCase CreateDamagedCalibration(string directory) {
        string path = OfficeSaveComRoundTrip.FreshPath(directory, "calibration-damaged.xlsx");
        using (ExcelDocument document = ExcelDocument.Create(path)) {
            ExcelSheet sheet = document.AddSheet("Damaged");
            sheet.Cell(1, 1).Value("Calibration");
            sheet.Cell(2, 1).Value(1);
            document.Save();
        }

        PackageEntries.Rewrite(path, "xl/worksheets/sheet1.xml", xml => {
            Assert.Contains("r=\"A2\"", xml);
            return xml.Replace("r=\"A2\"", "r=\"A1\"");
        });
        return new OfficeSaveComCase("calibration-damaged", path, 1, calibration: true);
    }

    private static byte[] Png(OfficeColor color) {
        var image = new OfficeRasterImage(16, 16, OfficeColor.Transparent);
        image.Fill(color);
        return OfficePngWriter.Encode(image);
    }
}
