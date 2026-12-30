using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_PivotWithoutRenderedCellsIsCalculatedFromItsCache(bool selectLiveSheet) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Sales");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Revenue");
        string[] regions = { "North", "South", "North", "East" };
        for (int index = 0; index < regions.Length; index++) {
            sheet.Cell(index + 2, 1).Value(regions[index]);
            sheet.Cell(index + 2, 2).Value(100d * (index + 1));
        }

        sheet.AddPivotTable(sourceRange: "A1:B5", destinationCell: "D1", new ExcelPivotTableOptions { Name = "RevenuePivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, "Total Revenue") } });

        using var stream = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(stream, new ExcelPdfExportOptions {
            Sheets = selectLiveSheet ? new[] { OfficeSheetSelector.From(sheet) } : null
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(stream.ToArray());
        string text = string.Join(" ", Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).Select(word => word.Text));
        Assert.Contains("400", text.Split(' '));
        Assert.Contains("Total", text);
        // Rendering for the PDF must not write the pivot output into the caller's workbook.
        Assert.Contains("RevenuePivot", sheet.GetPivotTablesWithoutRenderedCells());
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code.Contains("pivot-table", StringComparison.Ordinal));
    }

    // The formula at C6 owns D6:E6, which only the write of the pivot table notices, after its first rows.
    [Fact]
    public void SaveAsPdf_PivotThatFailsWhileItIsWrittenLeavesNoCellsAndKeepsTheOthers() {
        using var input = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet data = created.AddSheet("Data");
            data.Cell(1, 1).Value("Region");
            data.Cell(1, 2).Value("Revenue");
            string[] regions = { "North", "South", "West", "East", "North" };
            for (int index = 0; index < regions.Length; index++) {
                data.Cell(index + 2, 1).Value(regions[index]);
                data.Cell(index + 2, 2).Value(100d * (index + 1));
            }
            foreach (string name in new[] { "First", "Blocked", "Last" }) {
                created.AddSheet(name).AddPivotTable(data, "A1:B6", "D3", new ExcelPivotTableOptions {
                    Name = name + "Pivot", RowFields = new[] { "Region" },
                    DataFields = new[] { new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, name + "Sum") }
                });
            }
            created["Blocked"].Cell(1, 1).Value("Heading");
            created["Blocked"].SetDynamicArrayFormula("C6", "SEQUENCE(1,3)");
            created.Save(input);
        }
        using (var package = new System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            System.IO.Compression.ZipArchiveEntry entry = package.Entries.Single(item => {
                using var reader = new StreamReader(item.Open());
                return item.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal) && reader.ReadToEnd().Contains("SEQUENCE", StringComparison.Ordinal);
            });
            System.Xml.Linq.XDocument sheet;
            using (Stream read = entry.Open()) sheet = System.Xml.Linq.XDocument.Load(read);
            System.Xml.Linq.XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            sheet.Descendants(main + "f").Single().SetAttributeValue("ref", "C6:E6");
            using Stream write = entry.Open();
            write.SetLength(0);
            sheet.Save(write);
        }
        input.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(input);

        using var stream = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(stream);

        using PdfPigDocument pdf = PdfPigDocument.Open(stream.ToArray());
        string text = string.Join(" ", Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).Select(word => word.Text));
        Assert.Contains("FirstSum", text);
        Assert.Contains("Heading", text);
        Assert.DoesNotContain("BlockedSum", text);
        Assert.Contains("LastSum", text);
        OfficeDiagnostic failure = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code.Contains("pivot-table", StringComparison.Ordinal));
        Assert.Contains("'BlockedPivot'", failure.Message);
        Assert.Contains("dynamic array", failure.Message);
    }

    [Fact]
    public void BuiltInMediumTableStylesDrawHorizontalRulesOnly() {
        using ExcelDocument document = ExcelDocument.Create();
        Assert.True(ExcelBuiltInTableStylePaletteResolver.TryCreate(document, "TableStyleMedium2", out ExcelBuiltInTableStylePalette? medium));
        Assert.Equal(ExcelTableStyleBorderLayout.Horizontal, medium!.BorderLayout);
        Assert.True(ExcelBuiltInTableStylePaletteResolver.TryCreate(document, "TableStyleLight1", out ExcelBuiltInTableStylePalette? light));
        Assert.Equal(ExcelTableStyleBorderLayout.OutlineHorizontal, light!.BorderLayout);
        Assert.True(ExcelBuiltInTableStylePaletteResolver.TryCreate(document, "TableStyleLight15", out ExcelBuiltInTableStylePalette? grid));
        Assert.Equal(ExcelTableStyleBorderLayout.Grid, grid!.BorderLayout);
    }

    [Fact]
    public void SaveAsPdf_MediumTableStyleHasNoVerticalInnerLines() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Table");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(1, 2).Value("Value");
        sheet.Cell(1, 3).Value("Other");
        for (int row = 2; row <= 4; row++) {
            sheet.Cell(row, 1).Value("Row " + row);
            sheet.Cell(row, 2).Value(row);
            sheet.Cell(row, 3).Value(row * 2);
        }

        sheet.AddTable("A1:C4", true, "Values", ExcelTableStyle.TableStyleMedium2);
        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        var page = pdf.GetPage(1);
        double nameX = FindWordStartX(page, "Name");
        double valueX = FindWordStartX(page, "Value");
        // A stroked vertical segment between the first two columns would be an inner vertical border.
        bool hasVerticalInnerLine = page.Paths
            .Select(path => path.GetBoundingRectangle())
            .Where(box => box.HasValue)
            .Select(box => box!.Value)
            .Any(box => box.Width < 1.5 && box.Height > 5 && box.Left > nameX + 5 && box.Right < valueX - 1);
        Assert.False(hasVerticalInnerLine);
    }

    [Fact]
    public void AutoFitColumns_AllowsForBoldTableHeaderAndFilterButton() {
        using ExcelDocument plain = ExcelDocument.Create();
        ExcelSheet plainSheet = plain.AddSheet("Plain");
        plainSheet.Cell(1, 1).Value("Classification");
        plainSheet.Cell(2, 1).Value("A");
        plainSheet.AutoFitColumns();

        using ExcelDocument table = ExcelDocument.Create();
        ExcelSheet tableSheet = table.AddSheet("Table");
        tableSheet.Cell(1, 1).Value("Classification");
        tableSheet.Cell(2, 1).Value("A");
        tableSheet.AddTable("A1:A2", true, "Classes", ExcelTableStyle.TableStyleMedium2);
        tableSheet.AutoFitColumns();

        double plainWidth = plainSheet.GetColumnDefinitions().Single(column => column.StartIndex <= 1 && column.EndIndex >= 1).Width!.Value.ToCharacters(plainSheet);
        double tableWidth = tableSheet.GetColumnDefinitions().Single(column => column.StartIndex <= 1 && column.EndIndex >= 1).Width!.Value.ToCharacters(tableSheet);
        // A filter button is about two and a half digit widths wide.
        Assert.True(tableWidth > plainWidth + 2D, $"Table header width {tableWidth} should exceed the plain width {plainWidth} by the filter button.");
    }

    [Fact]
    public void SaveAsPdf_WideChartPrintsAtFullScaleAcrossPages() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Chart");
        sheet.Cell(1, 1).Value("Quarter");
        sheet.Cell(1, 2).Value("Value");
        for (int row = 2; row <= 5; row++) {
            sheet.Cell(row, 1).Value("Q" + (row - 1));
            sheet.Cell(row, 2).Value(row * 10);
        }

        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B5", new ExcelChartOptions { Row = 7, Column = 1, Width = OfficeLength.Pixels(1100), Height = OfficeLength.Pixels(300), Title = "Wide chart" });
        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        // At 100 % the 825 pt chart does not fit a 468 pt Letter text width and continues on a second page.
        Assert.True(pdf.NumberOfPages >= 2);
        var quarter = pdf.GetPage(1).GetWords().First(word => word.Text == "Quarter");
        Assert.InRange(quarter.Letters[0].PointSize, 10.5, 11.5);
    }

    [Fact]
    public void SaveAsPdf_HeaderPictureStaysInsideTheTopMargin() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("FirstRow");
        sheet.PageSetup.Header.Center.Text = "Logo Header";
        sheet.PageSetup.Header.Center.Image(CreateMinimalRgbPng(), width: OfficeLength.Points(96), height: OfficeLength.Points(40));

        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions {
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(420), OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(54))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        OfficeIMO.Pdf.PdfImagePlacement image = Assert.Single(OfficeIMO.Pdf.PdfImageExtractor.ExtractImagePlacements(bytes));
        // PDF y grows upwards: the body starts 54 pt below the top of the 320 pt page.
        Assert.True(image.Y >= 320D - 54D - 0.01D, $"Header picture bottom {image.Y} overlaps the sheet body.");
        Assert.True(image.Y + image.Height <= 320D + 0.01D);
    }
}
