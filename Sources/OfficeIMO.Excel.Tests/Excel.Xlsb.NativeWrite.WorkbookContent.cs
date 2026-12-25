using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using System.IO.Compression;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Workbook, worksheet and formula content that an XLSX workbook keeps when it is saved as XLSB, and edited afterwards.</summary>
public sealed class ExcelXlsbWorkbookContentTests {
    private const string VmlRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

    [Theory]
    [InlineData("SUM(Data!A:A)", "SUM('Data'!A:A)")]
    [InlineData("SUM($3:$4)", "SUM($3:$4)")]
    [InlineData("SUM(A70000:XFD1048576)", "SUM(A70000:XFD1048576)")]
    [InlineData("IF(A1>1,IF(A2>2,SUMIFS(A1:A3,A1:A3,\">1\"),\"low\"),\"none\")", "IF(A1>1,IF(A2>2,SUMIFS(A1:A3,A1:A3,\">1\"),\"low\"),\"none\")")]
    [InlineData("_xlfn.XLOOKUP(A1,A1:A3,A1:A3)", "_xlfn.XLOOKUP(A1,A1:A3,A1:A3)")]
    [InlineData("NETWORKDAYS(A1,A2)", "NETWORKDAYS(A1,A2)")]
    [InlineData("SUM(#REF!,A1)", "SUM(#REF!,A1)")]
    public void Formulas_keep_their_text_through_xlsb(string formula, string expected) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
        sheet.Cell(1, 5).Formula(formula);

        using ExcelDocument reloaded = Load(ToXlsb(document));

        Assert.Equal(expected, reloaded["Data"].GetFormulaText(1, 5));
    }

    [Fact]
    public void Defined_names_over_several_sheets_and_beside_local_names_survive_xlsb() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            foreach (string name in new[] { "First", "Middle", "Last" }) created.AddSheet(name).Cell(1, 1).Value(2);
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                Workbook workbook = package.WorkbookPart!.Workbook!;
                workbook.InsertAfter(new DefinedNames(
                    new DefinedName("SUM(First:Last!$A$1)") { Name = "Across" },
                    new DefinedName("'First'!$A$1") { Name = "Rate", LocalSheetId = 0U },
                    new DefinedName("'Last'!$A$1") { Name = "Rate" },
                    new DefinedName("Rate*2") { Name = "Twice" }), workbook.Sheets);
            });
        }

        using ExcelDocument reloaded = Load(ToXlsb(Load(xlsx)));

        using SpreadsheetDocument saved = reloaded.SdkSnapshot();
        DefinedName[] names = saved.WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>().ToArray();
        Assert.Equal("SUM('First:Last'!$A$1)", names.Single(name => name.Name == "Across").Text);
        Assert.Equal("Rate*2", names.Single(name => name.Name == "Twice").Text);
        Assert.Equal(2, names.Count(name => name.Name == "Rate"));
    }

    [Fact]
    public void Workbook_parts_survive_xlsb_and_an_edit_of_the_loaded_file() {
        byte[] macros = { 1, 2, 3, 4, 5 };
        byte[] printer = { 9, 8, 7, 6 };
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
            sheet.SetDynamicArrayFormula("C1", "_xlfn._xlws.SORT(A1:A3)");
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorkbookPart workbook = package.WorkbookPart!;
                Feed(workbook.AddNewPart<VbaProjectPart>(), macros);
                CustomXmlPart custom = workbook.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                Feed(custom, Encoding.UTF8.GetBytes("<invoice xmlns=\"urn:example\"><id>7</id></invoice>"));
                WorksheetPart worksheet = workbook.WorksheetParts.Single();
                SpreadsheetPrinterSettingsPart settings = worksheet.AddNewPart<SpreadsheetPrinterSettingsPart>("rIdPrinter");
                Feed(settings, printer);
                worksheet.Worksheet!.Append(new PageSetup { Orientation = OrientationValues.Landscape, Id = "rIdPrinter" });
            });
        }

        byte[] converted = ToXlsb(Load(xlsx));
        using ExcelDocument edited = Load(converted);
        edited["Data"].Cell(2, 1).Value(20);
        byte[] rewritten = ToXlsb(edited);

        foreach (byte[] xlsb in new[] { converted, rewritten }) {
            using ExcelDocument reloaded = Load(xlsb);
            Assert.Equal(macros, reloaded.GetVbaProjectBytes());
            ExcelFormulaCellInfo formula = Assert.Single(reloaded["Data"].InspectFormulas().Formulas);
            Assert.True(formula.IsDynamicArray);
            Assert.Equal(printer, FindEntry(xlsb, bytes => bytes.SequenceEqual(printer)));
            Assert.NotNull(FindEntry(xlsb, bytes => Encoding.UTF8.GetString(bytes).Contains("urn:example")));
        }
    }

    [Fact]
    public void Header_pictures_survive_xlsb_even_when_their_vml_is_not_well_formed() {
        const string vml = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape id=\"LH\"><v:imagedata r:id=\"rId1\"/><br></v:shape></xml>";
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Data").Cell(1, 1).Value("Header");
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorksheetPart worksheet = package.WorkbookPart!.WorksheetParts.Single();
                VmlDrawingPart drawing = worksheet.AddNewPart<VmlDrawingPart>("rIdHeader");
                Feed(drawing, Encoding.UTF8.GetBytes(vml));
                Feed(drawing.AddImagePart(ImagePartType.Png, "rId1"), new byte[] { 1, 2, 3 });
                worksheet.Worksheet!.Append(new HeaderFooter(new OddHeader("&L&G")), new LegacyDrawingHeaderFooter { Id = "rIdHeader" });
            });
        }

        byte[] converted = ToXlsb(Load(xlsx));
        using ExcelDocument edited = Load(converted);
        edited["Data"].Cell(1, 1).Value("Edited");
        using ExcelDocument reloaded = Load(ToXlsb(edited));

        WorksheetPart saved = reloaded["Data"].SdkWorksheetPart();
        string id = saved.Worksheet!.GetFirstChild<LegacyDrawingHeaderFooter>()!.Id!.Value!;
        OpenXmlPart part = saved.GetPartById(id);
        Assert.Equal(VmlRelationship, part.RelationshipType);
        using var text = new StreamReader(part.GetStream());
        Assert.Equal(vml, text.ReadToEnd());
        Assert.Single(part.Parts);
    }

    [Fact]
    public void Automatic_row_heights_and_the_window_survive_xlsb_and_added_rows() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.Cell(1, 1).Value("Tall");
            sheet.Cell(2, 1).Value("Default");
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorkbookPart workbook = package.WorkbookPart!;
                Worksheet worksheet = workbook.WorksheetParts.Single().Worksheet!;
                worksheet.GetFirstChild<SheetFormatProperties>()?.Remove();
                worksheet.InsertBefore(new SheetFormatProperties { DefaultRowHeight = 18D }, worksheet.GetFirstChild<SheetData>());
                worksheet.Descendants<Row>().First().Height = 42.75D;
                workbook.Workbook!.RemoveAllChildren<BookViews>();
                workbook.Workbook.InsertBefore(new BookViews(new WorkbookView {
                    XWindow = 120, YWindow = 240, WindowWidth = 20000U, WindowHeight = 9000U, TabRatio = 700U
                }), workbook.Workbook.Sheets);
            });
        }

        using ExcelDocument edited = Load(ToXlsb(Load(xlsx)));
        edited["Data"].Cell(3, 1).Value("Added");
        edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        edited["Data"].Cell(2, 1).Value("Saved twice");
        using ExcelDocument reloaded = Load(ToXlsb(edited));

        using SpreadsheetDocument package = reloaded.SdkSnapshot();
        Row[] rows = package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().ToArray();
        Assert.Equal(3, rows.Length);
        Assert.Equal(42.75D, rows[0].Height?.Value);
        Assert.NotEqual(true, rows[0].CustomHeight?.Value);
        Assert.All(rows.Skip(1), row => Assert.Null(row.Height));
        WorkbookView view = package.WorkbookPart.Workbook!.BookViews!.Elements<WorkbookView>().Single();
        Assert.Equal(120, view.XWindow?.Value);
        Assert.Equal(240, view.YWindow?.Value);
        Assert.Equal(20000U, view.WindowWidth?.Value);
        Assert.Equal(9000U, view.WindowHeight?.Value);
        Assert.Equal(700U, view.TabRatio?.Value);
    }

    [Fact]
    public void Color_filter_sort_order_gradient_and_table_style_survive_xlsb() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
            sheet.Cell(1, 1).GradientFill(OfficeColor.Parse("#FF0000"), OfficeColor.Parse("#0000FF"));
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorkbookPart workbook = package.WorkbookPart!;
                Worksheet worksheet = workbook.WorksheetParts.Single().Worksheet!;
                worksheet.InsertAfter(new AutoFilter(new FilterColumn(new ColorFilter { FormatId = 0U, CellColor = false }) { ColumnId = 0U }) { Reference = "A1:A3" },
                    worksheet.GetFirstChild<SheetData>());
                worksheet.InsertAfter(new SortState(new SortCondition { Reference = "A2:A3", Descending = true }) { Reference = "A2:A3" }, worksheet.GetFirstChild<AutoFilter>());
                Stylesheet styles = workbook.WorkbookStylesPart!.Stylesheet!;
                styles.DifferentialFormats?.Remove();
                styles.TableStyles?.Remove();
                var after = (OpenXmlElement?)styles.CellStyles ?? styles.CellFormats!;
                after.InsertAfterSelf(new TableStyles(new TableStyle(new TableStyleElement { Type = TableStyleValues.HeaderRow, FormatId = 0U }) {
                    Name = "Company", Pivot = false, Count = 1U
                }) { Count = 1U, DefaultTableStyle = "Company" });
                after.InsertAfterSelf(new DifferentialFormats(new DifferentialFormat(new Font(new Bold()))) { Count = 1U });
            });
        }

        using ExcelDocument reloaded = Load(ToXlsb(Load(xlsx)));

        using SpreadsheetDocument package = reloaded.SdkSnapshot();
        ColorFilter color = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<ColorFilter>());
        Assert.Equal(0U, color.FormatId?.Value);
        Assert.False(color.CellColor?.Value);
        SortCondition condition = Assert.Single(package.WorkbookPart.WorksheetParts.Single().Worksheet!.Descendants<SortCondition>());
        Assert.Equal("A2:A3", condition.Reference?.Value);
        Assert.True(condition.Descending?.Value);
        Stylesheet written = package.WorkbookPart.WorkbookStylesPart!.Stylesheet!;
        Assert.Equal(2, Assert.Single(written.Fills!.Descendants<GradientFill>()).Elements<GradientStop>().Count());
        TableStyle style = Assert.Single(written.TableStyles!.Elements<TableStyle>());
        Assert.Equal("Company", style.Name?.Value);
        Assert.Equal(0U, Assert.Single(style.Elements<TableStyleElement>()).FormatId?.Value);
    }

    [Fact]
    public void Content_xlsb_cannot_hold_is_left_out_alone_and_reported() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.Cell(1, 1).Value(5).Bold();
            sheet.Range("B1:B3").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10);
            sheet.Range("C1:C3").Validation().CustomFormula("[Book2.xlsx]Sheet1!A1>0");
            created.SetNamedRange("Kept", "'Data'!$A$1", save: false);
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorkbookPart workbook = package.WorkbookPart!;
                workbook.Workbook!.DefinedNames!.Append(new DefinedName("[1]Sheet1!$A$1") { Name = "Elsewhere" });
                Stylesheet styles = workbook.WorkbookStylesPart!.Stylesheet!;
                styles.NumberingFormats ??= new NumberingFormats();
                styles.NumberingFormats.Append(new NumberingFormat { NumberFormatId = 200U, FormatCode = new string('0', 300) });
            });
        }
        var reports = new List<OfficeConversionReport>();

        using ExcelDocument loaded = Load(xlsx);
        Assert.Throws<OfficeConversionException>(() => ToXlsb(loaded));
        byte[] saved = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });

        var findings = Assert.Single(reports).Diagnostics;
        Assert.Contains(findings, finding => finding.Code == "xlsb-write-number-format");
        Assert.Contains(findings, finding => finding.Message.Contains("C1:C3"));
        Assert.Contains(findings, finding => finding.Message.Contains("Elsewhere"));
        Assert.All(findings, finding => Assert.StartsWith("xlsb-", finding.Code, StringComparison.Ordinal));
        using ExcelDocument reloaded = Load(saved);
        Assert.True(reloaded["Data"].Cell(1, 1).GetStyle().Bold);
        Assert.Equal("B1:B3", Assert.Single(reloaded["Data"].GetDataValidations()).Range);
        Assert.Equal("Kept", Assert.Single(reloaded.GetNamedRanges()).Name);
    }

    private static ExcelDocument Load(byte[] bytes) => ExcelDocument.Load(new MemoryStream(bytes));

    /// <summary>Saves under the default policy, which refuses the file when anything would be lost.</summary>
    private static byte[] ToXlsb(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

    private static void Feed(OpenXmlPart part, byte[] bytes) {
        using var content = new MemoryStream(bytes);
        part.FeedData(content);
    }

    private static byte[]? FindEntry(byte[] package, Func<byte[], bool> matches) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return archive.Entries.Select(entry => PackageEntries.ReadBytes(package, entry.FullName)).FirstOrDefault(matches);
    }
}
