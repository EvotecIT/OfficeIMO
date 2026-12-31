using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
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
    [InlineData("SUM(A1 (A1:B2))", "SUM(A1 (A1:B2))")]
    [InlineData("SUM(Region (A1:B2))", "SUM(Region (A1:B2))")]
    [InlineData("SUM((A1,A2+1),A3)", "SUM((A1,A2+1),A3)")]
    public void Formulas_keep_their_text_through_xlsb(string formula, string expected) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
        document.SetNamedRange("Region", "'Data'!$A$1:$A$3", save: false);
        sheet.Cell(1, 5).Formula(formula);

        using ExcelDocument reloaded = Load(ToXlsb(document));

        Assert.Equal(expected, reloaded["Data"].GetFormulaText(1, 5));
    }

    [Theory]
    [InlineData("GCD")]
    [InlineData("_xlfn.CONCAT")]
    public void A_call_with_more_than_127_arguments_survives_xlsb(string function) {
        string formula = function + "(" + string.Join(",", Enumerable.Repeat("A1", 130)) + ")";
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(4);
        sheet.Cell(1, 2).Formula(formula);

        using ExcelDocument reloaded = Load(ToXlsb(document));

        Assert.Equal(formula, reloaded["Data"].GetFormulaText(1, 2));
    }

    [Fact]
    public void Protection_that_is_switched_off_survives_xlsb() {
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").Cell(1, 1).Value(4);
        byte[] xlsx = SdkPackageSnapshot.Edit(created.ToBytes(), static package => {
            Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.InsertAfter(new SheetProtection { FormatCells = false }, worksheet.GetFirstChild<SheetData>());
        });

        using ExcelDocument document = Load(xlsx);
        using ExcelDocument reloaded = Load(ToXlsb(document));

        SheetProtection protection = Assert.Single(reloaded["Data"].SdkWorksheetPart().Worksheet!.Elements<SheetProtection>());
        Assert.False(protection.Sheet?.Value ?? false);
        Assert.False(protection.FormatCells?.Value);
        reloaded["Data"].Cell(1, 1).Value(5);
        Assert.NotEmpty(ToXlsb(reloaded));
    }

    [Fact]
    public void A_name_with_a_character_xml_does_not_allow_is_reported_as_a_damaged_file() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).Value(4);
        document.SetNamedRange("Region", "'Data'!$A$1", save: false);
        byte[] package = ToXlsb(document);
        byte[] workbook = PackageEntries.ReadBytes(package, "xl/workbook.bin");
        int name = Encoding.Unicode.GetString(workbook).IndexOf("Region", StringComparison.Ordinal) * 2;
        if (name < 0) name = Encoding.Unicode.GetString(workbook, 1, workbook.Length - 1).IndexOf("Region", StringComparison.Ordinal) * 2 + 1;
        workbook[name] = 1;

        Assert.Throws<OfficeInvalidFileException>(() => Load(PackageEntries.Replace(package, "xl/workbook.bin", workbook)));
    }

    [Fact]
    public void A_computed_reference_inside_another_is_counted_in_its_length() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 5).Formula("SUM(OFFSET(A1:INDEX(A:A,3),0,0):B3)");

        using var package = new ZipArchive(new MemoryStream(ToXlsb(document)), ZipArchiveMode.Read);
        using Stream part = package.GetEntry("xl/worksheets/sheet1.bin")!.Open();
        byte[] tokens = XlsbRecordReader.ReadAll(part).Single(record => record.Type is >= 8 and <= 11).Data;
        int outer = Array.IndexOf(tokens, (byte)0x29); // PtgMemFunc, followed by the length of the expression it covers

        Assert.Equal(0x29, tokens[outer + 3]);
        int end = outer + 3 + BitConverter.ToUInt16(tokens, outer + 1);
        Assert.Equal(0x11, tokens[end - 1]); // PtgRange closes the outer reference
        Assert.Equal(0x42, tokens[end]);     // the call of SUM follows it
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void Validation_messages_keep_line_breaks_and_text_that_looks_escaped(ExcelFileFormat format) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("A1").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 1);
        sheet.SetDataValidationMessages("A1", new ExcelDataValidationMessageOptions {
            PromptTitle = "Use _x0041_", Prompt = "First\nSecond", Error = "Not _x0041_"
        });

        using ExcelDocument reloaded = Load(document.ToBytes(new ExcelSaveOptions { Format = format }));

        ExcelDataValidation rule = Assert.Single(reloaded["Data"].GetDataValidations());
        Assert.Equal("Use _x0041_", rule.PromptTitle);
        Assert.Equal("First\nSecond", rule.Prompt);
        Assert.Equal("Not _x0041_", rule.Error);
    }

    [Fact]
    public void The_way_text_functions_count_an_emoji_survives_xlsb_and_an_edit() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Value("\U0001F600");
        sheet.Cell(1, 2).Formula("LEN(A1)");
        byte[] xlsx = SdkPackageSnapshot.Edit(created, package => {
            var version = new OpenXmlUnknownElement("v", "version", "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion");
            version.SetAttribute(new OpenXmlAttribute("setVersion", string.Empty, "2"));
            package.WorkbookPart!.Workbook!.Append(new WorkbookExtensionList(new WorkbookExtension(version) { Uri = "{D14903EA-33C4-47F7-8F05-3474C54BE107}" }));
        });

        using ExcelDocument edited = Load(ToXlsb(Load(xlsx)));
        Assert.True(edited.ReadUnicodeFormulaTextPositionMode());
        edited["Data"].Cell(2, 1).Value("Edited");
        using ExcelDocument reloaded = Load(ToXlsb(edited));

        Assert.True(reloaded.ReadUnicodeFormulaTextPositionMode());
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
    public void Removing_a_sheet_with_a_local_name_keeps_dynamic_arrays_on_the_other_sheets() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Old").Cell(1, 1).Value(1);
            ExcelSheet sheet = created.AddSheet("Data");
            for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
            sheet.SetDynamicArrayFormula("C1", "_xlfn._xlws.SORT(A1:A3)");
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                Workbook workbook = package.WorkbookPart!.Workbook!;
                workbook.InsertAfter(new DefinedNames(new DefinedName("'Old'!$A$1") { Name = "Rate", LocalSheetId = 0U }), workbook.Sheets);
            });
        }

        using ExcelDocument edited = Load(ToXlsb(Load(xlsx)));
        Assert.True(edited.RemoveSheet("Old"));
        using ExcelDocument reloaded = Load(ToXlsb(edited));

        ExcelFormulaCellInfo formula = Assert.Single(reloaded["Data"].InspectFormulas().Formulas);
        Assert.True(formula.IsDynamicArray);
    }

    [Fact]
    public void A_formula_is_left_out_with_the_table_it_names() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Sales");
            sheet.Cell(1, 1).Value("Amount");
            sheet.Cell(1, 2).Value("Double");
            sheet.Cell(2, 1).Value(5);
            sheet.AddTable("A1:B2", hasHeaderRow: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: false);
            created.AddSheet("Report").Cell(1, 1).Formula("SUM(Sales[Amount])");
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorkbookPart workbook = package.WorkbookPart!;
                workbook.Workbook!.InsertAfter(new DefinedNames(
                    new DefinedName("'Report'!$B$1") { Name = "Rate" },
                    new DefinedName("[1]Sheet1!$A$1") { Name = "Rate", LocalSheetId = 0U }), workbook.Workbook.Sheets);
                Table table = workbook.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Single().Table!;
                table.TableColumns!.Elements<TableColumn>().Last().Append(new CalculatedColumnFormula("Rate*2"));
            });
        }

        using ExcelDocument reloaded = Load(Load(xlsx).ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report }));

        Assert.Empty(reloaded["Report"].InspectFormulas().Formulas);
        Assert.Empty(reloaded.SdkSnapshot().WorkbookPart!.WorksheetParts.SelectMany(part => part.TableDefinitionParts));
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
    public void Page_settings_the_workbook_leaves_out_keep_their_default_meaning_in_xlsb() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Data").Cell(1, 1).Value("Fit");
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                worksheet.RemoveAllChildren<SheetProperties>();
                worksheet.InsertAt(new SheetProperties(new PageSetupProperties { FitToPage = true }), 0);
                worksheet.RemoveAllChildren<PageSetup>();
                worksheet.InsertAfter(new PageSetup {
                    Orientation = OrientationValues.Landscape, FitToHeight = 0U, UsePrinterDefaults = true
                }, worksheet.Descendants<PageMargins>().LastOrDefault() ?? (OpenXmlElement)worksheet.GetFirstChild<SheetData>()!);
            });
        }

        using ExcelDocument reloaded = Load(ToXlsb(Load(xlsx)));

        using SpreadsheetDocument result = reloaded.SdkSnapshot();
        Worksheet saved = result.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        PageSetupProperties properties = saved.SheetProperties!.PageSetupProperties!;
        Assert.True(properties.FitToPage?.Value);
        Assert.NotEqual(false, properties.AutoPageBreaks?.Value);
        PageSetup setup = saved.GetFirstChild<PageSetup>()!;
        Assert.Equal(1U, setup.FitToWidth?.Value); // zero would mean any number of pages
        Assert.Equal(0U, setup.FitToHeight?.Value);
        Assert.Equal(100U, setup.Scale?.Value);
        Assert.Equal(OrientationValues.Landscape, setup.Orientation?.Value);
        Assert.NotEqual(false, setup.UsePrinterDefaults?.Value); // Excel would print in portrait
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
                worksheet.InsertAfter(new SortState(new SortCondition { Reference = "A2:A3", Descending = true, CustomList = "low,_x005F_x0042_,high" }) { Reference = "A2:A3" }, worksheet.GetFirstChild<AutoFilter>());
                Stylesheet styles = workbook.WorkbookStylesPart!.Stylesheet!;
                styles.DifferentialFormats?.Remove();
                styles.TableStyles?.Remove();
                var after = (OpenXmlElement?)styles.CellStyles ?? styles.CellFormats!;
                styles.GetFirstChild<Colors>()?.Remove();
                after.InsertAfterSelf(new Colors(new MruColors(new Color { Theme = 4U })));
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
        Assert.Equal("low,_x005F_x0042_,high", condition.CustomList?.Value);
        Stylesheet written = package.WorkbookPart.WorkbookStylesPart!.Stylesheet!;
        Assert.Equal(2, Assert.Single(written.Fills!.Descendants<GradientFill>()).Elements<GradientStop>().Count());
        TableStyle style = Assert.Single(written.TableStyles!.Elements<TableStyle>());
        Assert.Equal("Company", style.Name?.Value);
        Assert.Equal(4U, Assert.Single(written.Colors!.MruColors!.Elements<Color>()).Theme?.Value);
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
            sheet.Cell(1, 4).Formula("Rate*2");
            sheet.SetDynamicArrayFormula("F1", "A1:A3*2");
            created.SetNamedRange("Kept", "'Data'!$A$1", save: false);
            xlsx = SdkPackageSnapshot.Edit(created, package => {
                WorkbookPart workbook = package.WorkbookPart!;
                Metadata metadata = workbook.CellMetadataPart!.Metadata!;
                metadata.InnerXml = metadata.InnerXml.Replace("fCollapsed=\"0\"", "fCollapsed=\"1\"");
                Assert.Contains("fCollapsed=\"1\"", metadata.InnerXml);
                workbook.Workbook!.DefinedNames!.Append(new DefinedName("[1]Sheet1!$A$1") { Name = "Elsewhere" },
                    new DefinedName("'Data'!$A$1") { Name = "Rate" },
                    new DefinedName("[1]Sheet1!$A$1") { Name = "Rate", LocalSheetId = 0U });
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
        Assert.Contains(findings, finding => finding.Message.Contains("collapsed dynamic array"));
        // The sheet's own Rate was left out, so its formula must not pick up the workbook's Rate.
        Assert.Contains(findings, finding => finding.Message.Contains("Data!D1"));
        Assert.All(findings, finding => Assert.StartsWith("xlsb-", finding.Code, StringComparison.Ordinal));
        using ExcelDocument reloaded = Load(saved);
        Assert.True(reloaded["Data"].Cell(1, 1).GetStyle().Bold);
        Assert.Equal("B1:B3", Assert.Single(reloaded["Data"].GetDataValidations()).Range);
        Assert.Equal(new[] { "Kept", "Rate" }, reloaded.GetNamedRanges().Select(name => name.Name).OrderBy(name => name, StringComparer.Ordinal));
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
