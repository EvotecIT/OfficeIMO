using System.Text;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelSpreadsheetXmlTests {
    private const string Ss = "urn:schemas-microsoft-com:office:spreadsheet";
    private static byte[] Workbook(string content) => Encoding.UTF8.GetBytes("<Workbook xmlns=\"" + Ss + "\" xmlns:ss=\"" + Ss + "\">" + content + "</Workbook>");
    private static byte[] Cells(string content) => Workbook("<Worksheet ss:Name=\"Data\"><Table><Row>" + content + "</Row></Table></Worksheet>");

    [Fact]
    public void Xml_import_reads_native_Excel_saved_formulas_and_caches_without_calculation() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "SpreadsheetXmlCorpus", "excel-financial.xml");
        using var document = SpreadsheetXmlRoute.Import(path).Value;
        Assert.Equal(38, document.InspectFormulas().Formulas.Count);
        Assert.InRange(document.Sheets[0].Cell(1, 1).GetValue<double>(), 0.00770147248, 0.00770147250);
        Assert.Equal("#NUM!", document.InspectFormulas().Formulas.Single(formula => formula.CellReference == "A14").CachedValue);
        using var copy = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("RATE(48,-200,8000)", copy.Sheets[0].GetFormulaText(1, 1));
        Assert.Empty(copy.ValidateDocument());
    }

    [Fact]
    public void Xml_import_retains_types_sparse_positions_formula_caches_and_editable_workbook() {
        byte[] source = Workbook("""
            <Styles><Style ss:ID="date"><NumberFormat ss:Format="yyyy-mm-dd"/></Style></Styles>
            <Worksheet ss:Name="Data"><Table><Row ss:Index="3">
              <Cell ss:Index="2"><Data ss:Type="String">  00127 &amp; Łódź  </Data></Cell>
              <Cell><Data ss:Type="Number">1.2345678901234567</Data></Cell>
              <Cell><Data ss:Type="Boolean">1</Data></Cell>
              <Cell ss:StyleID="date"><Data ss:Type="DateTime">2026-10-19T12:30:00.000</Data></Cell>
              <Cell ss:Formula="=RC[-3]*2"><Data ss:Type="Number">99</Data></Cell>
              <Cell><Data ss:Type="Error">#N/A</Data></Cell>
              <Cell ss:Formula="=&quot;RC[-3]&quot;"><Data ss:Type="String">RC[-3]</Data></Cell>
            </Row></Table></Worksheet><Worksheet ss:Name="Empty"><Table/></Worksheet>
            """);
        var result = SpreadsheetXmlRoute.Import(source);
        var documentResult = result;
        documentResult.ThrowIfLoss();
        using var document = documentResult.Value;
        Assert.Equal(2, document.Sheets.Count);
        var sheet = document.Sheets[0];
        Assert.Equal("  00127 & Łódź  ", sheet.Cell(3, 2).GetValue<string>());
        Assert.Equal(1.2345678901234567, sheet.Cell(3, 3).GetValue<double>());
        Assert.True(sheet.Cell(3, 4).GetValue<bool>());
        Assert.Equal("C3*2", sheet.GetFormulaText(3, 6));
        Assert.Equal(99, sheet.Cell(3, 6).GetValue<double>());
        Assert.Equal("\"RC[-3]\"", sheet.GetFormulaText(3, 8));
        Assert.Equal("#N/A", sheet.TryGetExistingCell(3, 7)?.ValueText);
        sheet.Cell(4, 1).Value("Edited");
        using var saved = new MemoryStream(); document.Save(saved);
        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("Edited", reopened.Sheets[0].Cell(4, 1).GetValue<string>());
        using var reader = ExcelDocument.OpenReader(saved.ToArray(), new ExcelReaderOptions { SheetName = "Data", A1Range = "E3:E3", HasHeaderRow = false, TreatDatesUsingNumberFormat = true });
        Assert.True(reader.Read());
        Assert.Equal(new DateTime(2026, 10, 19, 12, 30, 0), reader.GetDateTime(0));
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void Xml_export_reimports_cells_and_formula_references_without_evaluating_them() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("A & B");
        sheet.Cell(2, 2).Value("00127"); sheet.Cell(2, 3).Value(false); sheet.Cell(2, 4).Value(12.5);
        sheet.Cell(4, 4).Value(42d); sheet.Cell(4, 4).Formula("D2*2");
        var result = SpreadsheetXmlRoute.Export(document);
        Assert.Equal("Workbook", XDocument.Parse(Encoding.UTF8.GetString(result.Value)).Root!.Name.LocalName);
        var imported = SpreadsheetXmlRoute.Import(result.Value);
        using var copy = imported.Value;
        Assert.Equal("A & B", copy.Sheets[0].Name);
        Assert.Equal("00127", copy.Sheets[0].Cell(2, 2).GetValue<string>());
        Assert.False(copy.Sheets[0].Cell(2, 3).GetValue<bool>());
        Assert.Equal(12.5, copy.Sheets[0].Cell(2, 4).GetValue<double>());
        Assert.Equal("D2*2", copy.Sheets[0].GetFormulaText(4, 4));
        Assert.Equal(42d, copy.Sheets[0].Cell(4, 4).GetValue<double>());
        Assert.Empty(copy.ValidateDocument());
    }

    [Fact]
    public void Xml_text_keeps_carriage_returns_through_export_import_and_package_save() {
        const string text = "A\rB\r\nC\nD";
        using var document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).Value(text);
        byte[] xml = SpreadsheetXmlRoute.Export(document).Value;
        using var imported = SpreadsheetXmlRoute.Import(xml).Value;
        Assert.Equal(text, imported.Sheets[0].Cell(1, 1).GetValue<string>());
        using var reopened = ExcelDocument.Load(new MemoryStream(imported.ToBytes()));
        Assert.Equal(text, reopened.Sheets[0].Cell(1, 1).GetValue<string>());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Xml_export_decodes_native_string_leaves_before_emitting_text_and_formula_caches(bool expandedStorage) {
        string payload = expandedStorage ? string.Concat(Enumerable.Repeat("_x0041_", 5000)) : "word _x005F_x0041_ _x0042_ &#xD; 😀";
        string expected = expandedStorage ? new string('A', 5000) : "word _x0041_ B \r 😀";
        byte[] fixture = SdkPackageSnapshot.Edit(ExcelXStringPersistenceTests.CreateNativeStringFixture(payload), package => {
            // Written as XML text with entitized line breaks, so the cached carriage return survives parsing.
            var worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
            XDocument worksheet;
            using (Stream stream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read)) worksheet = XDocument.Load(stream);
            XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            worksheet.Root!.Element(main + "sheetData")!.Elements(main + "row").Single().Add(
                new XElement(main + "c", new XAttribute("r", "G1"), new XAttribute("t", "str"),
                    new XElement(main + "f", "\"cached\""),
                    new XElement(main + "v", payload.Replace("&#xD;", "\r"))));
            using Stream target = worksheetPart.GetStream(FileMode.Create, FileAccess.Write);
            using XmlWriter writer = XmlWriter.Create(target, new XmlWriterSettings { NewLineHandling = NewLineHandling.Entitize });
            worksheet.Save(writer);
        });
        using var document = ExcelDocument.Load(new MemoryStream(fixture));

        byte[] output = SpreadsheetXmlRoute.Export(document).Value;

        XNamespace ss = Ss;
        XElement[] values = XDocument.Parse(Encoding.UTF8.GetString(output), LoadOptions.PreserveWhitespace).Descendants(ss + "Data").ToArray();
        Assert.Equal(7, values.Length);
        for (int column = 0; column < values.Length; column++)
            Assert.Equal(column == 5 ? "word _x0041_" : expected, values[column].Value);
        using var imported = SpreadsheetXmlRoute.Import(output).Value;
        for (int column = 1; column <= 7; column++)
            Assert.Equal(column == 6 ? "word _x0041_" : expected, imported.Sheets[0].Cell(1, column).GetValue<string>());
        Assert.True(Assert.Single(imported.Sheets[0].Cell(1, 4).GetRichText()).Bold);
        Assert.Equal("\"cached\"", imported.Sheets[0].GetFormulaText(1, 7));
    }

    [Theory]
    [InlineData("_x0001_")]
    [InlineData("_xD800_")]
    [InlineData("_xDC00_")]
    [InlineData("_xFFFF_")]
    public void Xml_export_rejects_unrepresentable_text_without_rewriting_source_payloads(string payload) {
        using var document = ExcelDocument.Load(new MemoryStream(ExcelXStringPersistenceTests.CreateNativeStringFixture(payload)));
        var workbook = document.SdkSnapshot().WorkbookPart!;
        var cells = workbook.WorksheetParts.Single().Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().ToArray();
        string[] before = cells.Select(cell => cell.OuterXml).ToArray();
        string sharedBefore = workbook.SharedStringTablePart!.SharedStringTable!.OuterXml;

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() => SpreadsheetXmlRoute.Export(document));

        Assert.Contains("XML Spreadsheet cannot represent cell text", exception.Message, StringComparison.Ordinal);
        using SdkPackageSnapshot after = SdkPackageSnapshot.Open(document);
        Assert.Equal(before, after.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>()
            .Select(cell => cell.OuterXml).ToArray());
        Assert.Equal(sharedBefore, after.WorkbookPart.SharedStringTablePart!.SharedStringTable!.OuterXml);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Xml_export_preserves_caches_and_never_invokes_save_calculation(bool evaluate) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(99d); sheet.Cell(1, 1).Formula("EXPORTCALL()");
        int calls = 0;
        document.Calculation.RegisterCustomFunction("EXPORTCALL", (_, _) => { calls++; return ExcelFormulaValue.FromNumber(5d); });
        document.Calculation.EvaluateFormulasBeforeSave = evaluate;
        document.Calculation.ClearCachedFormulaResultsBeforeSave = !evaluate;
        using var imported = SpreadsheetXmlRoute.Import(SpreadsheetXmlRoute.Export(document).Value).Value;
        Assert.Equal(0, calls);
        Assert.Equal(99d, sheet.Cell(1, 1).GetValue<double>());
        Assert.Equal(99d, imported.Sheets[0].Cell(1, 1).GetValue<double>());
        Assert.Equal(evaluate, document.Calculation.EvaluateFormulasBeforeSave);
        Assert.Equal(!evaluate, document.Calculation.ClearCachedFormulaResultsBeforeSave);
        // These policies still apply to the ordinary save route.
        _ = document.ToBytes();
        Assert.Equal(evaluate, calls > 0);
        if (evaluate) Assert.Equal(5d, sheet.Cell(1, 1).GetValue<double>());
        else Assert.Null(sheet.TryGetExistingCell(1, 1)!.ValueText);
    }

    [Theory]
    [InlineData("xml")]
    [InlineData("data")]
    public void Xml_export_preserves_source_part_limit_for_unused_shared_strings(string extension) {
        using var source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value("safe");
        using var package = new MemoryStream();
        byte[] sourceBytes = source.ToBytes();
        package.Write(sourceBytes, 0, sourceBytes.Length);
        package.Position = 0;
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry original = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/sharedStrings.xml"));
            original.Delete();
            string fileName = "sharedStrings." + extension;
            if (extension != "xml") {
                RenameReference(archive, "xl/_rels/workbook.xml.rels", fileName);
                RenameReference(archive, "[Content_Types].xml", fileName);
            }
            using var text = new StreamWriter(archive.CreateEntry("xl/" + fileName).Open(), new UTF8Encoding(false));
            text.Write("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"2\" uniqueCount=\"2\"><si><t>safe</t></si><si><t>");
            text.Write(new string('A', 12_000));
            text.Write("</t></si></sst>");
        }
        using var document = ExcelDocument.Load(new MemoryStream(package.ToArray()), new ExcelLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 4096 }
        });
        InvalidDataException error = Assert.Throws<InvalidDataException>(() => SpreadsheetXmlRoute.Export(document));
        Assert.Contains("expanded XML", error.Message, StringComparison.Ordinal);

        static void RenameReference(ZipArchive archive, string name, string fileName) {
            ZipArchiveEntry entry = Assert.IsType<ZipArchiveEntry>(archive.GetEntry(name));
            string text;
            using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(text.Replace("sharedStrings.xml", fileName));
        }
    }

    [Theory]
    [InlineData(false, "1900-01-01T06:00:00", 1.25)]
    [InlineData(false, "1900-03-01T06:00:00", 61.25)]
    [InlineData(true, "1904-01-01T06:00:00", 0.25)]
    public void Xml_dates_use_the_shared_excel_epoch_contract(bool date1904, string date, double expected) {
        byte[] input = Workbook((date1904 ? "<x:ExcelWorkbook xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><x:Date1904/></x:ExcelWorkbook>" : "")
            + "<Worksheet ss:Name=\"Date\"><Table><Row><Cell><Data ss:Type=\"DateTime\">" + date + "</Data></Cell></Row></Table></Worksheet>");
        using var document = SpreadsheetXmlRoute.Import(input).Value;
        Assert.Equal(expected, document.Sheets[0].Cell(1, 1).GetValue<double>());
        using var copy = SpreadsheetXmlRoute.Import(SpreadsheetXmlRoute.Export(document).Value).Value;
        Assert.Equal(expected, copy.Sheets[0].Cell(1, 1).GetValue<double>());
    }

    [Fact]
    public void Xml_paths_load_and_save_as_xml_spreadsheet_and_refuse_loss_by_default() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-spreadsheet-xml-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "book.xml");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).Value("Alpha");
                OfficeConversionReport saved = created.Save(path, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report });
                Assert.False(saved.HasLoss);
            }
            Assert.Equal("Workbook", XDocument.Load(path).Root!.Name.LocalName);

            // A copy of a workbook that was never XML Spreadsheet 2003 can still be written as one.
            using (var xlsx = ExcelDocument.Create()) {
                xlsx.AddSheet("Data").Cell(1, 1).Value("Copy");
                string copyPath = Path.Combine(directory, "copy.xml");
                xlsx.SaveCopy(copyPath);
                Assert.Equal("Workbook", XDocument.Load(copyPath).Root!.Name.LocalName);
                File.Delete(copyPath);
                xlsx.SaveCopyAsync(copyPath).GetAwaiter().GetResult();
                using var copied = ExcelDocument.Load(copyPath);
                Assert.Equal("Copy", copied.Sheets[0].Cell(1, 1).GetValue<string>());
            }

            using (var loaded = ExcelDocument.Load(path)) {
                Assert.Equal(ExcelFileFormat.SpreadsheetMl2003, loaded.SourceFormat);
                Assert.Equal(".xml", loaded.SourceFormatDescriptor.Extension);
                loaded.Sheets[0].Cell(2, 1).Value("Beta");
                // A workbook read from XML Spreadsheet 2003 saves back to it under the default loss policy.
                Assert.Equal(Path.GetFullPath(path), loaded.Save().OutputPath);

                loaded.Sheets[0].AddTable("A1:A2", hasHeaderRow: true, name: "DataTable", style: ExcelTableStyle.TableStyleMedium9);
                using var refused = new MemoryStream();
                var options = new ExcelSaveOptions { Format = ExcelFileFormat.SpreadsheetMl2003 };
                OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => loaded.Save(refused, options));
                Assert.True(error.Report.HasLoss);
                Assert.Equal(0, refused.Length);
                options.LossPolicy = OfficeLossPolicy.Report;
                Assert.True(loaded.Save(refused, options).HasLoss);
                long once = refused.Length;
                Assert.True(once > 0);
                // Saving again into the used stream replaces its contents instead of appending a second workbook.
                loaded.Save(refused, options);
                Assert.Equal(once, refused.Length);
            }

            using var reloaded = ExcelDocument.Load(path);
            Assert.Equal("Beta", reloaded.Sheets[0].Cell(2, 1).GetValue<string>());
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void Omitted_features_are_reported_and_strict_consumers_can_reject_the_result() {
        var result = SpreadsheetXmlRoute.Import(Workbook("""
            <Styles><Style ss:ID="Default"><Font ss:Bold="1"/><Unsupported/></Style></Styles>
            <Worksheet ss:Name="Data"><Table><Row><Cell ss:MergeAcross="1"><Data ss:Type="String">A</Data></Cell>
            <Cell><Data ss:Type="String">C</Data></Cell></Row></Table></Worksheet>
            """));
        using var document = result.Value;
        Assert.True(result.HasLoss);
        Assert.Throws<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.Equal("C", document.Sheets[0].Cell(1, 3).GetValue<string>());
        Assert.Contains(result.Report.Diagnostics, item => item.Message.Contains("Unsupported"));
        document.Sheets[0].AddTable("D1:F1", hasHeaderRow: true, name: "DataTable", style: ExcelTableStyle.TableStyleMedium9);
        Assert.True(SpreadsheetXmlRoute.Export(document).HasLoss);
    }

    [Theory]
    [InlineData("<Cell><Data ss:Type=\"Number\">NaN</Data></Cell>")]
    [InlineData("<Cell><Data ss:Type=\"Boolean\">true</Data></Cell>")]
    [InlineData("<Cell><Data ss:Type=\"Error\">bogus</Data></Cell>")]
    [InlineData("<Cell ss:Index=\"257\"/>")]
    [InlineData("<Cell ss:Index=\"2\"/><Cell ss:Index=\"1\"/>")]
    [InlineData("<Cell ss:StyleID=\"missing\"/>")]
    public void Invalid_types_coordinates_or_styles_fail_instead_of_changing_values(string cells) =>
        Assert.Throws<OfficeInvalidFileException>(() => SpreadsheetXmlRoute.Import(Cells(cells)));

    [Fact]
    public void Limits_cancellation_and_caller_stream_ownership_apply_before_returning_a_workbook() {
        byte[] source = Cells("<Cell><Data ss:Type=\"String\">Hello</Data></Cell>");
        using var stream = new MemoryStream(source);
        using var document = SpreadsheetXmlRoute.Import(stream).Value;
        Assert.True(stream.CanRead);
        Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() => SpreadsheetXmlRoute.Import(source, new() { MaxInputBytes = 10 })).LimitName);
        Assert.Equal("MaxCells", Assert.Throws<OfficeLimitExceededException>(() => SpreadsheetXmlRoute.Import(Cells("<Cell/><Cell/>"), new() { MaxCells = 1 })).LimitName);
        Assert.Equal("MaxXmlDepth", Assert.Throws<OfficeLimitExceededException>(() => SpreadsheetXmlRoute.Import(source, new() { MaxXmlDepth = 2 })).LimitName);
        Assert.Equal("MaxXmlElements", Assert.Throws<OfficeLimitExceededException>(() => SpreadsheetXmlRoute.Import(source, new() { MaxXmlElements = 2 })).LimitName);
        Assert.Throws<OperationCanceledException>(() => SpreadsheetXmlRoute.Import(source, cancellationToken: new CancellationToken(true)));
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => SpreadsheetXmlRoute.Export(document, new() { MaxOutputBytes = 16 })).LimitName);
        Assert.Throws<OfficeInvalidFileException>(() => SpreadsheetXmlRoute.Import(Encoding.UTF8.GetBytes("<!DOCTYPE Workbook [<!ENTITY x SYSTEM 'file:///does-not-exist'>]><Workbook xmlns='" + Ss + "'>&x;</Workbook>")));
    }

    [Fact]
    public void Defined_name_limit_and_case_insensitive_scope_uniqueness_apply_during_import() {
        byte[] source = Workbook("<Names><NamedRange ss:Name='Rate' ss:RefersTo='=1'/></Names>" +
            "<Worksheet ss:Name='Data'><Names><NamedRange ss:Name='Rate' ss:RefersTo='=2'/></Names></Worksheet>");
        using var document = SpreadsheetXmlRoute.Import(source, new() { MaxDefinedNames = 2 }).Value;
        Assert.Equal(2, document.SdkSnapshot().WorkbookPart!.Workbook.DefinedNames!.ChildElements.Count);
        Assert.Equal("MaxDefinedNames", Assert.Throws<OfficeLimitExceededException>(() => SpreadsheetXmlRoute.Import(source, new() { MaxDefinedNames = 1 })).LimitName);
        Assert.Throws<ArgumentOutOfRangeException>(() => SpreadsheetXmlRoute.Import(source, new() { MaxDefinedNames = 0 }));

        byte[] duplicate = Workbook("<Names><NamedRange ss:Name='Rate' ss:RefersTo='=1'/>" +
            "<NamedRange ss:Name='rate' ss:RefersTo='=2'/></Names><Worksheet ss:Name='Data'/>");
        Assert.Throws<OfficeInvalidFileException>(() => SpreadsheetXmlRoute.Import(duplicate));
    }

    [Theory]
    [InlineData("SUM(R[-2]C:R[-1]C)", "SUM(D2:D3)")]
    [InlineData("'Other sheet'!R1C1+RC[-1]", "'Other sheet'!$A$1+C4")]
    [InlineData("IF(RC[-1]=1,\"R1C1\",\"a\"\"RC\")", "IF(C4=1,\"R1C1\",\"a\"\"RC\")")]
    [InlineData("COUNT(R1C1:R2C2)+RATE(1,2,3)", "COUNT($A$1:$B$2)+RATE(1,2,3)")]
    [InlineData("'R1C1'!LoanRate+RC[-1]", "'R1C1'!LoanRate+C4")]
    [InlineData("'RC taxes'!LoanRate+'Bob''s RC plan'!LoanRate", "'RC taxes'!LoanRate+'Bob''s RC plan'!LoanRate")]
    [InlineData("'[R1C1.xls]RC plan'!LoanRate+'RC taxes'!RC[-1]", "'[R1C1.xls]RC plan'!LoanRate+'RC taxes'!C4")]
    public void R1C1_formula_conversion_preserves_literals_functions_and_qualified_references(string formula, string expected) {
        var syntax = ExcelFormulaSyntaxTree.Parse(formula, ExcelReferenceStyle.R1C1, 4, 4);
        Assert.Equal(formula, syntax.Text);
        Assert.Equal(expected, syntax.ConvertReferences(ExcelReferenceStyle.A1));
    }
}
