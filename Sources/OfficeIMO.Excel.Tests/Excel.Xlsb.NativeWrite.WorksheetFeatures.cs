using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Write;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Worksheet content after the cell table that the native XLSB writers encode and the reader projects.</summary>
public sealed class ExcelXlsbWorksheetFeatureTests {
    [Fact]
    public void Unsupported_worksheet_metadata_is_reported_once_and_keeps_the_merged_cells() {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.Cell(1, 1).Value("Merged");
            sheet.Range("A1:B1").Merge();
            xlsx = created.ToBytes();
        }
        using (var package = new MemoryStream()) {
            package.Write(xlsx, 0, xlsx.Length);
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                Assert.Contains("</sheetData>", xml);
                xml = xml.Replace("</sheetData>", "</sheetData><sheetCalcPr fullCalcOnLoad=\"1\"/>");
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false));
                writer.Write(xml);
            }
            xlsx = package.ToArray();
        }

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(xlsx));
        using var written = new MemoryStream();
        OfficeConversionReport report = document.Save(written,
            new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });

        OfficeDiagnostic finding = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Message.Contains("sheetCalcPr"));
        Assert.Equal(XlsbWriteLoss.Codes.WorksheetElement, finding.Code);
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == XlsbWriteLoss.Codes.Layout);
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(written.ToArray()));
        Assert.Equal("A1:B1", Assert.Single(reloaded["Data"].GetMergedRanges()).A1Range);
    }

    [Fact]
    public void Native_cell_writer_uses_only_cells_directly_in_the_row() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(3D);
        ExcelGridRow row = Assert.Single(sheet.GetWorksheetGridIncludingPendingCells().Rows);
        const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var extensionList = new OpenXmlUnknownElement("x", "extLst", spreadsheet);
        var extension = new OpenXmlUnknownElement("v", "payload", "urn:officeimo:xlsb-test");
        extension.Append(new Cell { CellReference = "B1", CellValue = new CellValue("4") });
        extensionList.Append(extension);
        row.Markup.Append(ExcelGridMarkup.Parse(extensionList.OuterXml));

        XlsbWriteCell cell = Assert.Single(XlsbWorksheetCellExtractor.ExtractNew(document, sheet, new XlsbRichValueTable(document)));

        Assert.Equal(1, cell.Row);
        Assert.Equal(1, cell.Column);
        Assert.Equal(3D, cell.Value);
    }

    [Fact]
    public void Native_multiline_text_import_keeps_the_workbook_deferred() {
        const string text = "First\r\nSecond";
        using ExcelDocument seed = ExcelDocument.Create();
        ExcelSheet sheet = seed.AddSheet("Lines");
        sheet.Cell(1, 1).Value(text);
        sheet.Cell(1, 2).Value(17);
        sheet.SetCellStyleIndex(1, 1, 0, save: false);
        byte[] native = seed.ToBytes(ExcelFileFormat.Xlsb);

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(native));
        Assert.True(document.IsPackageDeferred);
        Assert.Equal(native, document.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Empty(document.DeferredPackageOpenings);
        Assert.Equal(text, document.Sheets[0].Cell(1, 1).GetValue<string>());
        Assert.Equal(17, document.Sheets[0].Cell(1, 2).GetValue<int>());
    }

    [Fact]
    public void Page_breaks_and_ignored_errors_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("12");
            sheet.Cell(40, 3).Value(1);
            sheet.AddManualRowPageBreak(20, save: false);
            sheet.AddManualRowPageBreak(35, save: false);
            sheet.AddManualColumnPageBreak(2, save: false);
        });
        xlsx = EditWorksheet(xlsx, worksheet => worksheet.Append(new IgnoredErrors(
            new IgnoredError { SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A5 C3" }, NumberStoredAsText = true },
            new IgnoredError { SequenceOfReferences = new ListValue<StringValue> { InnerText = "D4" }, Formula = true, EvalError = true })));

        byte[] xlsb = SaveAsXlsb(xlsx);

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsb));
        ExcelSheet data = reloaded["Data"];
        Assert.Equal(new[] { 20, 35 }, data.GetManualRowPageBreaks());
        Assert.Equal(new[] { 2 }, data.GetManualColumnPageBreaks());
        IgnoredError[] ignored = data.SdkWorksheetPart().Worksheet!.GetFirstChild<IgnoredErrors>()!.Elements<IgnoredError>().ToArray();
        Assert.Equal(2, ignored.Length);
        Assert.Equal("A1:A5 C3", ignored[0].SequenceOfReferences!.InnerText);
        Assert.True(ignored[0].NumberStoredAsText?.Value);
        Assert.Null(ignored[0].Formula);
        Assert.Equal("D4", ignored[1].SequenceOfReferences!.InnerText);
        Assert.True(ignored[1].Formula?.Value);
        Assert.True(ignored[1].EvalError?.Value);
        Assert.Null(ignored[1].NumberStoredAsText);
    }

    [Theory]
    [InlineData("dataValidations", "data-validation extensions")]
    [InlineData("rowBreaks", "row page-break content")]
    [InlineData("ignoredErrors", "ignored-error extensions")]
    public void Xlsx_preserves_xml_comments_in_feature_markup_and_native_xlsb_refuses_them(string feature, string reason) {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(5);
            sheet.Range("A1:A5").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 1);
            sheet.AddManualRowPageBreak(10, save: false);
        });
        xlsx = EditWorksheet(xlsx, worksheet => {
            worksheet.Append(new IgnoredErrors(new IgnoredError {
                SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" },
                NumberStoredAsText = true
            }));
            OpenXmlElement collection = Assert.Single(worksheet.ChildElements, child => child.LocalName == feature);
            collection.Append(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- keep feature note -->"));
        }, orderElements: false);
        using var package = new ZipArchive(new MemoryStream(xlsx));
        using var reader = new StreamReader(package.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        Assert.Contains("<!-- keep feature note -->", reader.ReadToEnd(), StringComparison.Ordinal);
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsx));
        var exception = Assert.Throws<OfficeConversionException>(() => reloaded.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Contains(reason, exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb, "<x:formula1>", "note<x:formula1>")]
    [InlineData(ExcelFileFormat.Xlsb, "\" /></x:ignoredErrors>", "\"><![CDATA[note]]></x:ignoredError></x:ignoredErrors>")]
    [InlineData(ExcelFileFormat.Xls, "<x:formula1>", "note<x:formula1>")]
    [InlineData(ExcelFileFormat.Xls, "\" /></x:ignoredErrors>", "\"><![CDATA[note]]></x:ignoredError></x:ignoredErrors>")]
    public void Binary_export_refuses_text_inside_element_only_feature_markup(ExcelFileFormat format, string anchor, string replacement) {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(5);
            sheet.Range("A1:A5").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 1);
        });
        xlsx = EditWorksheet(xlsx, worksheet => worksheet.Append(new IgnoredErrors(new IgnoredError {
            SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" },
            NumberStoredAsText = true
        })));
        using (ExcelDocument clean = ExcelDocument.Load(new MemoryStream(xlsx))) clean.ToBytes(format);

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(ReplaceInWorksheet(xlsx, anchor, replacement)));

        Assert.Throws<OfficeConversionException>(() => reloaded.ToBytes(format));
    }

    private static byte[] ReplaceInWorksheet(byte[] xlsx, string anchor, string replacement) {
        using var output = new MemoryStream();
        output.Write(xlsx, 0, xlsx.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            int index = xml.IndexOf(anchor, StringComparison.Ordinal);
            Assert.True(index >= 0, anchor);
            xml = xml.Substring(0, index) + replacement + xml.Substring(index + anchor.Length);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false));
            writer.Write(xml);
        }
        return output.ToArray();
    }

    [Fact]
    public void Native_xlsb_rewrite_refuses_unmapped_markup_inside_a_validation_formula() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => {
            ExcelSheet data = document.AddSheet("Data");
            data.Cell(1, 1).Value(5);
            data.Range("A1:A5").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 1);
        }));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        ExcelSheet sheet = loaded["Data"];
        OfficeXmlNode validations = sheet.WorksheetMetadataRoot.Child(SpreadsheetNamespace, "dataValidations");
        OfficeXmlNode formula = Assert.Single(validations.Descendants(OfficeXmlNamespaces.SpreadsheetML, "formula1"));
        formula.Append(formula.CreateElement("urn:xlsb:test", "metadata", "t"));
        Assert.Contains("urn:xlsb:test", new DataValidations(Encoding.UTF8.GetString(validations.OuterXml())).OuterXml, StringComparison.Ordinal);
        sheet.Cell(1, 1).Value(6);

        var exception = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Contains("unsupported data-validation entry", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Editing_page_breaks_of_a_loaded_xlsb_keeps_the_other_native_records() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("12");
            sheet.AddManualRowPageBreak(10, save: false);
        });
        xlsx = EditWorksheet(xlsx, worksheet => worksheet.Append(new IgnoredErrors(
            new IgnoredError { SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" }, NumberStoredAsText = true })));
        byte[] source = SaveAsXlsb(xlsx);

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].AddManualRowPageBreak(30, save: false);
            loaded["Data"].AddManualColumnPageBreak(4, save: false);
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Assert.Equal(new[] { 10, 30 }, reloaded["Data"].GetManualRowPageBreaks());
        Assert.Equal(new[] { 4 }, reloaded["Data"].GetManualColumnPageBreaks());
        // The unchanged ignored-error collection is copied record for record.
        Assert.Equal(ReadRecords(source, 648, 650), ReadRecords(edited, 648, 650));
    }

    [Fact]
    public void Native_xlsb_rewrite_rejects_unknown_markup_nested_in_a_header_text_element() {
        const string headerText = "&CQuarterly";
        byte[] source = SaveAsXlsb(EditWorksheet(CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
        }), worksheet => worksheet.Append(new HeaderFooter(new OddHeader(headerText)))));

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        ExcelSheet data = loaded["Data"];
        OfficeXmlNode headerFooter = data.WorksheetMetadataRoot.Child(SpreadsheetNamespace, "headerFooter");
        Assert.True(headerFooter.Exists);
        OfficeXmlNode oddHeader = headerFooter.Child(SpreadsheetNamespace, "oddHeader");
        oddHeader.Append(oddHeader.CreateElement("urn:xlsb:test", "vendor", "t"));
        var changed = new HeaderFooter(Encoding.UTF8.GetString(headerFooter.OuterXml()));
        Assert.Equal(headerText, changed.OddHeader!.Text);
        Assert.Contains("urn:xlsb:test", changed.OuterXml, StringComparison.Ordinal);
        data.Cell(1, 1).Value(2);

        var exception = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains(exception.Report.Diagnostics, finding => finding.Code == "xlsb-write-print-settings");
    }

    [Fact]
    public void Unchanged_native_save_keeps_an_edit_made_by_the_destination() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => document.AddSheet("Data").Cell(1, 1).Value(1)));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        using var destination = new CallbackMemoryStream(() => loaded["Data"].Cell(1, 1).Value(2));
        loaded.Save(destination, options);
        Assert.Equal(source, destination.ToArray());

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(options)));
        Assert.Equal(2, reopened["Data"].Cell(1, 1).GetValue<int>());
    }

    [Fact]
    public void Native_save_limit_applies_to_the_xlsb_output() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => document.AddSheet("Data").Cell(1, 1).Value(1)));
        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        using ExcelDocument unrestricted = ExcelDocument.Load(new MemoryStream(source));
        unrestricted["Data"].Cell(1, 1).Value(2);
        byte[] expected = unrestricted.ToBytes(options);
        Assert.True(unrestricted.ToBytes().Length > expected.Length);

        using ExcelDocument bounded = ExcelDocument.Load(new MemoryStream(source));
        Assert.True(bounded.IsPackageDeferred);
        bounded["Data"].Cell(1, 1).Value(2);
        options.MaxInMemoryPackageBytes = expected.Length;
        Assert.Equal(expected, bounded.ToBytes(options));
    }

    [Fact]
    public async Task Cancelled_native_save_leaves_the_destination_and_pending_edit_intact() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => document.AddSheet("Data").Cell(1, 1).Value(1)));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        loaded["Data"].Cell(1, 1).Value(2);
        byte[] marker = { 1, 2, 3 };
        using var destination = new MemoryStream();
        destination.Write(marker, 0, marker.Length);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => loaded.SaveAsync(destination, options, cancellation.Token));
        Assert.Equal(marker, destination.ToArray());
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(options)));
        Assert.Equal(2, reopened["Data"].Cell(1, 1).GetValue<int>());
    }

    private sealed class CallbackMemoryStream(Action callback) : MemoryStream {
        public override void Write(byte[] buffer, int offset, int count) {
            callback();
            base.Write(buffer, offset, count);
        }
    }

    [Fact]
    public void Collections_added_to_a_loaded_xlsb_are_written_in_worksheet_grammar_order() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => document.AddSheet("Data").Cell(1, 1).Value(1)));

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].AddManualRowPageBreak(10, save: false);
            loaded["Data"].Range("B2:B5").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 1);
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        int[] types = ReadAllRecordTypes(edited);
        // MS-XLSB WORKSHEET places DVALS (573) before RWBRK (392).
        Assert.True(Array.IndexOf(types, 573) < Array.IndexOf(types, 392));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Assert.Equal(new[] { 10 }, reloaded["Data"].GetManualRowPageBreaks());
        Assert.Single(reloaded["Data"].GetDataValidations());
    }

    [Fact]
    public void Inserted_collections_keep_an_ACUID_prefix_with_the_record_it_belongs_to() {
        // BrtEndSheetData, [ACUID] BrtHLink, BrtEndSheet: ACUID is BrtACBegin, BrtUid, BrtACEnd.
        byte[] part = WriteRecords((146, new byte[0]), (37, new byte[] { 1 }), (3072, new byte[] { 2 }), (38, new byte[0]),
            (494, new byte[] { 3 }), (130, new byte[0]));
        var edits = new[] {
            new XlsbRecordBlockEdit(392, 393, new[] { new XlsbGeneratedRecord(392, new byte[8]), new XlsbGeneratedRecord(393, new byte[0]) }),
            new XlsbRecordBlockEdit(573, 574, new[] { new XlsbGeneratedRecord(573, new byte[18]), new XlsbGeneratedRecord(574, new byte[0]) }),
        };

        byte[] result = XlsbRecordBlockEdit.Apply(part, edits, int.MaxValue);

        using var stream = new MemoryStream(result);
        Assert.Equal(new[] { 146, 573, 574, 37, 3072, 38, 494, 392, 393, 130 }, XlsbRecordReader.ReadAll(stream).Select(record => record.Type));
    }

    private static byte[] WriteRecords(params (int Type, byte[] Payload)[] records) {
        using var stream = new MemoryStream();
        foreach ((int type, byte[] payload) in records) XlsbRecordWriter.Write(stream, type, payload);
        return stream.ToArray();
    }

    private static int[] ReadAllRecordTypes(byte[] xlsb) {
        using var archive = new ZipArchive(new MemoryStream(xlsb), ZipArchiveMode.Read);
        using var part = new MemoryStream();
        using (Stream entry = archive.GetEntry("xl/worksheets/sheet1.bin")!.Open()) entry.CopyTo(part);
        part.Position = 0;
        return XlsbRecordReader.ReadAll(part).Select(record => record.Type).ToArray();
    }

    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>Edits the single worksheet of a saved workbook and saves it again through OfficeIMO.</summary>
    private static byte[] EditWorksheet(byte[] xlsx, Action<Worksheet> edit, bool orderElements = true) {
        byte[] edited = SdkPackageSnapshot.Edit(xlsx, package => edit(package.WorkbookPart!.WorksheetParts.Single().Worksheet!));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(edited));
        if (orderElements) {
            foreach (ExcelSheet sheet in loaded.Sheets) sheet.EnsureWorksheetElementOrder();
        }
        return loaded.ToBytes();
    }

    private static byte[] CreateXlsx(Action<ExcelDocument> build) {
        using ExcelDocument document = ExcelDocument.Create();
        build(document);
        return document.ToBytes();
    }

    private static byte[] SaveAsXlsb(byte[] xlsx) {
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsx));
        return loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
    }

    private static string[] ReadRecords(byte[] xlsb, int beginType, int endType) {
        using var archive = new ZipArchive(new MemoryStream(xlsb), ZipArchiveMode.Read);
        using var part = new MemoryStream();
        using (Stream entry = archive.GetEntry("xl/worksheets/sheet1.bin")!.Open()) entry.CopyTo(part);
        part.Position = 0;
        var records = XlsbRecordReader.ReadAll(part).ToList();
        int begin = records.FindIndex(record => record.Type == beginType);
        int end = records.FindIndex(record => record.Type == endType);
        Assert.True(begin >= 0 && end > begin);
        return records.Skip(begin).Take(end - begin + 1).Select(record => record.Type + ":" + Convert.ToBase64String(record.Data)).ToArray();
    }
}
