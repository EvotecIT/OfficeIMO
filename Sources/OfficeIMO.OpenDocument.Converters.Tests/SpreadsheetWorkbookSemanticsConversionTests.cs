using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class SpreadsheetWorkbookSemanticsConversionTests {
    [Theory]
    [InlineData("=", 253)]
    [InlineData("", 255)]
    public void InlineListKeepsItsContentThroughOds(string prefix, int length) {
        using ExcelDocument source = ExcelDocument.Create();
        var sheet = source.AddSheet("Data");
        sheet.Range("A1").Validation().List("one", "two");
        string item = new string('x', length);
        string formula = "\"" + item + "\"";
        sheet.UpdateDataValidations("A1", rule => rule.Formula1 = prefix + formula);

        var ods = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes()));
        Assert.Equal(item, Assert.Single(Assert.Single(ods.Validations).ParsedCondition!.ListValues));
        using ExcelDocument converted = ods.ToExcel();
        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(converted.ToBytes()));
        Assert.Equal(formula, Assert.Single(saved.Sheets.Single().GetDataValidations()).Formula1);
    }

    [Fact]
    public void ExcelBackslashDefinedNameIsPreservedExactlyInOds() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data");
        source.SetNamedRange("\\Rate", "'Data'!A1", save: false,
            validationMode: ExcelDefinedNameValidationMode.Strict);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        OdsNamedRange namedRange = Assert.Single(conversion.Value.NamedRanges);
        Assert.Equal("\\Rate", namedRange.Name);
        OdsDocument persisted = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(persisted.Validate().IsValid);
        Assert.Equal("\\Rate", Assert.Single(persisted.NamedRanges).Name);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping =>
            mapping.Feature == "sheet-local-named-ranges"
            && mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void ExcelNamedRangeHyperlinksFollowCollisionSafeOdsNames() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet north = source.AddSheet("North");
        ExcelSheet south = source.AddSheet("South");
        north.SetNamedRange("LocalData", "A1", save: false);
        south.SetNamedRange("LocalData", "B1", save: false);
        north.SetInternalLink(1, 2, "LocalData", "North data");
        south.SetInternalLink(1, 3, "LocalData", "South data");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Equal("#LocalData", FindHyperlink(conversion.Value.GetSheet("North")!, 0, 1));
        Assert.Equal("#LocalData__South", FindHyperlink(conversion.Value.GetSheet("South")!, 0, 2));
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "sheet-local-named-ranges"
            && mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "hyperlinks"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void ExcelHyperlinkTooltipIsInspectedAndReportedAsUnsupportedByOds() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.SetHyperlink(1, 1, "https://example.test/docs", "Docs", style: true, tooltip: "Open docs");

        ExcelCellInfo authored = Assert.Single(source.Inspect().Worksheets.Single().Cells);
        Assert.Equal("Open docs", authored.Hyperlink!.Tooltip);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Equal("https://example.test/docs", FindHyperlink(conversion.Value.Sheets.Single(), 0, 0));
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "hyperlink-tooltips"
            && mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => conversion.Report.RequireNoSkippedOrUnsupported());
    }

    [Fact]
    public void ValidationDropdownVisibilityRoundTripsThroughTypedOdfDisplayList() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Range("A1").Validation().List(new[] { "One", "Two" });
        sheet.SetDataValidationMessages("A1", new ExcelDataValidationMessageOptions {
            SuppressDropDown = true,
            PreserveShowMessageFlags = true
        });

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        Assert.Equal(OdsValidationDisplayList.None, Assert.Single(toOds.Value.Validations).DisplayList);

        OdsDocument persisted = OdsDocument.Load(new MemoryStream(toOds.Value.ToBytes()));
        Assert.True(persisted.Validate().IsValid);
        Assert.Equal(OdsValidationDisplayList.None, Assert.Single(persisted.Validations).DisplayList);
        using ExcelDocument roundTrip = persisted.ConvertToExcelWithEvidence().Value;
        Assert.True(Assert.Single(roundTrip.Sheets.Single().GetDataValidations()).SuppressDropDown);
    }

    [Fact]
    public void SortedOdfValidationListIsReportedWhenExcelCannotPreserveItsDisplayOrder() {
        OdsDocument source = OdsDocument.Create();
        OdsValidation validation = source.AddValidation(
            "Names", OdsValidationConditionSyntax.CreateList(new[] { "B", "A" }));
        validation.DisplayList = OdsValidationDisplayList.SortAscending;
        source.AddSheet("Data").Cell(0, 0).ValidationName = validation.Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;

        Assert.False(Assert.Single(target.Sheets.Single().GetDataValidations()).SuppressDropDown);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "validation-display-lists"
            && mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void SpreadsheetMetadataMapsCreatorAndSubjectInBothDirections() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data");
        source.Properties.Title = "Quarterly report";
        source.Properties.Author = "Alice";
        source.Properties.Subject = "Forecast";

        OdsDocument ods = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes()));
        Assert.Equal("Quarterly report", ods.Properties.Title);
        Assert.Equal("Alice", ods.Properties.Author);
        Assert.Equal("Forecast", ods.Properties.Subject);

        using ExcelDocument roundTrip = ods.ToExcel();
        Assert.Equal("Quarterly report", roundTrip.Properties.Title);
        Assert.Equal("Alice", roundTrip.Properties.Author);
        Assert.Equal("Forecast", roundTrip.Properties.Subject);
    }

    [Fact]
    public void NonFirstActiveExcelWorksheetIsReportedUnsupportedByOds() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("First");
        ExcelSheet second = source.AddSheet("Second");
        source.ActiveSheet(second);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "worksheet-views"
            && mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => conversion.Report.RequireNoSkippedOrUnsupported());
    }

    private static string? FindHyperlink(OdsSheet sheet, long row, long column) => sheet.RowRuns
        .Where(rowRun => row >= rowRun.StartRow && row < rowRun.StartRow + rowRun.RepeatCount)
        .SelectMany(rowRun => rowRun.CellRuns)
        .Single(cellRun => column >= cellRun.StartColumn && column < cellRun.StartColumn + cellRun.RepeatCount)
        .HyperlinkHref;

    [Fact]
    public void FormattingAcrossEveryColumnStaysOneOdsColumnRun() {
        const string sheet = "<cols><col min=\"1\" max=\"2\" width=\"20\" customWidth=\"1\"/>"
            + "<col min=\"3\" max=\"16384\" width=\"10\" hidden=\"1\" customWidth=\"1\"/></cols>"
            + "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>";
        using ExcelDocument source = LoadWorkbook(sheet);

        OdsDocument saved = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes()));

        IReadOnlyList<OdsColumnRun> runs = saved.Sheets.Single().ColumnRuns;
        Assert.True(runs.Count <= 3);
        OdsColumnRun wide = runs[0], hidden = runs[runs.Count - 1];
        Assert.False(wide.Hidden);
        Assert.Equal((2L, 16382L, true), (hidden.StartColumn, hidden.RepeatCount, hidden.Hidden));
        Assert.True(wide.Width!.Value.ToPoints() > hidden.Width!.Value.ToPoints());
        using ExcelDocument roundTrip = saved.ToExcel();
        Assert.Equal(1d, Convert.ToDouble(roundTrip.Inspect().Worksheets.Single().Cells.Single().Value));
    }

    [Fact]
    public void ColumnRunsSplitOnlyWhereARangeCrossesThem() {
        OdsSheet sheet = OdsDocument.Create().AddSheet("Data");
        sheet.Cell(0, 0).Number(1);
        sheet.ColumnRange(2, 8).Single().Hidden = true;

        foreach (OdsColumn column in sheet.ColumnRange(5, 10)) column.StyleName = "wide";

        Assert.Equal(new[] {
                (2L, 3L, true, null), (5L, 5L, true, "wide"), (10L, 5L, false, (string?)"wide")
            },
            sheet.ColumnRuns.Where(run => run.StartColumn >= 2)
                .Select(run => (run.StartColumn, run.RepeatCount, run.Hidden, run.StyleName)));
        Assert.Equal(1, sheet.GetValue(0, 0).AsDecimal());
    }

    [Theory]
    [InlineData("Data!$3:$5", "$'Data'.$3:$'Data'.$5", "$'Data'.A3")]
    [InlineData("Data!$C:$D", "$'Data'.$C:$'Data'.$D", "$'Data'.C1")]
    public void WholeRowAndColumnNamesConvertWithABaseCell(string reference, string address, string baseCell) {
        using ExcelDocument source = LoadWorkbook("<sheetData/>",
            "<definedNames><definedName name=\"Whole\">" + reference + "</definedName></definedNames>");

        OdsDocument saved = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes()));

        OdsNamedRange name = Assert.Single(saved.NamedRanges);
        Assert.Equal(address, name.CellRangeAddress);
        Assert.Equal(baseCell, name.BaseCellAddress);
        Assert.True(saved.Validate().IsValid);
    }

    [Fact]
    public void CharactersXmlCannotHoldAreReplacedAndReported() {
        using ExcelDocument source = LoadWorkbook("<sheetData><row r=\"1\">"
            + "<c r=\"A1\" t=\"inlineStr\"><is><t>a_x0001_b</t></is></c>"
            + "<c r=\"B1\" t=\"inlineStr\"><is><t>half _xD83D_ pair</t></is></c>"
            + "<c r=\"C1\" t=\"str\"><f>A1</f><v>a_x0001_b</v></c>"
            + "<c r=\"D1\" t=\"inlineStr\"><is><t>whole \ud83d\ude80</t></is></c></row></sheetData>");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsSheet saved = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes())).Sheets.Single();

        Assert.Equal(new[] { "a\uFFFDb", "half \uFFFD pair", "a\uFFFDb", "whole \ud83d\ude80" },
            Enumerable.Range(0, 4).Select(column => saved.GetValue(0, column).LexicalValue));
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "text-characters"
            && mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    private static ExcelDocument LoadWorkbook(string worksheet, string definedNames = "") {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string type = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        var package = new MemoryStream();
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
            void Add(string path, string xml) {
                using var writer = new StreamWriter(archive.CreateEntry(path).Open());
                writer.Write(xml);
            }
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + $"<Override PartName=\"/xl/workbook.xml\" ContentType=\"{type}sheet.main+xml\"/>"
                + $"<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"{type}worksheet+xml\"/></Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"{relationships}\"><Relationship Id=\"rId1\" Type=\"{office}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Add("xl/workbook.xml", $"<workbook xmlns=\"{main}\" xmlns:r=\"{office}\"><sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets>{definedNames}</workbook>");
            Add("xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"{relationships}\"><Relationship Id=\"rId1\" Type=\"{office}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            Add("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{main}\">{worksheet}</worksheet>");
        }
        package.Position = 0;
        return ExcelDocument.Load(package);
    }
}
