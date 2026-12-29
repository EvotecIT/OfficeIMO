using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelWorkbookRoundTrips {
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Sheet = "xl/worksheets/sheet1.xml";

    private static XElement Read(byte[] bytes, string path = Sheet) {
        using var zip = new ZipArchive(new MemoryStream(bytes));
        using var stream = zip.GetEntry(path)!.Open();
        return XElement.Load(stream);
    }

    private static byte[] Edit(byte[] bytes, string path, Action<XElement> change) {
        var root = Read(bytes, path);
        change(root);
        using var output = new MemoryStream();
        output.Write(bytes, 0, bytes.Length);
        using (var zip = new ZipArchive(output, ZipArchiveMode.Update, true)) {
            zip.GetEntry(path)!.Delete();
            using var stream = zip.CreateEntry(path).Open();
            root.Save(stream, SaveOptions.DisableFormatting);
        }
        return output.ToArray();
    }

    private static XElement Cell(XElement sheet, string address) =>
        sheet.Descendants(Main + "c").Single(c => (string?)c.Attribute("r") == address);

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ClearingLastNoteKeepsButtonInSameDrawing(bool wrapped) {
        using var seed = ExcelDocument.Create();
        seed.AddSheet("Sheet").AddComment(1, 1, "Note");
        byte[] bytes = seed.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        string path = zip.Entries.Single(e => e.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase)).FullName;
        XNamespace v = "urn:schemas-microsoft-com:vml";
        XNamespace x = "urn:schemas-microsoft-com:office:excel";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        var button = new XElement(v + "shape", new XAttribute("id", "Button1"),
            new XElement(x + "ClientData", new XAttribute("ObjectType", "Button"), new XElement(x + "Row", 0), new XElement(x + "Column", 0)));
        bytes = Edit(bytes, path, root => root.Add(wrapped
            ? new XElement(mc + "AlternateContent", new XElement(mc + "Choice", new XAttribute("Requires", "v"), button))
            : button));
        using var doc = ExcelDocument.Load(new MemoryStream(bytes));
        doc.Sheets[0].ClearComment("A1");
        bytes = doc.ToBytes();
        Assert.NotNull(Read(bytes).Element(Main + "legacyDrawing"));
        Assert.Equal("Button1", (string?)Assert.Single(Read(bytes, path).Descendants(v + "shape")).Attribute("id"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DiscardingPivotDataRemovesRecordsAndReferences(bool reopen) {
        using var seed = ExcelDocument.Create();
        var sheet = seed.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("East");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "E2", new ExcelPivotTableOptions {
            SaveSourceData = true, RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales") }
        });
        byte[] bytes = seed.ToBytes();
        using var original = new ZipArchive(new MemoryStream(bytes));
        Assert.Contains(original.Entries, e => e.Name.StartsWith("pivotCacheRecords", StringComparison.Ordinal));
        using var loaded = reopen ? ExcelDocument.Load(new MemoryStream(bytes)) : null;
        var doc = loaded ?? seed;
        doc.SetRefreshOnOpen(savePivotSourceData: false);
        bytes = doc.ToBytes();
        using var saved = new ZipArchive(new MemoryStream(bytes));
        Assert.DoesNotContain(saved.Entries, e => e.Name.StartsWith("pivotCacheRecords", StringComparison.Ordinal));
        foreach (var entry in saved.Entries.Where(e => e.Name.EndsWith(".rels", StringComparison.Ordinal)))
            Assert.DoesNotContain("pivotCacheRecords", Read(bytes, entry.FullName).ToString());
        var definition = Read(bytes, saved.Entries.Single(e => e.Name.StartsWith("pivotCacheDefinition", StringComparison.Ordinal) && e.Name.EndsWith(".xml", StringComparison.Ordinal)).FullName);
        Assert.False((bool)definition.Attribute("saveData")!);
        Assert.DoesNotContain(definition.Attributes(), a => a.Name.LocalName == "id");
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void PlainTextDoesNotInheritRunsOrPhonetics(bool phonetic, bool editNotes) {
        using var seed = ExcelDocument.Create();
        seed.AddSheet("Data").Cell(1, 1).Value("Hello");
        const string path = "xl/sharedStrings.xml";
        byte[] bytes = Edit(seed.ToBytes(), path, root => {
            var item = root.Element(Main + "si")!;
            if (phonetic) item.Add(new XElement(Main + "rPh", new XAttribute("sb", 0), new XAttribute("eb", 5), new XElement(Main + "t", "Hello")));
            else item.ReplaceNodes(new XElement(Main + "r", new XElement(Main + "rPr", new XElement(Main + "b")), new XElement(Main + "t", "Hello")));
        });
        using var doc = ExcelDocument.Load(new MemoryStream(bytes));
        if (editNotes) doc.Sheets[0].AddComment(1, 1, "Original");
        doc.Sheets[0].Cell(2, 1).Value("Hello");
        bytes = doc.ToBytes();
        int index = (int)Cell(Read(bytes), "A2").Element(Main + "v")!;
        var items = Read(bytes, path).Elements(Main + "si").ToArray();
        Assert.NotNull(items[0].Element(Main + (phonetic ? "rPh" : "r")));
        Assert.Equal("Hello", Assert.Single(items[index].Elements()).Value);
        Assert.NotNull(items[index].Element(Main + "t"));
    }

    [Theory]
    [InlineData("UNIQUE(A1:A3)", "_xlfn.UNIQUE(A1:A3)")]
    [InlineData("SORT(A1:A3)", "_xlfn._xlws.SORT(A1:A3)")]
    [InlineData("FILTER(A1:A3,A1:A3>0)", "_xlfn._xlws.FILTER(A1:A3,A1:A3>0)")]
    [InlineData("SORTBY(A1:A3,A1:A3)", "_xlfn.SORTBY(A1:A3,A1:A3)")]
    [InlineData("RANDARRAY(3)", "_xlfn.RANDARRAY(3)")]
    [InlineData("SEQUENCE(3)", "_xlfn.SEQUENCE(3)")]
    public void FormulaStoresSpillAnchor(string formula, string expected) {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 2).Formula(formula);
        sheet.Cell(1, 3).Formula("SUM(UNIQUE(A1:A3))");
        var bytes = doc.ToBytes();
        var xml = Read(bytes);
        var anchor = Cell(xml, "B1");
        var f = anchor.Element(Main + "f")!;
        Assert.Equal(expected, f.Value);
        Assert.Equal("array", (string?)f.Attribute("t"));
        Assert.Equal("B1:B1", (string?)f.Attribute("ref"));
        Assert.True((int)anchor.Attribute("cm")! > 0);
        var relationship = Read(bytes, "xl/_rels/workbook.xml.rels").Elements()
            .Single(e => ((string?)e.Attribute("Type"))?.EndsWith("/sheetMetadata", StringComparison.Ordinal) == true);
        string path = new Uri(new Uri("https://workbook.invalid/xl/workbook.xml"), (string)relationship.Attribute("Target")!).AbsolutePath;
        var metadata = Read(bytes, path.TrimStart('/'));
        Assert.Contains(metadata.Descendants(Main + "metadataType"), type => (string?)type.Attribute("name") == "XLDAPR");
        Assert.Contains(metadata.Descendants(), element => element.Name.LocalName == "dynamicArrayProperties"
            && (bool?)element.Attribute("fDynamic") == true);
        Assert.Null(Cell(xml, "C1").Attribute("cm"));
        Assert.Equal("SUM(_xlfn.UNIQUE(A1:A3))", Cell(xml, "C1").Element(Main + "f")!.Value);
    }

    // How desktop Excel saved each formula, or one of the same form.
    [Theory]
    [InlineData("(SEQUENCE(3))", true)]
    [InlineData("SEQUENCE(3)*2", true)]
    [InlineData("-SEQUENCE(3)", true)]
    [InlineData("IF(MOD(SEQUENCE(2,3),2),SEQUENCE(2,3)*10,\"even\")", true)]
    [InlineData("ISEVEN(FILTER({2;3},{TRUE;FALSE}))", true)]
    [InlineData("SUM(E1^SEQUENCE(3))", true)]
    [InlineData("LET(items,SEQUENCE(6),mask,MOD(items,2),FILTER(items,mask))", true)]
    [InlineData("SUM(LAMBDA(item,SEQUENCE(item,2))(2))", true)]
    [InlineData("INDEX(SEQUENCE(2,3),0,1)", true)]
    [InlineData("COLUMNS(SEQUENCE(2,3))", false)]
    [InlineData("SUM(CHOOSECOLS(A1:C3,HSTACK(\"2\")))", false)]
    [InlineData("TYPE(FILTER({2;3},{TRUE;FALSE}))", false)]
    [InlineData("LET(bound,SEQUENCE(2,3),ROWS(bound))", false)]
    [InlineData("ROWS(SEQUENCE(2,3))+1", false)]
    [InlineData("INDEX(SORT(A1:A3),1)", false)]
    [InlineData("INDEX(SORT(A1:A3),1.0)", false)]
    [InlineData("LAMBDA(amount,amount*2)(7)", true)]
    [InlineData("LAMBDA(amount,amount*2) (7)", true)]
    [InlineData("SUM(LAMBDA(item,\"8\")(2))", false)]
    [InlineData("RANK.EQ(2,SEQUENCE(3))", false)]
    [InlineData("LET(n,SEQUENCE(3),IFNA(#N/A,0)+SUM(n))", false)]
    [InlineData("IFERROR(#DIV/0!,SEQUENCE(3))", true)]
    [InlineData("XIRR(VSTACK(-100,110),VSTACK(45000,45365))", false)]
    [InlineData("XNPV(0.1,VSTACK(-100,110),VSTACK(45000,45365))", false)]
    [InlineData("LET(x,SEQUENCE(3),SUM(LAMBDA(_xlop.x,_xlpm.x+1)(1)))", false)]
    [InlineData("LAMBDA(items,items+1)(SEQUENCE(3))", true)]
    [InlineData("LET(items,SEQUENCE(3),addOne,LAMBDA(item,item+1),addOne(2))", true)]
    [InlineData("LET(items,SEQUENCE(3),SUM(LAMBDA(items,[more],items+1)(1)))", false)]
    [InlineData("LET(e,SEQUENCE(3),SUM(e)*1E-3+Data!A1)", false)]
    [InlineData("LET(data,SEQUENCE(3),rows,2,ROWS(data)+Data!A1)", false)]
    [InlineData("sumproduct(A1:A3,B1:B3,sequence(3))", false)]
    [InlineData("\"SORT(\"&A1&'SORT('!A1", false)]
    [InlineData("REDUCE(0,{1,2,3},LAMBDA(total,amount,total+amount))", true)]
    [InlineData("SUM(REDUCE(0,{1,2,3},SUM))", false)]
    [InlineData("LET(fn,LAMBDA(item,item+1),'SORT('!fn(2))", true)]
    [InlineData("AddOne(2)", true)]
    [InlineData("SUM(AddOne(2))", false)]
    [InlineData("SUM(Data!AddOne(2))", false)]
    [InlineData("SUM(AddOne(SEQUENCE(3)))", true)]
    [InlineData("SUM(Data!AddOne(SEQUENCE(3)))", true)]
    [InlineData("'Q1.xlabel'!AddOne(2)", true)]
    [InlineData("Tools.xlam!Rate(2)", false)]
    [InlineData("Tools.xlt!Rate(2)", false)]
    [InlineData("Tools.xltm!Rate(2)", false)]
    [InlineData("'Old rates.xlsm'!Rate(2)", false)]
    [InlineData("[Book.xlsx]Data!Rate(2)", false)]
    public void FormulaWithAnArrayInsideIsStoredAsExcelStoresIt(string formula, bool dynamic) {
        using var doc = ExcelDocument.Create();
        doc.AddSheet("SORT(");
        doc.SetNamedFormula("AddOne", "LAMBDA(item,item+1)");
        doc.AddSheet("Data").Cell(1, 5).Formula(formula);
        var cell = Cell(Read(doc.ToBytes(), "xl/worksheets/sheet2.xml"), "E1");
        Assert.Equal(dynamic, cell.Attribute("cm") != null);
        Assert.Equal(dynamic ? "array" : null, (string?)cell.Element(Main + "f")!.Attribute("t"));
    }

    [Theory]
    [InlineData("INDEX(SEQUENCE(3),\"x")]
    [InlineData("INDEX(INDEX(SEQUENCE(3)")]
    [InlineData("SEQUENCE(3))")]
    public void UnfinishedFormulaIsStoredAsWritten(string formula) {
        using var doc = ExcelDocument.Create();
        doc.AddSheet("Data").Cell(1, 5).Formula(formula);
        var cell = Cell(Read(doc.ToBytes()), "E1");
        Assert.Null(cell.Attribute("cm"));
        Assert.Equal(formula.Replace("SEQUENCE", "_xlfn.SEQUENCE"), cell.Element(Main + "f")!.Value);
    }

    // Reading the array of every INDEX twice would take 2^60 steps here.
    [Fact]
    public void FormulaWithNestedIndexCallsIsStoredAsDynamic() {
        string formula = "SEQUENCE(3,3)";
        for (int level = 0; level < 60; level++) formula = "INDEX(" + formula + ",A1,1)";
        using var doc = ExcelDocument.Create();
        doc.AddSheet("Data").Cell(1, 5).Formula(formula);
        Assert.NotNull(Cell(Read(doc.ToBytes()), "E1").Attribute("cm"));
    }

    [Theory]
    [InlineData(" Amount ")]
    [InlineData("Amount")]
    public void ImportedTableIncludesTotalsImmediately(string header) {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        using var data = new DataTable("Sales");
        data.Columns.Add(header, typeof(double));
        data.Rows.Add(2d);
        data.Rows.Add(3d);
        sheet.AddTable(data);
        sheet.SetTableTotalsByName("Sales", new Dictionary<string, ExcelTableTotalsFunction> { [header] = ExcelTableTotalsFunction.Sum });
        byte[] bytes = doc.ToBytes();
        using var saved = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal("A1:A4", Assert.Single(saved.GetTables()).Range);
        Assert.Equal("5", Cell(Read(bytes), "A4").Element(Main + "v")?.Value);
    }

    [Theory]
    [InlineData("Net\nSales", "Net_x000A_Sales")]
    [InlineData("Net\tSales", "Net_x0009_Sales")]
    [InlineData("Net_x000A_Sales", "Net_x005F_x000A_Sales")]
    [InlineData("_x0041\nZ", "_x005F_x0041_x000A_Z")]
    public void TableCaptionMatchesHeader(string header, string encoded) {
        using var doc = ExcelDocument.Create();
        using var data = new DataTable("Sales");
        data.Columns.Add(header, typeof(double));
        data.Rows.Add(2d);
        doc.AddSheet("Data").AddTable(data);
        byte[] bytes = doc.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        var table = Read(bytes, zip.Entries.Single(e => e.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)).FullName);
        Assert.Equal(encoded, (string?)table.Descendants(Main + "tableColumn").Single().Attribute("name"));
        using var saved = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(header, Assert.Single(saved.GetTables()).Columns[0].Name);
        Assert.Equal(header, saved.Sheets[0].Cell(1, 1).GetValue<string>());
    }

    [Theory]
    [InlineData("2024-03-05T12:00:00Z")]
    [InlineData("2024-03-05T12:00:00-07:00")]
    [InlineData("12:00:00")]
    public void IsoCellsPreserveClockTime(string text) {
        using var seed = ExcelDocument.Create();
        var sheet = seed.AddSheet("Data");
        sheet.Cell(1, 1).Value("When");
        sheet.Cell(2, 1).Value(1d);
        byte[] bytes = Edit(seed.ToBytes(), Sheet, root => {
            var cell = Cell(root, "A2");
            cell.SetAttributeValue("t", "d");
            cell.SetElementValue(Main + "v", text);
        });
        var expected = text.Length == 8 ? DateTime.FromOADate(0.5) : new DateTime(2024, 3, 5, 12, 0, 0);
        using var doc = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(expected, doc.Sheets[0].Cell(2, 1).GetValue<DateTime>());
        using var reader = ExcelDocument.OpenReader(new MemoryStream(bytes));
        Assert.True(reader.Read());
        Assert.Equal(expected, reader.GetValue(0));
    }

    [Theory]
    [InlineData("YEARFRAC(DATE(2019,2,28),DATE(2019,2,28))", "0")]
    [InlineData("DAYS360(DATE(2019,2,28),DATE(2020,2,29))", "360")]
    [InlineData("\"2024-03-05\"+0", "45356")]
    [InlineData("\"1/2/2024\"+0", "45293")]
    [InlineData("\"12:00\"+0", "0.5")]
    [InlineData("ROUND(1.239,2.9)", "1.24")]
    [InlineData("TRUNC(1.239,2.9)", "1.23")]
    [InlineData("POWER(10,400)", "#NUM!")]
    public void CalculatedValuesSurviveSave(string formula, string expected) {
        using var doc = ExcelDocument.Create();
        doc.AddSheet("Data").Cell(1, 1).Formula(formula);
        doc.Calculate();
        var cell = Cell(Read(doc.ToBytes()), "A1");
        Assert.Equal(expected, cell.Element(Main + "v")?.Value);
        if (expected == "#NUM!") Assert.Equal("e", (string?)cell.Attribute("t"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NullClearsCell(bool databaseNull) {
        using var doc = ExcelDocument.Create();
        var cell = doc.AddSheet("Data").Cell(1, 1);
        cell.Value("before");
        cell.Value(databaseNull ? (object)DBNull.Value : null!);
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        Assert.Equal(ExcelCellDataKind.Blank, saved.Sheets[0].Cell(1, 1).GetValue().Kind);
    }

    [Fact]
    public void CalculatedSpillAndScalarFunctionSurviveReload() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Formula("=SEQUENCE(2)");
        sheet.Cell(1, 2).Formula("NORM.S.DIST(0,TRUE)");
        doc.Calculate();
        byte[] bytes = doc.ToBytes();
        var scalar = Cell(Read(bytes), "B1");
        Assert.Null(scalar.Attribute("cm"));
        Assert.Equal("_xlfn.NORM.S.DIST(0,TRUE)", scalar.Element(Main + "f")?.Value);
        using var saved = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(2d, saved.Sheets[0].Cell(2, 1).GetValue<double>());
    }

    [Fact]
    public void ReplacingSpillAtItsAnchorClearsPreviousResultsOnly() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Formula("SEQUENCE(3)");
        sheet.Cell(4, 1).Value("Keep");
        doc.Calculate();
        Assert.Throws<InvalidOperationException>(() => sheet.Cell(2, 1).Formula("SEQUENCE(2)"));
        sheet.Cell(1, 1).Formula("SEQUENCE(2)");
        doc.Calculate();
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        Assert.Equal(2d, saved.Sheets[0].Cell(2, 1).GetValue<double>());
        Assert.Equal(ExcelCellDataKind.Blank, saved.Sheets[0].Cell(3, 1).GetValue().Kind);
        Assert.Equal("Keep", saved.Sheets[0].Cell(4, 1).GetValue<string>());
    }

    [Fact]
    public void RepeatedRowDeletesPreserveWideRowAddresses() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        for (int i = 1; i <= 130; i++) sheet.Cell(3, i).Value((double)i);
        sheet.DeleteRows(1);
        sheet.DeleteRows(1);
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        for (int i = 1; i <= 130; i++) Assert.Equal((double)i, saved.Sheets[0].Cell(1, i).GetValue<double>());
    }

    [Fact]
    public void UpdatingPromptKeepsLongImportedList() {
        using var seed = ExcelDocument.Create();
        seed.AddSheet("Data").Range("A1").Validation().List("one", "two");
        string source = "\"" + new string('x', 300) + "\"";
        var bytes = Edit(seed.ToBytes(), Sheet, root => root.Descendants(Main + "formula1").Single().Value = source);
        using var doc = ExcelDocument.Load(new MemoryStream(bytes));
        doc.Sheets[0].UpdateDataValidations("A1", rule => rule.Prompt = "Select");
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        var rule = Assert.Single(saved.Sheets[0].GetDataValidations());
        Assert.Equal("Select", rule.Prompt);
        Assert.Equal(source, rule.Formula1);
    }

    [Fact]
    public void SpillReplacesBufferedValueBeforeCalculation() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        for (int row = 1; row <= 130; row++) sheet.Cell(row, 1).Value(row);
        sheet.Cell(130, 1).Formula("SEQUENCE(2)");
        doc.Calculate();
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        Assert.Equal(129, saved.Sheets[0].Cell(129, 1).GetValue<int>());
        Assert.Equal(1, saved.Sheets[0].Cell(130, 1).GetValue<int>());
        Assert.Equal(2, saved.Sheets[0].Cell(131, 1).GetValue<int>());
    }

    [Theory]
    [InlineData("Net_x000A_Sales")]
    [InlineData("Net\nSales")]
    public void BinaryTableKeepsLiteralHeader(string header) {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value(header);
        sheet.Cell(2, 1).Value(2);
        sheet.AddTable("A1:A2", hasHeaderRow: true, name: "Sales");
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes(ExcelFileFormat.Xlsb)));
        Assert.Equal(header, Assert.Single(saved.GetTables()).Columns[0].Name);
        Assert.Equal(header, saved.Sheets[0].Cell(1, 1).GetValue<string>());
    }

    [Theory]
    [InlineData("_x0041_", "_x005F_x0041_")]
    [InlineData("Net\u0001Sales", "Net_x0001_Sales")]
    public void DefaultSlicerCaptionPreservesColumnText(string header, string encoded) {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value(header);
        sheet.Cell(2, 1).Value(2);
        sheet.AddTable("A1:A2", hasHeaderRow: true, name: "Sales");
        doc.AddSlicer("Sales", header, "Data");
        byte[] bytes = doc.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        var views = Read(bytes, zip.Entries.Single(e => e.FullName.StartsWith("xl/slicers/", StringComparison.Ordinal)).FullName);
        Assert.Equal(encoded, (string?)views.Elements().Single().Attribute("caption"));
        using var saved = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(header, Assert.Single(saved.GetPivotInteractions()).SourceName);
    }

    [Fact]
    public void CalculatedColumnAcceptsPaddedLookup() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value("Qty");
        sheet.Cell(2, 1).Value(2);
        sheet.AddTable("A1:A2", hasHeaderRow: true, name: "Sales");
        sheet.Table("Sales").CalculatedColumn(" Qty ", "=1+2");
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        Assert.Equal("1+2", Assert.Single(saved.GetTables()).Columns[0].CalculatedColumnFormula);
    }

    [Fact]
    public void InlineListUpdateCountsOnlyContentAfterEquals() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Range("A1").Validation().List("one", "two");
        string source = "=\"" + new string('x', 4095) + "\"";
        sheet.UpdateDataValidations("A1", rule => rule.Formula1 = source);
        Assert.Throws<ArgumentException>(() => sheet.UpdateDataValidations("A1", rule => rule.Formula1 = source.Insert(2, "x")));
        using var saved = ExcelDocument.Load(new MemoryStream(doc.ToBytes()));
        Assert.Equal(source.Substring(1), Assert.Single(saved.Sheets[0].GetDataValidations()).Formula1);
    }

    [Fact]
    public void NonFinitePrecisionDoesNotRoundToInteger() {
        using var doc = ExcelDocument.Create();
        doc.AddSheet("Data").Cell(1, 1).Formula("ROUND(1.6,NaN)");
        doc.Calculate();
        var cell = Cell(Read(doc.ToBytes()), "A1");
        Assert.Equal("ROUND(1.6,NaN)", cell.Element(Main + "f")?.Value);
        Assert.Null(cell.Element(Main + "v"));
    }

    [Fact]
    public void TableLinkUsesLiteralHeader() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value("_x0041_");
        sheet.Cell(2, 1).Value("item");
        sheet.AddTable("A1:A2", name: "Sales");
        sheet.LinkByHeader("_x0041_", ExcelLinkTarget.Url(_ => "https://example.com/"), new ExcelLinkByHeaderOptions { Table = "Sales" });
        var link = Assert.Single(Read(doc.ToBytes()).Descendants(Main + "hyperlink"));
        Assert.Equal("A2", (string?)link.Attribute("ref"));
    }

    [Fact]
    public void DeletedLiteralHeaderInvalidatesStructuredReference() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value("Qty");
        sheet.Cell(1, 2).Value("_x0041_");
        sheet.Cell(2, 1).Value(1);
        sheet.Cell(2, 2).Value(2);
        sheet.AddTable("A1:B2", name: "Sales");
        sheet.Cell(4, 1).Formula("SUM(Sales[_x0041_])");
        sheet.DeleteColumns(2);
        Assert.Equal("SUM(#REF!)", Cell(Read(doc.ToBytes()), "A4").Element(Main + "f")?.Value);
    }

    [Fact]
    public void CurrentRowUsesSpacesInColumnName() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value(" Qty ");
        sheet.Cell(2, 1).Value(7);
        sheet.AddTable("A1:A2", name: "Sales");
        sheet.Cell(2, 3).Formula("SUM(Sales[@ Qty ])");
        doc.Calculate();
        Assert.Equal("7", Cell(Read(doc.ToBytes()), "C2").Element(Main + "v")?.Value);
    }

    [Fact]
    public void QueryFieldMatchesEscapedHeaderAfterDeletingNeighbor() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        doc.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
            ConnectionName = "SalesQuery", CommandText = "Sales", WorksheetName = sheet.Name,
            StartCell = "A1", TableName = "Sales", ColumnNames = new[] { "Qty", "_x0041_" }
        });
        sheet.DeleteColumns(1);
        byte[] bytes = doc.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        var query = Read(bytes, zip.Entries.Single(e => e.FullName.StartsWith("xl/queryTables/", StringComparison.Ordinal)).FullName);
        var field = Assert.Single(query.Descendants(Main + "queryTableField"));
        Assert.Equal("_x005F_x0041_", (string?)field.Attribute("name"));
        using var saved = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal("_x0041_", Assert.Single(saved.GetTables()).Columns[0].Name);
    }

    [Fact]
    public void BinaryExportUsesMatchingLiteralHeaderForLegacyColumnName() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(2, 2).Value("_x0041_");
        sheet.Cell(3, 2).Value(7);
        sheet.AddTable("B2:B3", name: "Sales");
        sheet.Cell(5, 2).Formula("SUM(Sales[_x0041_])");
        byte[] bytes = doc.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        string path = zip.Entries.Single(e => e.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)).FullName;
        byte[] legacy = Edit(bytes, path, table => table.Descendants(Main + "tableColumn").Single().SetAttributeValue("name", "_x0041_"));
        using var loaded = ExcelDocument.Load(new MemoryStream(legacy));
        using var saved = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(ExcelFileFormat.Xlsb)));
        Assert.Equal("_x0041_", Assert.Single(saved.GetTables()).Columns[0].Name);
        Assert.Equal("SUM(Sales[_x0041_])", saved.Sheets[0].GetFormulaText(5, 2));
    }

    [Fact]
    public void CalculatedColumnPreservesPaddedCurrentRowSource() {
        using var doc = ExcelDocument.Create();
        var sheet = doc.AddSheet("Data");
        sheet.Cell(1, 1).Value("Qty");
        sheet.Cell(1, 2).Value(" Qty ");
        sheet.Cell(1, 3).Value(" Total ");
        sheet.Cell(2, 1).Value(2);
        sheet.Cell(2, 2).Value(7);
        sheet.Cell(2, 3).Value(0);
        sheet.AddTable("A1:C2", name: "Sales");
        sheet.Table("Sales").CalculatedColumn(" Total ", "[@ Qty ]*2");
        doc.Calculate();
        var cell = Cell(Read(doc.ToBytes()), "C2");
        Assert.Equal("Sales[[#This Row],[ Qty ]]*2", cell.Element(Main + "f")?.Value);
        Assert.Equal("14", cell.Element(Main + "v")?.Value);
    }
}
