using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Write;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Pivot tables and their caches in XLSB files, compared with the parts Excel wrote.</summary>
public sealed class ExcelXlsbPivotTableTests {
    private static readonly string Corpus = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPivotCorpus");

    // Values that the schema gives an absent attribute, which Excel sometimes writes out.
    private static readonly HashSet<string> Defaults = new(StringComparer.Ordinal) {
        "applyNumberFormats=0", "applyBorderFormats=0", "applyFontFormats=0", "applyPatternFormats=0", "applyAlignmentFormats=0",
        "cacheField@numFmtId=0", "showColStripes=0", "showRowStripes=0", "top10@percent=0", "top10@top=1", "filters@blank=0", "customFilter@operator=equal",
        "pivotArea@fieldPosition=0", "sharedItems@containsBlank=0", "sharedItems@containsDate=0", "sharedItems@containsMixedTypes=0", "sharedItems@containsNonDate=1", "sharedItems@containsNumber=0",
        "sharedItems@containsSemiMixedTypes=1", "sharedItems@containsString=1", "pivotTableDefinition@colGrandTotals=1", "pivotTableDefinition@rowGrandTotals=1", "compactData=1",
        "outlineData=0", "multipleFieldFilters=1", "preserveFormatting=1", "dataField@subtotal=sum",
    };

    [Fact]
    public void Pivot_tables_made_by_Excel_survive_xlsb() {
        string[] files = Directory.GetFiles(Corpus, "*.xls?", SearchOption.AllDirectories);
        Assert.NotEmpty(files);
        foreach (string path in files) {
            using ExcelDocument source = ExcelDocument.Load(path);
            // Some of these workbooks hold formulas with unknown functions, which only this policy leaves out.
            using ExcelDocument loaded = Load(source.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            AssertSame(Describe(source.ToBytes(ExcelFileFormat.Xlsx)), loaded, Path.GetFileName(path));
        }
    }

    [Fact]
    public void Settings_of_pivot_tables_survive_xlsb() {
        using ExcelDocument created = CreateReport();
        const string x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        byte[] package = Edit(created.ToBytes(ExcelFileFormat.Xlsx), "/pivotTable", markup => {
            XElement root = markup.Root!;
            XNamespace main = root.Name.Namespace;
            root.Element(main + "dataFields")!.AddAfterSelf(XElement.Parse($"<x xmlns='{main}'><formats count='1'><format action='blank'><pivotArea type='all' dataOnly='0' grandRow='1' collapsedLevelsAreSubtotals='1' axis='axisRow' fieldPosition='1'>"
                + "<references count='2'><reference field='4294967294' count='1' selected='0'><x v='0'/></reference><reference field='0' count='1' defaultSubtotal='1'><x v='1'/></reference></references></pivotArea></format></formats>"
                + "<chartFormats count='1'><chartFormat chart='2' format='3' series='1'><pivotArea type='data' outline='0'/></chartFormat></chartFormats></x>").Elements());
            root.Element(main + "dataFields")!.Elements().First().Add(XElement.Parse($"<extLst xmlns='{main}'><ext uri='{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}' xmlns:x14='{x14}'><x14:dataField pivotShowAs='rankDescending'/></ext></extLst>"));
        });

        string[] expected = Describe(package);
        Assert.Contains(expected, static line => line.EndsWith("dataField pivotShowAs=rankDescending", StringComparison.Ordinal));
        // The same settings with other spellings of a boolean, and the newer ones marked as ignorable.
        package = Edit(package, "/pivotTable", static markup => {
            markup.Root!.SetAttributeValue(XNamespace.Xmlns + "x14", x14);
            markup.Root.SetAttributeValue(XNamespace.Xmlns + "mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            markup.Root.SetAttributeValue(XName.Get("Ignorable", "http://schemas.openxmlformats.org/markup-compatibility/2006"), "x14");
            markup.Root.SetAttributeValue("dataOnRows", "false");
        });
        using ExcelDocument source = ExcelDocument.Load(new MemoryStream(package));
        using ExcelDocument loaded = Load(source.ToBytes(ExcelFileFormat.Xlsb));
        AssertSame(expected, loaded, "Settings");
    }

    [Fact]
    public void Pivot_tables_of_a_loaded_xlsb_can_be_added_changed_and_removed() {
        using ExcelDocument created = CreateReport();
        byte[] original = created.ToBytes(ExcelFileFormat.Xlsb);

        // A change elsewhere leaves the native pivot parts alone.
        using ExcelDocument document = Load(original);
        document["Data"].Cell(9, 1).Value("Note");
        byte[] saved = document.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Equal(PivotParts(original), PivotParts(saved));

        document["Data"].Cell(5, 1).Value("East"); document["Data"].Cell(5, 2).Value("Pears"); document["Data"].Cell(5, 3).Value(9);
        document["Report"].UpdatePivotTableSource("Sales", document["Data"], "A1:C5");
        ExcelSheet second = document.AddSheet("Second");
        second.AddPivotTable(document["Data"], "A1:C4", "B2", new ExcelPivotTableOptions { Name = "Added", RowFields = { "Product" }, DataFields = { new ExcelPivotDataField("Amount") } });
        saved = document.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Equal(6, PivotParts(saved).Length);
        using ExcelDocument changed = Load(saved);
        AssertSame(Describe(document.ToBytes(ExcelFileFormat.Xlsx)), changed, "Changed");
        Assert.Equal(new[] { "Added", "Sales" }, changed.GetPivotTables().Select(static pivot => pivot.Name).OrderBy(static name => name, StringComparer.Ordinal));

        changed.RemoveSheet("Report");
        using ExcelDocument removed = Load(changed.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Equal("Added", Assert.Single(removed.GetPivotTables()).Name);
    }

    [Theory]
    [InlineData("A1", 0, 0)]
    [InlineData("B2", 1, 1)]
    [InlineData("B3", 2, 1)]
    [InlineData("L20", 19, 11)]
    public void The_parts_of_a_report_are_stored_as_positions_on_the_sheet(string cell, int row, int column) {
        using ExcelDocument document = CreateReport();
        // One header row and one with column items, so that the distances are 1, 2 and 1.
        document.AddSheet("Other").AddPivotTable(document["Data"], "A1:C4", cell, new ExcelPivotTableOptions {
            Name = "Second", RowFields = { "Region" }, ColumnFields = { "Product" }, DataFields = { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum) }
        });
        string[] expected = Describe(document.ToBytes(ExcelFileFormat.Xlsx));
        byte[] xlsb = document.ToBytes(ExcelFileFormat.Xlsb);
        byte[] Location(string name) => XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, name))).Single(static record => record.Type == 314).Data;
        int[] Values(string name) => new[] { 0, 8, 16, 20, 24 }.Select(offset => BitConverter.ToInt32(Location(name), offset)).ToArray();
        // The other report starts in A3.
        string second = PackageEntries.Names(xlsb).Single(name => name.Contains("/pivotTables/") && name.EndsWith(".bin", StringComparison.Ordinal) && !Values(name).Take(2).SequenceEqual(new[] { 2, 0 }));
        // The first row and column of the report, then its header row, first data row and first data column.
        Assert.Equal(new[] { row, column, row + 1, row + 2, column + 1 }, Values(second));
        AssertSame(expected, Load(xlsb), "positions");

        // Version 4.1.0 wrote the distances from the corner of the report, and the highest number for a missing number format.
        using var part = new MemoryStream();
        foreach (XlsbRecord record in XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, second)))) {
            if (record.Type == 314) for (int index = 0; index < 3; index++) BitConverter.GetBytes(index == 1 ? 2 : 1).CopyTo(record.Data, 16 + index * 4);
            if (record.Type == 285) BitConverter.GetBytes(uint.MaxValue).CopyTo(record.Data, 4);
            XlsbRecordWriter.Write(part, record.Type, record.Data);
        }
        AssertSame(expected, Load(PackageEntries.Replace(xlsb, second, part.ToArray())), "distances");
    }

    // Excel saved each workbook in both formats, with calculated fields, calculated items or formats that follow the pivot table.
    [Theory]
    [InlineData("pivot-calculated-field")]
    [InlineData("pivot-calculated-item")]
    [InlineData("pivot-conditional-formats")]
    public void Pivot_tables_with_formulas_and_formats_match_Excel(string name) {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "XlsbCorpus", "excel-generated", name);
        byte[] xlsx = File.ReadAllBytes(path + ".xlsx"), xlsb = File.ReadAllBytes(path + ".xlsb");
        string[] expected = Describe(xlsx);
        using (ExcelDocument read = Load(xlsb)) AssertSame(expected, read, name + " read");

        using ExcelDocument source = Load(xlsx);
        byte[] written = source.ToBytes(ExcelFileFormat.Xlsb);

        using (ExcelDocument loaded = Load(written)) AssertSame(expected, loaded, name + " written");
        Assert.Equal(FormulaRecords(xlsb), FormulaRecords(written));

        static string[] FormulaRecords(byte[] package) {
            using var archive = new ZipArchive(new MemoryStream(package));
            return archive.Entries.Where(static entry => entry.FullName.Contains("/pivot") && entry.FullName.EndsWith(".bin", StringComparison.Ordinal))
                .OrderBy(static entry => entry.FullName, StringComparer.Ordinal)
                .SelectMany(entry => XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(package, entry.FullName)))).Where(static record => record.Type is 31 or 5153 or 183 or >= 243 and <= 260 or 382 or >= 558 and <= 561 or 641 or 642).Select(static record => record.Type + " " + BitConverter.ToString(record.Data)).ToArray();
        }
    }

    [Theory]
    [InlineData("Amount/2", "Amount/2")]
    [InlineData("IF('amount'>3,-Amount%,\"none\")", "IF(Amount>3,-Amount%,\"none\")")]
    [InlineData("Amount+PI()", "Amount+PI()")]
    [InlineData("IF(TRUE,'TRUE')", "IF(TRUE,'TRUE')")] // the constant and the field
    [InlineData("Amount*A1", null)] // cells
    [InlineData("SUM(Amount:Amount)", null)]
    [InlineData("Missing+1", null)]
    public void The_formula_of_a_calculated_field_is_kept_or_reported(string formula, string? expected) {
        using ExcelDocument document = CreateReport(new ExcelPivotCalculatedField("TRUE", "Amount"), new ExcelPivotCalculatedField("Half", formula));
        if (expected == null) {
            Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
            return;
        }
        byte[] xlsb = document.ToBytes(ExcelFileFormat.Xlsb);
        using ExcelDocument loaded = Load(xlsb);
        Assert.Contains(Describe(loaded.ToBytes(ExcelFileFormat.Xlsx)), line => line.EndsWith("cacheField databaseField=0 formula=" + expected + " name=Half", StringComparison.Ordinal));
    }

    // Excel doesn't open a workbook with these, in any format.
    [Theory]
    [InlineData("Amount+NOW()", "NOW")]
    [InlineData("IF(Amount>3,\"it's\",_xlfn.sumif (Amount,1))", "SUMIF")]
    [InlineData("DCOUNT(Amount,1,Amount)", "DCOUNT")]
    [InlineData("'NOW()'&\"TODAY()\"&Index", null)]
    public void A_function_that_Excel_refuses_in_pivot_tables_is_refused(string formula, string? function) {
        if (function == null) {
            Assert.Equal(formula, new ExcelPivotCalculatedField("Half", formula).Formula);
            return;
        }
        Assert.Contains(function, Assert.Throws<ArgumentException>(() => new ExcelPivotCalculatedField("Half", formula)).Message);
    }

    [Fact]
    public void A_loaded_formula_that_Excel_refuses_is_reported() {
        using ExcelDocument created = CreateReport(new ExcelPivotCalculatedField("Half", "Amount+PI()"));
        byte[] xlsx = created.ToBytes(ExcelFileFormat.Xlsx);
        string cache = PackageEntries.Names(xlsx).Single(static name => name.Contains("pivotCacheDefinition") && name.EndsWith(".xml", StringComparison.Ordinal));
        string text = Encoding.UTF8.GetString(PackageEntries.ReadBytes(xlsx, cache));
        Assert.Contains("PI()", text);
        using ExcelDocument document = Load(PackageEntries.Replace(xlsx, cache, Encoding.UTF8.GetBytes(text.Replace("PI()", "NOW()"))));

        Assert.Contains("NOW", Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb)).Message);
    }

    [Fact]
    public void A_formula_with_an_item_name_that_two_items_share_is_reported() {
        // The text 1 and the number 1 look the same in a formula.
        byte[] xlsx = Edit(Generated("pivot-calculated-item.xlsx"), "pivotCacheDefinition", static cache => {
            XElement[] items = cache.Descendants().Where(static node => node.Name.LocalName == "s").ToArray();
            items[0].SetAttributeValue("v", "1");
            items[1].ReplaceWith(new XElement(items[1].Name.Namespace + "n", new XAttribute("v", "1")));
            foreach (XAttribute formula in cache.Descendants().Attributes("formula")) formula.Value = formula.Value.Replace("Product[Tea]", "Product['1']").Replace("Product[Coffee]", "Product[Juice]");
        });
        using ExcelDocument document = Load(xlsx);

        Assert.Contains("calculatedItem", Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb)).Message);
    }

    // The worksheet stores such a rule in the Excel 2010 form, which this part of a pivot table can't name.
    [Fact]
    public void A_rule_that_refers_to_another_sheet_stops_following_its_pivot_table() {
        byte[] xlsx = Edit(Generated("pivot-conditional-formats.xlsx"), "worksheets/sheet2", static sheet =>
            sheet.Descendants().Single(static node => node.Name.LocalName == "formula").Value = "Data!$D$2");
        using ExcelDocument document = Load(xlsx);
        Assert.Contains("refers to another sheet", Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb)).Message);

        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        byte[] saved = loaded.ToBytes(ExcelFileFormat.Xlsx);
        Assert.Equal(new[] { "1", "2" }, Elements("pivotTable", "conditionalFormat").Select(static format => (string)format.Attribute("priority")!));
        XElement rule = Assert.Single(Elements("worksheets/sheet2", "cfRule"), static item => (string?)item.Attribute("priority") == "3");
        Assert.Contains("'Data'!$D$2", rule.Value);
        Assert.Null(rule.Parent!.Attribute("pivot"));

        XElement[] Elements(string part, string name) => XDocument.Parse(Encoding.UTF8.GetString(PackageEntries.ReadBytes(saved,
            PackageEntries.Names(saved).Single(entry => entry.Contains(part) && entry.EndsWith(".xml", StringComparison.Ordinal))))).Descendants().Where(node => node.Name.LocalName == name).ToArray();
    }

    private static byte[] Generated(string name) =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "XlsbCorpus", "excel-generated", name));

    [Fact]
    public void A_pivot_table_that_xlsb_cannot_hold_is_reported() {
        using ExcelDocument document = CreateReport(new ExcelPivotCalculatedField("Half", "Amount/A2"));
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Empty(loaded.GetPivotTables());
        Assert.Equal("East", loaded["Data"].Cell(2, 1).GetValue<string>());
    }

    private static void AssertSame(string[] expected, ExcelDocument document, string name) {
        string[] actual = Describe(document.ToBytes(ExcelFileFormat.Xlsx));
        Assert.True(expected.SequenceEqual(actual), name + ": " + string.Join(Environment.NewLine, expected.Except(actual).Select(static line => "- " + line).Concat(actual.Except(expected).Select(static line => "+ " + line))));
    }

    private static ExcelDocument CreateReport(params ExcelPivotCalculatedField[] calculated) {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        data.Cell(1, 1).Value("Region"); data.Cell(1, 2).Value("Product"); data.Cell(1, 3).Value("Amount");
        data.Cell(2, 1).Value("East"); data.Cell(2, 2).Value("Apples"); data.Cell(2, 3).Value(10);
        data.Cell(3, 1).Value("West"); data.Cell(3, 2).Value("Pears"); data.Cell(3, 3).Value(2.5);
        data.Cell(4, 1).Value("West"); data.Cell(4, 2).Value("Apples"); data.Cell(4, 3).Value(4);
        document.AddSheet("Report").AddPivotTable(data, "A1:C4", "A3", new ExcelPivotTableOptions {
            Name = "Sales", RowFields = { "Region" }, ColumnFields = { "Product" }, Layout = ExcelPivotLayout.Tabular, PivotStyleName = "PivotStyleMedium9",
            DataFields = { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum, "Total", numberFormat: "0.00 \"kg\""), new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Maximum, "Share", showDataAs: ExcelPivotShowDataAs.PercentOfTotal) },
            GrandTotalCaption = "All", MissingCaption = "-", ErrorCaption = "?", RowHeaderCaption = "Where", ShowDrill = false, ShowColumnGrandTotals = false,
            CalculatedFields = calculated.ToList(),
        });
        return document;
    }

    private static ExcelDocument Load(byte[] xlsb) => ExcelDocument.Load(new MemoryStream(xlsb));

    private static byte[] Edit(byte[] xlsx, string part, Action<XDocument> edit) {
        using var package = new MemoryStream();
        package.Write(xlsx, 0, xlsx.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.Contains(part) && !item.FullName.EndsWith(".rels", StringComparison.Ordinal));
            XDocument markup;
            using (Stream input = entry.Open()) markup = XDocument.Load(input);
            string name = entry.FullName;
            entry.Delete();
            edit(markup);
            using Stream output = archive.CreateEntry(name).Open();
            markup.Save(output);
        }
        return package.ToArray();
    }

    private static string[] PivotParts(byte[] xlsb) {
        using var package = new ZipArchive(new MemoryStream(xlsb));
        return package.Entries.Where(static entry => entry.FullName.Contains("/pivot") && entry.FullName.EndsWith(".bin", StringComparison.Ordinal)).OrderBy(static entry => entry.FullName, StringComparer.Ordinal).Select(static entry => {
            using var content = new MemoryStream();
            using (Stream part = entry.Open()) part.CopyTo(content);
            return entry.FullName + " " + Convert.ToBase64String(content.ToArray());
        }).ToArray();
    }

    /// <summary>Every element of the pivot parts, one line each, in an order that part names don't change, without revision ids and defaults.</summary>
    private static string[] Describe(byte[] xlsx) {
        using var package = new ZipArchive(new MemoryStream(xlsx));
        return package.Entries.Where(static entry => entry.FullName.Contains("/pivot") && !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)).Select(entry => {
            using Stream part = entry.Open();
            return XDocument.Load(part).Descendants().Select(node => string.Join("/", node.AncestorsAndSelf().Reverse().Select(static item => item.Name.LocalName)) + " "
                + string.Join(" ", node.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration && !attribute.Name.NamespaceName.Contains("/revision") && !attribute.Name.NamespaceName.Contains("markup-compatibility"))
                    .Where(attribute => !Defaults.Contains(attribute.Name.LocalName + "=" + attribute.Value) && !Defaults.Contains(node.Name.LocalName + "@" + attribute.Name.LocalName + "=" + attribute.Value))
                    .OrderBy(static attribute => attribute.Name.LocalName, StringComparer.Ordinal).Select(static attribute => attribute.Name.LocalName + "=" + Normalize(attribute.Value)))).ToArray();
        }).OrderBy(static lines => string.Join("\n", lines), StringComparer.Ordinal).SelectMany(static lines => lines).ToArray();
    }

    // Excel writes some numbers with more digits than they need.
    private static string Normalize(string value) => value.Contains('.') && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
        ? number.ToString("R", CultureInfo.InvariantCulture) : value;
}
