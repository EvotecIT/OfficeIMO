using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// A loaded workbook lists and reads its tables without opening the Open XML SDK package, and describes them as
    /// the SDK model does.
    /// </summary>
    public class ExcelWithoutSdkTables {
        [Fact]
        public void TableListingsDoNotOpenTheSdkAndMatchTheModel() {
            byte[] source = CreateWorkbook();
            List<string> expected;
            using (var document = ExcelDocument.Load(new MemoryStream(source))) {
                Assert.NotNull(document.OpenXmlDocument);
                expected = Describe(document);
            }
            using (var document = ExcelDocument.Load(new MemoryStream(source))) {
                Assert.Equal(expected, Describe(document));
                Assert.Empty(document.OpenXmlSdkFallbacks);
            }
        }

        [Fact]
        public void TableRowsAndRangesAreReadWithoutTheSdk() {
            byte[] source = CreateWorkbook();
            using var document = ExcelDocument.Load(new MemoryStream(source));
            ExcelSheet sheet = document.Sheets[1];

            Assert.Equal("B2:D5", sheet.GetTableRange("Orders"));
            Assert.Null(sheet.GetTableRange("Missing"));
            Assert.Equal("B2:D5", sheet.Table("Orders").Range);
            List<Order> rows = sheet.Table("Orders").RowsAs<Order>().ToList();

            Assert.Equal(new[] { "Ann", "Bob" }, rows.Select(row => row.Customer));
            Assert.Equal(new[] { 10d, 20d }, rows.Select(row => row.Amount));
            Assert.Empty(document.OpenXmlSdkFallbacks);
        }

        [Fact]
        public void AWorksheetWithoutASheetEntryListsItsTablesAsTheModelDoes() {
            // The workbook still relates the Data worksheet, but no sheet entry names it.
            byte[] source = Rewrite(CreateWorkbook(), "xl/workbook.xml", xml => Regex.Replace(xml, "<(\\w+:)?sheet [^>]*name=\"Data\"[^>]*/>", string.Empty));
            List<string> listed = AssertListingsMatchTheModel(source);
            Assert.Contains(listed, line => line.StartsWith("workbook Orders|Orders|B2:D5||-1|", StringComparison.Ordinal));
        }

        [Fact]
        public void RowCountsWithSurroundingWhitespaceReadAsTheModelReadsThem() {
            byte[] source = RewriteTables(CreateWorkbook(), xml => xml.Replace("totalsRowCount=\"1\"", "totalsRowCount=\" 1 \""));
            AssertListingsMatchTheModel(source);
            using var document = ExcelDocument.Load(new MemoryStream(source));
            Assert.Equal(new[] { "Ann", "Bob" }, document.Sheets[1].Table("Orders").RowsAs<Order>().Select(row => row.Customer));
        }

        [Fact]
        public void TableElementsInsideExtensionsAreIgnoredAsTheModelIgnoresThem() {
            // Extensions repeat table element names, in the table's own namespace; only the table's children describe it.
            int extended = 0;
            byte[] source = RewriteTables(CreateWorkbook(), xml => Regex.Replace(xml, "</(\\w+:)?table>\\s*$", match => {
                extended++;
                string p = match.Groups[1].Value;
                return "<" + p + "extLst><" + p + "ext uri=\"{00000000-0000-0000-0000-000000000001}\">"
                    + "<" + p + "autoFilter ref=\"A1:B1\"/><" + p + "tableStyleInfo name=\"Ghost\" showFirstColumn=\"1\" showLastColumn=\"1\"/>"
                    + "<" + p + "tableColumns count=\"1\"><" + p + "tableColumn id=\"9\" name=\"Ghost\"/></" + p + "tableColumns>"
                    + "</" + p + "ext></" + p + "extLst>" + match.Value;
            }));
            Assert.Equal(2, extended);
            source = Rewrite(source, "xl/worksheets/sheet2.xml", xml => Regex.Replace(xml, "</(\\w+:)?worksheet>\\s*$", match => {
                string p = match.Groups[1].Value;
                string ghost = "<" + p + "autoFilter ref=\"A1:B1\"/>";
                return "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
                    + "xmlns:unknown=\"urn:unavailable-excel-feature\"><mc:Choice Requires=\"unknown\">"
                    + ghost + "</mc:Choice><mc:Fallback/></mc:AlternateContent>"
                    + "<" + p + "extLst><" + p + "ext uri=\"{00000000-0000-0000-0000-000000000002}\">"
                    + ghost + "</" + p + "ext></" + p + "extLst>" + match.Value;
            }));
            List<string> listed = AssertListingsMatchTheModel(source);
            Assert.DoesNotContain(listed, line => line.Contains("Ghost"));
            using var document = ExcelDocument.Load(new MemoryStream(source));
            ExcelSheet sheet = document.Sheets[1];
            ExcelAutoFilterInfo filter = Assert.Single(sheet.GetAutoFilters());
            Assert.Equal("Orders", filter.TableName);
            Assert.Equal("B2:D4", filter.Range);
            Assert.Empty(filter.Columns);
            Assert.Equal(new[] { "Ann", "Bob" }, sheet.Table("Orders").RowsAs<Order>().Select(row => row.Customer));
            Assert.Empty(document.OpenXmlSdkFallbacks);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void ResizingATableUpdatesItsCompatibilitySortConditions(bool removeSortedColumn, bool preserveSortMetadata) {
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
            XNamespace vendor = "urn:officeimo:sort-metadata";
            using var seed = ExcelDocument.Create();
            ExcelSheet sheet = seed.AddSheet("Data");
            sheet.SetValues(new (int Row, int Column, object Value)[] {
                (1, 1, "Name"), (1, 2, "Amount"), (2, 1, "A"), (2, 2, 6), (3, 1, "B"), (3, 2, 9)
            });
            sheet.AddTable("A1:B3", name: "Orders");
            byte[] source = RewriteTables(seed.ToBytes(), xml => {
                XElement table = XElement.Parse(xml);
                string sortedColumn = removeSortedColumn ? "B2:B3" : "A2:A3";
                var alternate = new XElement(compatibility + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "mc", compatibility.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "x14", excel2010.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "unknown", "urn:unsupported-sort-condition"),
                    new XElement(compatibility + "Choice", new XAttribute("Requires", "x14"),
                        new XElement(excel2010 + "sortCondition", new XAttribute("ref", sortedColumn))),
                    new XElement(compatibility + "Fallback",
                        new XElement(spreadsheet + "sortCondition", new XAttribute("ref", sortedColumn))));
                if (!removeSortedColumn) {
                    alternate.AddFirst(new XElement(compatibility + "Choice", new XAttribute("Requires", "x14 unknown"),
                        new XElement(excel2010 + "sortCondition", new XAttribute("ref", "B2:B3"))));
                }
                var sorting = new XElement(spreadsheet + "sortState", new XAttribute("ref", "A2:B3"), alternate);
                if (preserveSortMetadata) {
                    sorting.Add(new XElement(compatibility + "AlternateContent",
                        new XAttribute(XNamespace.Xmlns + "vendor", vendor.NamespaceName),
                        new XAttribute(XNamespace.Xmlns + "x14", excel2010.NamespaceName),
                        new XAttribute(compatibility + "Ignorable", "vendor"),
                        new XAttribute(vendor + "marker", "keep"),
                        new XElement(compatibility + "Choice", new XAttribute("Requires", "x14")),
                        new XElement(compatibility + "Fallback")));
                }
                table.Element(spreadsheet + "tableColumns")!.AddBeforeSelf(sorting);
                return table.ToString(SaveOptions.DisableFormatting);
            });
            using var workbook = ExcelDocument.Load(new MemoryStream(source));
            workbook.Sheets[0].ResizeTable("Orders", removeSortedColumn ? "A1:A3" : "A1:B5");

            using var archive = new ZipArchive(new MemoryStream(workbook.ToBytes()), ZipArchiveMode.Read);
            ZipArchiveEntry tableEntry = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal));
            using Stream tableStream = tableEntry.Open();
            XElement tableRoot = XElement.Load(tableStream);
            if (removeSortedColumn) {
                if (preserveSortMetadata) {
                    XElement nonemptyState = Assert.Single(tableRoot.Elements(spreadsheet + "sortState"));
                    XElement unrelated = Assert.Single(nonemptyState.Elements(compatibility + "AlternateContent"));
                    Assert.Equal("keep", (string?)unrelated.Attribute(vendor + "marker"));
                    Assert.DoesNotContain(nonemptyState.Descendants(), node => node.Name.LocalName == "sortCondition");
                } else {
                    Assert.Empty(tableRoot.Elements(spreadsheet + "sortState"));
                }
                return;
            }
            XElement sortState = Assert.Single(tableRoot.Elements(spreadsheet + "sortState"));
            Assert.Equal("A2:B5", (string?)sortState.Attribute("ref"));
            XElement alternate = Assert.Single(sortState.Elements(compatibility + "AlternateContent"));
            XElement[] choices = alternate.Elements(compatibility + "Choice").ToArray();
            Assert.Equal(2, choices.Length);
            Assert.Equal("B2:B3", (string?)choices[0].Element(excel2010 + "sortCondition")?.Attribute("ref"));
            Assert.Equal("A2:A5", (string?)choices[1].Element(excel2010 + "sortCondition")?.Attribute("ref"));
            Assert.Equal("A2:A5", (string?)alternate.Element(compatibility + "Fallback")?.Element(spreadsheet + "sortCondition")?.Attribute("ref"));
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void UpdatingATableFilterPreservesItsSortState(bool compatibleSort, bool resize) {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            using var seed = ExcelDocument.Create();
            ExcelSheet sheet = seed.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Amount");
            sheet.Cell(2, 1).SetValue(5);
            sheet.Cell(3, 1).SetValue(7);
            sheet.AddTable("A1:A3", name: "Orders");
            byte[] source = RewriteTables(seed.ToBytes(), xml => {
                XElement table = XElement.Parse(xml);
                var sort = new XElement(ns + "sortState", new XAttribute("ref", "A2:A3"),
                    new XElement(ns + "sortCondition", new XAttribute("ref", "A2:A3")));
                table.Element(ns + "autoFilter")!.Add(compatibleSort
                    ? new XElement(mc + "AlternateContent",
                        new XAttribute(XNamespace.Xmlns + "unknown", "urn:unsupported-autofilter-sort"),
                        new XElement(mc + "Choice", new XAttribute("Requires", "unknown"), new XElement(sort)),
                        new XElement(mc + "Fallback", sort))
                    : sort, new XElement(ns + "extLst", new XElement(ns + "ext", new XAttribute("uri", "urn:test:sort"), new XElement(sort))));
                return table.ToString(SaveOptions.DisableFormatting);
            });

            using var workbook = ExcelDocument.Load(new MemoryStream(source));
            ExcelSheet edited = workbook.Sheets[0];
            edited.ApplyAutoFilterValueCriteria("A1:A3", 0, new[] { "5" });
            if (resize) edited.ResizeTable("Orders", "A1:A2");

            using var archive = new ZipArchive(new MemoryStream(workbook.ToBytes()), ZipArchiveMode.Read);
            ZipArchiveEntry tableEntry = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal));
            using Stream stream = tableEntry.Open();
            XElement filter = XElement.Load(stream).Element(ns + "autoFilter")!;
            Assert.Equal(new[] { "filterColumn", compatibleSort ? "AlternateContent" : "sortState", "extLst" }, filter.Elements().Select(child => child.Name.LocalName));
            XElement sortState = compatibleSort
                ? filter.Element(mc + "AlternateContent")!.Element(mc + "Fallback")!.Element(ns + "sortState")!
                : filter.Element(ns + "sortState")!;
            string expected = resize ? "A2:A2" : "A2:A3";
            Assert.Equal(expected, (string?)sortState.Attribute("ref"));
            Assert.Equal(expected, (string?)sortState.Element(ns + "sortCondition")!.Attribute("ref"));
            Assert.Equal("A2:A3", (string?)filter.Element(ns + "extLst")!.Descendants(ns + "sortState").Single().Attribute("ref"));
            if (compatibleSort) {
                XElement choice = filter.Element(mc + "AlternateContent")!.Element(mc + "Choice")!;
                Assert.Equal("A2:A3", (string?)choice.Element(ns + "sortState")!.Attribute("ref"));
            }
        }

        [Theory]
        [InlineData(true, "A3:B5", "A3:A5", "B3:B5")]
        [InlineData(false, "A2:B3", "A2:A3", "B2:B3")]
        public void RowShiftsUpdateBothCompatibilityBranchesOfATableSort(
            bool insert, string expectedSort, string expectedChoice, string expectedFallback) {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
            using var seed = ExcelDocument.Create();
            ExcelSheet sheet = seed.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Name");
            sheet.Cell(1, 2).SetValue("Amount");
            sheet.Cell(4, 1).SetValue("A");
            sheet.Cell(4, 2).SetValue(5);
            sheet.AddTable("A1:B4", name: "Orders");
            byte[] source = RewriteTables(seed.ToBytes(), xml => {
                XElement table = XElement.Parse(xml);
                table.Element(ns + "autoFilter")!.Add(new XElement(mc + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "x14", x14.NamespaceName),
                    new XElement(mc + "Choice", new XAttribute("Requires", "x14"),
                        new XElement(ns + "sortState", new XAttribute("ref", "A2:B4"),
                            new XElement(x14 + "sortCondition", new XAttribute("ref", "A2:A4")))),
                    new XElement(mc + "Fallback",
                        new XElement(ns + "sortState", new XAttribute("ref", "A2:B4"),
                            new XElement(ns + "sortCondition", new XAttribute("ref", "B2:B4"))))));
                return table.ToString(SaveOptions.DisableFormatting);
            });

            using var workbook = ExcelDocument.Load(new MemoryStream(source));
            ExcelSheet edited = Assert.Single(workbook.Sheets);
            if (insert) {
                edited.InsertRows(2);
            } else {
                edited.DeleteRows(3);
            }

            using var archive = new ZipArchive(new MemoryStream(workbook.ToBytes()), ZipArchiveMode.Read);
            ZipArchiveEntry tableEntry = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal));
            using Stream stream = tableEntry.Open();
            XElement filter = XElement.Load(stream).Element(ns + "autoFilter")!;
            XElement alternate = Assert.Single(filter.Elements(mc + "AlternateContent"));
            XElement choice = Assert.Single(alternate.Elements(mc + "Choice"));
            XElement fallback = Assert.Single(alternate.Elements(mc + "Fallback"));
            XElement choiceSort = Assert.Single(choice.Elements(ns + "sortState"));
            XElement fallbackSort = Assert.Single(fallback.Elements(ns + "sortState"));
            Assert.Equal(expectedSort, (string?)choiceSort.Attribute("ref"));
            Assert.Equal(expectedSort, (string?)fallbackSort.Attribute("ref"));
            Assert.Equal(expectedChoice, (string?)Assert.Single(choiceSort.Elements(x14 + "sortCondition")).Attribute("ref"));
            Assert.Equal(expectedFallback, (string?)Assert.Single(fallbackSort.Elements(ns + "sortCondition")).Attribute("ref"));
        }

        [Fact]
        public void RenamingATableColumnRewritesTheCompatibilityFallbackFormula() {
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            using var seed = ExcelDocument.Create();
            ExcelSheet sheet = seed.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Amount");
            sheet.Cell(2, 1).SetValue(5);
            sheet.AddTable("A1:A2", name: "Orders");
            byte[] source = RewriteTables(seed.ToBytes(), xml => {
                XElement table = XElement.Parse(xml);
                XElement column = Assert.Single(table.Descendants(spreadsheet + "tableColumn"));
                column.Add(new XElement(compatibility + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "mc", compatibility.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "unknown", "urn:unsupported-table-formula"),
                    new XElement(compatibility + "Choice", new XAttribute("Requires", "unknown"),
                        new XElement(spreadsheet + "calculatedColumnFormula", "Orders[Amount]")),
                    new XElement(compatibility + "Fallback", new XElement(compatibility + "AlternateContent",
                        new XElement(compatibility + "Choice", new XAttribute("Requires", "unknown"),
                            new XElement(spreadsheet + "calculatedColumnFormula", "Orders[Amount]")),
                        new XElement(compatibility + "Fallback",
                            new XElement(spreadsheet + "calculatedColumnFormula", "Orders[Amount]"))))));
                return table.ToString(SaveOptions.DisableFormatting);
            });

            using var workbook = ExcelDocument.Load(new MemoryStream(source));
            workbook.Sheets[0].SetTableSchema("Orders", new[] { "Net" });

            using var archive = new ZipArchive(new MemoryStream(workbook.ToBytes()), ZipArchiveMode.Read);
            ZipArchiveEntry tableEntry = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal));
            using Stream stream = tableEntry.Open();
            XElement savedColumn = Assert.Single(XElement.Load(stream).Descendants(spreadsheet + "tableColumn"));
            XElement compatibilityFormula = Assert.Single(savedColumn.Elements(compatibility + "AlternateContent"));
            XElement nested = Assert.Single(compatibilityFormula.Element(compatibility + "Fallback")!.Elements(compatibility + "AlternateContent"));
            Assert.Equal("Orders[Net]", (string?)nested.Element(compatibility + "Fallback")?.Element(spreadsheet + "calculatedColumnFormula"));
            Assert.Equal("Orders[Amount]", (string?)nested.Element(compatibility + "Choice")?.Element(spreadsheet + "calculatedColumnFormula"));
            Assert.Equal("Orders[Amount]", (string?)compatibilityFormula.Element(compatibility + "Choice")?.Element(spreadsheet + "calculatedColumnFormula"));
        }

        [Fact]
        public void ATablePartInAnUnsupportedChoiceDoesNotOwnTheHeaderCells() {
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            byte[] source = Rewrite(CreateWorkbook(), "xl/worksheets/sheet2.xml", xml => {
                XElement worksheet = XElement.Parse(xml);
                XElement parts = worksheet.Element(spreadsheet + "tableParts")!;
                XElement[] entries = parts.Elements(spreadsheet + "tablePart").ToArray();
                Assert.Equal(2, entries.Length);

                XElement hiddenPart = entries[1];
                hiddenPart.Remove();
                parts.SetAttributeValue("count", 1);
                parts.Add(new XElement(compatibility + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "mc", compatibility.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "unknown", "urn:unsupported-related-table"),
                    new XElement(compatibility + "Choice", new XAttribute("Requires", "unknown"), hiddenPart),
                    new XElement(compatibility + "Fallback")));
                return worksheet.ToString(SaveOptions.DisableFormatting);
            });

            using var document = ExcelDocument.Load(new MemoryStream(source));
            Assert.NotNull(document.OpenXmlDocument);
            ExcelSheet sheet = document.Sheets[1];
            sheet.Cell("A8").SetFormula("1+1");
            Assert.Equal("1+1", sheet.Cell("A8").GetValue().Formula);
        }

        [Theory]
        [InlineData("+1")]
        [InlineData("bogus")]
        public void AnInvalidRowCountFailsAsItDoesThroughTheModel(string count) {
            byte[] source = RewriteTables(CreateWorkbook(), xml => xml.Replace("totalsRowCount=\"1\"", "totalsRowCount=\"" + count + "\""));
            foreach (bool openSdkFirst in new[] { true, false }) {
                using var document = ExcelDocument.Load(new MemoryStream(source));
                if (openSdkFirst) Assert.NotNull(document.OpenXmlDocument);
                Assert.Throws<FormatException>(() => document.GetTables());
                Assert.Throws<FormatException>(() => document.Sheets[1].Table("Orders").RowsAs<Order>().ToList());
            }
        }

        [Fact]
        public void ADamagedTableOnOneWorksheetDoesNotHideTablesOnAnother() {
            byte[] source = CreateWorkbook(sumSheet: true);
            // Damage the table part of the Other sheet; the formula on the Data sheet reads only its own table.
            source = RewriteTables(source, xml => xml.Contains("name=\"Others\"") ? xml.Substring(0, xml.Length / 2) : xml);
            using var document = ExcelDocument.Load(new MemoryStream(source));
            document.Calculate();
            Assert.True(document.Sheets[1].TryGetCachedFormulaValue(12, 1, out string? total));
            Assert.Equal("30", total);
        }

        private static List<string> AssertListingsMatchTheModel(byte[] source) {
            List<string> expected;
            using (var document = ExcelDocument.Load(new MemoryStream(source))) {
                Assert.NotNull(document.OpenXmlDocument);
                expected = Describe(document);
            }
            using (var document = ExcelDocument.Load(new MemoryStream(source))) {
                Assert.Equal(expected, Describe(document));
            }
            return expected;
        }

        private static byte[] RewriteTables(byte[] package, Func<string, string> rewrite) {
            foreach (string name in EntryNames(package).Where(name => name.StartsWith("xl/tables/", StringComparison.Ordinal))) {
                package = Rewrite(package, name, rewrite);
            }
            return package;
        }

        private static List<string> EntryNames(byte[] package) {
            using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
            return archive.Entries.Select(entry => entry.FullName).ToList();
        }

        private static byte[] Rewrite(byte[] package, string entryName, Func<string, string> rewrite) {
            using var stream = new MemoryStream();
            stream.Write(package, 0, package.Length);
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.GetEntry(entryName)!;
                string text;
                using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) text = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry(entryName).Open(), new UTF8Encoding(false));
                writer.Write(rewrite(text));
            }
            return stream.ToArray();
        }

        public sealed class Order {
            public string Customer { get; set; } = string.Empty;
            public double Amount { get; set; }
            public bool Paid { get; set; }
        }

        private static List<string> Describe(ExcelDocument document) {
            var lines = new List<string>();
            foreach (ExcelTableInfo table in document.GetTables()) lines.Add("workbook " + Describe(table));
            foreach (ExcelSheet sheet in document.Sheets) {
                foreach (ExcelTableInfo table in sheet.GetTables()) lines.Add(sheet.Name + " " + Describe(table));
            }
            return lines;
        }

        private static string Describe(ExcelTableInfo table) =>
            string.Join("|", table.Name, table.DisplayName, table.Range, table.SheetName, table.SheetIndex, table.StyleName,
                table.HasHeaderRow, table.TotalsRowShown, table.HasAutoFilter, table.ShowFirstColumn, table.ShowLastColumn,
                table.ShowRowStripes, table.ShowColumnStripes,
                string.Join(",", table.Columns.Select(column => column.Index + ":" + column.Name + ":" + column.TotalsRowFunction)));

        // A sheet without tables, then two tables with different styles, filters and a totals row.
        private static byte[] CreateWorkbook(bool sumSheet = false) {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(stream)) {
                document.AddSheet("Empty").Cell(1, 1).SetValue("nothing here");
                ExcelSheet data = document.AddSheet("Data");
                data.Cell(2, 2).SetValue("Customer");
                data.Cell(2, 3).SetValue("Amount");
                data.Cell(2, 4).SetValue("Paid");
                data.Cell(3, 2).SetValue("Ann");
                data.Cell(3, 3).SetValue(10d);
                data.Cell(3, 4).SetValue(true);
                data.Cell(4, 2).SetValue("Bob");
                data.Cell(4, 3).SetValue(20d);
                data.Cell(4, 4).SetValue(false);
                data.AddTable("B2:D4", hasHeader: true, name: "Orders", style: ExcelTableStyle.TableStyleLight9)
                    .SetTotals(new Dictionary<string, ExcelTableTotalsFunction> { ["Amount"] = ExcelTableTotalsFunction.Sum });
                data.Cell(8, 1).SetValue("Code");
                data.Cell(8, 2).SetValue("Label");
                data.Cell(9, 1).SetValue(1);
                data.Cell(9, 2).SetValue("one");
                data.AddTable("A8:B9", hasHeader: true, name: "Codes", style: ExcelTableStyle.TableStyleDark2, includeAutoFilter: false)
                    .SetStyle(ExcelTableStyle.TableStyleDark2, showFirstColumn: true, showColumnStripes: true);
                if (sumSheet) {
                    data.Cell(12, 1).SetFormula("SUM(Orders[Amount])");
                    ExcelSheet other = document.AddSheet("Other");
                    other.Cell(1, 1).SetValue("Key");
                    other.Cell(2, 1).SetValue("k");
                    other.AddTable("A1:A2", hasHeader: true, name: "Others", style: ExcelTableStyle.TableStyleLight1);
                }
                document.Save();
            }
            return stream.ToArray();
        }
    }
}
