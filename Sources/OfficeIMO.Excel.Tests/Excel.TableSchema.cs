using OfficeIMO.Excel;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_TableSchema_RenamesResizesAndRewritesStructuredReferences() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Amount");
            sheet.Cell(2, 1).SetValue("EU");
            sheet.Cell(2, 2).SetValue(10);
            sheet.AddTable("A1:B2", true, "Sales", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("SUM(Sales[Amount])");

            ExcelTable renamed = sheet.Table("Sales").Rename("Ledger");
            renamed.SetSchema(new[] { "Region", "Net" }, "A1:B3");

            ExcelTableInfo table = Assert.Single(document.GetTables());
            Assert.Equal("Ledger", table.Name);
            Assert.Equal("A1:B3", table.Range);
            Assert.Equal(new[] { "Region", "Net" }, table.Columns.Select(column => column.Name));
            Assert.Equal("SUM(Ledger[Net])", sheet.GetFormulaCells().Single().Formula);
        }

        [Fact]
        public void Test_TableSchema_RenamesReferencesInBothSavedCompatibilityBranches() {
            using var package = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell("A1").SetValue("Amount");
                sheet.Cell("A2").SetValue(10);
                sheet.AddTable("A1:A2", true, "Sales", ExcelTableStyle.TableStyleMedium2);
                document.Save(package);
            }

            const string partName = "xl/worksheets/sheet1.xml";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = zip.GetEntry(partName)!;
                XElement worksheet;
                using (Stream input = entry.Open()) worksheet = XElement.Load(input);
                XNamespace main = worksheet.Name.Namespace;
                XElement Rule(string formula) => new XElement(main + "conditionalFormatting", new XAttribute("sqref", "B1"),
                    new XElement(main + "cfRule", new XAttribute("type", "expression"), new XAttribute("priority", 1),
                        new XElement(main + "formula", formula)));
                worksheet.Element(main + "tableParts")!.AddBeforeSelf(new XElement(mc + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"),
                    new XElement(mc + "Choice", new XAttribute("Requires", "x14"), Rule("SUM(Sales[Amount])>0")),
                    new XElement(mc + "Fallback", Rule("SUM(Sales[Amount])<0"))));
                worksheet.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{D08CBAC2-78E7-4894-A650-12513B7D3458}"),
                    new XElement(main + "formula", "SUM(Sales[Amount])"))));
                entry.Delete();
                using Stream output = zip.CreateEntry(partName).Open();
                worksheet.Save(output, SaveOptions.DisableFormatting);
            }

            package.Position = 0;
            using var renamed = new MemoryStream();
            using (var document = ExcelDocument.Load(package)) {
                document.Sheets[0].Table("Sales").Rename("Ledger");
                document.Save(renamed);
            }

            renamed.Position = 0;
            using var savedPackage = new ZipArchive(renamed, ZipArchiveMode.Read);
            using Stream part = savedPackage.GetEntry(partName)!.Open();
            XElement saved = XElement.Load(part);
            XNamespace schema = saved.Name.Namespace;
            XElement branches = Assert.Single(saved.Elements(mc + "AlternateContent"));
            Assert.Equal("SUM(Ledger[Amount])>0", Assert.Single(branches.Element(mc + "Choice")!.Descendants(schema + "formula")).Value);
            Assert.Equal("SUM(Ledger[Amount])<0", Assert.Single(branches.Element(mc + "Fallback")!.Descendants(schema + "formula")).Value);
            Assert.Equal("SUM(Sales[Amount])", Assert.Single(saved.Element(schema + "extLst")!.Descendants(schema + "formula")).Value);
        }

        [Fact]
        public void Test_TableSchema_RejectsDuplicateColumnNamesWithoutMutation() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddTable("A1:B2", true, "DataTable", ExcelTableStyle.TableStyleMedium2);

            Assert.Throws<ArgumentException>(() =>
                sheet.SetTableSchema("DataTable", new[] { "Same", "same" }));
            Assert.Equal(new[] { "A", "B" }, Assert.Single(document.GetTables()).Columns.Select(column => column.Name));
        }

        [Fact]
        public void Test_TableSchema_SwapsColumnNamesWithoutCascadingStructuredReferences() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddTable("A1:B2", true, "DataTable", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("DataTable[A]+DataTable[B]");

            sheet.SetTableSchema("DataTable", new[] { "B", "A" });

            Assert.Equal("DataTable[B]+DataTable[A]", sheet.GetFormulaCells().Single().Formula);
        }

        [Fact]
        public void Test_TableSchema_RejectsResizeOverlappingAnotherTable() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(1, 3).SetValue("B");
            sheet.Cell(2, 3).SetValue(2);
            sheet.AddTable("A1:A2", true, "First", ExcelTableStyle.TableStyleMedium2);
            sheet.AddTable("C1:C2", true, "Second", ExcelTableStyle.TableStyleMedium2);

            Assert.Throws<InvalidOperationException>(() => sheet.SetTableSchema("First", new[] { "A", "New", "B" }, "A1:C2"));
            Assert.Equal("A1:A2", document.GetTables().Single(table => table.Name == "First").Range);
        }

        [Fact]
        public void Test_TableSchema_ShrinkInvalidatesRemovedStructuredColumn() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddTable("A1:B2", true, "Sales", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("SUM(Sales[B])");

            sheet.ResizeTable("Sales", "A1:A2");

            Assert.Equal("SUM(#REF!)", Assert.Single(sheet.GetFormulaCells()).Formula);
        }

        [Fact]
        public void Test_TableSchema_RenamesRowContextStructuredReference() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Amount");
            sheet.Cell(2, 1).SetValue(1);
            sheet.AddTable("A1:A2", true, "Sales", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("Sales[@Amount]*2");

            sheet.SetTableSchema("Sales", new[] { "Net" });

            Assert.Equal("Sales[@Net]*2", Assert.Single(sheet.GetFormulaCells()).Formula);
        }

        [Fact]
        public void Test_TableSchema_ExpansionGeneratesUnusedColumnName() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Column2");
            sheet.Cell(2, 1).SetValue(1);
            sheet.AddTable("A1:A2", true, "Sales", ExcelTableStyle.TableStyleMedium2);

            sheet.ResizeTable("Sales", "A1:B2");

            Assert.Equal(new[] { "Column2", "Column3" }, Assert.Single(document.GetTables()).Columns.Select(column => column.Name));
        }

        [Fact]
        public void Test_TableSchema_RewritesAndInvalidatesEscapedBracketColumnNames() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Keep");
            sheet.Cell(1, 2).SetValue("Cost [ old");
            sheet.Cell(2, 1).SetValue(1);
            sheet.Cell(2, 2).SetValue(2);
            sheet.AddTable("A1:B2", true, "Table1", ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(4, 1).SetFormula("SUM(Table1[Cost '[ old])");

            ExcelFormulaStructuredReferenceSyntax parsed = Assert.Single(
                ExcelFormulaSyntaxTree.Parse("Table1[Cost '[ old]").Nodes
                    .OfType<ExcelFormulaStructuredReferenceSyntax>());
            Assert.Equal("[Cost '[ old]", parsed.Selector);

            sheet.SetTableSchema("Table1", new[] { "Keep", "Cost ] new" });
            Assert.Equal("SUM(Table1[Cost '] new])", Assert.Single(sheet.GetFormulaCells()).Formula);

            sheet.ResizeTable("Table1", "A1:A2");
            Assert.Equal("SUM(#REF!)", Assert.Single(sheet.GetFormulaCells()).Formula);
        }
    }
}
