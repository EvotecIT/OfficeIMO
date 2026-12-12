using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void DynamicArrays_AuthoredMetadataOpensAndSpillsInDesktopExcel() {
            string path = Path.Combine(_directoryWithFiles, "AuthoredDynamicArray.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
                var inspected = Assert.Single(sheet.InspectFormulas().Formulas);
                Assert.True(inspected.Array?.IsDynamic);
                Assert.Equal("G1:G1", inspected.Array.Range);
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            AssertWorkbookOpensViaExcelComWhenAvailable(path,
                "Authored dynamic-array metadata must open and spill in desktop Excel.",
                new Dictionary<string, string> { ["G1"] = "1", ["H1"] = "2", ["G2"] = "3", ["H2"] = "4" });
        }

        [Fact]
        public void DynamicArrays_RecalculateResizesAndRefreshesDependentCells() {
            string path = Path.Combine(_directoryWithFiles, "ResizedDynamicArray.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(2);
                sheet.Cell(1, 2).Value(2);
                sheet.Cell(1, 5).Formula("G2+H2");
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,B1)");
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCellText(1, 7, out var anchor));
                Assert.Equal("1", anchor);
                Assert.True(sheet.TryGetCellText(2, 8, out var child));
                Assert.Equal("4", child);
                Assert.True(sheet.TryGetCachedFormulaValue(1, 5, out var dependent));
                Assert.Equal("7", dependent);
                Assert.Equal("G1:H2", Assert.Single(sheet.InspectFormulas().Formulas, f => f.Array?.IsDynamic == true).Array!.Range);
                Assert.Throws<InvalidOperationException>(() => sheet.Cell(2, 8).Value(99));
                Assert.Throws<InvalidOperationException>(() => sheet.Cell(2, 8).Error("#N/A"));
                Assert.Throws<InvalidOperationException>(() => sheet.Cell(2, 8).Formula("1+1"));
                Assert.Throws<InvalidOperationException>(() => sheet.SetValues(new[] { (Row: 2, Column: 8, Value: (object)99) }));
                Assert.Throws<InvalidOperationException>(() => sheet.Range("H2:H2").Clear(ExcelClearOptions.Values));

                sheet.Cell(1, 1).Value(4);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCellText(4, 8, out var grown));
                Assert.Equal("8", grown);
                Assert.Equal("G1:H4", Assert.Single(sheet.InspectFormulas().Formulas, f => f.Array?.IsDynamic == true).Array!.Range);

                sheet.Cell(1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.False(sheet.TryGetCellText(4, 8, out _));
                Assert.False(sheet.TryGetCellText(2, 8, out _));
                Assert.Equal("G1:H1", Assert.Single(sheet.InspectFormulas().Formulas, f => f.Array?.IsDynamic == true).Array!.Range);
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            using (var reopened = ExcelDocument.Load(path)) {
                var sheet = reopened["Data"];
                Assert.True(sheet.TryGetCellText(1, 8, out var child));
                Assert.Equal("2", child);
                Assert.False(sheet.TryGetCellText(2, 8, out _));
            }
        }

        [Fact]
        public void DynamicArrays_BlockedSpillRecoversWhenBlockerClears() {
            string path = Path.Combine(_directoryWithFiles, "BlockedDynamicArray.xlsx");
            using var document = ExcelDocument.Create(path);
            var sheet = document.AddSheet("Data");
            sheet.Cell(2, 8).Value("blocker");
            sheet.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
            sheet.Cell(1, 9).Formula("G1");
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
            Assert.Equal("#SPILL!", error);
            Assert.True(sheet.TryGetCellText(2, 8, out var blocker));
            Assert.Equal("blocker", blocker);
            Assert.False(sheet.TryGetCellText(1, 8, out _));
            Assert.True(sheet.TryGetCachedFormulaValue(1, 9, out var propagated));
            Assert.Equal("#SPILL!", propagated);
            sheet.Range("H2:H2").Clear(ExcelClearOptions.Values);
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCellText(2, 8, out var recovered));
            Assert.Equal("4", recovered);
            Assert.Equal("G1:H2", Assert.Single(sheet.InspectFormulas().Formulas, f => f.Array?.IsDynamic == true).Array!.Range);
            document.Save(new ExcelSaveOptions { ValidatePackage = true });
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void DynamicArrays_ExcelProducedFixtureRetainsCalculatedCases() {
            string source = Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx");
            string path = Path.Combine(_directoryWithFiles, "CalculatedExcelDynamicSpills.xlsx");
            File.Copy(source, path, overwrite: true);
            using (var document = ExcelDocument.Load(path)) {
                document.Calculate();
                foreach (var (name, address, expected) in new[] {
                    ("Initial", "G1", "1"), ("Grown", "H4", "8"),
                    ("Shrunk", "G1", "1"), ("Blocked", "G1", "#SPILL!"),
                    ("Recovered", "H2", "4"), ("Merged", "G1", "#SPILL!"),
                    ("Table", "G1", "#SPILL!"), ("Edge", "XFD1048576", "#SPILL!"),
                    ("EmptyFilter", "G1", "#CALC!"), ("EmptyUnique", "G1", "#CALC!"),
                    ("ZeroRows", "G1", "#CALC!"), ("ZeroColumns", "G1", "#CALC!"),
                    ("NegativeRows", "G1", "#VALUE!"), ("NegativeColumns", "G1", "#VALUE!")
                }) {
                    var (row, column) = ExcelA1.ParseCellRef(address);
                    Assert.True(document[name].TryGetCellText(row, column, out var actual), name);
                    Assert.Equal(expected, actual);
                }
                Assert.False(document["Shrunk"].TryGetCellText(2, 8, out _));
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            using (var reopened = ExcelDocument.Load(path)) {
                Assert.True(reopened["Blocked"].TryGetCachedFormulaValue(1, 7, out var blocked));
                Assert.Equal("#SPILL!", blocked);
                Assert.True(reopened["Initial"].TryGetCellText(2, 8, out var child));
                Assert.Equal("4", child);
            }
        }

        [Fact]
        public void DynamicArrays_OneFreshSpillCanFeedAnotherBeforeEitherIsCached() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.SetDynamicArrayFormula("G1", "SEQUENCE(K2,2)");
            sheet.SetDynamicArrayFormula("K1", "SEQUENCE(2,2)");
            Assert.All(sheet.InspectFormulas().Formulas, formula => Assert.True(formula.IsSupportedByOfficeIMO));
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCellText(3, 8, out var downstream));
            Assert.Equal("6", downstream);
            Assert.True(sheet.TryGetCellText(2, 12, out var upstream));
            Assert.Equal("4", upstream);
        }

        [Fact]
        public void DynamicArrays_ClearedImportedSpillCanYieldItsFormerChildToAnotherSpill() {
            using var source = ExcelDocument.Create();
            var original = source.AddSheet("Data");
            original.Cell("A1").Value(1);
            original.Cell("A2").Value(2);
            original.SetDynamicArrayFormula("H1", "SEQUENCE(A1,1,10)");
            original.SetDynamicArrayFormula("G2", "SEQUENCE(1,A2,20)");
            original.Cell("E1").Formula("H2+1");
            source.RecalculateSupportedFormulas();
            Assert.True(original.TryGetCellText(2, 8, out var oldChild));
            Assert.Equal("21", oldChild);

            using var package = new MemoryStream(source.ToBytes());
            using var workbook = ExcelDocument.Load(package);
            var sheet = workbook["Data"];
            workbook.ClearCachedFormulaResults();
            sheet.Cell("A1").Value(2);
            sheet.Cell("A2").Value(1);
            workbook.RecalculateSupportedFormulas();

            Assert.True(sheet.TryGetCachedFormulaValue(1, 5, out var dependent));
            Assert.Equal("12", dependent);
            Assert.True(sheet.TryGetCellText(2, 8, out var newChild));
            Assert.Equal("11", newChild);
        }

        [Fact]
        public void DynamicArrays_RichTextAndImagesCannotReplaceOwnedCells() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
            document.RecalculateSupportedFormulas();
            Assert.Throws<InvalidOperationException>(() =>
                sheet.Cell(2, 8).RichText(new[] { new ExcelRichTextRun("text") }));
            Assert.Throws<InvalidOperationException>(() =>
                sheet.Cell(1, 7).RichText(new[] { new ExcelRichTextRun("text") }));
            Assert.Throws<InvalidOperationException>(() => sheet.SetInCellImage(2, 8, TinyPng));
            Assert.Throws<InvalidOperationException>(() => sheet.SetInCellImage(1, 7, TinyPng));
            var table = new System.Data.DataTable();
            table.Columns.Add("Value", typeof(int));
            table.Rows.Add(99);
            Assert.Throws<InvalidOperationException>(() =>
                sheet.WriteData(table, row: 2, column: 8, includeHeaders: false));
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCellText(2, 8, out var child));
            Assert.Equal("4", child);
        }

        [Fact]
        public void DynamicArrays_ImportedContentInsideOldRangeBlocksWithoutDataLoss() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
            document.RecalculateSupportedFormulas();
            var child = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                cell => cell.Reference == "H2");
            child.ValueText = null;
            child.ValueType = ExcelCellValueType.InlineString;
            child.InlineString = ExcelGridMarkup.Parse(new DocumentFormat.OpenXml.Spreadsheet.InlineString(
                new DocumentFormat.OpenXml.Spreadsheet.Text("external")).OuterXml);
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
            Assert.Equal("#SPILL!", error);
            Assert.True(sheet.TryGetCellText(2, 8, out var retained));
            Assert.Equal("external", retained);
        }

        [Fact]
        public void DynamicArrays_ChangedPlainCacheInsideOldRangeBlocksWithoutDataLoss() {
            string path = Path.Combine(_directoryWithFiles, "ChangedNativeSpillChild.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                var child = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                    cell => cell.Reference == "H2");
                child.ValueText = "99";
                child.ValueType = ExcelCellValueType.Number;
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
                Assert.Equal("#SPILL!", error);
                Assert.True(sheet.TryGetCellText(2, 8, out var retained));
                Assert.Equal("99", retained);
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            AssertWorkbookOpensViaExcelComWhenAvailable(path,
                "A changed spill child must remain an intact blocker in desktop Excel.",
                new Dictionary<string, string> { ["G1"] = "#SPILL!", ["H2"] = "99" });
        }

        [Fact]
        public void DynamicArrays_ChangedPlainCacheSurvivesShrink() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(2);
            sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
            document.RecalculateSupportedFormulas();
            var child = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                cell => cell.Reference == "H2");
            child.ValueText = "99";
            sheet.Cell(1, 1).Value(1);
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
            Assert.Equal("#SPILL!", error);
            Assert.True(sheet.TryGetCellText(2, 8, out var retained));
            Assert.Equal("99", retained);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void DynamicArrays_LoadedUnchangedChildrenCanShrink(bool setColumnWidthFirst) {
            string path = Path.Combine(_directoryWithFiles, "LoadedDynamicShrink.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(2);
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                if (setColumnWidthFirst) sheet.ColumnWidth(2, ExcelColumnWidth.Characters(17));
                sheet.Cell(1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCellText(1, 7, out var anchor));
                Assert.Equal("1", anchor);
                Assert.False(sheet.TryGetCellText(2, 8, out _));
                Assert.Equal("G1:H1", Assert.Single(sheet.InspectFormulas().Formulas).Array!.Range);
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            AssertWorkbookOpensViaExcelComWhenAvailable(path,
                "An unchanged loaded spill must shrink without retaining old child values.",
                new Dictionary<string, string> { ["G1"] = "1", ["H1"] = "2" });
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void DynamicArrays_LoadedSpillUsesOnlyActiveGridCells(bool processCompatibility) {
            using var source = ExcelDocument.Create();
            ExcelSheet original = source.AddSheet("Data");
            original.Cell("A1").Value(2);
            original.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
            source.RecalculateSupportedFormulas();

            using var package = new MemoryStream();
            byte[] bytes = source.ToBytes();
            package.Write(bytes, 0, bytes.Length);
            using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                const string partName = "xl/worksheets/sheet1.xml";
                ZipArchiveEntry part = zip.GetEntry(partName)!;
                XElement worksheet;
                using (Stream input = part.Open()) worksheet = XElement.Load(input);
                XNamespace ns = worksheet.Name.Namespace;
                XElement extensions = worksheet.Element(ns + "extLst") ?? new XElement(ns + "extLst");
                if (extensions.Parent == null) worksheet.Add(extensions);
                extensions.Add(new XElement(ns + "ext", new XAttribute("uri", "{42CDDB32-5A64-438A-8F22-D4916E5836A1}"),
                    new XElement(ns + "sheetData", new XElement(ns + "row", new XElement(ns + "c",
                        new XAttribute("r", "H2"), new XElement(ns + "v", "444"))))));
                if (processCompatibility) {
                    XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
                    XElement active = Assert.Single(worksheet.Element(ns + "sheetData")!.Elements(ns + "row")
                        .Elements(ns + "c"), cell => (string?)cell.Attribute("r") == "H2");
                    active.ReplaceWith(new XElement(mc + "AlternateContent",
                        new XAttribute(XNamespace.Xmlns + "unrecognized", "urn:example:worksheet-feature"),
                        new XElement(mc + "Choice", new XAttribute("Requires", "unrecognized"),
                            new XElement(ns + "c", new XAttribute("r", "H2"), new XElement(ns + "v", "555"))),
                        new XElement(mc + "Fallback", new XElement(active))));
                }
                part.Delete();
                using Stream output = zip.CreateEntry(partName).Open();
                worksheet.Save(output, SaveOptions.DisableFormatting);
            }

            package.Position = 0;
            using var workbook = ExcelDocument.Load(package, processCompatibility ? new ExcelLoadOptions {
                PackageOptions = new OfficeOpenXmlPackageOptions { MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly }
            } : null);
            ExcelSheet sheet = workbook.Sheets[0];
            sheet.Cell("A1").Value(1);
            workbook.RecalculateSupportedFormulas();

            Assert.Equal("G1:H1", Assert.Single(sheet.InspectFormulas().Formulas).Array!.Range);
            Assert.True(sheet.TryGetCellText(1, 8, out string child));
            Assert.Equal("2", child);
            Assert.False(sheet.TryGetCellText(2, 8, out _));
        }

        [Fact]
        public void DynamicArrays_UnrelatedWorkbookEditBeforeSheetAccessDoesNotBlockShrink() {
            string path = Path.Combine(_directoryWithFiles, "WorkbookPropertyBeforeDynamicShrink.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(2);
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                document.Properties.Title = "Updated workbook title";
                var sheet = document["Data"];
                sheet.Cell(1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCellText(1, 8, out var value));
                Assert.Equal("2", value);
                Assert.False(sheet.TryGetCellText(2, 8, out _));
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void DynamicArrays_ManyLoadedOwnersShrinkIndependently() {
            string path = Path.Combine(_directoryWithFiles, "ManyLoadedDynamicShrinks.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                for (int index = 0; index < 100; index++) {
                    int row = index * 4 + 1;
                    sheet.Cell(row, 1).Value(2);
                    sheet.SetDynamicArrayFormula($"G{row}", $"SEQUENCE(A{row},2)");
                }
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                for (int index = 0; index < 100; index++)
                    sheet.Cell(index * 4 + 1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                for (int index = 0; index < 100; index++) {
                    int row = index * 4 + 1;
                    Assert.True(sheet.TryGetCellText(row, 8, out var value));
                    Assert.Equal("2", value);
                    Assert.False(sheet.TryGetCellText(row + 1, 8, out _));
                }
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void DynamicArrays_ExcelProducedCachedSpillShrinksAfterLoad() {
            string source = Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-shrink-source.xlsx");
            string path = Path.Combine(_directoryWithFiles, "CalculatedExcelShrink.xlsx");
            File.Copy(source, path, overwrite: true);
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                Assert.True(sheet.TryGetCellText(2, 8, out var prior));
                Assert.Equal("4", prior);
                sheet.Cell(1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCellText(1, 8, out var retained));
                Assert.Equal("2", retained);
                Assert.False(sheet.TryGetCellText(2, 8, out _));
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            AssertWorkbookOpensViaExcelComWhenAvailable(path,
                "An Excel-produced dynamic spill must shrink safely after loading.",
                new Dictionary<string, string> { ["G1"] = "1", ["H1"] = "2" });
        }

        [Fact]
        public void DynamicArrays_LoadedChangedChildStillBlocksShrink() {
            string path = Path.Combine(_directoryWithFiles, "LoadedChangedDynamicShrink.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(2);
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                var child = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                    cell => cell.Reference == "H2");
                child.ValueText = "99";
                sheet.Cell(1, 1).Value(1);
                // The loaded package keeps cells in the worksheet grid, so the stored cell is read from the saved file.
                using (var savedPackage = ZipFile.OpenRead(path))
                using (var original = savedPackage.GetEntry("xl/worksheets/sheet1.xml")!.Open()) {
                    var xml = System.Xml.Linq.XDocument.Load(original);
                    var savedCell = Assert.Single(xml.Descendants(), element => element.Name.LocalName == "c"
                        && (string?)element.Attribute("r") == "H2");
                    Assert.Equal("4", Assert.Single(savedCell.Elements(), element => element.Name.LocalName == "v").Value);
                }
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
                Assert.Equal("#SPILL!", error);
                Assert.True(sheet.TryGetCellText(2, 8, out var retained));
                Assert.Equal("99", retained);
            }
        }

        [Fact]
        public void DynamicArrays_LoadedFilterCanReplaceUnchangedOldCaches() {
            string path = Path.Combine(_directoryWithFiles, "LoadedDynamicFilter.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("alpha");
                sheet.Cell(2, 1).Value("beta");
                sheet.Cell(3, 1).Value("gamma");
                sheet.Cell(1, 2).Value(1);
                sheet.Cell(2, 2).Value(1);
                sheet.Cell(3, 2).Value(0);
                sheet.SetDynamicArrayFormula("G1", "FILTER(A1:A3,B1:B3)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                sheet.Cell(1, 2).Value(0);
                sheet.Cell(3, 2).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCellText(1, 7, out var first));
                Assert.Equal("beta", first);
                Assert.True(sheet.TryGetCellText(2, 7, out var second));
                Assert.Equal("gamma", second);
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void DynamicArrays_SavedExternalChangeCannotBecomeOwnershipBaseline() {
            string path = Path.Combine(_directoryWithFiles, "SavedExternalDynamicChild.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(2);
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document["Data"];
                var child = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                    cell => cell.Reference == "H2");
                child.ValueText = "99";
                using (Stream current = sheet.WorksheetPart.OpenWorksheetSnapshot())
                using (Stream target = sheet.WorksheetPart.OpenWrite()) {
                    current.CopyTo(target);
                }
                sheet.Cell(1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
                Assert.Equal("#SPILL!", error);
                Assert.True(sheet.TryGetCellText(2, 8, out var retained));
                Assert.Equal("99", retained);
            }
        }

        [Fact]
        public void DynamicArrays_ExternalEditBeforeSheetAccessCannotBecomeOwnershipBaseline() {
            string path = Path.Combine(_directoryWithFiles, "ExternalEditBeforeDynamicSheetAccess.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(2);
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
                document.RecalculateSupportedFormulas();
                document.Save();
            }
            using (var document = ExcelDocument.Load(path)) {
                ExcelPartRef part = Assert.Single(ExcelPartRef.WorksheetParts(document));
                XDocument worksheet;
                using (Stream original = part.OpenRead()) worksheet = XDocument.Load(original);
                XElement child = Assert.Single(worksheet.Descendants(), element => element.Name.LocalName == "c"
                    && (string?)element.Attribute("r") == "H2");
                Assert.Single(child.Elements(), element => element.Name.LocalName == "v").Value = "99";
                using (Stream target = part.OpenWrite()) worksheet.Save(target);
                var sheet = document["Data"];
                sheet.Cell(1, 1).Value(1);
                document.RecalculateSupportedFormulas();
                Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
                Assert.Equal("#SPILL!", error);
                Assert.True(sheet.TryGetCellText(2, 8, out var retained));
                Assert.Equal("99", retained);
            }
        }

        [Fact]
        public void DynamicArrays_OwnershipSurvivesNewSheetWrappers() {
            using var document = ExcelDocument.Create();
            document.SheetCachingEnabled = false;
            var authored = document.AddSheet("Data");
            var other = document["Data"];
            Assert.NotSame(authored, other);
            other.Cell(5, 5).Value(1); // Populate the shared write index before formula authoring.
            authored.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
            document.RecalculateSupportedFormulas();
            Assert.Throws<InvalidOperationException>(() => other.Cell(2, 8).Value(99));
            var child = Assert.Single(ExcelWorksheetScan.Cells(other.GetOrCreateSheetData()),
                cell => cell.Reference == "H2");
            child.ValueText = "99";
            document.RecalculateSupportedFormulas();
            Assert.True(authored.TryGetCachedFormulaValue(1, 7, out var error));
            Assert.Equal("#SPILL!", error);
            Assert.True(other.TryGetCellText(2, 8, out var retained));
            Assert.Equal("99", retained);
        }

        [Fact]
        public void DynamicArrays_TextTransformationCannotRewriteSpillChildren() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("alpha");
            sheet.Cell(2, 1).Value("beta");
            sheet.Cell(1, 2).Value(1);
            sheet.Cell(2, 2).Value(1);
            sheet.SetDynamicArrayFormula("G1", "FILTER(A1:A2,B1:B2)");
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCellText(2, 7, out var original));
            Assert.Equal("beta", original);
            Assert.Throws<InvalidOperationException>(() => sheet.Cell(2, 7).TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.Uppercase));
            Assert.True(sheet.TryGetCellText(2, 7, out var retained));
            Assert.Equal("beta", retained);
        }

        [Fact]
        public void DynamicArrays_BlockedNativeErrorAndClearOwnership() {
            string path = Path.Combine(_directoryWithFiles, "BlockedNativeDynamicArray.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(2, 8).Value("blocker");
                sheet.SetDynamicArrayFormula("G1", "SEQUENCE(2,2)");
                sheet.Cell(1, 9).Formula("G1");
                document.RecalculateSupportedFormulas();
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
                Assert.Empty(document.ValidateDocument());
            }
            AssertWorkbookOpensViaExcelComWhenAvailable(path,
                "Authored blocked dynamic arrays must remain native Excel spill errors.",
                new Dictionary<string, string> { ["G1"] = "#SPILL!", ["H2"] = "blocker", ["I1"] = "#SPILL!" });
            using (var reopened = ExcelDocument.Load(path)) {
                var sheet = reopened["Data"];
                sheet.ClearArrayFormula("G1");
                sheet.Cell(1, 7).Value(7);
                Assert.True(sheet.TryGetCellText(1, 7, out var text));
                Assert.Equal("7", text);
                Assert.DoesNotContain(sheet.InspectFormulas().Formulas, f => f.Array?.IsDynamic == true);
                reopened.Save(new ExcelSaveOptions { ValidatePackage = true });
            }
        }

        [Fact]
        public void DynamicArrays_GrowthCollisionRetiresOldChildrenAndRecovers() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(2);
            sheet.SetDynamicArrayFormula("G1", "SEQUENCE(A1,2)");
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCellText(2, 8, out var oldChild));
            Assert.Equal("4", oldChild);
            sheet.Cell(3, 8).Value("blocker");
            sheet.Cell(1, 1).Value(4);
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out var error));
            Assert.Equal("#SPILL!", error);
            Assert.False(sheet.TryGetCellText(2, 8, out _));
            Assert.True(sheet.TryGetCellText(3, 8, out var blocker));
            Assert.Equal("blocker", blocker);
            sheet.Range("H3:H3").Clear(ExcelClearOptions.Values);
            document.RecalculateSupportedFormulas();
            Assert.True(sheet.TryGetCellText(4, 8, out var recovered));
            Assert.Equal("8", recovered);
        }

        [Fact]
        public void DynamicArrays_HundredThousandCellLimitRemainsBounded() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.SetDynamicArrayFormula("A1", "SEQUENCE(100000,1)");
            Assert.Equal(1, document.RecalculateSupportedFormulas());
            Assert.True(sheet.TryGetCellText(100000, 1, out var final));
            Assert.Equal("100000", final);
            Assert.Equal("A1:A100000", Assert.Single(sheet.InspectFormulas().Formulas).Array!.Range);
            sheet.SetDynamicArrayFormula("C1", "SEQUENCE(100001,1)");
            Assert.Equal(1, document.RecalculateSupportedFormulas());
            Assert.False(sheet.TryGetCachedFormulaValue(1, 3, out _));
            Assert.False(sheet.TryGetCellText(2, 3, out _));
        }
    }
}
