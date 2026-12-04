using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ColumnCellShiftAndMove_RemapCellWatchesAndSmartTags() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(2, 2).SetValue("Move");
            sourceSheet.Cell(3, 3).SetValue("Keep");
            const string spreadsheetNamespace =
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                worksheet.Append(new CellWatches(
                    new CellWatch { CellReference = "B2" },
                    new CellWatch { CellReference = "C3" }));

                var tags = new OpenXmlUnknownElement(string.Empty, "cellSmartTags", spreadsheetNamespace);
                tags.SetAttribute(new OpenXmlAttribute(string.Empty, "count", string.Empty, "2"));
                tags.Append(
                    CreateCellSmartTag(spreadsheetNamespace, "B2"),
                    CreateCellSmartTag(spreadsheetNamespace, "C3"));
                worksheet.Append(tags);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertColumnsTransactional(2);
            (string[] watches, string[] tags, string? count) = ReadCellWatchAndSmartTagReferences(document);
            Assert.Equal("C2", watches[0]);
            Assert.Equal("C2", tags[0]);
            Assert.Equal("D3", watches[1]);

            sheet.InsertCells("C2", ExcelCellShiftDirection.Right);
            (watches, tags, _) = ReadCellWatchAndSmartTagReferences(document);
            Assert.Equal("D2", watches[0]);
            Assert.Equal("D2", tags[0]);

            sheet.Range("D2").MoveTo("E4");
            (watches, tags, _) = ReadCellWatchAndSmartTagReferences(document);
            Assert.Equal("E4", watches[0]);
            Assert.Equal("E4", tags[0]);

            sheet.DeleteCells("E4", ExcelCellShiftDirection.Left);
            (watches, tags, count) = ReadCellWatchAndSmartTagReferences(document);
            Assert.Equal("D3", Assert.Single(watches));
            Assert.Equal("D3", Assert.Single(tags));
            Assert.Equal("1", count);
        }

        [Fact]
        public void Test_FileBackedEdit_ReportsPackageSecuritySizeRuleForActiveLimit() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedPackageSecurityLimit.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).SetValue("value");
                created.Save(path);
            }

            long sourceBytes = new FileInfo(path).Length;
            var security = new OfficePackageSecurityOptions { MaxPackageBytes = sourceBytes - 1L };
            OfficePackageSecurityException exception = Assert.Throws<OfficePackageSecurityException>(() =>
                ExcelDocument.OpenFileBacked(path, new ExcelLoadOptions {
                    MaxInputBytes = sourceBytes + 1L,
                    PackageSecurity = security
                }));

            Assert.Equal(OfficePackageSecurityRule.PackageSize, exception.Rule);
            Assert.Equal((double) sourceBytes, exception.ObservedValue);
            Assert.Equal((double) (sourceBytes - 1L), exception.Limit);
        }

        [Fact]
        public void Test_FormulaDependencies_ResolveDynamicArraySpillAnchor() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Spill");
            sheet.Cell(1, 2).SetValue(1);
            sheet.Cell(1, 1).SetFormula("SUM(B1#)");

            ExcelFormulaCellInfo formula = Assert.Single(sheet.InspectFormulas().Formulas);

            Assert.Equal(new[] { "Spill!B1" }, formula.Dependencies);
            Assert.DoesNotContain(formula.DependencyIssues, issue =>
                issue.IndexOf("Cannot resolve dependency", StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private static OpenXmlElement CreateCellSmartTag(string spreadsheetNamespace, string reference) {
            var tag = new OpenXmlUnknownElement(string.Empty, "cellSmartTag", spreadsheetNamespace);
            tag.SetAttribute(new OpenXmlAttribute(string.Empty, "r", string.Empty, reference));
            return tag;
        }

        private static string GetCellSmartTagReference(OpenXmlElement tag) =>
            tag.GetAttributes().Single(attribute => attribute.LocalName == "r").Value
            ?? throw new InvalidOperationException("The cell smart tag reference attribute has no value.");

        /// <summary>Cell watch references, cell smart tag references and the smart tag count, read from the workbook's current saved package.</summary>
        private static (string[] Watches, string[] Tags, string? Count) ReadCellWatchAndSmartTagReferences(ExcelDocument document) {
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            Worksheet worksheet = snapshot.WorkbookPart.WorksheetParts.Single().Worksheet!;
            string[] watches = worksheet.Descendants<CellWatch>().Select(watch => watch.CellReference!.Value!).ToArray();
            OpenXmlElement? tags = worksheet.ChildElements.SingleOrDefault(element => element.LocalName == "cellSmartTags");
            if (tags == null) return (watches, Array.Empty<string>(), null);
            return (
                watches,
                tags.ChildElements.Select(GetCellSmartTagReference).ToArray(),
                tags.GetAttributes().Single(attribute => attribute.LocalName == "count").Value);
        }
    }
}
