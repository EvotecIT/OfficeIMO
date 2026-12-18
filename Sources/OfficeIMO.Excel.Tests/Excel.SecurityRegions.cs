using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_SecurityRegions_KeepMatchingExtensionElementsOutsideWorksheetMetadata() {
            const string partName = "xl/worksheets/sheet1.xml";
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace future = "urn:officeimo:test:unused-feature";
            using var seed = ExcelDocument.Create();
            seed.AddSheet("Data");
            byte[] seedBytes = seed.ToBytes();
            using var input = new MemoryStream();
            input.Write(seedBytes, 0, seedBytes.Length);
            using (var archive = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry original = archive.GetEntry(partName)!;
                XElement worksheet;
                using (Stream stream = original.Open()) worksheet = XElement.Load(stream);
                original.Delete();
                worksheet.Add(new XElement(spreadsheet + "printOptions", new XAttribute("gridLines", "1")));
                worksheet.Add(new XElement(compatibility + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "future", future.NamespaceName),
                    new XElement(compatibility + "Choice", new XAttribute("Requires", "future"),
                        new XElement(spreadsheet + "sheetProtection", new XAttribute("sheet", "1"))),
                    new XElement(compatibility + "Fallback",
                        new XElement(spreadsheet + "pageMargins", new XAttribute("left", "0.7")))));
                worksheet.Add(new XElement(spreadsheet + "pageSetup", new XAttribute("paperSize", "1")));
                worksheet.Add(new XElement(spreadsheet + "ignoredErrors",
                    new XElement(spreadsheet + "ignoredError", new XAttribute("sqref", "C1"), new XAttribute("evalError", "1")),
                    new XElement(spreadsheet + "extLst", new XElement(spreadsheet + "ext",
                        new XAttribute("uri", "urn:officeimo:test:ignored-errors")))));
                worksheet.Add(new XElement(spreadsheet + "extLst", new XElement(spreadsheet + "ext",
                    new XAttribute("uri", "urn:officeimo:test:security-regions"),
                    new XElement(spreadsheet + "sheetProtection", new XAttribute("sheet", "1")),
                    new XElement(spreadsheet + "protectedRanges", new XElement(spreadsheet + "protectedRange",
                        new XAttribute("name", "ExtensionRange"), new XAttribute("sqref", "A99"))),
                    new XElement(spreadsheet + "ignoredErrors", new XElement(spreadsheet + "ignoredError",
                        new XAttribute("sqref", "B99"), new XAttribute("evalError", "1"))))));
                using Stream replacement = archive.CreateEntry(partName).Open();
                worksheet.Save(replacement);
            }

            input.Position = 0;
            using var document = ExcelDocument.Load(input);
            ExcelSheet sheet = document.Sheets[0];
            Assert.False(sheet.IsProtected);
            Assert.Empty(sheet.GetAllowedEditRanges());
            Assert.Equal("C1", Assert.Single(Assert.Single(sheet.GetIgnoredErrorRegions()).Ranges));
            sheet.ClearIgnoredErrorRegions();
            Assert.Empty(sheet.GetIgnoredErrorRegions());

            sheet.Protect();
            sheet.SetAllowedEditRange("Inputs", new[] { "A1" });
            sheet.AddIgnoredErrorRegion(new[] { "B1" }, ExcelIgnoredErrorKinds.EvaluationError);
            using var saved = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
            using Stream savedSheet = saved.GetEntry(partName)!.Open();
            XElement root = XElement.Load(savedSheet);
            Assert.Equal("A1", (string?)root.Element(spreadsheet + "protectedRanges")!.Element(spreadsheet + "protectedRange")!.Attribute("sqref"));
            XElement ignoredErrors = root.Element(spreadsheet + "ignoredErrors")!;
            Assert.Equal("B1", (string?)ignoredErrors.Element(spreadsheet + "ignoredError")!.Attribute("sqref"));
            Assert.Null(ignoredErrors.Element(spreadsheet + "extLst"));
            XElement alternate = root.Element(compatibility + "AlternateContent")!;
            Assert.Equal(spreadsheet + "printOptions", ((XElement)alternate.PreviousNode!).Name);
            Assert.Equal(spreadsheet + "pageSetup", ((XElement)alternate.NextNode!).Name);
            Assert.Equal("1", (string?)alternate.Element(compatibility + "Choice")!
                .Element(spreadsheet + "sheetProtection")!.Attribute("sheet"));
            XElement extension = root.Elements().Last();
            Assert.Equal(spreadsheet + "extLst", extension.Name);
            Assert.Equal("A99", (string?)extension.Descendants(spreadsheet + "protectedRange").Single().Attribute("sqref"));
            Assert.Equal("B99", (string?)extension.Descendants(spreadsheet + "ignoredError").Single().Attribute("sqref"));
        }

        [Fact]
        public void Test_SecurityRegions_ManageAllowedEditAndIgnoredErrorsWithoutOpenXmlTypes() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Protect();

            sheet.SetAllowedEditRange("Inputs", new[] { "A2:A5", "C2" }, password: "edit");
            sheet.AddIgnoredErrorRegion(
                new[] { "B2:B5" },
                ExcelIgnoredErrorKinds.NumberStoredAsText | ExcelIgnoredErrorKinds.FormulaRange);

            ExcelAllowedEditRangeInfo allowed = Assert.Single(sheet.GetAllowedEditRanges());
            Assert.Equal("Inputs", allowed.Name);
            Assert.Equal(new[] { "A2:A5", "C2" }, allowed.Ranges);
            Assert.True(allowed.IsPasswordProtected);

            ExcelIgnoredErrorRegionInfo ignored = Assert.Single(sheet.GetIgnoredErrorRegions());
            Assert.Equal(new[] { "B2:B5" }, ignored.Ranges);
            Assert.True(ignored.Errors.HasFlag(ExcelIgnoredErrorKinds.NumberStoredAsText));
            Assert.True(ignored.Errors.HasFlag(ExcelIgnoredErrorKinds.FormulaRange));

            sheet.InsertRows(3, 2);

            Assert.Equal(new[] { "A2:A7", "C2" }, Assert.Single(sheet.GetAllowedEditRanges()).Ranges);
            Assert.Equal(new[] { "B2:B7" }, Assert.Single(sheet.GetIgnoredErrorRegions()).Ranges);
            Assert.True(sheet.RemoveAllowedEditRange("inputs"));
            Assert.Equal(1, sheet.RemoveIgnoredErrorRegions("B4"));
            Assert.Empty(sheet.GetAllowedEditRanges());
            Assert.Empty(sheet.GetIgnoredErrorRegions());
        }

        [Fact]
        public void Test_SecurityRegions_RejectAllowedEditRangeBeforeProtection() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");

            var exception = Assert.Throws<System.InvalidOperationException>(() =>
                sheet.SetAllowedEditRange("Inputs", new[] { "A1" }));

            Assert.Contains("Protect", exception.Message);
            Assert.Empty(sheet.GetAllowedEditRanges());
        }

        [Fact]
        public void Test_SecurityRegions_CellDeletionRemovesFullyDeletedRegions() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Protect();
            sheet.SetAllowedEditRange("OnlyCell", new[] { "A1" });
            sheet.AddIgnoredErrorRegion(new[] { "A1" }, ExcelIgnoredErrorKinds.NumberStoredAsText);

            ExcelMutationResult result = sheet.DeleteCells("A1", ExcelCellShiftDirection.Left);

            Assert.True(result.PackageIsValid, string.Join(" | ", result.Diagnostics.Select(item => item.Message)));
            Assert.Empty(sheet.GetAllowedEditRanges());
            Assert.Empty(sheet.GetIgnoredErrorRegions());
        }

        [Fact]
        public void Test_SecurityRegions_RejectOtherWorksheetQualifiers() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Other");
            sheet.Protect();

            Assert.Throws<System.ArgumentException>(() => sheet.SetAllowedEditRange("Inputs", new[] { "Other!A1" }));
            Assert.Throws<System.ArgumentException>(() => sheet.AddIgnoredErrorRegion(new[] { "Other!A1" }, ExcelIgnoredErrorKinds.NumberStoredAsText));
            sheet.SetAllowedEditRange("Inputs", new[] { "'Data'!A1" });
            Assert.Equal("A1", Assert.Single(Assert.Single(sheet.GetAllowedEditRanges()).Ranges));
        }

        [Fact]
        public void Test_SecurityRegions_ReplacementClearsModernPasswordHash() {
            using var original = ExcelDocument.Create();
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Protect();
            originalSheet.SetAllowedEditRange("Inputs", new[] { "A1" });
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                ProtectedRange hashed = Assert.Single(GetWorksheetPartByName(package, "Data").Worksheet.Descendants<ProtectedRange>());
                hashed.AlgorithmName = "SHA-512";
                hashed.HashValue = "AQID";
                hashed.SaltValue = "BAUG";
                hashed.SpinCount = 1000U;
            });
            ExcelSheet sheet = document["Data"];

            sheet.SetAllowedEditRange("Inputs", new[] { "B2" });

            using var snapshot = SdkPackageSnapshot.Open(document);
            ProtectedRange range = Assert.Single(snapshot.Worksheet("Data").Worksheet.Descendants<ProtectedRange>());
            Assert.Null(range.AlgorithmName);
            Assert.Null(range.HashValue);
            Assert.Null(range.SaltValue);
            Assert.Null(range.SpinCount);
            Assert.False(Assert.Single(sheet.GetAllowedEditRanges()).IsPasswordProtected);
        }
    }
}
