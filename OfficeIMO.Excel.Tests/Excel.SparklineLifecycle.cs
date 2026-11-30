using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Office2010.Excel;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Sparklines_SplittingGroupPreservesMarkupInsideMovedSparkline() {
            const string worksheetPart = "xl/worksheets/sheet1.xml";
            XNamespace x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
            XNamespace xm = "http://schemas.microsoft.com/office/excel/2006/main";
            using var source = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").AddSparklines("A1:C2", "D1:D2");
                document.Save(source);
            }
            using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
                using Stream entry = zip.GetEntry(worksheetPart)!.Open();
                XDocument xml = XDocument.Load(entry);
                XElement moved = Assert.Single(xml.Descendants(x14 + "sparkline"), element => (string?)element.Element(xm + "sqref") == "D1");
                moved.Element(xm + "f")!.AddAfterSelf(new XComment("keep data-range annotation"));
                moved.Add(new XProcessingInstruction("sparkline", "keep-after-location"));
                entry.Position = 0;
                entry.SetLength(0);
                xml.Save(entry);
            }

            source.Position = 0;
            using var edited = ExcelDocument.Load(source);
            Assert.Equal(1, edited["Data"].SetSparklineType("D1", ExcelSparklineType.Column));
            using var saved = new MemoryStream();
            edited.Save(saved);
            Assert.Empty(edited.OpenXmlSdkFallbacks);
            saved.Position = 0;
            using var output = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
            using Stream worksheet = output.GetEntry(worksheetPart)!.Open();
            XDocument reopened = XDocument.Load(worksheet);
            XElement changed = Assert.Single(reopened.Descendants(x14 + "sparklineGroup"), element => (string?)element.Attribute("type") == "column");
            XElement sparkline = Assert.Single(changed.Descendants(x14 + "sparkline"));
            Assert.Equal("D1", (string?)sparkline.Element(xm + "sqref"));
            Assert.Equal("keep data-range annotation", Assert.Single(sparkline.Nodes().OfType<XComment>()).Value);
            Assert.Equal("keep-after-location", Assert.Single(sparkline.Nodes().OfType<XProcessingInstruction>(), item => item.Target == "sparkline").Data);
            Assert.Equal(2, reopened.Descendants(x14 + "sparklineGroup").Count());
        }

        [Fact]
        public void Sparklines_DeferredSplitAndViewEditBothSurviveReopen() {
            using var source = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").AddSparklines("A1:C2", "D1:D2");
                document.Save(source);
            }

            source.Position = 0;
            using var edited = ExcelDocument.Load(source);
            Assert.True(edited.IsSdkDeferred);
            ExcelSheet sheet = edited["Data"];
            Assert.Equal(1, sheet.SetSparklineType("D1", ExcelSparklineType.Column));
            sheet.View.ShowGridlines = false;
            using var saved = new MemoryStream();
            edited.Save(saved);
            Assert.Empty(edited.OpenXmlSdkFallbacks);

            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            ExcelSheet savedSheet = reopened["Data"];
            Assert.False(savedSheet.View.ShowGridlines);
            Assert.Collection(savedSheet.GetSparklines().OrderBy(item => item.LocationRange, StringComparer.Ordinal),
                item => Assert.Equal(("D1", ExcelSparklineType.Column), (item.LocationRange, item.Type)),
                item => Assert.Equal(("D2", ExcelSparklineType.Line), (item.LocationRange, item.Type)));
        }

        [Fact]
        public void Test_Sparklines_SupportReadUpdateDeleteLifecycle() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelSparklineGroup group = sheet.AddSparklines("A1:C2", "D1:D2");

            Assert.Equal(new[] { "D1", "D2" }, sheet.GetSparklines().Select(item => item.LocationRange));
            Assert.Equal(2, sheet.SetSparklineType("D1:D2", ExcelSparklineType.Column));
            Assert.All(sheet.GetSparklines(), item => Assert.Equal(ExcelSparklineType.Column, item.Type));
            Assert.Equal(1, sheet.RemoveSparklines("D1"));
            group.Type = ExcelSparklineType.Stacked;
            ExcelSparklineInfo remaining = Assert.Single(sheet.GetSparklines());
            Assert.Equal("D2", remaining.LocationRange);
            Assert.Equal(ExcelSparklineType.Stacked, remaining.Type);
            Assert.Equal(1, sheet.ClearSparklines());
            Assert.Empty(sheet.GetSparklines());

            ExcelSparklineGroup replacement = sheet.AddSparklines("A1:C2", "D1:D2");
            group.Type = ExcelSparklineType.Column;
            Assert.Equal(ExcelSparklineType.Line, replacement.Type);
            Assert.All(sheet.GetSparklines(), item => Assert.Equal(ExcelSparklineType.Line, item.Type));
        }

        [Fact]
        public void Test_Sparklines_TypeUpdateSplitsPartiallyMatchedGroup() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelSparklineGroup group = sheet.AddSparklines("A1:C2", "D1:D2");

            Assert.Equal(1, document["Data"].SetSparklineType("D1", ExcelSparklineType.Column));
            group.Type = ExcelSparklineType.Stacked;

            ExcelSparklineInfo[] sparklines = sheet.GetSparklines().OrderBy(item => item.LocationRange).ToArray();
            Assert.Equal(ExcelSparklineType.Column, sparklines[0].Type);
            Assert.Equal(ExcelSparklineType.Stacked, sparklines[1].Type);
            Assert.NotEqual(sparklines[0].GroupIndex, sparklines[1].GroupIndex);
        }

        [Fact]
        public void Sparklines_HandlesFollowTheirSdkGroupsWhenPositionsChange() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelSparklineGroup removed = sheet.AddSparklines("A1:C1", "D1");
            ExcelSparklineGroup retained = sheet.AddSparklines("A2:C2", "D2");
            sheet.AddSparklines("A3:C3", "D3");
            var worksheet = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().Worksheet;
            worksheet.Descendants<SparklineGroup>().First().Remove();

            removed.Type = ExcelSparklineType.Column;
            retained.Type = ExcelSparklineType.Stacked;

            using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Collection(reopened["Data"].GetSparklines(),
                item => Assert.Equal(("D2", ExcelSparklineType.Stacked), (item.LocationRange, item.Type)),
                item => Assert.Equal(("D3", ExcelSparklineType.Line), (item.LocationRange, item.Type)));
        }

        [Fact]
        public void Test_Sparklines_GroupHandleSurvivesPackageSave() {
            string path = Path.Combine(_directoryWithFiles, "SparklineHandleAfterSave.xlsx");
            using var document = ExcelDocument.Create(path);
            ExcelSparklineGroup group = document.AddSheet("Data").AddSparklines("A1:C1", "D1");
            _ = document.OpenXmlDocument;
            document.Save();
            group.Type = ExcelSparklineType.Column;
            document.Save();

            using var reopened = ExcelDocument.Load(path);
            Assert.Equal(ExcelSparklineType.Column, Assert.Single(reopened["Data"].GetSparklines()).Type);
        }

#if NET
        [Fact]
        public void Test_Sparklines_FailedPartWriteKeepsRemainingGroupBoundToItsHandle() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelSparklineGroup removed = sheet.AddSparklines("A1:C1", "D1");
            ExcelSparklineGroup remaining = sheet.AddSparklines("A2:C2", "D2");

            var part = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single();
            _ = part.Worksheet;
            // The ZIP package refuses a second open of the same entry while this stream is held.
            using (part.GetStream(FileMode.Open, FileAccess.ReadWrite)) {
                Assert.Throws<IOException>(() => sheet.RemoveSparklines("D1"));
            }

            removed.Type = ExcelSparklineType.Column;
            Assert.Equal(ExcelSparklineType.Line, Assert.Single(sheet.GetSparklines()).Type);

            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            ExcelSparklineInfo sparkline = Assert.Single(reopened["Data"].GetSparklines());
            Assert.Equal("D2", sparkline.LocationRange);
            Assert.Equal(ExcelSparklineType.Line, sparkline.Type);

            remaining.Type = ExcelSparklineType.Stacked;
            Assert.Equal(ExcelSparklineType.Stacked, Assert.Single(sheet.GetSparklines()).Type);
        }
#endif

        [Fact]
        public void Test_Sparklines_RejectForeignDestinationQualifiers() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Other");
            sheet.AddSparklines("A1:C1", "D1");

            Assert.Throws<System.ArgumentException>(() => sheet.SetSparklineType("Other!D1", ExcelSparklineType.Column));
            Assert.Throws<System.ArgumentException>(() => sheet.RemoveSparklines("[Book.xlsx]Data!D1"));
            Assert.Single(sheet.GetSparklines());
        }
    }
}
