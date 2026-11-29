using DocumentFormat.OpenXml.Office2010.Excel;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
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
