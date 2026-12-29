using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        /// <summary>
        /// OfficeIMO 4.0 and 4.1 wrote four extension ids in capitals, which Excel does not recognize. A save corrects them
        /// whichever way it writes the package, and leaves other extensions as they are.
        /// </summary>
        [Theory]
        [InlineData("untouched")]
        [InlineData("other sheet")]
        [InlineData("same sheet")]
        [InlineData("opened package")]
        [InlineData("UTF-16")]
        public void SavingAWorkbookFromAnEarlierVersionCorrectsItsExtensionIds(string change) {
            const string foreign = "{0a1b2c3d-1111-4AAA-8bbb-0123456789ab}";
            string[] ids = {
                "{78C0D931-6437-407d-A8EE-F0AAD7539E65}", "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}",
                "{7E03D99C-DC04-49d9-9315-930204A7B6E9}", "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"
            };
            using var workbook = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sales = document.AddSheet("Sales");
                object[][] rows = { new object[] { "Region", "Date", "Amount" }, new object[] { "East", new DateTime(2026, 1, 2), 10D },
                    new object[] { "West", new DateTime(2026, 2, 3), 20D } };
                for (int row = 0; row < rows.Length; row++) {
                    for (int column = 0; column < 3; column++) sales.Cell(row + 1, column + 1).Value(rows[row][column]);
                }
                sales.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Range = "C2:C3", Type = ExcelConditionalFormatType.DataBar, DataBarColor = OfficeColor.Blue,
                    Source = ExcelConditionalFormattingSource.Office2010Extension,
                    DataBarThresholds = new[] {
                        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Minimum },
                        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum }
                    }
                });
                sales.AddPivotTable("A1:C3", "F2", options: new ExcelPivotTableOptions {
                    Name = "ByRegion", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum) }
                });
                document.AddSlicer("ByRegion", "Region", "Sales");
                document.AddPivotTimeline("ByRegion", "Date", "Sales");
                document.AddSheet("Notes").Cell(1, 1).Value("Text");
                document.Save(workbook);
            }
            Assert.All(ids, id => Assert.Contains(id, ReadExtensionIds(workbook)));
            using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
                foreach (ZipArchiveEntry entry in package.Entries.Where(item => item.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToList()) {
                    string xml;
                    using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                    string old = ids.Aggregate(xml, (text, id) => text.Replace(id, id.ToUpperInvariant()));
                    if (old == xml) continue;
                    old = Regex.Replace(old, "</(\\w+:)?extLst>(?=</(\\w+:)?worksheet>)", "<$1ext uri=\"" + foreign + "\"/>$0");
                    using Stream target = entry.Open();
                    target.SetLength(0);
                    byte[] bytes = Encoding.UTF8.GetBytes(old);
                    if (change == "UTF-16") {
                        bytes = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(Regex.Replace(old, "^<\\?xml.*?\\?>", string.Empty))).ToArray();
                    }
                    target.Write(bytes, 0, bytes.Length);
                }
            }
            Assert.All(ids, id => Assert.DoesNotContain(id, ReadExtensionIds(workbook)));

            using var saved = new MemoryStream();
            workbook.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                if (change == "other sheet") document["Notes"].Cell(2, 1).Value("Changed");
                if (change == "same sheet") document["Sales"].Cell(2, 3).Value(15D);
                if (change == "opened package") document.OpenDeferredPackage("Test");
                document.Save(saved);
            }

            List<string> written = ReadExtensionIds(saved);
            Assert.All(ids, id => Assert.Contains(id, written));
            Assert.All(ids, id => Assert.DoesNotContain(id.ToUpperInvariant(), written));
            Assert.Contains(foreign, written);
        }

        private static List<string> ReadExtensionIds(MemoryStream workbook) {
            using var package = new ZipArchive(new MemoryStream(workbook.ToArray()), ZipArchiveMode.Read);
            var ids = new List<string>();
            foreach (ZipArchiveEntry entry in package.Entries.Where(item => item.FullName.EndsWith(".xml", StringComparison.Ordinal))) {
                using var reader = new StreamReader(entry.Open());
                foreach (Match match in Regex.Matches(reader.ReadToEnd(), "ext [^>]*uri=\"([^\"]+)\"")) ids.Add(match.Groups[1].Value);
            }
            return ids;
        }
    }
}
