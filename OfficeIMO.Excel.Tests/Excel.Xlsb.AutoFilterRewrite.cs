using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Write;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Xlsb_LoadedWorkbook_RewritesEqualityListAutoFilterCriteria() {
            byte[] source;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Status");
                sheet.Cell(1, 2).SetValue("Owner");
                sheet.Cell(2, 1).SetValue("Open");
                sheet.Cell(2, 2).SetValue("Ada");
                sheet.Cell(3, 1).SetValue("Closed");
                sheet.Cell(3, 2).SetValue("Grace");
                sheet.Range("A1:B3").AutoFilter().Column(0U).Equals(new[] { "Open" });
                source = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            }

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source, writable: false));
            ExcelSheet loadedSheet = Assert.Single(loaded.Sheets);
            loadedSheet.Range("A1:B3").AutoFilter().Column(0U).Equals(new[] { "Open", "Closed" }).Column(1U).Equals(new[] { "Ada" });

            byte[] rewritten = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            Assert.Equal(
                ReadPackageEntry(source, "xl/workbook.bin"),
                ReadPackageEntry(rewritten, "xl/workbook.bin"));
            using (var archive = new ZipArchive(new MemoryStream(rewritten, writable: false), ZipArchiveMode.Read)) {
                using Stream worksheetStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/worksheets/sheet1.bin")).Open();
                IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(worksheetStream);
                Assert.Single(records, record => record.Type == 161);
                Assert.Single(records, record => record.Type == 162);
                Assert.Equal(2, records.Count(record => record.Type == 163));
                Assert.Equal(3, records.Count(record => record.Type == 167));
            }

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            AutoFilter filter = Assert.IsType<AutoFilter>(
                Assert.Single(reloaded.Sheets).SdkWorksheetPart().Worksheet.GetFirstChild<AutoFilter>());
            Assert.Equal("A1:B3", filter.Reference?.Value);
            FilterColumn[] columns = filter.Elements<FilterColumn>().OrderBy(column => column.ColumnId?.Value).ToArray();
            Assert.Equal(2, columns.Length);
            Assert.Equal(new[] { "Open", "Closed" },
                columns[0].GetFirstChild<Filters>()!.Elements<Filter>().Select(value => value.Val?.Value));
            Assert.Equal(new[] { "Ada" },
                columns[1].GetFirstChild<Filters>()!.Elements<Filter>().Select(value => value.Val?.Value));
        }

        [Fact]
        public void Xlsb_LoadedWorkbook_ClearsEqualityListCriteriaWithoutRemovingFilterRange() {
            byte[] source;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Status");
                sheet.Cell(2, 1).SetValue("Open");
                sheet.Range("A1:A2").AutoFilter().Column(0U).Equals(new[] { "Open" });
                source = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            }

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source, writable: false));
            Assert.Single(loaded.Sheets).Range("A1:A2").AutoFilter().Column(0U).Clear();

            byte[] rewritten = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            AutoFilter filter = Assert.IsType<AutoFilter>(
                Assert.Single(reloaded.Sheets).SdkWorksheetPart().Worksheet.GetFirstChild<AutoFilter>());
            Assert.Equal("A1:A2", filter.Reference?.Value);
            Assert.Empty(filter.Elements<FilterColumn>());
        }

        [Fact]
        public void Xlsb_LoadedWorkbook_RewrittenAutoFilterOpensInDesktopExcelWhenAvailable() {
            if (!IsWindowsPlatform()) return;

            string path = Path.Combine(
                Path.GetTempPath(),
                $"OfficeIMO.Xlsb.AutoFilter.{Guid.NewGuid():N}.xlsb");
            try {
                byte[] source;
                using (ExcelDocument document = ExcelDocument.Create()) {
                    ExcelSheet sheet = document.AddSheet("Report");
                    sheet.Cell(1, 1).SetValue("Status");
                    sheet.Cell(2, 1).SetValue("Open");
                    sheet.Cell(3, 1).SetValue("Closed");
                    sheet.Range("A1:A3").AutoFilter().Column(0U).Equals(new[] { "Open" });
                    source = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
                }

                using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source, writable: false))) {
                    Assert.Single(loaded.Sheets).Range("A1:A3").AutoFilter().Column(0U).Equals(new[] { "Open", "Closed" });
                    File.WriteAllBytes(path, loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
                }

                AssertWorkbookOpensViaExcelComWhenAvailable(
                    path,
                    "The rewritten XLSB AutoFilter workbook failed to open in desktop Excel.");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Xlsb_LoadedWorkbook_PreservesRecognizedRecordsInsideUnsupportedAutoFilterAndBlocksMutation() {
            byte[] source;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Status");
                sheet.Cell(2, 1).SetValue("Open");
                sheet.Range("A1:A2").AutoFilter().Column(0U).Equals(new[] { "Open" });
                source = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            }

            byte[] nonCanonical = InsertWorksheetRecordBeforeAutoFilterEnd(
                source,
                recordType: 477,
                payload: new byte[] { 0x00, 0x00 });
            using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(nonCanonical, writable: false))) {
                ExcelSheet sheet = Assert.Single(loaded.Sheets);
                sheet.Cell(2, 1).SetValue("Edited");
                byte[] rewritten = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
                IReadOnlyList<XlsbRecord> records = ReadWorksheetRecords(rewritten);
                int begin = records.ToList().FindIndex(record => record.Type == 161);
                int end = records.ToList().FindIndex(record => record.Type == 162);
                Assert.Contains(records.Skip(begin + 1).Take(end - begin - 1),
                    record => record.Type == 477 && record.Data.SequenceEqual(new byte[] { 0x00, 0x00 }));
            }

            using ExcelDocument changed = ExcelDocument.Load(new MemoryStream(nonCanonical, writable: false));
            Assert.Single(changed.Sheets).Range("A1:A2").AutoFilter().Column(0U).Equals(new[] { "Open", "Closed" });
            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => changed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            Assert.Contains("outside the supported equality-list, custom, top 10, dynamic and icon subset", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Xlsb_LoadedWorkbook_RejectsForeignNamespaceAutoFilterAttributes() {
            byte[] source;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Status");
                sheet.Cell(2, 1).SetValue("Open");
                sheet.Range("A1:A2").AutoFilter().Column(0U).Equals(new[] { "Open" });
                source = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            }

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source, writable: false));
            ExcelSheet loadedSheet = Assert.Single(loaded.Sheets);
            loadedSheet.Range("A1:A2").AutoFilter().Column(0U).Equals(new[] { "Open", "Closed" });
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(loaded, package => {
                AutoFilter filter = Assert.IsType<AutoFilter>(
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<AutoFilter>());
                Filters values = Assert.IsType<Filters>(Assert.Single(filter.Elements<FilterColumn>()).GetFirstChild<Filters>());
                values.SetAttribute(new OpenXmlAttribute("ext", "blank", "urn:officeimo:test", "1"));
            });

            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            Assert.Contains("attribute 'blank'", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Xlsb_NewWorkbook_AllowsRelationshipQualifiedHyperlinkIdButRejectsUnqualifiedId() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).SetValue("OfficeIMO");
            sheet.SetHyperlink(
                1,
                1,
                "https://evotec.xyz/",
                display: "OfficeIMO",
                style: false);

            Assert.NotEmpty(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                Hyperlink hyperlink = Assert.Single(
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<Hyperlinks>()!.Elements<Hyperlink>());
                Assert.False(string.IsNullOrEmpty(hyperlink.Id?.Value));
                hyperlink.SetAttribute(new OpenXmlAttribute(string.Empty, "id", string.Empty, "rIdShadow"));
            });

            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            Assert.Contains("attribute 'id'", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Xlsb_NewWorkbook_RejectsUnqualifiedPageSetupId() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).SetValue("Status");
            sheet.PageSetup.FitToWidth = 1U; sheet.PageSetup.FitToHeight = 0U;
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                PageSetup pageSetup = Assert.IsType<PageSetup>(
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<PageSetup>());
                pageSetup.SetAttribute(new OpenXmlAttribute(string.Empty, "id", string.Empty, "rIdShadow"));
            });

            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            Assert.Contains("attribute 'id'", exception.Message, StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Xlsb_LoadedWorkbook_FailsClosedWhenFilterDatabaseNameWouldNeedChanging(bool remove) {
            byte[] source;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Status");
                sheet.Cell(2, 1).SetValue("Open");
                sheet.Range("A1:A2").AutoFilter();
                source = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            }

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source, writable: false));
            ExcelSheet loadedSheet = Assert.Single(loaded.Sheets);
            if (remove) {
                Assert.True(loadedSheet.Range("A1:B2").AutoFilter().Clear());
            } else {
                loadedSheet.Range("A1:B2").AutoFilter();
            }

            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            Assert.Contains("_FilterDatabase", exception.Message, StringComparison.Ordinal);
        }

        private static byte[] ReadPackageEntry(byte[] package, string entryName) {
            using var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read);
            using Stream stream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry(entryName)).Open();
            using var output = new MemoryStream();
            stream.CopyTo(output);
            return output.ToArray();
        }

        private static IReadOnlyList<XlsbRecord> ReadWorksheetRecords(byte[] package) {
            byte[] worksheet = ReadPackageEntry(package, "xl/worksheets/sheet1.bin");
            using var stream = new MemoryStream(worksheet, writable: false);
            return XlsbRecordReader.ReadAll(stream);
        }

        private static byte[] InsertWorksheetRecordBeforeAutoFilterEnd(
            byte[] package,
            int recordType,
            byte[] payload) {
            IReadOnlyList<XlsbRecord> records = ReadWorksheetRecords(package);
            using var worksheet = new MemoryStream();
            bool inserted = false;
            foreach (XlsbRecord record in records) {
                if (!inserted && record.Type == 162) {
                    XlsbRecordWriter.Write(worksheet, recordType, payload);
                    inserted = true;
                }
                XlsbRecordWriter.Write(worksheet, record.Type, record.Data);
            }
            Assert.True(inserted);
            return XlsbNativePackageWriter.RewritePackage(
                package,
                new Dictionary<string, byte[]> {
                    ["xl/worksheets/sheet1.bin"] = worksheet.ToArray()
                },
                maxPartBytes: 128 * 1024 * 1024,
                maxPackageBytes: 512L * 1024 * 1024);
        }
    }
}
