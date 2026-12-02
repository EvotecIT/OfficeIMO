using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetPrinterSettings() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("PrinterSettings");
                    sheet.Cell(1, 1).SetValue("Printer settings");

                    OfficeIMO.Excel.OpenXml.ExcelPartRef printerSettingsPart = sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings);
                    using var stream = new MemoryStream(new byte[] { 0x01, 0x02, 0x03, 0x04 });
                    printerSettingsPart.Feed(stream);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Contains(worksheet.MetadataRecords, record => record.Kind == LegacyXlsWorksheetMetadataKind.PrinterSettings);
                Assert.Equal(1, result.ImportReport.WorksheetMetadataRecordsByKind[LegacyXlsWorksheetMetadataKind.PrinterSettings]);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_ProjectsStrictPrinterSettingsRelationship() {
            using var input = new MemoryStream();
            using (ExcelDocument authored = ExcelDocument.Create()) {
                ExcelSheet sheet = authored.AddSheet("Data");
                sheet.Cell(1, 1).SetValue(1);
                OfficeIMO.Excel.OpenXml.ExcelPartRef printer = sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings);
                using var settings = new MemoryStream(new byte[] { 1, 2, 3, 4 });
                printer.Feed(settings);
                authored.Save(input);
            }

            using (var archive = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry relationships = archive.GetEntry("xl/worksheets/_rels/sheet1.xml.rels")!;
                XDocument markup;
                using (Stream entry = relationships.Open()) markup = XDocument.Load(entry);
                XElement printer = Assert.Single(markup.Root!.Elements(), element =>
                    ((string?)element.Attribute("Type"))?.EndsWith("/printerSettings", StringComparison.Ordinal) == true);
                printer.SetAttributeValue("Type", "http://purl.oclc.org/ooxml/officeDocument/relationships/printerSettings");
                using Stream updated = relationships.Open();
                updated.SetLength(0);
                markup.Save(updated);
            }

            input.Position = 0;
            using ExcelDocument document = ExcelDocument.Load(input);
            using var output = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(output);
            Assert.Contains(Assert.Single(result.Workbook.Worksheets).MetadataRecords,
                record => record.Kind == LegacyXlsWorksheetMetadataKind.PrinterSettings);
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedWorksheetPrinterSettingsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("printer settings payload lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).SetValue("Oversized printer settings");

                OfficeIMO.Excel.OpenXml.ExcelPartRef printerSettingsPart = sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings);
                using var stream = new MemoryStream(new byte[65534]);
                printerSettingsPart.Feed(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksMultipleWorksheetPrinterSettingsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("multiple worksheet printer settings parts", (document, sheet) => {
                sheet.Cell(1, 1).SetValue("Multiple printer settings");

                OfficeIMO.Excel.OpenXml.ExcelPartRef firstPrinterSettingsPart = sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings);
                using var firstStream = new MemoryStream(new byte[] { 0x01, 0x02 });
                firstPrinterSettingsPart.Feed(firstStream);

                OfficeIMO.Excel.OpenXml.ExcelPartRef secondPrinterSettingsPart = sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings);
                using var secondStream = new MemoryStream(new byte[] { 0x03, 0x04 });
                secondPrinterSettingsPart.Feed(secondStream);
            });
        }
    }
}
