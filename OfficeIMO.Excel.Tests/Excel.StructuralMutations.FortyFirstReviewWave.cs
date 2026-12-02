using System.Xml.Linq;
using System.IO.Compression;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Utilities;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_OpenFileBacked_BoundsCompressedContentTypesBeforeNormalization() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            try {
                using (var file = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                using (var archive = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: false))
                using (Stream contentTypes = archive.CreateEntry("[Content_Types].xml", CompressionLevel.Optimal).Open()) {
                    byte[] prefix = Encoding.UTF8.GetBytes("<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
                    contentTypes.Write(prefix, 0, prefix.Length);
                    var padding = new byte[8192];
                    for (int index = 0; index < padding.Length; index++) padding[index] = (byte)' ';
                    long remaining = ExcelPackageUtilities.MaximumContentTypesEntryBytes + 1L;
                    while (remaining > 0) {
                        int count = (int)Math.Min(padding.Length, remaining);
                        contentTypes.Write(padding, 0, count);
                        remaining -= count;
                    }
                }

                Assert.True(new FileInfo(path).Length < 1_000_000L);
                InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                    ExcelDocument.OpenFileBacked(path));
                Assert.Contains("content-types part", exception.Message, StringComparison.OrdinalIgnoreCase);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public async Task Test_RemovePivotInteraction_RechecksSharedCacheInsideTransaction()
        {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            data.Cell(1, 1).SetValue("Region");
            data.Cell(1, 2).SetValue("Sales");
            data.Cell(2, 1).SetValue("East");
            data.Cell(2, 2).SetValue(10d);
            data.AddPivotTable("A1:B2", "D2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            ExcelPivotInteractionInfo first = document.AddPivotSlicer("SalesPivot", "Region", data.Name, new ExcelSlicerViewOptions { Name = "FirstFilter", Row = 6, Column = 1 });
            ReaderWriterLockSlim workbookLock = document.EnsureLock();
            workbookLock.EnterReadLock();
            Task<bool>? removal = null;
            using var removalStarted = new ManualResetEventSlim();
            try
            {
                removal = Task.Factory.StartNew(() =>
                {
                    removalStarted.Set();
                    return document.RemovePivotInteraction("FirstFilter");
                }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
                Assert.True(removalStarted.Wait(TimeSpan.FromSeconds(10)));
                Assert.True(SpinWait.SpinUntil(() => workbookLock.WaitingWriteCount > 0 || removal.IsCompleted, TimeSpan.FromSeconds(10)), $"Removal task did not reach the transaction boundary (status: {removal.Status}).");
                Assert.False(removal.IsCompleted, "Removal completed before it acquired the held workbook transaction lock.");
                using (data.BeginNoLock())
                {
                    document.AddPivotSlicer("SalesPivot", "Region", data.Name, new ExcelSlicerViewOptions { Name = "SecondFilter", CacheName = first.CacheName, Row = 6, Column = 5 });
                }
            }
            finally
            {
                workbookLock.ExitReadLock();
            }

            Assert.True(await removal!);
            ExcelPivotInteractionInfo remaining = Assert.Single(document.GetPivotInteractions());
            Assert.Equal("SecondFilter", remaining.Name);
            Assert.Equal(first.CacheName, remaining.CacheName);
            Assert.Single(document.SdkWorkbookPart().SlicerCacheParts);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_ExtendedConnectionParameters_RemapAcrossStructuralAndRangeEdits() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelQueryBackedTableInfo query = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "ExtendedConnection",
                WorksheetName = sheet.Name,
                TableName = "ExtendedResults",
                ColumnNames = new[] { "Value" }
            });
            OfficeIMO.Excel.OpenXml.ExcelPartRef nativePart = document.WorkbookPartRoot.FirstPartOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Connections);
            Assert.True(nativePart.Exists);
            document.WorkbookPartRoot.DeletePart(nativePart);
            string xml =
                "<connections xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\">" +
                "<connection id=\"" + query.ConnectionId + "\" name=\"ExtendedConnection\" type=\"5\">" +
                "<parameters count=\"1\"><parameter name=\"Input\" cell=\"A5\"/></parameters>" +
                "<extLst><ext uri=\"urn:officeimo:connection-extension-test\"><vendor:parameter xmlns:vendor=\"urn:officeimo:connection-extension-test\" cell=\"A5\"/></ext></extLst>" +
                "</connection></connections>";
            ExcelPackagePartInfo partInfo = document.AddWorkbookConnectionMetadata(xml);
            OfficeIMO.Excel.OpenXml.ExcelPartRef part = document.WorkbookPartRoot.GetPartById(partInfo.RelationshipId);
            Assert.True(part.Exists);
            Assert.Equal(OfficeIMO.Excel.OpenXml.ExcelPartKind.Extended, part.Kind);

            sheet.InsertRows(3, 2);
            Assert.Contains("cell=\"A7\"", ReadConnectionPartText(part), StringComparison.Ordinal);

            sheet.Range("A7").MoveTo("C9");
            Assert.Contains("cell=\"C9\"", ReadConnectionPartText(part), StringComparison.Ordinal);

            sheet.InsertColumnsTransactional(2, 1);
            Assert.Contains("cell=\"D9\"", ReadConnectionPartText(part), StringComparison.Ordinal);

            sheet.InsertCells("D5", ExcelCellShiftDirection.Down);
            Assert.Contains("cell=\"D10\"", ReadConnectionPartText(part), StringComparison.Ordinal);

            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTransactionalMutation(_ => {
                WriteConnectionPartText(part, ReadConnectionPartText(part).Replace("D10", "A1"));
                throw new InvalidOperationException("Rollback probe");
            }, new ExcelMutationPlanOptions(), CancellationToken.None));
            Assert.Contains("cell=\"D10\"", ReadConnectionPartText(part), StringComparison.Ordinal);

            using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            OfficeIMO.Excel.OpenXml.ExcelPartRef reloadedPart = reopened.WorkbookPartRoot.GetPartById(partInfo.RelationshipId);
            XDocument stored = XDocument.Parse(ReadConnectionPartText(reloadedPart));
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace vendor = "urn:officeimo:connection-extension-test";
            Assert.Equal("D10", (string?)stored.Descendants(spreadsheet + "parameter").Single().Attribute("cell"));
            Assert.Equal("A5", (string?)stored.Descendants(vendor + "parameter").Single().Attribute("cell"));
        }

        [Fact]
        public void Test_ConnectionParameters_UseWorksheetQueryMetadataBeforeAndAfterSave() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(5, 1).SetValue("Input");
            const string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            const uint connectionId = 29;
            ExcelPackagePartInfo connection = document.AddWorkbookConnectionMetadata(
                $"<connections xmlns=\"{ns}\"><connection id=\"{connectionId}\" name=\"Inputs\" type=\"5\">"
                + "<parameters count=\"1\"><parameter name=\"Input\" cell=\"A5\"/></parameters></connection></connections>");
            document.AddWorksheetQueryTableMetadata(sheet.Name,
                $"<queryTable xmlns=\"{ns}\" name=\"Inputs\" connectionId=\"{connectionId}\"/>");

            Assert.Contains(sheet.PlanInsertRows(5).Impacts, impact => impact.Category == "connection-parameters" && impact.ItemCount == 1);
            sheet.InsertRows(5);

            using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            XDocument stored = XDocument.Parse(ReadConnectionPartText(reopened.WorkbookPartRoot.GetPartById(connection.RelationshipId)));
            Assert.Equal("A6", (string?)stored.Descendants(XName.Get("parameter", ns)).Single().Attribute("cell"));
            Assert.Equal("Input", reopened["Data"].Cell(6, 1).GetValue<string>());
        }

        [Fact]
        public void Test_PackageWorksheetCopy_ReusesSharedInCellImagePayload() {
            using var sourceDocument = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = sourceDocument.AddSheet("Source");
            source.SetInCellImage(1, 1, TinyPng, altText: "Shared A");
            source.Cell(1, 2).SetValue("placeholder");
            ExcelGridCell first = ExcelWorksheetScan.Cells(source.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A1");
            ExcelGridCell second = ExcelWorksheetScan.Cells(source.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B1");
            second.ValueText = first.ValueText;
            second.ValueType = first.ValueType;
            second.ValueMetadataIndex = first.ValueMetadataIndex;
            second.InlineString = default;
            Assert.Equal(2, source.GetInCellImages().Count);

            using var targetDocument = ExcelDocument.Create(new MemoryStream());
            targetDocument.AddSheet("Existing");
            ExcelSheet copied = targetDocument.CopyWorksheetFrom(
                sourceDocument,
                source.Name,
                "Copied",
                ExcelSheetNameValidationMode.Sanitize,
                new ExcelWorksheetCopyOptions { CopyMode = ExcelWorksheetCopyMode.Package });

            Assert.Equal(2, copied.GetInCellImages().Count);
            OfficeIMO.Excel.OpenXml.ExcelPartRef relationshipPart = targetDocument.WorkbookPartRoot.Parts
                .Select(pair => pair.Part)
                .Where(part => part.Kind == OfficeIMO.Excel.OpenXml.ExcelPartKind.Extended)
                .Single(part => part.Parts.Any(child =>
                    child.Part.ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase)));
            Assert.Single(relationshipPart.Parts, child =>
                child.Part.ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase));
            Assert.Empty(targetDocument.ValidateOpenXml());
        }

        private static string ReadConnectionPartText(OfficeIMO.Excel.OpenXml.ExcelPartRef part) {
            using Stream stream = part.OpenRead();
            using var reader = new StreamReader(stream, Encoding.UTF8);
            return reader.ReadToEnd();
        }

        private static void WriteConnectionPartText(OfficeIMO.Excel.OpenXml.ExcelPartRef part, string xml) {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml), writable: false);
            part.Feed(stream);
        }
    }
}