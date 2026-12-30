using OpenXmlBreak = DocumentFormat.OpenXml.Spreadsheet.Break;
using OpenXmlColumnBreaks = DocumentFormat.OpenXml.Spreadsheet.ColumnBreaks;
using OpenXmlRowBreaks = DocumentFormat.OpenXml.Spreadsheet.RowBreaks;
using OpenXmlAutoFilter = DocumentFormat.OpenXml.Spreadsheet.AutoFilter;
using OpenXmlConditionalFormattingOperatorValues = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormattingOperatorValues;
using OpenXmlCustomFilter = DocumentFormat.OpenXml.Spreadsheet.CustomFilter;
using OpenXmlDataValidationErrorStyleValues = DocumentFormat.OpenXml.Spreadsheet.DataValidationErrorStyleValues;
using OpenXmlDataValidationOperatorValues = DocumentFormat.OpenXml.Spreadsheet.DataValidationOperatorValues;
using OpenXmlFilter = DocumentFormat.OpenXml.Spreadsheet.Filter;
using OpenXmlFilterColumn = DocumentFormat.OpenXml.Spreadsheet.FilterColumn;
using OpenXmlFilterOperatorValues = DocumentFormat.OpenXml.Spreadsheet.FilterOperatorValues;
using OpenXmlWorksheetPart = DocumentFormat.OpenXml.Packaging.WorksheetPart;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Compound;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Core.Internal;
using System.Globalization;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_SavesSamePathCreatedXlsWorkbook() {
            string xlsPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(xlsPath)) {
                    ExcelSheet sheet = document.AddSheet("SamePath");
                    sheet.Cell(1, 1).Value("Native XLS");

                    document.Save();

                    sheet = document.Sheets.Single(candidate => candidate.Name == "SamePath");
                    sheet.Cell(1, 2).Value("After reopen");
                    document.Save();
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell firstCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCell secondCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 2);
                Assert.Equal("Native XLS", Assert.IsType<string>(firstCell.Value));
                Assert.Equal("After reopen", Assert.IsType<string>(secondCell.Value));
            } finally {
                TryDelete(xlsPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCompleteBofRecordsAndActualWorkbookStreamSize() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Biff");
                    sheet.Cell(1, 1).Value("BIFF8 BOF");

                    document.Save(xlsOutputPath);
                }

                IReadOnlyList<byte[]> bofPayloads = GetBiffRecordPayloads(xlsOutputPath, 0x0809);
                Assert.Equal(2, bofPayloads.Count);
                Assert.All(bofPayloads, payload => {
                    Assert.Equal(16, payload.Length);
                    Assert.Equal((ushort)0x0600, ReadUInt16(payload, 0));
                    Assert.Equal(1, payload[8] & 1); // Written on Windows, which the format asks for.
                    Assert.Equal(6, payload[12]); // Needs BIFF8 to be read.
                });
                Assert.Equal((ushort)0x0005, ReadUInt16(bofPayloads[0], 2));
                Assert.Equal((ushort)0x0010, ReadUInt16(bofPayloads[1], 2));

                byte[] fileBytes = File.ReadAllBytes(xlsOutputPath);
                Assert.Equal(4096U, ReadUInt32(fileBytes, 56));
                CompoundDirectoryEntry workbookEntry = Assert.Single(
                    ReadFirstCompoundDirectorySector(fileBytes),
                    entry => string.Equals(entry.Name, "Workbook", StringComparison.OrdinalIgnoreCase));
                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.True(result.Workbook.Worksheets.Count > 0);

                byte[] workbookStream = ReadCompoundStream(fileBytes, "Workbook");
                Assert.Equal(
                    checked((ulong)GetBiffContentLength(workbookStream, expectedEndOfFileRecords: result.Workbook.Worksheets.Count + 1)),
                    workbookEntry.StreamSize);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_LoadedAutoSaveWorkbookDoesNotCopyOpenXmlPackageOverXlsOnDispose() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("CopyBack");
                    sheet.Cell(1, 1).Value("OpenXML source");
                    document.Save();
                }

                using (ExcelDocument document = ExcelDocument.Load(openXmlPath, new OfficeIMO.Excel.ExcelLoadOptions { PersistenceMode = OfficeIMO.OfficeDocumentPersistenceMode.SaveOnDispose })) {
                    ExcelSheet sheet = document.Sheets.Single();
                    sheet.Cell(1, 1).Value("Native XLS target");
                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsCell cell = Assert.Single(Assert.Single(result.Workbook.Worksheets).Cells, item => item.Row == 1 && item.Column == 1);
                Assert.Equal("Native XLS target", Assert.IsType<string>(cell.Value));

                using ExcelDocument sourceDocument = ExcelDocument.Load(openXmlPath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
                ExcelSheet sourceSheet = Assert.Single(sourceDocument.Sheets);
                Assert.True(sourceSheet.TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? sourceValue));
                Assert.Equal("OpenXML source", sourceValue!.Text);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeStreamSave_DisablesAutoSaveCopyBackOnDispose() {
            using var stream = new MemoryStream();

            using (ExcelDocument document = ExcelDocument.Create(stream, new OfficeIMO.Excel.ExcelCreateOptions { PersistenceMode = OfficeIMO.OfficeDocumentPersistenceMode.SaveOnDispose })) {
                ExcelSheet sheet = document.AddSheet("StreamXls");
                sheet.Cell(1, 1).Value("Native stream XLS");

                document.Save(stream, ExcelFileFormat.Xls);
            }

            AssertLegacyXlsStreamCell(stream, 1, 1, "Native stream XLS");
        }

        [Fact]
        public void LegacyXls_NativeSave_PreservesUnchangedChartWorkbookWithoutLossOptIn() {
            string sourcePath = Path.Combine(
                GetTestsProjectRoot(),
                "Documents",
                "LegacyXlsCorpus",
                "excel-com-generated",
                "objects.xls");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using ExcelDocument document = ExcelDocument.Load(sourcePath);
                Assert.True(document.SourceFormat == ExcelFileFormat.Xls);
                Assert.Single(document.Sheets.SelectMany(sheet => sheet.Charts));
                Assert.NotEmpty(document.LegacyXlsChartSheets);

                document.Save(xlsOutputPath);
                using ExcelDocument saved = ExcelDocument.Load(xlsOutputPath);
                Assert.Equal(document.LegacyXlsChartSheets.Count, saved.LegacyXlsChartSheets.Count);
                Assert.True(OfficeIMO.Core.Internal.OfficeCompoundFileReader.TryRead(File.ReadAllBytes(sourcePath), out OfficeIMO.Core.Internal.OfficeCompoundFile? before, out string? error), error);
                Assert.True(OfficeIMO.Core.Internal.OfficeCompoundFileReader.TryRead(File.ReadAllBytes(xlsOutputPath), out OfficeIMO.Core.Internal.OfficeCompoundFile? after, out error), error);
                foreach (var stream in before!.Streams.Where(item => !item.Key.Equals("Workbook", StringComparison.OrdinalIgnoreCase)))
                    Assert.Equal(stream.Value, after!.Streams[stream.Key]);
            } finally {
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_PreservesImportedVbaProjectAndWritesWorkbookMarker() {
            byte[] workbookStream = LegacyXlsTestWorkbookBuilder.CreateMinimalWorkbookStream();
            byte[] vbaPayload = { 0x01, 0x00, 0x4d, 0x41, 0x43, 0x52, 0x4f };
            byte[] compound = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFileWithVbaProjectPayload(
                workbookStream,
                vbaPayload);

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(compound));
            Assert.True(document.SourceFormat == ExcelFileFormat.Xls);
            Assert.Empty(document.LegacyXlsUnsupportedFeatures);
            XlsCompoundFeatureRecord feature = Assert.Single(document.LegacyXlsCompoundFeatures);
            Assert.Equal(XlsCompoundFeatureRecordKind.VbaProject, feature.Kind);
            ExcelSheet sheet = Assert.Single(document.Sheets);
            sheet.Cell(1, 1).Value("Edited with VBA preserved");

            using var conversionOutput = new MemoryStream(new byte[] { 7, 8, 9 }, writable: true);
            OfficeConversionException conversionException = Assert.Throws<OfficeConversionException>(() =>
                document.Save(conversionOutput, new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }));
            Assert.Contains(nameof(ExcelSaveOptions.LossPolicy), conversionException.Message);
            Assert.Equal(new byte[] { 7, 8, 9 }, conversionOutput.ToArray());

            using var output = new MemoryStream();
            // The marker is written when the whole workbook is, not when its original records are kept.
            document.Save(output, new ExcelSaveOptions { Format = ExcelFileFormat.Xls, SafePreflight = true });
            byte[] savedBytes = output.ToArray();

            Assert.Equal(vbaPayload, ReadCompoundStream(savedBytes, "_VBA_PROJECT_CUR/VBA/dir"));
            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(savedBytes));
            result.EnsureNoImportErrors();
            Assert.True(result.Workbook.HasVbaProjectMarker);
            Assert.Contains(result.CompoundFeatures, item => item.Kind == XlsCompoundFeatureRecordKind.VbaProject);
            LegacyXlsCell cell = Assert.Single(Assert.Single(result.Workbook.Worksheets).Cells,
                item => item.Row == 1 && item.Column == 1);
            Assert.Equal("Edited with VBA preserved", Assert.IsType<string>(cell.Value));
        }

        [Fact]
        public void LegacyXls_NativeSave_StillBlocksImportedOleObjectsWithoutExplicitOptIn() {
            byte[] workbookStream = LegacyXlsTestWorkbookBuilder.CreateMinimalWorkbookStream();
            byte[] olePayload = { 0x01, 0x4f, 0x4c, 0x45 };
            byte[] compound = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFileWithOleObjectPayload(
                workbookStream,
                olePayload);

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(compound));
            Assert.Contains(document.LegacyXlsCompoundFeatures,
                feature => feature.Kind == XlsCompoundFeatureRecordKind.OleObject);
            using var output = new MemoryStream(new byte[] { 1, 2, 3, 4 }, writable: true);

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.Save(output, new ExcelSaveOptions { Format = ExcelFileFormat.Xls, SafePreflight = true }));

            Assert.Contains(nameof(ExcelSaveOptions.LossPolicy), exception.Message);
            Assert.Equal(new byte[] { 1, 2, 3, 4 }, output.ToArray());

            using var allowedOutput = new MemoryStream();
            document.Save(allowedOutput, new ExcelSaveOptions {
                Format = ExcelFileFormat.Xls, SafePreflight = true, LossPolicy = OfficeLossPolicy.Report
            });
            Assert.Equal(
                olePayload,
                ReadCompoundStream(allowedOutput.ToArray(), "ObjectPool/OLEPackage/\u0001Ole10Native"));
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksLegacyDigitalSignaturesByDefault() {
            byte[] workbookStream = LegacyXlsTestWorkbookBuilder.CreateMinimalWorkbookStream();
            byte[] compound = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFileWithDigitalSignatureStream(workbookStream);
            byte[] signatureStream = ReadCompoundStream(compound, "_signatures");

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(compound));
            Assert.Contains(document.LegacyXlsUnsupportedFeatures,
                feature => feature.Kind == XlsUnsupportedFeatureKind.DigitalSignature);
            Assert.Contains(document.LegacyXlsCompoundFeatures,
                feature => feature.Kind == XlsCompoundFeatureRecordKind.DigitalSignature);
            using var blockedOutput = new MemoryStream(new byte[] { 4, 3, 2, 1 }, writable: true);

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.Save(blockedOutput, ExcelFileFormat.Xls));

            Assert.Contains("DigitalSignature", exception.Message);
            Assert.Equal(new byte[] { 4, 3, 2, 1 }, blockedOutput.ToArray());

            using var allowedOutput = new MemoryStream();
            document.Save(allowedOutput, ExcelFileFormat.Xls, new ExcelSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            });
            Assert.Equal(
                signatureStream,
                ReadCompoundStream(allowedOutput.ToArray(), "_signatures"));
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetLayoutMetadata() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Layout");
                    sheet.Cell(1, 1).Value("Merged header");
                    sheet.Cell(2, 2).Value(12.5d);
                    sheet.Cell(3, 1).Value("Hidden row marker");
                    sheet.Range("A1:C1").Merge();
                    sheet.DefaultColumnWidth(ExcelColumnWidth.Characters(11d));
                    sheet.DefaultRowHeight(OfficeIMO.OfficeLength.Points(18.5d),hidden: true);
                    sheet.ColumnWidth(2, ExcelColumnWidth.Characters(12.5d));
                    sheet.ColumnOutline(2, 2, collapsed: true);
                    sheet.ColumnHidden(3, true);
                    sheet.RowHeight(2, OfficeIMO.OfficeLength.Points(21d));
                    sheet.RowOutline(2, 1, collapsed: true);
                    sheet.RowHidden(3, true);
                    sheet.View.Freeze(2, 1);
                    sheet.View.ShowGridlines = false;
                    sheet.View.ShowRowColumnHeadings = false;
                    sheet.View.ShowZeros = false;
                    sheet.View.RightToLeft = true;
                    sheet.View.ZoomScale = 125;
                    sheet.View.ZoomScaleNormal = 90;
                    sheet.View.Kind = ExcelWorksheetViewKind.PageBreakPreview;
                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.SheetView sheetView = GetWorksheetPartByName(package, sheet.Name).Worksheet
                            .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetViews>()!
                            .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetView>()!;
                        sheetView.ShowFormulas = true;
                        sheetView.DefaultGridColor = false;
                        sheetView.ColorId = 22U;
                        sheetView.ShowOutlineSymbols = false;
                        sheetView.TabSelected = true;
                        sheetView.TopLeftCell = "D6";
                        sheetView.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Pane>()!.State = DocumentFormat.OpenXml.Spreadsheet.PaneStateValues.FrozenSplit;
                    });
                }

                using ExcelDocument loaded = ExcelDocument.Load(xlsOutputPath);
                ExcelSheet loadedSheet = loaded.Sheets.Single();

                Assert.True(loaded.SourceFormat == ExcelFileFormat.Xls);
                Assert.Equal(ExcelColumnWidth.Characters(11d), loadedSheet.DefaultColumnWidth);
                Assert.Equal(OfficeIMO.OfficeLength.Points(18.5d), loadedSheet.DefaultRowHeight);
                Assert.True(loadedSheet.DefaultRowsHidden);

                ExcelMergedRangeInfo merge = Assert.Single(loadedSheet.GetMergedRanges());
                Assert.Equal("A1:C1", merge.A1Range);
                Assert.Equal(1, merge.StartRow);
                Assert.Equal(3, merge.EndColumn);

                ExcelColumnInfo widthColumn = Assert.Single(loadedSheet.GetColumnDefinitions(), column => column.StartIndex == 2 && column.EndIndex == 2);
                Assert.Equal(12.5d, (widthColumn.Width?.CharacterCount));
                Assert.Equal((byte?)2, widthColumn.OutlineLevel);
                Assert.True(widthColumn.Collapsed);

                ExcelColumnInfo hiddenColumn = Assert.Single(loadedSheet.GetColumnDefinitions(), column => column.StartIndex == 3 && column.EndIndex == 3);
                Assert.True(hiddenColumn.Hidden);

                ExcelRowInfo heightRow = Assert.Single(loadedSheet.GetRowDefinitions(), row => row.Index == 2);
                Assert.Equal(21d, (heightRow.Height?.ToPoints()));
                Assert.True(heightRow.CustomHeight);
                Assert.Equal((byte?)1, heightRow.OutlineLevel);
                Assert.True(heightRow.Collapsed);

                ExcelRowInfo hiddenRow = Assert.Single(loadedSheet.GetRowDefinitions(), row => row.Index == 3);
                Assert.True(hiddenRow.Hidden);

                ExcelWorksheetViewInfo view = loadedSheet.View.Inspect();
                Assert.True(view.HasPane);
                Assert.Equal(2, view.FrozenRowCount);
                Assert.Equal(1, view.FrozenColumnCount);
                Assert.False(view.ShowGridlines);
                Assert.False(loadedSheet.View.ShowRowColumnHeadings);
                Assert.False(loadedSheet.View.ShowZeros);
                Assert.True(view.RightToLeft);
                Assert.Equal(125U, view.ZoomScale);
                Assert.Equal(90U, view.ZoomScaleNormal);
                Assert.Equal(125U, loadedSheet.View.ZoomScale);
                Assert.Equal("pageBreakPreview", view.View);
                DocumentFormat.OpenXml.Spreadsheet.SheetView loadedSheetView = loadedSheet.SdkWorksheetPart().Worksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetViews>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetView>()!;
                DocumentFormat.OpenXml.Spreadsheet.Pane loadedPane = loadedSheetView.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Pane>()!;
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PaneStateValues.FrozenSplit, loadedPane.State!.Value);
                Assert.True(loadedSheetView.ShowFormulas!.Value);
                Assert.False(loadedSheetView.DefaultGridColor!.Value);
                Assert.Equal(22U, loadedSheetView.ColorId!.Value);
                Assert.False(loadedSheetView.ShowOutlineSymbols!.Value);
                Assert.True(loadedSheetView.TabSelected!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.SheetViewValues.PageBreakPreview, loadedSheetView.View!.Value);
                Assert.Equal(90U, loadedSheetView.ZoomScaleNormal!.Value);
                Assert.Equal("D6", loadedSheetView.TopLeftCell!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesPageLayoutView() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("PageLayout");
                    sheet.Cell(1, 1).Value("Page layout view");
                    sheet.View.ZoomScale = 115;
                    sheet.View.ZoomScaleNormal = 100;
                    sheet.View.Kind = ExcelWorksheetViewKind.PageLayout;
                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.DoesNotContain(result.Workbook.UnsupportedFeatures, feature => feature.RecordType == 0x088b);
                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.True(legacySheet.PageLayoutView);
                Assert.Equal(115U, legacySheet.PageLayoutZoomScale);
                XlsSheetFutureMetadataRecord pageLayoutMetadata = Assert.Single(
                    legacySheet.FutureMetadataRecords,
                    record => record.Kind == XlsWorkbookMetadataKind.PageLayoutView);
                Assert.True(pageLayoutMetadata.HasMatchingFutureRecordHeader);
                Assert.Equal((ushort)0x0005, pageLayoutMetadata.HeaderFlags);
                Assert.Equal(4, pageLayoutMetadata.BodyByteCount);

                ExcelSheet loadedSheet = result.Document.Sheets.Single();
                ExcelWorksheetViewInfo view = loadedSheet.View.Inspect();
                Assert.Equal("pageLayout", view.View);
                Assert.Equal(115U, view.ZoomScale);
                Assert.Equal(100U, view.ZoomScaleNormal);

                using ExcelDocument normalLoaded = ExcelDocument.Load(xlsOutputPath);
                ExcelWorksheetViewInfo normalView = normalLoaded.Sheets.Single().View.Inspect();
                Assert.Equal("pageLayout", normalView.View);
                Assert.Equal(115U, normalView.ZoomScale);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetTabColor() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("TabColor");
                    sheet.Cell(1, 1).Value("Tab color");
                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.Worksheet worksheet = GetWorksheetPartByName(package, sheet.Name).Worksheet;
                        DocumentFormat.OpenXml.Spreadsheet.SheetProperties sheetProperties =
                            worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()
                            ?? worksheet.InsertAt(new DocumentFormat.OpenXml.Spreadsheet.SheetProperties(), 0);
                        sheetProperties.TabColor = new DocumentFormat.OpenXml.Spreadsheet.TabColor {
                            Rgb = "FF336699"
                        };
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.True(legacySheet.TabColorIndex.HasValue);
                XlsSheetFutureMetadataRecord sheetExtensionMetadata = Assert.Single(
                    legacySheet.FutureMetadataRecords,
                    record => record.Kind == XlsWorkbookMetadataKind.SheetExtension);
                Assert.True(sheetExtensionMetadata.HasMatchingFutureRecordHeader);
                Assert.Equal(8, sheetExtensionMetadata.BodyByteCount);

                DocumentFormat.OpenXml.Spreadsheet.SheetProperties projectedProperties = result.Document.Sheets.Single()
                    .SdkWorksheetPart()
                    .Worksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()!;
                Assert.Equal("FF336699", projectedProperties.TabColor!.Rgb!.Value);

                using ExcelDocument normalLoaded = ExcelDocument.Load(xlsOutputPath);
                DocumentFormat.OpenXml.Spreadsheet.SheetProperties normalProperties = normalLoaded.Sheets.Single()
                    .SdkWorksheetPart()
                    .Worksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()!;
                Assert.Equal("FF336699", normalProperties.TabColor!.Rgb!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSplitPanes() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Split");
                    sheet.Cell(1, 1).Value("Split pane");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.Worksheet worksheet = GetWorksheetPartByName(package, sheet.Name).Worksheet;
                        DocumentFormat.OpenXml.Spreadsheet.SheetViews sheetViews = worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetViews>() ?? worksheet.InsertAt(new DocumentFormat.OpenXml.Spreadsheet.SheetViews(), 0);
                        DocumentFormat.OpenXml.Spreadsheet.SheetView sheetView = sheetViews.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetView>() ?? sheetViews.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.SheetView { WorkbookViewId = 0U });
                        sheetView.RemoveAllChildren<DocumentFormat.OpenXml.Spreadsheet.Pane>();
                        sheetView.PrependChild(new DocumentFormat.OpenXml.Spreadsheet.Pane {
                            State = DocumentFormat.OpenXml.Spreadsheet.PaneStateValues.Split,
                            HorizontalSplit = 1200D,
                            VerticalSplit = 900D,
                            TopLeftCell = "C5",
                            ActivePane = DocumentFormat.OpenXml.Spreadsheet.PaneValues.BottomRight
                        });
                        worksheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.NotNull(legacySheet.SplitPane);
                Assert.Equal((ushort)1200, legacySheet.SplitPane!.HorizontalSplit);
                Assert.Equal((ushort)900, legacySheet.SplitPane.VerticalSplit);
                Assert.Equal((ushort)4, legacySheet.SplitPane.TopRow);
                Assert.Equal((ushort)2, legacySheet.SplitPane.LeftColumn);
                Assert.Equal((byte)0, legacySheet.SplitPane.ActivePane);

                DocumentFormat.OpenXml.Spreadsheet.Pane projectedPane = result.Document.Sheets.Single().SdkWorksheetPart().Worksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetViews>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetView>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Pane>()!;
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PaneStateValues.Split, projectedPane.State!.Value);
                Assert.Equal(1200D, projectedPane.HorizontalSplit!.Value);
                Assert.Equal(900D, projectedPane.VerticalSplit!.Value);
                Assert.Equal("C5", projectedPane.TopLeftCell!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PaneValues.BottomRight, projectedPane.ActivePane!.Value);

                using ExcelDocument normalLoaded = ExcelDocument.Load(xlsOutputPath);
                DocumentFormat.OpenXml.Spreadsheet.Pane normalPane = normalLoaded.Sheets.Single().SdkWorksheetPart().Worksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetViews>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetView>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Pane>()!;
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PaneStateValues.Split, normalPane.State!.Value);
                Assert.Equal("C5", normalPane.TopLeftCell!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookAndWorksheetCodeNames() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("CodeNames");
                    sheet.Cell(1, 1).Value("Code name metadata");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.Workbook workbook = package.WorkbookPart!.Workbook;
                        DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties workbookProperties =
                            workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties>()
                            ?? new DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties();
                        if (workbookProperties.Parent == null) {
                            DocumentFormat.OpenXml.Spreadsheet.Sheets? sheets = workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Sheets>();
                            if (sheets != null) {
                                workbook.InsertBefore(workbookProperties, sheets);
                            } else {
                                workbook.Append(workbookProperties);
                            }
                        }

                        workbookProperties.CodeName = "ThisWorkbook";

                        DocumentFormat.OpenXml.Spreadsheet.Worksheet worksheet = GetWorksheetPartByName(package, sheet.Name).Worksheet;
                        DocumentFormat.OpenXml.Spreadsheet.SheetProperties sheetProperties =
                            worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()
                            ?? new DocumentFormat.OpenXml.Spreadsheet.SheetProperties();
                        if (sheetProperties.Parent == null) {
                            worksheet.InsertAt(sheetProperties, 0);
                        }

                        sheetProperties.CodeName = "MetadataSheet";
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.Equal("ThisWorkbook", result.Workbook.CodeName);
                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal("MetadataSheet", legacySheet.CodeName);
                Assert.Equal(1, result.ImportReport.WorkbookCodeNames["ThisWorkbook"]);
                Assert.Equal(1, result.ImportReport.WorksheetCodeNames["MetadataSheet"]);

                using var projected = SdkPackageSnapshot.Open(result.Document);
                DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties projectedWorkbookProperties =
                    projected.WorkbookPart.Workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties>()!;
                Assert.Equal("ThisWorkbook", projectedWorkbookProperties.CodeName!.Value);
                DocumentFormat.OpenXml.Spreadsheet.SheetProperties projectedSheetProperties =
                    projected.WorkbookPart.WorksheetParts.Single().Worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()!;
                Assert.Equal("MetadataSheet", projectedSheetProperties.CodeName!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSheetTabIds() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet summary = document.AddSheet("Summary");
                    ExcelSheet data = document.AddSheet("Data");
                    summary.Cell(1, 1).Value("Tab id source");
                    data.Cell(1, 1).Value(42d);

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.Sheet[] sheets =
                            package.WorkbookPart!.Workbook.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().ToArray();
                        sheets[0].SheetId = 7U;
                        sheets[1].SheetId = 9U;
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.NotNull(result.Workbook.SheetTabIds);
                Assert.Equal(new ushort[] { 7, 9 }, result.Workbook.SheetTabIds!.TabIds);

                uint[] projectedSheetIds = result.Document.SdkWorkbookPart().Workbook.Sheets!
                    .Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>()
                    .Select(sheet => sheet.SheetId!.Value)
                    .ToArray();
                Assert.Equal(new uint[] { 7U, 9U }, projectedSheetIds);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCalculationSettings() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Calc");
                    sheet.Cell(1, 1).Value("Calculation settings");
                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        package.WorkbookPart!.Workbook.Append(new DocumentFormat.OpenXml.Spreadsheet.CalculationProperties {
                            CalculationMode = DocumentFormat.OpenXml.Spreadsheet.CalculateModeValues.AutoNoTable,
                            IterateCount = 42U,
                            FullPrecision = false,
                            ReferenceMode = DocumentFormat.OpenXml.Spreadsheet.ReferenceModeValues.R1C1,
                            IterateDelta = 0.005d,
                            Iterate = true,
                            CalculationOnSave = true
                        });
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.Equal(7, result.Workbook.CalculationSettings.Records.Count);
                Assert.Equal(LegacyXlsCalculationMode.AutomaticExceptTables, result.Workbook.CalculationSettings.Mode);
                Assert.Equal((short)42, result.Workbook.CalculationSettings.IterationCount);
                Assert.False(result.Workbook.CalculationSettings.FullPrecision!.Value);
                Assert.False(result.Workbook.CalculationSettings.A1ReferenceMode!.Value);
                Assert.Equal(0.005d, result.Workbook.CalculationSettings.Delta!.Value);
                Assert.True(result.Workbook.CalculationSettings.IterationEnabled!.Value);
                Assert.True(result.Workbook.CalculationSettings.RecalculateBeforeSave!.Value);

                DocumentFormat.OpenXml.Spreadsheet.CalculationProperties projectedProperties = result.Document.SdkWorkbookPart().Workbook
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.CalculationProperties>()!;
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.CalculateModeValues.AutoNoTable, projectedProperties.CalculationMode!.Value);
                Assert.Equal(42U, projectedProperties.IterateCount!.Value);
                Assert.False(projectedProperties.FullPrecision!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.ReferenceModeValues.R1C1, projectedProperties.ReferenceMode!.Value);
                Assert.Equal(0.005d, projectedProperties.IterateDelta!.Value);
                Assert.True(projectedProperties.Iterate!.Value);
                Assert.True(projectedProperties.CalculationOnSave!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetFullCalculationOnLoad() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("SheetCalc");
                    sheet.Cell(1, 1).Value("Sheet recalc");
                    SaveAfterPackageEdit(document, xlsOutputPath, package =>
                        GetWorksheetPartByName(package, sheet.Name).Worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.SheetCalculationProperties {
                            FullCalculationOnLoad = true
                        }));
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorksheet worksheet = result.Workbook.Worksheets[0];
                Assert.True(worksheet.FullCalculationOnLoad.GetValueOrDefault());
                Assert.Contains(worksheet.MetadataRecords, record => record.Kind == LegacyXlsWorksheetMetadataKind.Uncalced);

                DocumentFormat.OpenXml.Spreadsheet.SheetCalculationProperties projectedProperties = result.Document.Sheets[0]
                    .SdkWorksheetPart()
                    .Worksheet!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetCalculationProperties>()!;
                Assert.NotNull(projectedProperties);
                Assert.True(projectedProperties.FullCalculationOnLoad!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetPhoneticSettings() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Phonetic");
                    sheet.Cell(1, 1).Value("Worksheet phonetic defaults");
                    SaveAfterPackageEdit(document, xlsOutputPath, package =>
                        GetWorksheetPartByName(package, sheet.Name).Worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.PhoneticProperties {
                            FontId = 0U,
                            Type = DocumentFormat.OpenXml.Spreadsheet.PhoneticValues.Hiragana,
                            Alignment = DocumentFormat.OpenXml.Spreadsheet.PhoneticAlignmentValues.Center
                        }));
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = result.Workbook.Worksheets[0];
                LegacyXlsPhoneticSettings settings = Assert.IsType<LegacyXlsPhoneticSettings>(worksheet.PhoneticSettings);
                Assert.Equal((ushort)0, settings.FontId);
                Assert.Equal(LegacyXlsPhoneticType.Hiragana, settings.Type);
                Assert.Equal(LegacyXlsPhoneticAlignment.Center, settings.Alignment);
                Assert.Empty(settings.Ranges);
                Assert.Contains(worksheet.MetadataRecords, record => record.Kind == LegacyXlsWorksheetMetadataKind.PhoneticSettings);

                DocumentFormat.OpenXml.Spreadsheet.PhoneticProperties projectedProperties = result.Document.Sheets[0]
                    .SdkWorksheetPart()
                    .Worksheet!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.PhoneticProperties>()!;
                Assert.NotNull(projectedProperties);
                Assert.Equal(0U, projectedProperties.FontId!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PhoneticValues.Hiragana, projectedProperties.Type!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PhoneticAlignmentValues.Center, projectedProperties.Alignment!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookOptions() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Options");
                    sheet.Cell(1, 1).Value("Workbook options");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.Workbook workbook = package.WorkbookPart!.Workbook;
                        DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties workbookProperties =
                            workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties>()
                            ?? new DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties();
                        if (workbookProperties.Parent == null) {
                            DocumentFormat.OpenXml.Spreadsheet.Sheets? sheets = workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Sheets>();
                            if (sheets != null) {
                                workbook.InsertBefore(workbookProperties, sheets);
                            } else {
                                workbook.Append(workbookProperties);
                            }
                        }

                        workbookProperties.BackupFile = true;
                        workbookProperties.SaveExternalLinkValues = false;
                        workbookProperties.ShowObjects = DocumentFormat.OpenXml.Spreadsheet.ObjectDisplayValues.None;
                        workbookProperties.ShowBorderUnselectedTables = false;
                        workbookProperties.RefreshAllConnections = true;
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.True(result.Workbook.SaveBackup!.Value);
                Assert.True(result.Workbook.DoNotSaveExternalLinkValues!.Value);
                Assert.Equal((ushort)2, result.Workbook.HiddenObjectsMode!.Value);
                Assert.True(result.Workbook.HideBordersForInactiveTables!.Value);
                Assert.True(result.Workbook.HasRefreshAllMarker);

                DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties projectedProperties = result.Document.SdkWorkbookPart().Workbook
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties>()!;
                Assert.True(projectedProperties.BackupFile!.Value);
                Assert.False(projectedProperties.SaveExternalLinkValues!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.ObjectDisplayValues.None, projectedProperties.ShowObjects!.Value);
                Assert.False(projectedProperties.ShowBorderUnselectedTables!.Value);
                Assert.True(projectedProperties.RefreshAllConnections!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Theory]
        [InlineData(null, null)]
        [InlineData(ExcelPaperSize.A4, null)]
        [InlineData(null, OfficePageOrientation.Portrait)]
        [InlineData(ExcelPaperSize.A4, OfficePageOrientation.Landscape)]
        public void LegacyXls_NativeSave_KeepsPaperSizeAndOrientationAsSetOrUnset(ExcelPaperSize? paperSize, OfficePageOrientation? orientation) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Print");
            sheet.Cell(1, 1).Value("Printable sheet");
            // Margins alone also write the record that holds the paper size and orientation.
            sheet.PageSetup.Margins(OfficeLength.Inches(0.7d), OfficeLength.Inches(0.7d), OfficeLength.Inches(0.75d), OfficeLength.Inches(0.75d), OfficeLength.Inches(0.3d), OfficeLength.Inches(0.3d));
            if (paperSize.HasValue) sheet.PageSetup.PaperSize = paperSize;
            if (orientation.HasValue) sheet.PageSetup.Orientation = orientation;

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

            ExcelSheetPageSetup setup = loaded.Sheets.Single().PageSetup;
            Assert.Equal(paperSize, setup.PaperSize);
            Assert.Equal(orientation, setup.Orientation);
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesPageSetupAndPrintMetadata() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Print");
                    sheet.Cell(1, 1).Value("Printable sheet");
                    sheet.Cell(20, 5).Value(42d);
                    sheet.PageSetup.Margins(OfficeLength.Inches(0.25d), OfficeLength.Inches(0.35d), OfficeLength.Inches(0.45d), OfficeLength.Inches(0.55d), OfficeLength.Inches(0.2d), OfficeLength.Inches(0.25d));
                    sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
                    sheet.PageSetup.FitToWidth = 1U; sheet.PageSetup.FitToHeight = 0U; sheet.PageSetup.Scale = 90U; sheet.PageSetup.PageOrder = ExcelPageOrder.OverThenDown;
                    sheet.PageSetup.PrintGridLines = true; sheet.PageSetup.PrintHeadings = true; sheet.PageSetup.HorizontalCentered = true; sheet.PageSetup.VerticalCentered = false;
                    sheet.PageSetup.Header.Left.Text = "Left header";
                    sheet.PageSetup.Header.Center.Text = "Page &P";
                    sheet.PageSetup.Header.Right.Text = "Right header";
                    sheet.PageSetup.Footer.Left.Text = "Left footer";
                    sheet.PageSetup.Footer.Center.Text = "Generated";
                    sheet.PageSetup.Footer.Right.Text = "Page &P of &N";
                    sheet.AddManualRowPageBreak(10);
                    sheet.AddManualColumnPageBreak(3);

                    document.Save(xlsOutputPath);
                }

                using ExcelDocument loaded = ExcelDocument.Load(xlsOutputPath);
                ExcelSheet loadedSheet = loaded.Sheets.Single();

                Assert.True(loaded.SourceFormat == ExcelFileFormat.Xls);

                ExcelSheetPageSetup pageSetup = loadedSheet.PageSetup;
                Assert.Equal(OfficePageOrientation.Landscape, pageSetup.Orientation);
                Assert.Equal(1U, pageSetup.FitToWidth);
                Assert.Equal(0U, pageSetup.FitToHeight);
                Assert.Equal(90U, pageSetup.Scale);
                Assert.Equal(ExcelPageOrder.OverThenDown, pageSetup.PageOrder);
                Assert.NotNull(pageSetup.Margins);
                Assert.Equal(0.25d, pageSetup.Margins!.Left.ToInches(), 6);
                Assert.Equal(0.35d, pageSetup.Margins.Right.ToInches(), 6);
                Assert.Equal(0.45d, pageSetup.Margins.Top.ToInches(), 6);
                Assert.Equal(0.55d, pageSetup.Margins.Bottom.ToInches(), 6);
                Assert.Equal(0.2d, pageSetup.Margins.HeaderDistance.ToInches(), 6);
                Assert.Equal(0.25d, pageSetup.Margins.FooterDistance.ToInches(), 6);

                ExcelSheetPageSetup printOptions = loadedSheet.PageSetup;
                Assert.True(printOptions.PrintGridLines);
                Assert.True(printOptions.PrintHeadings);
                Assert.True(printOptions.HorizontalCentered);
                Assert.False(printOptions.VerticalCentered);

                ExcelSheet.ExcelHeaderFooterInfo headerFooter = loadedSheet.GetHeaderFooter();
                Assert.Equal("Left header", headerFooter.HeaderLeft);
                Assert.Equal("Page &P", headerFooter.HeaderCenter);
                Assert.Equal("Right header", headerFooter.HeaderRight);
                Assert.Equal("Left footer", headerFooter.FooterLeft);
                Assert.Equal("Generated", headerFooter.FooterCenter);
                Assert.Equal("Page &P of &N", headerFooter.FooterRight);

                Assert.Equal(new[] { 10 }, loadedSheet.GetManualRowPageBreaks());
                Assert.Equal(new[] { 3 }, loadedSheet.GetManualColumnPageBreaks());
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_KeepsHeaderAndFooterPicturesWithTheirText() {
            byte[] logo = HeaderFooterEscapesTestImage();
            // Noise doesn't compress, so this image needs several records.
            var random = new Random(7);
            var noise = new OfficeRasterImage(120, 90);
            for (int y = 0; y < noise.Height; y++) {
                for (int x = 0; x < noise.Width; x++) noise.SetPixel(x, y, OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
            }
            byte[] photo = OfficePngWriter.Encode(noise);
            Assert.True(photo.Length > 2 * 8224);
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet report = document.AddSheet("Report");
            report.Cell(1, 1).Value("Totals");
            byte[] onSheet = OfficePngWriter.Encode(new OfficeRasterImage(3, 2));
            report.AddImage("C3:D6", onSheet, new ExcelImageOptions { ContentType = "image/png" });
            report.PageSetup.Header.Left.Text = "R&&Contoso && Sons";
            report.PageSetup.Header.Right.Text = "Page &P of &N";
            report.PageSetup.Header.Right.Image(photo, width: OfficeLength.Points(60d), height: OfficeLength.Points(45d));
            report.PageSetup.Footer.Center.Text = "Confidential";
            report.PageSetup.Footer.Center.Image(logo, width: OfficeLength.Points(24d), height: OfficeLength.Points(18d));
            ExcelSheet second = document.AddSheet("Second");
            second.Cell(1, 1).Value("More");
            second.SetLegacyComment(1, 1, "Checked", "Reviewer", visible: false, anchor: null);
            second.PageSetup.Header.Center.Image(logo, width: OfficeLength.Points(36d), height: OfficeLength.Points(27d));

            // Saving without accepting any loss succeeds.
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

            ExcelSheet.ExcelHeaderFooterInfo saved = report.GetHeaderFooter(), read = loaded.Sheets[0].GetHeaderFooter();
            Assert.Equal((saved.HeaderLeft, saved.HeaderCenter, saved.HeaderRight), (read.HeaderLeft, read.HeaderCenter, read.HeaderRight));
            Assert.Equal((saved.FooterLeft, saved.FooterCenter, saved.FooterRight), (read.FooterLeft, read.FooterCenter, read.FooterRight));
            AssertPicture(photo, 60d, 45d, read.HeaderRightImage);
            AssertPicture(logo, 24d, 18d, read.FooterCenterImage);
            Assert.Null(read.HeaderLeftImage);
            Assert.Equal(onSheet, Assert.Single(loaded.Sheets[0].Images).ToBytes());
            AssertPicture(logo, 36d, 27d, loaded.Sheets[1].GetHeaderFooter().HeaderCenterImage);
            Assert.Equal("Checked", Assert.Single(loaded.Sheets[1].GetComments()).Text);

            static void AssertPicture(byte[] bytes, double width, double height, ExcelHeaderFooterImageInfo? picture) {
                Assert.NotNull(picture);
                Assert.Equal(bytes, picture!.Bytes);
                Assert.Equal(width, picture.Width.ToPoints(), 3);
                Assert.Equal(height, picture.Height.ToPoints(), 3);
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void LegacyXls_NativeSave_ReportsAFirstPagePictureAndKeepsAllText(bool differentFirstPage) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Totals");
            sheet.PageSetup.Header.Center.Text = "Every page";
            sheet.PageSetup.Footer.Left.Image(HeaderFooterEscapesTestImage());
            sheet.PageSetup.FirstPageHeader.Center.Text = "&GCover && more";
            // The text stays in the file while it is switched off.
            sheet.PageSetup.DifferentFirstPage = differentFirstPage;

            Assert.Throws<OfficeConversionException>(() => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report })));

            ExcelSheet.ExcelHeaderFooterInfo read = loaded.Sheets.Single().GetHeaderFooter();
            Assert.Equal("Every page", read.HeaderCenter);
            Assert.Equal("Cover && more", read.FirstHeaderCenter);
            Assert.NotNull(read.FooterLeftImage);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void LegacyXls_NativeSave_KeepsAPictureNamedByItsLongCode(bool textFirst) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            if (textFirst) sheet.PageSetup.Header.Left.Text = "&[Picture] Contoso";
            sheet.PageSetup.Header.Left.Image(HeaderFooterEscapesTestImage());
            if (!textFirst) sheet.PageSetup.Header.Left.Text = "&[Picture] Contoso";
            // Files hold only the short code, so Excel shows the picture in the .xlsx file too.
            Assert.Equal("&G Contoso", sheet.GetHeaderFooter().HeaderLeft);

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

            ExcelSheet.ExcelHeaderFooterInfo read = loaded.Sheets.Single().GetHeaderFooter();
            Assert.Equal("&G Contoso", read.HeaderLeft);
            Assert.Equal(HeaderFooterEscapesTestImage(), read.HeaderLeftImage?.Bytes);
        }

        [Fact]
        public void LegacyXls_Load_AMissingHeaderPictureDoesNotMoveTheNextOne() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            byte[] logo = HeaderFooterEscapesTestImage();
            sheet.PageSetup.Header.Left.Image(logo);
            sheet.PageSetup.Header.Center.Image(logo);
            sheet.PageSetup.Header.Right.Image(OfficePngWriter.Encode(new OfficeRasterImage(3, 2)));
            byte[] xls = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            // Only the center picture keeps its name, and it refers to an image the file doesn't have.
            int[] names = Find(0x80, 0x83, 0x06, 0, 0, 0), images = Find(0x04, 0x41).Where(offset => xls.AsSpan(offset + 3, 3).SequenceEqual(new byte[3])).ToArray();
            Assert.Equal((3, 3), (names.Length, images.Length));
            xls[names[0]] = xls[names[2]] = 0x81;
            xls[images[1] + 2] = 99;

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xls));

            ExcelSheet.ExcelHeaderFooterInfo read = loaded.Sheets[0].GetHeaderFooter();
            Assert.NotNull(read.HeaderLeftImage);
            Assert.Null(read.HeaderCenterImage);
            Assert.NotNull(read.HeaderRightImage);

            int[] Find(params byte[] pattern) => Enumerable.Range(0, xls.Length - pattern.Length).Where(offset => pattern.AsSpan().SequenceEqual(xls.AsSpan(offset, pattern.Length))).ToArray();
        }

        [Theory]
        [InlineData("cropleft=\"32768f\"", true)]
        [InlineData("grayscale=\"t\"", true)]
        [InlineData("chromakey=\"white\"", true)]
        [InlineData("cropleft=\"0\" gain=\"65536f\"", false)]
        public void LegacyXls_NativeSave_ReportsACroppedOrRecoloredHeaderPicture(string attributes, bool reported) {
            string filePath = Path.Combine(_directoryWithFiles, "HeaderPictureEffects" + Guid.NewGuid().ToString("N") + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Report").PageSetup.Header.Left.Image(HeaderFooterEscapesTestImage());
                document.Save();
            }
            string id = GetSingleVmlImageRelationshipId(filePath);
            ReplaceFirstVmlPart(filePath, $"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"><v:shape id=\"LH\" style=\"width:24pt;height:18pt\"><v:imagedata o:relid=\"{id}\" {attributes}/></v:shape></xml>");

            using ExcelDocument loaded = ExcelDocument.Load(filePath);
            Exception? refused = Record.Exception(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

            Assert.Equal(reported, refused is OfficeConversionException);
            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report })));
            Assert.NotNull(saved.Sheets[0].GetHeaderFooter().HeaderLeftImage);
        }

        [Fact]
        public void LegacyXls_HeaderPicturesBeyondTheDrawingLimitAreReported() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.PageSetup.Header.Left.Image(HeaderFooterEscapesTestImage());

            Assert.Throws<NotSupportedException>(() => LegacyXlsHeaderFooterPictureWriter.Create(sheet, images: null, shapeIdBase: 0));
        }

        [Fact]
        public void LegacyXls_PageLayoutRecordWithTheViewSwitchedOffIsANormalView() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("View");
            sheet.Cell(1, 1).Value("Normal view");
            sheet.View.Kind = ExcelWorksheetViewKind.PageLayout;
            byte[] xls = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            // Excel writes this record for every worksheet, with the first bit of its last field cleared for a normal view.
            int record = xls.AsSpan().IndexOf(new byte[] { 0x8b, 0x08, 0x10, 0x00, 0x8b, 0x08 });
            Assert.True(record > 0);
            xls[record + 4 + 14] &= 0xfe;

            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xls));

            Assert.Equal(ExcelWorksheetViewKind.Normal, loaded.Sheets.Single().View.Kind);
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xls)]
        [InlineData(ExcelFileFormat.Xlsb)]
        public void FormulaWithoutAResultIsStillCalculatedForPagesAfterARowIsInsertedAboveIt(ExcelFileFormat format) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Formulas");
            sheet.CellFormula(1, 1, "1200+34");
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = format })));

            loaded.Sheets.Single().InsertRows(1);

            Assert.Contains("1234", OfficeIMO.Pdf.PdfReadDocument.Open(OfficeIMO.Excel.Pdf.ExcelPdfConverterExtensions.ToPdf(loaded).ToBytes()).ExtractText(), StringComparison.Ordinal);
            // The next save keeps the missing result too.
            using ExcelDocument again = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = format })));
            Assert.Equal(1234d, again.Sheets.Single().EvaluateUncachedFormulaDisplayValues(1, 1, 5, 5).Values[(2, 1)]);
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xls)]
        [InlineData(ExcelFileFormat.Xlsb)]
        public void FormulasSavedWithoutAResultAreCalculatedForDrawingAndEmptyResultsAreKept(ExcelFileFormat format) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Formulas");
            sheet.Cell(1, 1).Value(20d);
            sheet.CellFormula(2, 1, "A1+1");
            sheet.CellFormula(3, 1, "A2*2");
            sheet.CellFormula(4, 1, "NA()");
            sheet.SetArrayFormula("A5:A5", "SUM(A1:A1)");
            sheet.CellFormula(6, 1, "CELL(\"filename\",A1)");

            byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = format });
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(saved));
            var (values, unsupported) = loaded.Sheets.Single().EvaluateUncachedFormulaDisplayValues(1, 1, 10, 10);

            Assert.Equal("A6", Assert.Single(unsupported));
            Assert.Equal(21d, values[(2, 1)]);
            Assert.Equal(42d, values[(3, 1)]);
            Assert.Equal("#N/A", values[(4, 1)]);
            Assert.Equal(20d, values[(5, 1)]);
            Assert.Equal(saved, loaded.ToBytes(new ExcelSaveOptions { Format = format }));

            using ExcelDocument empty = ExcelDocument.Create();
            ExcelSheet calculated = empty.AddSheet("Empty");
            calculated.CellFormula(1, 1, "\"\"");
            empty.Calculate();
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(empty.ToBytes(new ExcelSaveOptions { Format = format })));
            Assert.Empty(reloaded.Sheets.Single().EvaluateUncachedFormulaDisplayValues(1, 1, 10, 10).Values);
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksManualRowPageBreaksOutsideBiff8LimitsBeforeWriting() {
            AssertNativeXlsSaveNotSupportedAfterPackageEdit("manual row page breaks outside BIFF8 worksheet limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Out-of-range row break");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.AppendChild(new OpenXmlRowBreaks(
                    new OpenXmlBreak {
                        Id = 65536U,
                        Min = 0U,
                        Max = 255U,
                        ManualPageBreak = true
                    }) {
                    Count = 1U,
                    ManualBreakCount = 1U
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksManualColumnPageBreaksOutsideBiff8LimitsBeforeWriting() {
            AssertNativeXlsSaveNotSupportedAfterPackageEdit("manual column page breaks outside BIFF8 worksheet limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Out-of-range column break");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.AppendChild(new OpenXmlColumnBreaks(
                    new OpenXmlBreak {
                        Id = 257U,
                        Min = 0U,
                        Max = 65535U,
                        ManualPageBreak = true
                    }) {
                    Count = 1U,
                    ManualBreakCount = 1U
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksTerminalManualColumnPageBreakBeforeWriting() {
            AssertNativeXlsSaveNotSupportedAfterPackageEdit("manual column page breaks outside BIFF8 worksheet limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Terminal column break");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.AppendChild(new OpenXmlColumnBreaks(
                    new OpenXmlBreak {
                        Id = 256U,
                        Min = 0U,
                        Max = 65535U,
                        ManualPageBreak = true
                    }) {
                    Count = 1U,
                    ManualBreakCount = 1U
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetOptionsAndGridSetMetadata() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Options");
                    sheet.Cell(1, 1).Value("Worksheet options");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.Worksheet worksheet = GetWorksheetPartByName(package, sheet.Name).Worksheet!;
                        DocumentFormat.OpenXml.Spreadsheet.SheetProperties? sheetProperties = worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>();
                        if (sheetProperties == null) {
                            sheetProperties = new DocumentFormat.OpenXml.Spreadsheet.SheetProperties();
                            worksheet.InsertAt(sheetProperties, 0);
                        }

                        sheetProperties.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.OutlineProperties {
                            ApplyStyles = true,
                            SummaryBelow = false,
                            SummaryRight = true
                        });
                        sheetProperties.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.PageSetupProperties {
                            FitToPage = true
                        });
                        worksheet.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.PrintOptions {
                            GridLines = true,
                            GridLinesSet = false
                        });
                        worksheet.Save();
                    });
                }

                using (LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath)) {
                    result.EnsureNoImportErrors();
                    Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                    LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                    Assert.True(legacySheet.ApplyOutlineStyles);
                    Assert.False(legacySheet.SummaryRowsBelow);
                    Assert.True(legacySheet.SummaryColumnsRightWhenLeftToRight);
                    Assert.True(legacySheet.PageSetup!.FitToPage);
                    Assert.True(legacySheet.PageSetup.PrintGridLines);
                    Assert.False(legacySheet.GridSet);
                    Assert.Contains(legacySheet.MetadataRecords, record => record.Kind == LegacyXlsWorksheetMetadataKind.SheetOptions);
                    Assert.Contains(legacySheet.MetadataRecords, record => record.Kind == LegacyXlsWorksheetMetadataKind.GridSet);
                }

                using ExcelDocument loaded = ExcelDocument.Load(xlsOutputPath);
                ExcelSheet loadedSheet = loaded.Sheets.Single();
                DocumentFormat.OpenXml.Spreadsheet.Worksheet loadedWorksheet = loadedSheet.SdkWorksheetPart().Worksheet!;
                DocumentFormat.OpenXml.Spreadsheet.OutlineProperties loadedOutline = loadedWorksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.OutlineProperties>()!;
                DocumentFormat.OpenXml.Spreadsheet.PageSetupProperties loadedPageSetupProperties = loadedWorksheet
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetProperties>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.PageSetupProperties>()!;
                DocumentFormat.OpenXml.Spreadsheet.PrintOptions loadedPrintOptions = loadedWorksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.PrintOptions>()!;

                Assert.True(loaded.SourceFormat == ExcelFileFormat.Xls);
                Assert.True(loadedOutline.ApplyStyles!.Value);
                Assert.False(loadedOutline.SummaryBelow!.Value);
                Assert.True(loadedOutline.SummaryRight!.Value);
                Assert.True(loadedPageSetupProperties.FitToPage!.Value);
                Assert.True(loadedPrintOptions.GridLines!.Value);
                Assert.False(loadedPrintOptions.GridLinesSet!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesHeaderFooterVariants() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Variants");
                    sheet.Cell(1, 1).Value("Header/footer variants");
                    sheet.PageSetup.Header.Center.Text = "Odd header";
                    sheet.PageSetup.Footer.Right.Text = "Odd footer";
                    sheet.PageSetup.AlignHeaderFooterWithMargins = false;
                    sheet.PageSetup.ScaleHeaderFooterWithDocument = false;
                    sheet.PageSetup.FirstPageHeader.Left.Text = "First left";
                    sheet.PageSetup.FirstPageFooter.Center.Text = "First footer";
                    sheet.PageSetup.EvenPageHeader.Right.Text = "Even right";
                    sheet.PageSetup.EvenPageFooter.Left.Text = "Even footer";

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.NotNull(legacySheet.PageSetup);
                Assert.Equal("&COdd header", legacySheet.PageSetup!.HeaderText);
                Assert.Equal("&ROdd footer", legacySheet.PageSetup.FooterText);
                Assert.Equal("&LFirst left", legacySheet.PageSetup.FirstHeaderText);
                Assert.Equal("&CFirst footer", legacySheet.PageSetup.FirstFooterText);
                Assert.Equal("&REven right", legacySheet.PageSetup.EvenHeaderText);
                Assert.Equal("&LEven footer", legacySheet.PageSetup.EvenFooterText);
                Assert.True(legacySheet.PageSetup.DifferentFirstHeaderFooter);
                Assert.True(legacySheet.PageSetup.DifferentOddEvenHeaderFooter);
                Assert.False(legacySheet.PageSetup.ScaleHeaderFooterWithDocument);
                Assert.False(legacySheet.PageSetup.AlignHeaderFooterWithMargins);

                using ExcelDocument loaded = ExcelDocument.Load(xlsOutputPath);
                ExcelSheet.ExcelHeaderFooterInfo headerFooter = loaded.Sheets.Single().GetHeaderFooter();
                Assert.Equal("Odd header", headerFooter.HeaderCenter);
                Assert.Equal("Odd footer", headerFooter.FooterRight);
                Assert.Equal("First left", headerFooter.FirstHeaderLeft);
                Assert.Equal("First footer", headerFooter.FirstFooterCenter);
                Assert.Equal("Even right", headerFooter.EvenHeaderRight);
                Assert.Equal("Even footer", headerFooter.EvenFooterLeft);
                Assert.True(headerFooter.DifferentFirstPage);
                Assert.True(headerFooter.DifferentOddAndEvenPages);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSheetVisibility() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet visible = document.AddSheet("Visible");
                    visible.Cell(1, 1).Value("Visible");

                    ExcelSheet hidden = document.AddSheet("Hidden");
                    hidden.Cell(1, 1).Value("Hidden");
                    hidden.Hidden(true);

                    ExcelSheet veryHidden = document.AddSheet("VeryHidden");
                    veryHidden.Cell(1, 1).Value("VeryHidden");
                    veryHidden.VeryHidden(true);

                    document.Save(xlsOutputPath);
                }

                using ExcelDocument loaded = ExcelDocument.Load(xlsOutputPath);

                ExcelSheet visibleSheet = loaded.Sheets.Single(sheet => sheet.Name == "Visible");
                ExcelSheet hiddenSheet = loaded.Sheets.Single(sheet => sheet.Name == "Hidden");
                ExcelSheet veryHiddenSheet = loaded.Sheets.Single(sheet => sheet.Name == "VeryHidden");

                Assert.False(visibleSheet.Hidden);
                Assert.False(visibleSheet.VeryHidden);
                Assert.True(hiddenSheet.Hidden);
                Assert.False(hiddenSheet.VeryHidden);
                Assert.True(veryHiddenSheet.Hidden);
                Assert.True(veryHiddenSheet.VeryHidden);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesActiveWorkbookWindow() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    document.AddSheet("First").Cell(1, 1).Value("First");
                    document.AddSheet("Second").Cell(1, 1).Value("Second");
                    document.AddSheet("Third").Cell(1, 1).Value("Third");
                    document.ActiveSheet(document.GetSheet("Third"));
                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.WorkbookView workbookView = package.WorkbookPart!.Workbook
                            .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.BookViews>()!
                            .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookView>()!;
                        workbookView.XWindow = 123;
                        workbookView.YWindow = 234;
                        workbookView.WindowWidth = 6000U;
                        workbookView.WindowHeight = 5000U;
                        workbookView.Visibility = DocumentFormat.OpenXml.Spreadsheet.VisibilityValues.Hidden;
                        workbookView.Minimized = true;
                        workbookView.ShowHorizontalScroll = false;
                        workbookView.ShowVerticalScroll = false;
                        workbookView.ShowSheetTabs = false;
                        workbookView.TabRatio = 725U;
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbookWindow window = Assert.Single(result.Workbook.Windows);
                Assert.Equal((short)123, window.HorizontalPositionTwips);
                Assert.Equal((short)234, window.VerticalPositionTwips);
                Assert.Equal((short)6000, window.WidthTwips);
                Assert.Equal((short)5000, window.HeightTwips);
                Assert.True(window.Hidden);
                Assert.True(window.Minimized);
                Assert.False(window.VeryHidden);
                Assert.Equal((ushort)2, window.ActiveSheetIndex);
                Assert.Equal((ushort)2, window.FirstVisibleSheetTabIndex);
                Assert.Equal((ushort)1, window.SelectedSheetTabCount);
                Assert.False(window.HorizontalScrollBarVisible);
                Assert.False(window.VerticalScrollBarVisible);
                Assert.False(window.SheetTabsVisible);
                Assert.Equal((ushort)725, window.SheetTabRatio);

                using var projected = SdkPackageSnapshot.Open(result.Document);
                DocumentFormat.OpenXml.Spreadsheet.WorkbookView projectedView = projected.WorkbookPart.Workbook
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.BookViews>()!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookView>()!;
                Assert.Equal(123, projectedView.XWindow!.Value);
                Assert.Equal(234, projectedView.YWindow!.Value);
                Assert.Equal(6000U, projectedView.WindowWidth!.Value);
                Assert.Equal(5000U, projectedView.WindowHeight!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.VisibilityValues.Hidden, projectedView.Visibility!.Value);
                Assert.True(projectedView.Minimized!.Value);
                Assert.Equal(2U, projectedView.ActiveTab!.Value);
                Assert.Equal(2U, projectedView.FirstSheet!.Value);
                Assert.False(projectedView.ShowHorizontalScroll!.Value);
                Assert.False(projectedView.ShowVerticalScroll!.Value);
                Assert.False(projectedView.ShowSheetTabs!.Value);
                Assert.Equal(725U, projectedView.TabRatio!.Value);

                bool[] selectedTabs = result.Document.Sheets
                    .Select(sheet => projected.Worksheet(sheet.Name).Worksheet
                        .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetViews>()!
                        .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetView>()!
                        .TabSelected!.Value)
                    .ToArray();
                Assert.Equal(new[] { false, false, true }, selectedTabs);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesNumberFormats() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Formats");
                    sheet.Cell(1, 1).Value(44562d);
                    sheet.Cell(1, 1).NumberFormat("yyyy-mm-dd");
                    sheet.Cell(2, 1).Value(new DateTime(2026, 1, 2));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);

                LegacyXlsCell customDateCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat customDateFormat = workbook.CellFormats[customDateCell.StyleIndex];
                Assert.Equal("yyyy-mm-dd", customDateFormat.NumberFormatCode);
                Assert.False(customDateFormat.IsBuiltInNumberFormat);
                Assert.True(customDateFormat.IsDateLike);
                Assert.Contains(workbook.NumberFormats, format => format.FormatId == customDateFormat.NumberFormatId && format.FormatCode == "yyyy-mm-dd");

                LegacyXlsCell builtInDateCell = Assert.Single(worksheet.Cells, cell => cell.Row == 2 && cell.Column == 1);
                LegacyXlsCellFormat builtInDateFormat = workbook.CellFormats[builtInDateCell.StyleIndex];
                Assert.Equal((ushort)14, builtInDateFormat.NumberFormatId);
                Assert.True(builtInDateFormat.IsBuiltInNumberFormat);
                Assert.True(builtInDateFormat.IsDateLike);
                Assert.DoesNotContain(workbook.NumberFormats, format => format.FormatId == 14);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesBasicCellFontStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Fonts");
                    sheet.Cell(1, 1).Value(12.345d);
                    sheet.Cell(1, 1)
                        .NumberFormat("0.00")
                        .Bold()
                        .Italic()
                        .Underline()
                        .FontFamily("Consolas")
                        .Color(global::OfficeIMO.OfficeColor.Parse("#123456"));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell styledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[styledCell.StyleIndex];
                Assert.True(cellFormat.ApplyFont);
                Assert.Equal("0.00", cellFormat.NumberFormatCode);

                LegacyXlsFont font = GetLegacyFont(workbook, cellFormat.FontIndex);
                Assert.Equal("Consolas", font.Name);
                Assert.True(font.Bold);
                Assert.True(font.Italic);
                Assert.True(font.Underline);
                Assert.True(workbook.TryResolveColor(font.ColorIndex, out string? fontColor));
                Assert.Equal("FF123456", fontColor);

                ExcelCellStyleInfo projectedStyle = result.Document.Sheets[0].Cell(1, 1).GetStyle();
                Assert.True(projectedStyle.Bold);
                Assert.True(projectedStyle.Italic);
                Assert.True(projectedStyle.Underline);
                Assert.Equal("Consolas", projectedStyle.FontFamily);
                Assert.Equal("FF123456", projectedStyle.FontColorArgb);
                Assert.Equal("0.00", projectedStyle.NumberFormatCode);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCellFontFamilyAndCharset() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("FontBytes");
                    sheet.Cell(1, 1).Value("Font bytes");
                    sheet.Cell(1, 1).FontFamily("Arial");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var openXmlFont = new DocumentFormat.OpenXml.Spreadsheet.Font(
                            new DocumentFormat.OpenXml.Spreadsheet.FontName { Val = "Arial" },
                            new DocumentFormat.OpenXml.Spreadsheet.FontFamilyNumbering { Val = 2 });
                        var charset = new DocumentFormat.OpenXml.OpenXmlUnknownElement(string.Empty, "charset", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                        charset.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("val", string.Empty, "238"));
                        openXmlFont.AppendChild(charset);
                        stylesheet.Fonts!.Append(openXmlFont);
                        stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

                        var format = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        format.FontId = stylesheet.Fonts.Count!.Value - 1U;
                        format.ApplyFont = true;
                        stylesheet.CellFormats.Append(format);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell styledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[styledCell.StyleIndex];
                LegacyXlsFont font = GetLegacyFont(workbook, cellFormat.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.Equal((byte)2, font.Family);
                Assert.Equal((byte)238, font.CharacterSet);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCellFontVerticalTextAlignment() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("FontEscapement");
                    sheet.Cell(1, 1).Value("Superscript");
                    sheet.Cell(1, 1).FontFamily("Arial");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var openXmlFont = new DocumentFormat.OpenXml.Spreadsheet.Font(
                            new DocumentFormat.OpenXml.Spreadsheet.FontName { Val = "Arial" },
                            new DocumentFormat.OpenXml.Spreadsheet.VerticalTextAlignment { Val = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentRunValues.Superscript });
                        stylesheet.Fonts!.Append(openXmlFont);
                        stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

                        var format = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        format.FontId = stylesheet.Fonts.Count!.Value - 1U;
                        format.ApplyFont = true;
                        stylesheet.CellFormats.Append(format);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell styledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[styledCell.StyleIndex];
                LegacyXlsFont font = GetLegacyFont(workbook, cellFormat.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.Equal(LegacyXlsFontEscapement.Superscript, font.Escapement);

                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                DocumentFormat.OpenXml.Spreadsheet.Font projectedFont = projectedStylesheet.Fonts!.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().ElementAt((int)projectedFormat.FontId!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentRunValues.Superscript, projectedFont.VerticalTextAlignment!.Val!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCellFontOptionFlags() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("FontOptionFlags");
                    sheet.Cell(1, 1).Value("Option flags");
                    sheet.Cell(1, 1).FontFamily("Arial");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var openXmlFont = new DocumentFormat.OpenXml.Spreadsheet.Font(
                            new DocumentFormat.OpenXml.Spreadsheet.FontName { Val = "Arial" },
                            new DocumentFormat.OpenXml.Spreadsheet.Outline(),
                            new DocumentFormat.OpenXml.Spreadsheet.Shadow(),
                            new DocumentFormat.OpenXml.Spreadsheet.Condense(),
                            new DocumentFormat.OpenXml.Spreadsheet.Extend());
                        stylesheet.Fonts!.Append(openXmlFont);
                        stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

                        var format = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        format.FontId = stylesheet.Fonts.Count!.Value - 1U;
                        format.ApplyFont = true;
                        stylesheet.CellFormats.Append(format);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell styledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[styledCell.StyleIndex];
                LegacyXlsFont font = GetLegacyFont(workbook, cellFormat.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.True(font.Outline);
                Assert.True(font.Shadow);
                Assert.True(font.Condense);
                Assert.True(font.Extend);

                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                DocumentFormat.OpenXml.Spreadsheet.Font projectedFont = projectedStylesheet.Fonts!.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().ElementAt((int)projectedFormat.FontId!.Value);
                Assert.NotNull(projectedFont.Outline);
                Assert.NotNull(projectedFont.Shadow);
                Assert.NotNull(projectedFont.Condense);
                Assert.NotNull(projectedFont.Extend);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCellFontUnderlineStyle() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("UnderlineStyle");
                    sheet.Cell(1, 1).Value("Double underline");
                    sheet.Cell(1, 1).FontFamily("Arial");

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var openXmlFont = new DocumentFormat.OpenXml.Spreadsheet.Font(
                            new DocumentFormat.OpenXml.Spreadsheet.FontName { Val = "Arial" },
                            new DocumentFormat.OpenXml.Spreadsheet.Underline { Val = DocumentFormat.OpenXml.Spreadsheet.UnderlineValues.Double });
                        stylesheet.Fonts!.Append(openXmlFont);
                        stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

                        var format = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        format.FontId = stylesheet.Fonts.Count!.Value - 1U;
                        format.ApplyFont = true;
                        stylesheet.CellFormats.Append(format);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell styledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[styledCell.StyleIndex];
                LegacyXlsFont font = GetLegacyFont(workbook, cellFormat.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.Equal((byte)0x02, font.UnderlineStyle);

                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                DocumentFormat.OpenXml.Spreadsheet.Font projectedFont = projectedStylesheet.Fonts!.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().ElementAt((int)projectedFormat.FontId!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.UnderlineValues.Double, projectedFont.Underline!.Val!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesBasicCellFillStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Fills");
                    sheet.Cell(1, 1).Value("Filled");
                    sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell filledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[filledCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? foregroundColor));
                Assert.Equal("FFABCDEF", foregroundColor);
                Assert.True(workbook.TryResolveColor(cellFormat.FillBackgroundColorIndex, out string? backgroundColor));
                Assert.Equal("FFABCDEF", backgroundColor);

                ExcelCellStyleInfo projectedStyle = result.Document.Sheets[0].Cell(1, 1).GetStyle();
                Assert.Equal("FFABCDEF", projectedStyle.FillColorArgb);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesPatternedCellFillStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("PatternFills");
                    sheet.Cell(1, 1).Value("Patterned");
                    sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#EEEEEE"));

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var patternedFill = new DocumentFormat.OpenXml.Spreadsheet.Fill(new DocumentFormat.OpenXml.Spreadsheet.PatternFill {
                            PatternType = DocumentFormat.OpenXml.Spreadsheet.PatternValues.DarkGrid,
                            ForegroundColor = new DocumentFormat.OpenXml.Spreadsheet.ForegroundColor { Rgb = "FF123456" },
                            BackgroundColor = new DocumentFormat.OpenXml.Spreadsheet.BackgroundColor { Rgb = "FFABCDEF" }
                        });
                        stylesheet.Fills!.Append(patternedFill);
                        stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                        var patternedFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        patternedFormat.FillId = stylesheet.Fills.Count!.Value - 1;
                        patternedFormat.ApplyFill = true;
                        stylesheet.CellFormats.Append(patternedFormat);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell filledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[filledCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)9, cellFormat.FillPattern);
                Assert.True(workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? foregroundColor));
                Assert.Equal("FF123456", foregroundColor);
                Assert.True(workbook.TryResolveColor(cellFormat.FillBackgroundColorIndex, out string? backgroundColor));
                Assert.Equal("FFABCDEF", backgroundColor);

                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                DocumentFormat.OpenXml.Spreadsheet.Fill projectedFill = projectedStylesheet.Fills!.Elements<DocumentFormat.OpenXml.Spreadsheet.Fill>().ElementAt((int)projectedFormat.FillId!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.PatternValues.DarkGrid, projectedFill.PatternFill!.PatternType!.Value);
                Assert.Equal("FF123456", projectedFill.PatternFill.ForegroundColor!.Rgb!.Value);
                Assert.Equal("FFABCDEF", projectedFill.PatternFill.BackgroundColor!.Rgb!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesBasicCellAlignmentStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Alignment");
                    sheet.Cell(1, 1).Value("Wrapped text");
                    sheet.Cell(1, 1).HorizontalAlignment(ExcelHorizontalAlignment.Center);
                    sheet.Cell(1, 1).VerticalAlignment(ExcelVerticalAlignment.Bottom);
                    sheet.Cell(1, 1).WrapText();
                    sheet.Cell(2, 1).Value("Top aligned text");
                    sheet.Cell(2, 1).VerticalAlignment(ExcelVerticalAlignment.Top);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell alignedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[alignedCell.StyleIndex];
                Assert.True(cellFormat.ApplyAlignment);
                Assert.Equal((byte)2, cellFormat.HorizontalAlignment);
                Assert.Equal((byte)2, cellFormat.VerticalAlignment);
                Assert.True(cellFormat.WrapText);
                LegacyXlsCell topAlignedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 2 && cell.Column == 1);
                LegacyXlsCellFormat topAlignedCellFormat = workbook.CellFormats[topAlignedCell.StyleIndex];
                Assert.True(topAlignedCellFormat.ApplyAlignment);
                Assert.Equal((byte)0, topAlignedCellFormat.VerticalAlignment);

                ExcelCellStyleInfo projectedStyle = result.Document.Sheets[0].Cell(1, 1).GetStyle();
                Assert.Equal("center", projectedStyle.HorizontalAlignmentToken);
                Assert.Equal("bottom", projectedStyle.VerticalAlignmentToken);
                Assert.True(projectedStyle.WrapText);
                ExcelCellStyleInfo topProjectedStyle = result.Document.Sheets[0].Cell(2, 1).GetStyle();
                Assert.Equal("top", topProjectedStyle.VerticalAlignmentToken);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExtendedCellAlignmentStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Alignment");
                    sheet.Cell(1, 1).Value("Extended alignment");
                    sheet.Cell(1, 1).HorizontalAlignment(ExcelHorizontalAlignment.Right);

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var alignedFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        alignedFormat.Alignment = new DocumentFormat.OpenXml.Spreadsheet.Alignment {
                            Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Right,
                            Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Center,
                            TextRotation = 45U,
                            Indent = 3U,
                            ShrinkToFit = true,
                            ReadingOrder = 2U
                        };
                        alignedFormat.ApplyAlignment = true;
                        stylesheet.CellFormats.Append(alignedFormat);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell alignedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[alignedCell.StyleIndex];
                Assert.True(cellFormat.ApplyAlignment);
                Assert.Equal((byte)3, cellFormat.HorizontalAlignment);
                Assert.Equal((byte)1, cellFormat.VerticalAlignment);
                Assert.Equal((byte)45, cellFormat.TextRotation);
                Assert.Equal((byte)3, cellFormat.Indent);
                Assert.True(cellFormat.ShrinkToFit);
                Assert.Equal((byte)2, cellFormat.ReadingOrder);

                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                Assert.True(projectedFormat.ApplyAlignment!.Value);
                Assert.NotNull(projectedFormat.Alignment);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Right, projectedFormat.Alignment!.Horizontal!.Value);
                Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Center, projectedFormat.Alignment.Vertical!.Value);
                Assert.Equal(45U, projectedFormat.Alignment.TextRotation!.Value);
                Assert.Equal(3U, projectedFormat.Alignment.Indent!.Value);
                Assert.True(projectedFormat.Alignment.ShrinkToFit!.Value);
                Assert.Equal(2U, projectedFormat.Alignment.ReadingOrder!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesBasicCellBorderStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Borders");
                    sheet.Cell(1, 1).Value("Bordered");
                    sheet.Cell(1, 1)
                        .FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"))
                        .Border(ExcelBorderStyle.Thin, global::OfficeIMO.OfficeColor.Parse("#654321"))
                        .DiagonalBorder(ExcelBorderStyle.Dotted, global::OfficeIMO.OfficeColor.Parse("#123456"), diagonalUp: true, diagonalDown: true);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell borderedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[borderedCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? fillColor));
                Assert.Equal("FFABCDEF", fillColor);
                Assert.True(cellFormat.ApplyBorder);
                Assert.NotNull(cellFormat.Border);
                LegacyXlsBorder border = cellFormat.Border!;
                Assert.Equal((byte)1, border.LeftStyle);
                Assert.Equal((byte)1, border.RightStyle);
                Assert.Equal((byte)1, border.TopStyle);
                Assert.Equal((byte)1, border.BottomStyle);
                Assert.Equal((byte)4, border.DiagonalStyle);
                Assert.True(border.DiagonalUp);
                Assert.True(border.DiagonalDown);
                Assert.True(workbook.TryResolveColor(border.LeftColorIndex, out string? leftColor));
                Assert.Equal("FF654321", leftColor);
                Assert.True(workbook.TryResolveColor(border.RightColorIndex, out string? rightColor));
                Assert.Equal("FF654321", rightColor);
                Assert.True(workbook.TryResolveColor(border.TopColorIndex, out string? topColor));
                Assert.Equal("FF654321", topColor);
                Assert.True(workbook.TryResolveColor(border.BottomColorIndex, out string? bottomColor));
                Assert.Equal("FF654321", bottomColor);
                Assert.True(workbook.TryResolveColor(border.DiagonalColorIndex, out string? diagonalColor));
                Assert.Equal("FF123456", diagonalColor);

                ExcelCellStyleInfo projectedStyle = result.Document.Sheets[0].Cell(1, 1).GetStyle();
                Assert.Equal("FFABCDEF", projectedStyle.FillColorArgb);
                Assert.NotNull(projectedStyle.Border);
                Assert.Equal("thin", projectedStyle.Border!.Left!.Style);
                Assert.Equal("FF654321", projectedStyle.Border.Left.ColorArgb);
                Assert.Equal("thin", projectedStyle.Border.Right!.Style);
                Assert.Equal("FF654321", projectedStyle.Border.Right.ColorArgb);
                Assert.Equal("thin", projectedStyle.Border.Top!.Style);
                Assert.Equal("FF654321", projectedStyle.Border.Top.ColorArgb);
                Assert.Equal("thin", projectedStyle.Border.Bottom!.Style);
                Assert.Equal("FF654321", projectedStyle.Border.Bottom.ColorArgb);
                Assert.Equal("dotted", projectedStyle.Border.Diagonal!.Style);
                Assert.Equal("FF123456", projectedStyle.Border.Diagonal.ColorArgb);
                Assert.True(projectedStyle.Border.DiagonalUp);
                Assert.True(projectedStyle.Border.DiagonalDown);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesAutomaticBorderColorWhenOpenXmlBorderOmitsColor() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("AutoBorder");
                    sheet.Cell(1, 1).Value("Automatic border");
                    sheet.Cell(1, 1).Border(ExcelBorderStyle.Thin);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell borderedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsBorder? border = workbook.CellFormats[borderedCell.StyleIndex].Border;
                Assert.NotNull(border);
                Assert.Equal((byte)1, border.LeftStyle);
                Assert.Equal((byte)1, border.RightStyle);
                Assert.Equal((byte)1, border.TopStyle);
                Assert.Equal((byte)1, border.BottomStyle);
                Assert.Equal((ushort)0x0040, border.LeftColorIndex);
                Assert.Equal((ushort)0x0040, border.RightColorIndex);
                Assert.Equal((ushort)0x0040, border.TopColorIndex);
                Assert.Equal((ushort)0x0040, border.BottomColorIndex);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesCellProtectionStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Protection");
                    sheet.Cell(1, 1).Value("Unlocked hidden formula");
                    sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var protectedFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        protectedFormat.Protection = new DocumentFormat.OpenXml.Spreadsheet.Protection {
                            Locked = false,
                            Hidden = true
                        };
                        protectedFormat.ApplyProtection = true;
                        stylesheet.CellFormats.Append(protectedFormat);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell protectedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[protectedCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(cellFormat.ApplyProtection);
                Assert.False(cellFormat.Locked);
                Assert.True(cellFormat.FormulaHidden);

                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                Assert.True(projectedFormat.ApplyProtection!.Value);
                Assert.NotNull(projectedFormat.Protection);
                Assert.False(projectedFormat.Protection!.Locked!.Value);
                Assert.True(projectedFormat.Protection.Hidden!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesQuotePrefixStyles() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("QuotePrefix");
                    sheet.Cell(1, 1).Value("00123");
                    sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var quotePrefixFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        quotePrefixFormat.QuotePrefix = true;
                        stylesheet.CellFormats.Append(quotePrefixFormat);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell quotePrefixedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[quotePrefixedCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(cellFormat.QuotePrefix);
                Assert.False(cellFormat.ApplyProtection);

                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                DocumentFormat.OpenXml.Spreadsheet.Stylesheet projectedStylesheet = result.Document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                DocumentFormat.OpenXml.Spreadsheet.CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                Assert.True(projectedFormat.QuotePrefix!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksGradientFillBeforeWriting() {
            AssertNativeXlsSaveNotSupportedAfterPackageEdit("gradient fills", (document, sheet) => {
                sheet.Cell(1, 1).Value("Gradient");
                sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
            }, (package, worksheetPart) => {

                DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                var gradientFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                var gradientFill = new DocumentFormat.OpenXml.Spreadsheet.Fill(
                    new DocumentFormat.OpenXml.Spreadsheet.GradientFill(
                        new DocumentFormat.OpenXml.Spreadsheet.GradientStop(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FFFF0000" }) { Position = 0D },
                        new DocumentFormat.OpenXml.Spreadsheet.GradientStop(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF00FF00" }) { Position = 1D }) {
                        Degree = 45D
                    });

                stylesheet.Fills!.Append(gradientFill);
                stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                gradientFormat.FillId = stylesheet.Fills.Count!.Value - 1;
                gradientFormat.ApplyFill = true;
                stylesheet.CellFormats.Append(gradientFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                stylesheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesThemeOrTintFillColors() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("ThemeColor");
                    sheet.Cell(1, 1).Value("Theme color");
                    sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        OpenXmlWorksheetPart worksheetPart = GetWorksheetPartByName(package, sheet.Name);
                        DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                        uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                        DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                        var themedFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                        var themedFill = new DocumentFormat.OpenXml.Spreadsheet.Fill(new DocumentFormat.OpenXml.Spreadsheet.PatternFill {
                            PatternType = DocumentFormat.OpenXml.Spreadsheet.PatternValues.Solid,
                            ForegroundColor = new DocumentFormat.OpenXml.Spreadsheet.ForegroundColor {
                                Theme = 1U,
                                Tint = 0.4D
                            },
                            BackgroundColor = new DocumentFormat.OpenXml.Spreadsheet.BackgroundColor {
                                Indexed = 64U
                            }
                        });

                        stylesheet.Fills!.Append(themedFill);
                        stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                        themedFormat.FillId = stylesheet.Fills.Count!.Value - 1;
                        themedFormat.ApplyFill = true;
                        stylesheet.CellFormats.Append(themedFormat);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                        stylesheet.Save();
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell themedCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[themedCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? foregroundColor));
                Assert.Equal("FF5774A4", foregroundColor);

                ExcelCellStyleInfo projectedStyle = result.Document.Sheets[0].Cell(1, 1).GetStyle();
                Assert.Equal("FF5774A4", projectedStyle.FillColorArgb);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksStyleExtensionPayloadsBeforeWriting() {
            AssertNativeXlsSaveNotSupportedAfterPackageEdit("cell-format style extension payloads", (document, sheet) => {
                sheet.Cell(1, 1).Value("Style extension");
                sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
            }, (package, worksheetPart) => {

                DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                DocumentFormat.OpenXml.Spreadsheet.CellFormat baseFormat = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)baseStyleIndex);
                var extensionFormat = (DocumentFormat.OpenXml.Spreadsheet.CellFormat)baseFormat.CloneNode(true);
                extensionFormat.Append(new DocumentFormat.OpenXml.Spreadsheet.ExtensionList(new DocumentFormat.OpenXml.Spreadsheet.Extension {
                    Uri = "{00000000-0000-0000-0000-000000000001}"
                }));

                stylesheet.CellFormats.Append(extensionFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                stylesheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSupportedNumericFormulas() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            double dateSerial = new DateTime(2026, 1, 2).ToOADate();
            string dateSerialText = dateSerial.ToString(CultureInfo.InvariantCulture);

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Formulas");
                    sheet.Cell(1, 1).Value(2d);
                    sheet.Cell(2, 1).Value(3d);
                    sheet.Cell(1, 3).Value(2d);
                    sheet.Cell(1, 4).Value(20d);
                    sheet.Cell(2, 3).Value(3d);
                    sheet.Cell(2, 4).Value(30d);
                    sheet.Cell(4, 3).Value(2d);
                    sheet.Cell(4, 4).Value(3d);
                    sheet.Cell(5, 3).Value(200d);
                    sheet.Cell(5, 4).Value(300d);
                    sheet.Cell(3, 1).Formula("SUM(A1:A2)");
                    sheet.Cell(4, 1).Formula("A1+A2");
                    sheet.Cell(5, 1).Formula("$A$1+2");
                    sheet.Cell(6, 1).Value(7d);
                    sheet.Cell(6, 1).Formula("SUM(A1,A2,2)");
                    sheet.Cell(7, 1).Value(2.5d);
                    sheet.Cell(7, 1).Formula("AVERAGE(A1,A2)");
                    sheet.Cell(8, 1).Value(2d);
                    sheet.Cell(8, 1).Formula("MIN(A1,A2)");
                    sheet.Cell(9, 1).Value(3d);
                    sheet.Cell(9, 1).Formula("MAX(A1,A2)");
                    sheet.Cell(10, 1).Value(3d);
                    sheet.Cell(10, 1).Formula("COUNT(A1,A2,2)");
                    sheet.Cell(11, 1).Value(3d);
                    sheet.Cell(11, 1).Formula("ABS(-3)");
                    sheet.Cell(12, 1).Value(2d);
                    sheet.Cell(12, 1).Formula("INT(2.9)");
                    sheet.Cell(13, 1).Value(3d);
                    sheet.Cell(13, 1).Formula("ROUND(2.6,0)");
                    sheet.Cell(14, 1).Value(4d);
                    sheet.Cell(14, 1).Formula("SQRT(16)");
                    sheet.Cell(15, 1).Value(Math.PI);
                    sheet.Cell(15, 1).Formula("PI()");
                    sheet.Cell(16, 1).Value(0.02d);
                    sheet.Cell(16, 1).Formula("A1%");
                    sheet.Cell(17, 1).Value(2.03d);
                    sheet.Cell(17, 1).Formula("A1+A2%");
                    sheet.Cell(18, 1).Value(-2d);
                    sheet.Cell(18, 1).Formula("-A1");
                    sheet.Cell(19, 1).Value(-1d);
                    sheet.Cell(19, 1).Formula("A1+-A2");
                    sheet.Cell(20, 1).Value(1d);
                    sheet.Cell(20, 1).Formula("SUM(-A1,+A2)");
                    sheet.Cell(21, 1).Value(5d);
                    sheet.Cell(21, 1).Formula("(A1+A2)");
                    sheet.Cell(22, 1).Value(10d);
                    sheet.Cell(22, 1).Formula("A1*(A2+A1)");
                    sheet.Cell(23, 1).Value(-5d);
                    sheet.Cell(23, 1).Formula("-(A1+A2)");
                    sheet.Cell(24, 1).Value(0.05d);
                    sheet.Cell(24, 1).Formula("(A1+A2)%");
                    sheet.Cell(25, 1).Value(0d);
                    sheet.Cell(25, 1).Formula("SIN(0)");
                    sheet.Cell(26, 1).Value(1d);
                    sheet.Cell(26, 1).Formula("COS(0)");
                    sheet.Cell(27, 1).Value(0d);
                    sheet.Cell(27, 1).Formula("TAN(0)");
                    sheet.Cell(28, 1).Value(Math.E);
                    sheet.Cell(28, 1).Formula("EXP(1)");
                    sheet.Cell(29, 1).Value(Math.Log(2d));
                    sheet.Cell(29, 1).Formula("LN(2)");
                    sheet.Cell(30, 1).Value(2d);
                    sheet.Cell(30, 1).Formula("LOG10(100)");
                    sheet.Cell(31, 1).Value(-1d);
                    sheet.Cell(31, 1).Formula("SIGN(-2)");
                    sheet.Cell(32, 1).Value(1d);
                    sheet.Cell(32, 1).Formula("MOD(7,3)");
                    sheet.Cell(33, 1).Value(3d);
                    sheet.Cell(33, 1).Formula("ROUNDUP(2.1,0)");
                    sheet.Cell(34, 1).Value(2d);
                    sheet.Cell(34, 1).Formula("ROUNDDOWN(2.9,0)");
                    sheet.Cell(35, 1).Value(8d);
                    sheet.Cell(35, 1).Formula("POWER(2,3)");
                    sheet.Cell(36, 1).Value(3d);
                    sheet.Cell(36, 1).Formula("COUNTA(A1,A2,\"x\")");
                    sheet.Cell(37, 1).Value(24d);
                    sheet.Cell(37, 1).Formula("PRODUCT(A1,A2,4)");
                    sheet.Cell(38, 1).Value(3d);
                    sheet.Cell(38, 1).Formula("MEDIAN(A1,A2,4)");
                    sheet.Cell(39, 1).Value(13d);
                    sheet.Cell(39, 1).Formula("SUMPRODUCT(A1:A2,A1:A2)");
                    sheet.Cell(40, 1).Value(dateSerial);
                    sheet.Cell(40, 1).Formula("DATE(2026,1,2)");
                    sheet.Cell(41, 1).Value(TimeSpan.FromHours(12).TotalDays);
                    sheet.Cell(41, 1).Formula("TIME(12,0,0)");
                    sheet.Cell(42, 1).Value(2026d);
                    sheet.Cell(42, 1).Formula($"YEAR({dateSerialText})");
                    sheet.Cell(43, 1).Value(1d);
                    sheet.Cell(43, 1).Formula($"MONTH({dateSerialText})");
                    sheet.Cell(44, 1).Value(2d);
                    sheet.Cell(44, 1).Formula($"DAY({dateSerialText})");
                    sheet.Cell(45, 1).Value(12d);
                    sheet.Cell(45, 1).Formula("HOUR(0.5)");
                    sheet.Cell(46, 1).Value(0d);
                    sheet.Cell(46, 1).Formula("MINUTE(0.5)");
                    sheet.Cell(47, 1).Value(0d);
                    sheet.Cell(47, 1).Formula("SECOND(0.5)");
                    sheet.Cell(48, 1).Value(1d);
                    sheet.Cell(48, 1).Formula("ROW(A1)");
                    sheet.Cell(49, 1).Value(2d);
                    sheet.Cell(49, 1).Formula("COLUMN(B1)");
                    sheet.Cell(50, 1).Value(Math.Atan(1d));
                    sheet.Cell(50, 1).Formula("ATAN(1)");
                    sheet.Cell(51, 1).Value(2d);
                    sheet.Cell(51, 1).Formula("ROWS(A1:A2)");
                    sheet.Cell(52, 1).Value(2d);
                    sheet.Cell(52, 1).Formula("COLUMNS(A1:B1)");
                    sheet.Cell(53, 1).Value(Math.Sqrt(0.5d));
                    sheet.Cell(53, 1).Formula("STDEV(A1:A2)");
                    sheet.Cell(54, 1).Value(3d);
                    sheet.Cell(54, 1).Formula("LARGE(A1:A2,1)");
                    sheet.Cell(55, 1).Value(2d);
                    sheet.Cell(55, 1).Formula("COUNTBLANK(B1:B2)");
                    sheet.Cell(56, 1).Value(1d);
                    sheet.Cell(56, 1).Formula("COUNTIF(A1:A2,\">2\")");
                    sheet.Cell(57, 1).Value(1d);
                    sheet.Cell(57, 1).Formula("RSQ(A1:A2,A1:A2)");
                    sheet.Cell(58, 1).Value(dateSerial);
                    sheet.Cell(58, 1).Formula("DATEVALUE(\"1/2/2026\")");
                    sheet.Cell(59, 1).Value(0.5d);
                    sheet.Cell(59, 1).Formula("VAR(A1:A2)");
                    sheet.Cell(60, 1).Value(2d / 1.1d + 3d / (1.1d * 1.1d));
                    sheet.Cell(60, 1).Formula("NPV(0.1,A1:A2)");
                    sheet.Cell(61, 1).Value(30d);
                    sheet.Cell(61, 1).Formula("INDEX(C1:D2,2,2)");
                    sheet.Cell(62, 1).Value(2d);
                    sheet.Cell(62, 1).Formula("MATCH(3,A1:A2,0)");
                    sheet.Cell(63, 1).Value(30d);
                    sheet.Cell(63, 1).Formula("VLOOKUP(3,C1:D2,2,FALSE)");
                    sheet.Cell(64, 1).Value(300d);
                    sheet.Cell(64, 1).Formula("HLOOKUP(3,C4:D5,2,FALSE)");
                    sheet.Cell(65, 1).Value(5d);
                    sheet.Cell(65, 1).Formula("SUBTOTAL(9,A1:A2)");
                    sheet.Cell(66, 1).Value(3d);
                    sheet.Cell(66, 1).Formula("SUMIF(A1:A2,\">2\")");
                    sheet.Cell(67, 1).Value(20d);
                    sheet.Cell(67, 1).Formula("IF(A1>2,10,20)");
                    sheet.Cell(68, 1).Value(5d);
                    sheet.Cell(68, 1).Formula("IF(A2>=3,A1+A2,0)");
                    sheet.Cell(69, 1).Value(5d);
                    sheet.Cell(69, 1).Formula("ROUND(A1+A2,0)");
                    sheet.Cell(70, 1).Value(9d);
                    sheet.Cell(70, 1).Formula("SUM(A1+A2,4)");
                    sheet.Cell(71, 1).Value(20d);
                    sheet.Cell(71, 1).Formula("CHOOSE(A1,10,20,30)");
                    sheet.Cell(72, 1).Value(5d);
                    sheet.Cell(72, 1).Formula("CHOOSE(1,A1+A2,10)");
                    sheet.Cell(73, 1).Value(3d);
                    sheet.Cell(73, 1).Formula("OFFSET(A1,1,0)");
                    sheet.Cell(74, 1).Value(5d);
                    sheet.Cell(74, 1).Formula("SUM(OFFSET(A1,0,0,2,1))");
                    sheet.Cell(75, 1).Value(8d);
                    sheet.Cell(75, 1).Formula("A1^A2");
                    sheet.Cell(76, 1).Value(25d);
                    sheet.Cell(76, 1).Formula("(A1+A2)^2");
                    sheet.Cell(77, 1).Value(10d);
                    sheet.Cell(77, 1).Formula("IF(A1>2,10,)");
                    sheet.Cell(78, 1).Value(2d);
                    sheet.Cell(78, 1).Formula("COUNT(A1,,A2)");
                    document.Calculation.EvaluateFormulasBeforeSave = true;

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);

                LegacyXlsCell sumFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 3 && cell.Column == 1);
                Assert.True(sumFormula.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Number, sumFormula.Kind);
                Assert.Equal(5d, Assert.IsType<double>(sumFormula.Value));
                Assert.Equal("SUM(A1:A2)", sumFormula.FormulaText);

                LegacyXlsCell additionFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 4 && cell.Column == 1);
                Assert.True(additionFormula.IsFormula);
                Assert.Equal(5d, Assert.IsType<double>(additionFormula.Value));
                Assert.Equal("A1+A2", additionFormula.FormulaText);

                LegacyXlsCell absoluteFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 5 && cell.Column == 1);
                Assert.True(absoluteFormula.IsFormula);
                Assert.Equal(4d, Assert.IsType<double>(absoluteFormula.Value));
                Assert.Equal("$A$1+2", absoluteFormula.FormulaText);

                LegacyXlsCell multiArgumentSum = Assert.Single(worksheet.Cells, cell => cell.Row == 6 && cell.Column == 1);
                Assert.True(multiArgumentSum.IsFormula);
                Assert.Equal(7d, Assert.IsType<double>(multiArgumentSum.Value));
                Assert.Equal("SUM(A1,A2,2)", multiArgumentSum.FormulaText);

                LegacyXlsCell averageFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 7 && cell.Column == 1);
                Assert.True(averageFormula.IsFormula);
                Assert.Equal(2.5d, Assert.IsType<double>(averageFormula.Value));
                Assert.Equal("AVERAGE(A1,A2)", averageFormula.FormulaText);

                LegacyXlsCell minFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 8 && cell.Column == 1);
                Assert.True(minFormula.IsFormula);
                Assert.Equal(2d, Assert.IsType<double>(minFormula.Value));
                Assert.Equal("MIN(A1,A2)", minFormula.FormulaText);

                LegacyXlsCell maxFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 9 && cell.Column == 1);
                Assert.True(maxFormula.IsFormula);
                Assert.Equal(3d, Assert.IsType<double>(maxFormula.Value));
                Assert.Equal("MAX(A1,A2)", maxFormula.FormulaText);

                LegacyXlsCell countFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 10 && cell.Column == 1);
                Assert.True(countFormula.IsFormula);
                Assert.Equal(3d, Assert.IsType<double>(countFormula.Value));
                Assert.Equal("COUNT(A1,A2,2)", countFormula.FormulaText);

                LegacyXlsCell absFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 11 && cell.Column == 1);
                Assert.True(absFormula.IsFormula);
                Assert.Equal(3d, Assert.IsType<double>(absFormula.Value));
                Assert.Equal("ABS(-3)", absFormula.FormulaText);

                LegacyXlsCell intFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 12 && cell.Column == 1);
                Assert.True(intFormula.IsFormula);
                Assert.Equal(2d, Assert.IsType<double>(intFormula.Value));
                Assert.Equal("INT(2.9)", intFormula.FormulaText);

                LegacyXlsCell roundFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 13 && cell.Column == 1);
                Assert.True(roundFormula.IsFormula);
                Assert.Equal(3d, Assert.IsType<double>(roundFormula.Value));
                Assert.Equal("ROUND(2.6,0)", roundFormula.FormulaText);

                LegacyXlsCell sqrtFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 14 && cell.Column == 1);
                Assert.True(sqrtFormula.IsFormula);
                Assert.Equal(4d, Assert.IsType<double>(sqrtFormula.Value));
                Assert.Equal("SQRT(16)", sqrtFormula.FormulaText);

                LegacyXlsCell piFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 15 && cell.Column == 1);
                Assert.True(piFormula.IsFormula);
                Assert.Equal(Math.PI, Assert.IsType<double>(piFormula.Value), precision: 12);
                Assert.Equal("PI()", piFormula.FormulaText);

                LegacyXlsCell percentFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 16 && cell.Column == 1);
                Assert.True(percentFormula.IsFormula);
                Assert.Equal(0.02d, Assert.IsType<double>(percentFormula.Value), precision: 12);
                Assert.Equal("A1%", percentFormula.FormulaText);

                LegacyXlsCell binaryPercentFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 17 && cell.Column == 1);
                Assert.True(binaryPercentFormula.IsFormula);
                Assert.Equal(2.03d, Assert.IsType<double>(binaryPercentFormula.Value), precision: 12);
                Assert.Equal("A1+A2%", binaryPercentFormula.FormulaText);

                LegacyXlsCell unaryMinusFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 18 && cell.Column == 1);
                Assert.True(unaryMinusFormula.IsFormula);
                Assert.Equal(-2d, Assert.IsType<double>(unaryMinusFormula.Value));
                Assert.Equal("-A1", unaryMinusFormula.FormulaText);

                LegacyXlsCell binaryUnaryFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 19 && cell.Column == 1);
                Assert.True(binaryUnaryFormula.IsFormula);
                Assert.Equal(-1d, Assert.IsType<double>(binaryUnaryFormula.Value));
                Assert.Equal("A1+-A2", binaryUnaryFormula.FormulaText);

                LegacyXlsCell aggregateUnaryFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 20 && cell.Column == 1);
                Assert.True(aggregateUnaryFormula.IsFormula);
                Assert.Equal(1d, Assert.IsType<double>(aggregateUnaryFormula.Value));
                Assert.Equal("SUM(-A1,+A2)", aggregateUnaryFormula.FormulaText);

                LegacyXlsCell parenthesizedFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 21 && cell.Column == 1);
                Assert.True(parenthesizedFormula.IsFormula);
                Assert.Equal(5d, Assert.IsType<double>(parenthesizedFormula.Value));
                Assert.Equal("(A1+A2)", parenthesizedFormula.FormulaText);

                LegacyXlsCell parenthesizedTermFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 22 && cell.Column == 1);
                Assert.True(parenthesizedTermFormula.IsFormula);
                Assert.Equal(10d, Assert.IsType<double>(parenthesizedTermFormula.Value));
                Assert.Equal("A1*(A2+A1)", parenthesizedTermFormula.FormulaText);

                LegacyXlsCell unaryParenthesizedFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 23 && cell.Column == 1);
                Assert.True(unaryParenthesizedFormula.IsFormula);
                Assert.Equal(-5d, Assert.IsType<double>(unaryParenthesizedFormula.Value));
                Assert.Equal("-(A1+A2)", unaryParenthesizedFormula.FormulaText);

                LegacyXlsCell parenthesizedPercentFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 24 && cell.Column == 1);
                Assert.True(parenthesizedPercentFormula.IsFormula);
                Assert.Equal(0.05d, Assert.IsType<double>(parenthesizedPercentFormula.Value), precision: 12);
                Assert.Equal("(A1+A2)%", parenthesizedPercentFormula.FormulaText);

                AssertNumericFormula(worksheet, 25, 0d, "SIN(0)");
                AssertNumericFormula(worksheet, 26, 1d, "COS(0)");
                AssertNumericFormula(worksheet, 27, 0d, "TAN(0)");
                AssertNumericFormula(worksheet, 28, Math.E, "EXP(1)", precision: 12);
                AssertNumericFormula(worksheet, 29, Math.Log(2d), "LN(2)", precision: 12);
                AssertNumericFormula(worksheet, 30, 2d, "LOG10(100)");
                AssertNumericFormula(worksheet, 31, -1d, "SIGN(-2)");
                AssertNumericFormula(worksheet, 32, 1d, "MOD(7,3)");
                AssertNumericFormula(worksheet, 33, 3d, "ROUNDUP(2.1,0)");
                AssertNumericFormula(worksheet, 34, 2d, "ROUNDDOWN(2.9,0)");
                AssertNumericFormula(worksheet, 35, 8d, "POWER(2,3)");
                AssertNumericFormula(worksheet, 36, 3d, "COUNTA(A1,A2,\"x\")");
                AssertNumericFormula(worksheet, 37, 24d, "PRODUCT(A1,A2,4)");
                AssertNumericFormula(worksheet, 38, 3d, "MEDIAN(A1,A2,4)");
                AssertNumericFormula(worksheet, 39, 13d, "SUMPRODUCT(A1:A2,A1:A2)");
                AssertNumericFormula(worksheet, 40, dateSerial, "DATE(2026,1,2)");
                AssertNumericFormula(worksheet, 41, TimeSpan.FromHours(12).TotalDays, "TIME(12,0,0)", precision: 12);
                AssertNumericFormula(worksheet, 42, 2026d, $"YEAR({dateSerialText})");
                AssertNumericFormula(worksheet, 43, 1d, $"MONTH({dateSerialText})");
                AssertNumericFormula(worksheet, 44, 2d, $"DAY({dateSerialText})");
                AssertNumericFormula(worksheet, 45, 12d, "HOUR(0.5)");
                AssertNumericFormula(worksheet, 46, 0d, "MINUTE(0.5)");
                AssertNumericFormula(worksheet, 47, 0d, "SECOND(0.5)");
                AssertNumericFormula(worksheet, 48, 1d, "ROW(A1)");
                AssertNumericFormula(worksheet, 49, 2d, "COLUMN(B1)");
                AssertNumericFormula(worksheet, 50, Math.Atan(1d), "ATAN(1)", precision: 12);
                AssertNumericFormula(worksheet, 51, 2d, "ROWS(A1:A2)");
                AssertNumericFormula(worksheet, 52, 2d, "COLUMNS(A1:B1)");
                AssertNumericFormula(worksheet, 53, Math.Sqrt(0.5d), "STDEV(A1:A2)", precision: 12);
                AssertNumericFormula(worksheet, 54, 3d, "LARGE(A1:A2,1)");
                AssertNumericFormula(worksheet, 55, 2d, "COUNTBLANK(B1:B2)");
                AssertNumericFormula(worksheet, 56, 1d, "COUNTIF(A1:A2,\">2\")");
                AssertNumericFormula(worksheet, 57, 1d, "RSQ(A1:A2,A1:A2)");
                AssertNumericFormula(worksheet, 58, dateSerial, "DATEVALUE(\"1/2/2026\")");
                AssertNumericFormula(worksheet, 59, 0.5d, "VAR(A1:A2)");
                AssertNumericFormula(worksheet, 60, 2d / 1.1d + 3d / (1.1d * 1.1d), "NPV(0.1,A1:A2)", precision: 12);
                AssertNumericFormula(worksheet, 61, 30d, "INDEX(C1:D2,2,2)");
                AssertNumericFormula(worksheet, 62, 2d, "MATCH(3,A1:A2,0)");
                AssertNumericFormula(worksheet, 63, 30d, "VLOOKUP(3,C1:D2,2,FALSE)");
                AssertNumericFormula(worksheet, 64, 300d, "HLOOKUP(3,C4:D5,2,FALSE)");
                AssertNumericFormula(worksheet, 65, 5d, "SUBTOTAL(9,A1:A2)");
                AssertNumericFormula(worksheet, 66, 3d, "SUMIF(A1:A2,\">2\")");
                AssertNumericFormula(worksheet, 67, 20d, "IF(A1>2,10,20)");
                AssertNumericFormula(worksheet, 68, 5d, "IF(A2>=3,A1+A2,0)");
                AssertNumericFormula(worksheet, 69, 5d, "ROUND(A1+A2,0)");
                AssertNumericFormula(worksheet, 70, 9d, "SUM(A1+A2,4)");
                AssertNumericFormula(worksheet, 71, 20d, "CHOOSE(A1,10,20,30)");
                AssertNumericFormula(worksheet, 72, 5d, "CHOOSE(1,A1+A2,10)");
                AssertNumericFormula(worksheet, 73, 3d, "OFFSET(A1,1,0)");
                AssertNumericFormula(worksheet, 74, 5d, "SUM(OFFSET(A1,0,0,2,1))");
                AssertNumericFormula(worksheet, 75, 8d, "A1^A2");
                AssertNumericFormula(worksheet, 76, 25d, "(A1+A2)^2");
                AssertNumericFormula(worksheet, 77, 0d, "IF(A1>2,10,)");
                AssertNumericFormula(worksheet, 78, 3d, "COUNT(A1,,A2)");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesFormulasReferencingDefinedNames() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("NamedFormulas");
                    sheet.Cell(1, 1).Value(2d);
                    sheet.Cell(2, 1).Value(3d);
                    sheet.Cell(1, 2).Value(9d);

                    document.SetNamedRange("SalesBlock", "'NamedFormulas'!A1:A2", save: false);
                    document.SetNamedRange("LocalBase", "B1", sheet, save: false);

                    sheet.Cell(3, 1).Value(5d);
                    sheet.Cell(3, 1).Formula("SUM(SalesBlock)");
                    sheet.Cell(4, 1).Value(10d);
                    sheet.Cell(4, 1).Formula("LocalBase+1");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell globalNameFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 3 && cell.Column == 1);
                Assert.True(globalNameFormula.IsFormula);
                Assert.Equal(5d, Assert.IsType<double>(globalNameFormula.Value));
                Assert.Equal("SUM(SalesBlock)", globalNameFormula.FormulaText);

                LegacyXlsCell localNameFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 4 && cell.Column == 1);
                Assert.True(localNameFormula.IsFormula);
                Assert.Equal(10d, Assert.IsType<double>(localNameFormula.Value));
                Assert.Equal("LocalBase+1", localNameFormula.FormulaText);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookInternalSheetQualifiedFormulas() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet data = document.AddSheet("Data Sheet");
                    data.Cell(1, 1).Value(2d);
                    data.Cell(2, 1).Value(3d);

                    ExcelSheet region1 = document.AddSheet("Region 1");
                    region1.Cell(1, 1).Value(2d);
                    region1.Cell(2, 1).Value(4d);

                    ExcelSheet region2 = document.AddSheet("Region 2");
                    region2.Cell(1, 1).Value(3d);
                    region2.Cell(2, 1).Value(6d);

                    ExcelSheet calc = document.AddSheet("Calc");
                    calc.Cell(1, 1).Value(5d);
                    calc.Cell(1, 1).Formula("'Data Sheet'!A1+'Data Sheet'!A2");
                    calc.Cell(2, 1).Value(5d);
                    calc.Cell(2, 1).Formula("SUM('Data Sheet'!A1:A2)");
                    calc.Cell(3, 1).Value(2d);
                    calc.Cell(3, 1).Formula("'Data Sheet'!$A$1");
                    calc.Cell(4, 1).Value(5d);
                    calc.Cell(4, 1).Formula("SUM('Region 1:Region 2'!A1)");
                    calc.Cell(5, 1).Value(15d);
                    calc.Cell(5, 1).Formula("SUM('Region 1:Region 2'!A1:A2)");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets, sheet => sheet.Name == "Calc");
                AssertNumericFormula(worksheet, 1, 5d, "'Data Sheet'!A1+'Data Sheet'!A2");
                AssertNumericFormula(worksheet, 2, 5d, "SUM('Data Sheet'!A1:A2)");
                AssertNumericFormula(worksheet, 3, 2d, "'Data Sheet'!$A$1");
                AssertNumericFormula(worksheet, 4, 5d, "SUM('Region 1:Region 2'!A1)");
                AssertNumericFormula(worksheet, 5, 15d, "SUM('Region 1:Region 2'!A1:A2)");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSupportedBooleanAndTextFormulas() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("FormulaKinds");
                    sheet.Cell(1, 1).Value(2d);
                    sheet.Cell(2, 1).Value(3d);
                    sheet.Cell(3, 1).Value(true);
                    sheet.Cell(3, 1).Formula("A2>A1");
                    sheet.Cell(4, 1).Value("AlphaBeta");
                    sheet.Cell(4, 1).Formula("\"Alpha\"&\"Beta\"");
                    sheet.Cell(5, 1).Value(true);
                    sheet.Cell(5, 1).Formula("TRUE()");
                    sheet.Cell(6, 1).Value(false);
                    sheet.Cell(6, 1).Formula("FALSE()");
                    sheet.Cell(7, 1).Value(false);
                    sheet.Cell(7, 1).Formula("AND(TRUE,FALSE)");
                    sheet.Cell(8, 1).Value(true);
                    sheet.Cell(8, 1).Formula("OR(FALSE,TRUE)");
                    sheet.Cell(9, 1).Value(true);
                    sheet.Cell(9, 1).Formula("NOT(FALSE)");
                    sheet.Cell(10, 1).Value("AlphaBeta");
                    sheet.Cell(10, 1).Formula("CONCATENATE(\"Alpha\",\"Beta\")");
                    sheet.Cell(11, 1).Value("Al");
                    sheet.Cell(11, 1).Formula("LEFT(\"Alpha\",2)");
                    sheet.Cell(12, 1).Value("ta");
                    sheet.Cell(12, 1).Formula("RIGHT(\"Beta\",2)");
                    sheet.Cell(13, 1).Value("lph");
                    sheet.Cell(13, 1).Formula("MID(\"Alpha\",2,3)");
                    sheet.Cell(14, 1).Value("HaHa");
                    sheet.Cell(14, 1).Formula("REPT(\"Ha\",2)");
                    sheet.Cell(15, 1).Value("2.5");
                    sheet.Cell(15, 1).Formula("TEXT(2.5,\"0.0\")");
                    sheet.Cell(16, 1).Value(5d);
                    sheet.Cell(16, 1).Formula("LEN(\"Alpha\")");
                    sheet.Cell(17, 1).Value(42d);
                    sheet.Cell(17, 1).Formula("VALUE(\"42\")");
                    sheet.Cell(18, 1).Value("alpha");
                    sheet.Cell(18, 1).Formula("LOWER(\"Alpha\")");
                    sheet.Cell(19, 1).Value("ALPHA");
                    sheet.Cell(19, 1).Formula("UPPER(\"Alpha\")");
                    sheet.Cell(20, 1).Value("Alpha Beta");
                    sheet.Cell(20, 1).Formula("PROPER(\"alpha beta\")");
                    sheet.Cell(21, 1).Value("Alpha Beta");
                    sheet.Cell(21, 1).Formula("TRIM(\" Alpha  Beta \")");
                    sheet.Cell(22, 1).Value("AlZZa");
                    sheet.Cell(22, 1).Formula("REPLACE(\"Alpha\",3,2,\"ZZ\")");
                    sheet.Cell(23, 1).Value(3d);
                    sheet.Cell(23, 1).Formula("SEARCH(\"ph\",\"Alpha\")");
                    sheet.Cell(24, 1).Value(3d);
                    sheet.Cell(24, 1).Formula("FIND(\"ph\",\"Alpha\")");
                    sheet.Cell(25, 1).Value("AlXXa");
                    sheet.Cell(25, 1).Formula("SUBSTITUTE(\"Alpha\",\"ph\",\"XX\")");
                    sheet.Cell(26, 1).Value(true);
                    sheet.Cell(26, 1).Formula("ISBLANK(B1)");
                    sheet.Cell(27, 1).Value(true);
                    sheet.Cell(27, 1).Formula("ISNUMBER(A1)");
                    sheet.Cell(28, 1).Value(true);
                    sheet.Cell(28, 1).Formula("ISTEXT(A10)");
                    sheet.Cell(29, 1).Value(true);
                    sheet.Cell(29, 1).Formula("ISLOGICAL(A3)");
                    sheet.Cell(30, 1).Value(true);
                    sheet.Cell(30, 1).Formula("ISNONTEXT(A1)");
                    sheet.Cell(31, 1).Value(true);
                    sheet.Cell(31, 1).Formula("ISREF(A1)");
                    sheet.Cell(32, 1).Value(true);
                    sheet.Cell(32, 1).Formula("ISNA(#N/A)");
                    sheet.Cell(33, 1).Value(true);
                    sheet.Cell(33, 1).Formula("ISERR(#VALUE!)");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);

                LegacyXlsCell booleanFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 3 && cell.Column == 1);
                Assert.True(booleanFormula.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Boolean, booleanFormula.Kind);
                Assert.True(Assert.IsType<bool>(booleanFormula.Value));
                Assert.Equal("A2>A1", booleanFormula.FormulaText);

                LegacyXlsCell textFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 4 && cell.Column == 1);
                Assert.True(textFormula.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Text, textFormula.Kind);
                Assert.Equal("AlphaBeta", Assert.IsType<string>(textFormula.Value));
                Assert.Equal("\"Alpha\"&\"Beta\"", textFormula.FormulaText);

                LegacyXlsCell trueFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 5 && cell.Column == 1);
                Assert.True(trueFormula.IsFormula);
                Assert.True(Assert.IsType<bool>(trueFormula.Value));
                Assert.Equal("TRUE()", trueFormula.FormulaText);

                LegacyXlsCell falseFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 6 && cell.Column == 1);
                Assert.True(falseFormula.IsFormula);
                Assert.False(Assert.IsType<bool>(falseFormula.Value));
                Assert.Equal("FALSE()", falseFormula.FormulaText);

                LegacyXlsCell andFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 7 && cell.Column == 1);
                Assert.True(andFormula.IsFormula);
                Assert.False(Assert.IsType<bool>(andFormula.Value));
                Assert.Equal("AND(TRUE,FALSE)", andFormula.FormulaText);

                LegacyXlsCell orFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 8 && cell.Column == 1);
                Assert.True(orFormula.IsFormula);
                Assert.True(Assert.IsType<bool>(orFormula.Value));
                Assert.Equal("OR(FALSE,TRUE)", orFormula.FormulaText);

                LegacyXlsCell notFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 9 && cell.Column == 1);
                Assert.True(notFormula.IsFormula);
                Assert.True(Assert.IsType<bool>(notFormula.Value));
                Assert.Equal("NOT(FALSE)", notFormula.FormulaText);

                AssertTextFormula(worksheet, 10, "AlphaBeta", "CONCATENATE(\"Alpha\",\"Beta\")");
                AssertTextFormula(worksheet, 11, "Al", "LEFT(\"Alpha\",2)");
                AssertTextFormula(worksheet, 12, "ta", "RIGHT(\"Beta\",2)");
                AssertTextFormula(worksheet, 13, "lph", "MID(\"Alpha\",2,3)");
                AssertTextFormula(worksheet, 14, "HaHa", "REPT(\"Ha\",2)");
                AssertTextFormula(worksheet, 15, "2.5", "TEXT(2.5,\"0.0\")");
                AssertNumericFormula(worksheet, 16, 5d, "LEN(\"Alpha\")");
                AssertNumericFormula(worksheet, 17, 42d, "VALUE(\"42\")");
                AssertTextFormula(worksheet, 18, "alpha", "LOWER(\"Alpha\")");
                AssertTextFormula(worksheet, 19, "ALPHA", "UPPER(\"Alpha\")");
                AssertTextFormula(worksheet, 20, "Alpha Beta", "PROPER(\"alpha beta\")");
                AssertTextFormula(worksheet, 21, "Alpha Beta", "TRIM(\" Alpha  Beta \")");
                AssertTextFormula(worksheet, 22, "AlZZa", "REPLACE(\"Alpha\",3,2,\"ZZ\")");
                AssertNumericFormula(worksheet, 23, 3d, "SEARCH(\"ph\",\"Alpha\")");
                AssertNumericFormula(worksheet, 24, 3d, "FIND(\"ph\",\"Alpha\")");
                AssertTextFormula(worksheet, 25, "AlXXa", "SUBSTITUTE(\"Alpha\",\"ph\",\"XX\")");
                AssertBooleanFormula(worksheet, 26, expectedValue: true, "ISBLANK(B1)");
                AssertBooleanFormula(worksheet, 27, expectedValue: true, "ISNUMBER(A1)");
                AssertBooleanFormula(worksheet, 28, expectedValue: true, "ISTEXT(A10)");
                AssertBooleanFormula(worksheet, 29, expectedValue: true, "ISLOGICAL(A3)");
                AssertBooleanFormula(worksheet, 30, expectedValue: true, "ISNONTEXT(A1)");
                AssertBooleanFormula(worksheet, 31, expectedValue: true, "ISREF(A1)");
                AssertBooleanFormula(worksheet, 32, expectedValue: true, "ISNA(#N/A)");
                AssertBooleanFormula(worksheet, 33, expectedValue: true, "ISERR(#VALUE!)");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSupportedErrorCellsAndFormulaErrors() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Errors");
                    sheet.Cell(1, 1).Value(1d);

                    sheet.Cell(2, 1).Value("#N/A");
                    SetOpenXmlErrorCell(sheet, "A2", "#N/A");

                    sheet.Cell(3, 1).Value("#DIV/0!");
                    sheet.Cell(3, 1).Formula("A1/0");
                    SetOpenXmlErrorCell(sheet, "A3", "#DIV/0!");
                    sheet.Cell(4, 1).Value("#N/A");
                    sheet.Cell(4, 1).Formula("NA()");
                    SetOpenXmlErrorCell(sheet, "A4", "#N/A");
                    sheet.Cell(5, 1).Value(true);
                    sheet.Cell(5, 1).Formula("ISERROR(#N/A)");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);

                LegacyXlsCell scalarError = Assert.Single(worksheet.Cells, cell => cell.Row == 2 && cell.Column == 1);
                Assert.False(scalarError.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Error, scalarError.Kind);
                Assert.Equal("#N/A", Assert.IsType<string>(scalarError.Value));

                LegacyXlsCell formulaError = Assert.Single(worksheet.Cells, cell => cell.Row == 3 && cell.Column == 1);
                Assert.True(formulaError.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Error, formulaError.Kind);
                Assert.Equal("#DIV/0!", Assert.IsType<string>(formulaError.Value));
                Assert.Equal("A1/0", formulaError.FormulaText);

                LegacyXlsCell naFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 4 && cell.Column == 1);
                Assert.True(naFormula.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Error, naFormula.Kind);
                Assert.Equal("#N/A", Assert.IsType<string>(naFormula.Value));
                Assert.Equal("NA()", naFormula.FormulaText);

                LegacyXlsCell isErrorFormula = Assert.Single(worksheet.Cells, cell => cell.Row == 5 && cell.Column == 1);
                Assert.True(isErrorFormula.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Boolean, isErrorFormula.Kind);
                Assert.True(Assert.IsType<bool>(isErrorFormula.Value));
                Assert.Equal("ISERROR(#N/A)", isErrorFormula.FormulaText);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesVolatileFormulasWithCachedResults() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            double todaySerial = new DateTime(2026, 1, 2).ToOADate();
            double nowSerial = todaySerial + 0.5d;

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Volatile");
                    sheet.Cell(1, 1).Value(0.42d);
                    sheet.Cell(1, 1).Formula("RAND()");
                    sheet.Cell(2, 1).Value(todaySerial);
                    sheet.Cell(2, 1).Formula("TODAY()");
                    sheet.Cell(3, 1).Value(nowSerial);
                    sheet.Cell(3, 1).Formula("NOW()");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);

                AssertNumericFormula(worksheet, 1, 0.42d, "RAND()", precision: 12);
                AssertNumericFormula(worksheet, 2, todaySerial, "TODAY()");
                AssertNumericFormula(worksheet, 3, nowSerial, "NOW()");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesDateSystemAndExplicitOpenXmlDateCells() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            DateTime date = new DateTime(2024, 2, 3);

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    document.DateSystem = ExcelDateSystem.NineteenFour;
                    ExcelSheet sheet = document.AddSheet("Dates");
                    sheet.Cell(1, 1).Value(date.ToString("O", CultureInfo.InvariantCulture));
                    sheet.Cell(1, 1).NumberFormat("yyyy-mm-dd");
                    SetOpenXmlDateCell(sheet, "A1", date.ToString("O", CultureInfo.InvariantCulture));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.True(result.Workbook.Uses1904DateSystem);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell dateCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);

                Assert.False(dateCell.IsFormula);
                Assert.Equal(LegacyXlsCellValueKind.Number, dateCell.Kind);
                double serial = Assert.IsType<double>(dateCell.Value);
                Assert.Equal(date.ToOADate() - 1462d, serial, 6);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public async Task LegacyXls_NativeSave_WritesLegacyXlsStreamsWhenRequested() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");

            try {
                using ExcelDocument document = ExcelDocument.Create(openXmlPath);
                ExcelSheet sheet = document.AddSheet("Streamed");
                sheet.Cell(1, 1).Value("Sync");
                sheet.Cell(2, 1).Value(42d);
                var options = new ExcelSaveOptions();

                using var syncStream = new MemoryStream();
                document.Save(syncStream, ExcelFileFormat.Xls, options);
                AssertLegacyXlsStreamCell(syncStream, 1, 1, "Sync");

                sheet.Cell(1, 1).Value("Async");
                using var asyncStream = new MemoryStream();
                await document.SaveAsync(asyncStream, ExcelFileFormat.Xls, options);
                AssertLegacyXlsStreamCell(asyncStream, 1, 1, "Async");
            } finally {
                TryDelete(openXmlPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesDocumentProperties() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            DateTime created = new DateTime(2026, 6, 26, 8, 15, 0, DateTimeKind.Utc);
            DateTime lastPrinted = new DateTime(2026, 6, 26, 9, 45, 0, DateTimeKind.Utc);
            DateTime reviewedAt = new DateTime(2026, 6, 26, 10, 30, 0, DateTimeKind.Utc);
            byte[] binaryPayload = { 0x00, 0x01, 0x42, 0x80, 0xff };

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Metadata");
                    sheet.Cell(1, 1).Value("Document metadata");
                    document.Properties.Title = "Native Metadata Workbook";
                    document.Properties.Subject = "Native XLS metadata parity";
                    document.Properties.Author = "OfficeIMO Native Writer";
                    document.Properties.Keywords = "xls, native, metadata";
                    document.Properties.Description = "Native XLS SummaryInformation comments";
                    document.Properties.Category = "Native Category";
                    document.Properties.LastModifiedBy = "Native Reviewer";
                    document.Properties.Revision = "12";
                    document.Properties.Created = created;
                    document.Properties.LastPrinted = lastPrinted;
                    document.ApplicationProperties.Company = "EvotecIT";
                    document.ApplicationProperties.Manager = "Workbook Manager";
                    document.CustomProperties.Set("ReleaseStatus", new OfficeCustomProperty("Ready"));
                    document.CustomProperties.Set("Ticket", new OfficeCustomProperty(1998));
                    document.CustomProperties.Set("Score", new OfficeCustomProperty(98.5d));
                    document.CustomProperties.Set("Reviewed", new OfficeCustomProperty(true));
                    document.CustomProperties.Set("ReviewedAt", OfficeCustomProperty.FromValue(reviewedAt));
                    document.CustomProperties.Set("BinaryPayload", OfficeCustomProperty.FromValue(binaryPayload));
                    document.CustomProperties.Set("SignedByte", new OfficeCustomProperty((sbyte)-12, OfficeCustomPropertyType.NumberInteger));
                    document.CustomProperties.Set("SignedShort", new OfficeCustomProperty((short)-32000, OfficeCustomPropertyType.NumberInteger));
                    document.CustomProperties.Set("UnsignedByte", new OfficeCustomProperty((byte)250, OfficeCustomPropertyType.NumberInteger));
                    document.CustomProperties.Set("UnsignedShort", new OfficeCustomProperty((ushort)65000, OfficeCustomPropertyType.NumberInteger));
                    document.CustomProperties.Set("UnsignedInt32", new OfficeCustomProperty(4000000000U, OfficeCustomPropertyType.NumberInteger));
                    document.CustomProperties.Set("UnsignedInt64", new OfficeCustomProperty(ulong.MaxValue, OfficeCustomPropertyType.NumberInteger));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                ExcelDocument loaded = result.Document;
                AssertCompoundRootTreeContains(
                    xlsOutputPath,
                    "\u0005SummaryInformation",
                    "\u0005DocumentSummaryInformation",
                    "Workbook");
                Assert.Equal("Native Metadata Workbook", loaded.Properties.Title);
                Assert.Equal("Native XLS metadata parity", loaded.Properties.Subject);
                Assert.Equal("OfficeIMO Native Writer", loaded.Properties.Author);
                Assert.Equal("xls, native, metadata", loaded.Properties.Keywords);
                Assert.Equal("Native XLS SummaryInformation comments", loaded.Properties.Description);
                Assert.Equal("Native Category", loaded.Properties.Category);
                Assert.Equal("Native Reviewer", loaded.Properties.LastModifiedBy);
                Assert.Equal("12", loaded.Properties.Revision);
                AssertSameInstant(created, loaded.Properties.Created);
                AssertSameInstant(lastPrinted, loaded.Properties.LastPrinted);
                Assert.Equal("EvotecIT", loaded.ApplicationProperties.Company);
                Assert.Equal("Workbook Manager", loaded.ApplicationProperties.Manager);
                Assert.Equal("Ready", loaded.CustomProperties["ReleaseStatus"].Text);
                Assert.Equal(1998, loaded.CustomProperties["Ticket"].NumberInteger);
                Assert.Equal(98.5d, loaded.CustomProperties["Score"].NumberDouble);
                Assert.True(loaded.CustomProperties["Reviewed"].Bool);
                AssertSameInstant(reviewedAt, loaded.CustomProperties["ReviewedAt"].Date);
                Assert.Equal(OfficeCustomPropertyType.Binary, loaded.CustomProperties["BinaryPayload"].PropertyType);
                Assert.Equal(binaryPayload, loaded.CustomProperties["BinaryPayload"].Binary);
                Assert.Equal(-12, loaded.CustomProperties["SignedByte"].Value);
                Assert.Equal(-32000, loaded.CustomProperties["SignedShort"].Value);
                Assert.Equal((byte)250, loaded.CustomProperties["UnsignedByte"].Value);
                Assert.Equal((ushort)65000, loaded.CustomProperties["UnsignedShort"].Value);
                Assert.Equal(4000000000U, loaded.CustomProperties["UnsignedInt32"].Value);
                Assert.Equal(ulong.MaxValue, loaded.CustomProperties["UnsignedInt64"].Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookAndWorksheetProtection() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Protected");
                    sheet.Cell(1, 1).Value("Protected content");
                    document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                        ProtectStructure = true,
                        ProtectWindows = true,
                        LegacyPasswordHash = "CAFE"
                    });
                    sheet.Protect(new ExcelSheetProtectionOptions {
                        LegacyPasswordHash = "BEEF",
                        ProtectObjects = true,
                        ProtectScenarios = false
                    });

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorkbook workbook = result.Workbook;
                Assert.NotNull(workbook.Protection);
                Assert.True(workbook.Protection!.IsProtected);
                Assert.Equal("CAFE", workbook.Protection.LegacyPasswordHash);
                Assert.True(workbook.WindowsLocked);

                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                Assert.NotNull(worksheet.Protection);
                Assert.True(worksheet.Protection!.IsProtected);
                Assert.Equal("BEEF", worksheet.Protection.LegacyPasswordHash);
                Assert.True(worksheet.Protection.ProtectObjects);
                Assert.False(worksheet.Protection.ProtectScenarios);

                ExcelDocument loaded = result.Document;
                Assert.True(loaded.IsWorkbookProtected);
                Assert.True(loaded.Sheets.Single().IsProtected);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookProtectionPasswordWithoutLocks() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("PasswordOnly");
                    sheet.Cell(1, 1).Value("Password-only workbook protection metadata");
                    SaveAfterPackageEdit(document, xlsOutputPath, package =>
                        package.WorkbookPart!.Workbook.Append(new DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection {
                            WorkbookPassword = "CAFE"
                        }));
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                Assert.NotNull(workbook.Protection);
                Assert.False(workbook.Protection!.IsProtected);
                Assert.Equal("CAFE", workbook.Protection.LegacyPasswordHash);
                Assert.False(workbook.WindowsLocked);

                DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection projectedProtection = result.Document.SdkWorkbookPart().Workbook
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection>()!;
                Assert.Equal("CAFE", projectedProtection.WorkbookPassword!.Value);
                Assert.False(projectedProtection.LockStructure!.Value);
                Assert.False(projectedProtection.LockWindows!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetProtectionPermissionExceptions() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Protected");
                    sheet.Cell(1, 1).Value("Protected table editing");
                    sheet.Protect(ExcelSheetProtectionOptions.TableEditing());

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                Assert.NotNull(worksheet.Protection);
                Assert.True(worksheet.Protection!.IsProtected);
                Assert.NotNull(worksheet.Protection.Permissions);
                Assert.True(worksheet.Protection.Permissions!.AllowSelectLockedCells);
                Assert.True(worksheet.Protection.Permissions.AllowSelectUnlockedCells);
                Assert.True(worksheet.Protection.Permissions.AllowInsertRows);
                Assert.True(worksheet.Protection.Permissions.AllowSort);
                Assert.True(worksheet.Protection.Permissions.AllowAutoFilter);
                Assert.False(worksheet.Protection.Permissions.AllowFormatCells);

                ExcelWorksheetProtectionInfo projectedProtection = Assert.Single(result.Document.Inspect().Worksheets).Protection!;
                Assert.True(projectedProtection.AllowSelectLockedCells);
                Assert.True(projectedProtection.AllowSelectUnlockedCells);
                Assert.True(projectedProtection.AllowInsertRows);
                Assert.True(projectedProtection.AllowSort);
                Assert.True(projectedProtection.AllowAutoFilter);
                Assert.False(projectedProtection.AllowFormatCells);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookRevisionProtection() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Revision");
                    sheet.Cell(1, 1).Value("Revision protection");
                    document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                        ProtectStructure = true,
                        LegacyPasswordHash = "CAFE"
                    });

                    SaveAfterPackageEdit(document, xlsOutputPath, package => {
                        DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection protection = package.WorkbookPart!.Workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection>()!;
                        protection.LockRevision = true;
                        protection.RevisionsPassword = "BEEF";
                    });
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorkbook workbook = result.Workbook;
                Assert.NotNull(workbook.Protection);
                Assert.True(workbook.Protection!.IsProtected);
                Assert.Equal("CAFE", workbook.Protection.LegacyPasswordHash);
                Assert.True(workbook.RevisionTrackingLocked);
                Assert.Equal((ushort)0xBEEF, workbook.RevisionTrackingPasswordHash);
                Assert.Contains(workbook.MetadataRecords, record => record.Kind == XlsWorkbookMetadataKind.RevisionProtection);
                Assert.Contains(workbook.MetadataRecords, record => record.Kind == XlsWorkbookMetadataKind.RevisionProtectionPassword);

                DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection projectedProtection = result.Document.SdkWorkbookPart().Workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.WorkbookProtection>()!;
                Assert.True(projectedProtection.LockStructure!.Value);
                Assert.Equal("CAFE", projectedProtection.WorkbookPassword!.Value);
                Assert.True(projectedProtection.LockRevision!.Value);
                Assert.Equal("BEEF", projectedProtection.RevisionsPassword!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorkbookWriteReservation() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Reservation");
                    sheet.Cell(1, 1).Value("Write reservation");
                    document.WriteReservation(new ExcelWorkbookWriteReservationOptions {
                        ReadOnlyRecommended = true,
                        UserName = "Native Writer",
                        LegacyPasswordHash = "CAFE"
                    });

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                Assert.NotNull(result.Workbook.WriteReservation);
                Assert.True(result.Workbook.WriteReservation!.ReadOnlyRecommended);
                Assert.Equal("CAFE", result.Workbook.WriteReservation.LegacyPasswordHash);
                Assert.Equal("Native Writer", result.Workbook.WriteReservation.UserName);

                ExcelWorkbookWriteReservationInfo reservation = result.Document.GetWriteReservation();
                Assert.True(reservation.Exists);
                Assert.True(reservation.ReadOnlyRecommended);
                Assert.Equal("Native Writer", reservation.UserName);
                Assert.Equal("CAFE", reservation.LegacyPasswordHash);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWriteAccessUserNameWithoutReservationPassword() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Reservation");
                    sheet.Cell(1, 1).Value("Write access");
                    document.WriteReservation(new ExcelWorkbookWriteReservationOptions {
                        ReadOnlyRecommended = true,
                        UserName = "Reservation Owner"
                    });

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                Assert.NotNull(result.Workbook.WriteReservation);
                Assert.True(result.Workbook.WriteReservation!.ReadOnlyRecommended);
                Assert.Null(result.Workbook.WriteReservation.LegacyPasswordHash);
                Assert.Null(result.Workbook.WriteReservation.UserName);
                Assert.Equal("Reservation Owner", result.Workbook.LastWriteUserName);
                Assert.Contains(result.Workbook.MetadataRecords, record => record.Kind == XlsWorkbookMetadataKind.FileSharing);
                Assert.Contains(result.Workbook.MetadataRecords, record => record.Kind == XlsWorkbookMetadataKind.WriteAccess);

                ExcelWorkbookWriteReservationInfo reservation = result.Document.GetWriteReservation();
                Assert.True(reservation.Exists);
                Assert.True(reservation.ReadOnlyRecommended);
                Assert.Equal("Reservation Owner", reservation.UserName);
                Assert.Null(reservation.LegacyPasswordHash);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalAndInternalHyperlinks() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet links = document.AddSheet("Links");
                    ExcelSheet target = document.AddSheet("Target");
                    target.Cell(2, 2).Value("Target cell");
                    links.SetHyperlink(1, 1, "https://evotec.xyz/xls", "Evotec", style: false);
                    links.SetInternalLink(2, 1, target, "B2", "Jump", style: false);
                    links.Cell(3, 1).Value("Spec");
                    AddExternalHyperlink(links, "A3", "../docs/spec.pdf", UriKind.Relative);
                    links.Cell(4, 1).Value("Unicode Spec");
                    AddExternalHyperlink(links, "A4", "../docs/zażółć.xlsx", UriKind.Relative);
                    links.SetHyperlink(5, 1, "mailto:support@officeimo.net", "Support", style: false);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorksheet worksheet = result.Workbook.Worksheets[0];
                Assert.Equal(5, worksheet.Hyperlinks.Count);
                LegacyXlsHyperlink externalLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 1 && link.StartColumn == 1);
                LegacyXlsHyperlink internalLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 2 && link.StartColumn == 1);
                LegacyXlsHyperlink relativeLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 3 && link.StartColumn == 1);
                LegacyXlsHyperlink unicodeRelativeLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 4 && link.StartColumn == 1);
                LegacyXlsHyperlink mailtoLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 5 && link.StartColumn == 1);
                Assert.True(externalLink.IsExternal);
                Assert.Equal("https://evotec.xyz/xls", externalLink.Target);
                Assert.False(internalLink.IsExternal);
                Assert.Equal("'Target'!B2", internalLink.Target);
                Assert.True(relativeLink.IsExternal);
                Assert.Equal("../docs/spec.pdf", relativeLink.Target);
                Assert.True(unicodeRelativeLink.IsExternal);
                Assert.Equal("../docs/zażółć.xlsx", unicodeRelativeLink.Target);
                Assert.True(mailtoLink.IsExternal);
                Assert.Equal("mailto:support@officeimo.net", mailtoLink.Target);

                LegacyXlsCell externalCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCell internalCell = Assert.Single(worksheet.Cells, cell => cell.Row == 2 && cell.Column == 1);
                LegacyXlsCell relativeCell = Assert.Single(worksheet.Cells, cell => cell.Row == 3 && cell.Column == 1);
                LegacyXlsCell unicodeRelativeCell = Assert.Single(worksheet.Cells, cell => cell.Row == 4 && cell.Column == 1);
                LegacyXlsCell mailtoCell = Assert.Single(worksheet.Cells, cell => cell.Row == 5 && cell.Column == 1);
                Assert.Equal("Evotec", Assert.IsType<string>(externalCell.Value));
                Assert.Equal("Jump", Assert.IsType<string>(internalCell.Value));
                Assert.Equal("Spec", Assert.IsType<string>(relativeCell.Value));
                Assert.Equal("Unicode Spec", Assert.IsType<string>(unicodeRelativeCell.Value));
                Assert.Equal("Support", Assert.IsType<string>(mailtoCell.Value));

                IReadOnlyDictionary<string, ExcelHyperlinkInfo> projectedLinks = result.Document.Sheets[0].GetHyperlinks();
                Assert.True(projectedLinks["A1"].IsExternal);
                Assert.Equal("https://evotec.xyz/xls", projectedLinks["A1"].Target);
                Assert.False(projectedLinks["A2"].IsExternal);
                Assert.Equal("'Target'!B2", projectedLinks["A2"].Target);
                Assert.True(projectedLinks["A3"].IsExternal);
                Assert.Equal("../docs/spec.pdf", projectedLinks["A3"].Target);
                Assert.True(projectedLinks["A4"].IsExternal);
                Assert.Equal("../docs/zażółć.xlsx", projectedLinks["A4"].Target);
                Assert.True(projectedLinks["A5"].IsExternal);
                Assert.Equal("mailto:support@officeimo.net", projectedLinks["A5"].Target);

                byte[] expectedHLinkClsid = {
                    0xd0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11,
                    0x8c, 0x82, 0x00, 0xaa, 0x00, 0x4b, 0xa9, 0x0b
                };
                Assert.All(GetBiffRecordPayloads(xlsOutputPath, 0x01b8), payload => {
                    Assert.True(payload.Length >= 24);
                    Assert.Equal(expectedHLinkClsid, payload.Skip(8).Take(16).ToArray());
                });
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesHyperlinkTooltips() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet links = document.AddSheet("Links");
                    ExcelSheet target = document.AddSheet("Target");
                    links.SetHyperlink(1, 1, "https://officeimo.net/legacy-xls", "OfficeIMO", style: false, tooltip: "Open OfficeIMO XLS docs");
                    links.SetInternalLink(2, 1, target, "A1", "Jump", style: false, tooltip: "Jump inside workbook");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorksheet worksheet = result.Workbook.Worksheets[0];
                Assert.Equal(2, worksheet.Hyperlinks.Count);
                LegacyXlsHyperlink externalLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 1 && link.StartColumn == 1);
                LegacyXlsHyperlink internalLink = Assert.Single(worksheet.Hyperlinks, link => link.StartRow == 2 && link.StartColumn == 1);
                Assert.Equal("https://officeimo.net/legacy-xls", externalLink.Target);
                Assert.Equal("Open OfficeIMO XLS docs", externalLink.Tooltip);
                Assert.Equal("'Target'!A1", internalLink.Target);
                Assert.Equal("Jump inside workbook", internalLink.Tooltip);

                IReadOnlyDictionary<string, ExcelHyperlinkInfo> projectedLinks = result.Document.Sheets[0].GetHyperlinks();
                Assert.Equal("Open OfficeIMO XLS docs", projectedLinks["A1"].Tooltip);
                Assert.Equal("Jump inside workbook", projectedLinks["A2"].Tooltip);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetAutoFilterRangeAndCriteria() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Filtered");
                    sheet.Cell(1, 1).Value("Status");
                    sheet.Cell(1, 2).Value("Amount");
                    sheet.Cell(1, 3).Value("Notes");
                    sheet.Cell(2, 1).Value("Open");
                    sheet.Cell(2, 2).Value(12d);
                    sheet.Cell(2, 3).Value("Ready");
                    sheet.Cell(3, 1).Value("Pending");
                    sheet.Cell(3, 2).Value(18d);
                    sheet.Cell(3, 3).Value("Review");
                    sheet.Cell(4, 1).Value("Closed");
                    sheet.Cell(4, 2).Value(25d);
                    sheet.Cell(4, 3).Value("Done");
                    sheet.Range("A1:C4").AutoFilter();
                    sheet.Range("A1:C4").AutoFilter().Column("Status").Equals(new[] { "Open", "Pending" });
                    sheet.Range("A1:C4").AutoFilter().Column("Amount").Between(10d, 20d);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal((ushort)3, legacySheet.AutoFilterDropDownCount);
                Assert.Equal(2, legacySheet.AutoFilterCriteria.Count);
                Assert.Contains(result.Workbook.DefinedNames, name =>
                    name.Name == "_FilterDatabase"
                    && name.Reference == "'Filtered'!$A$1:$C$4"
                    && name.LocalSheetIndex == 0
                    && name.Hidden
                    && name.BuiltIn);

                LegacyXlsAutoFilterCriteria statusCriteria = Assert.Single(legacySheet.AutoFilterCriteria, criteria => criteria.ColumnId == 0U);
                Assert.Equal(LegacyXlsAutoFilterKind.Custom, statusCriteria.Kind);
                Assert.Equal(LegacyXlsAutoFilterJoinOperator.Or, statusCriteria.JoinOperator);
                Assert.Equal(new[] { "Open", "Pending" }, statusCriteria.Conditions.Select(condition => condition.Value).ToArray());
                Assert.All(statusCriteria.Conditions, condition => Assert.Equal(LegacyXlsAutoFilterOperator.Equal, condition.Operator));

                LegacyXlsAutoFilterCriteria amountCriteria = Assert.Single(legacySheet.AutoFilterCriteria, criteria => criteria.ColumnId == 1U);
                Assert.Equal(LegacyXlsAutoFilterKind.Custom, amountCriteria.Kind);
                Assert.Equal(LegacyXlsAutoFilterJoinOperator.And, amountCriteria.JoinOperator);
                Assert.Equal(LegacyXlsAutoFilterOperator.GreaterThanOrEqual, amountCriteria.Conditions[0].Operator);
                Assert.Equal("10", amountCriteria.Conditions[0].Value);
                Assert.Equal(LegacyXlsAutoFilterOperator.LessThanOrEqual, amountCriteria.Conditions[1].Operator);
                Assert.Equal("20", amountCriteria.Conditions[1].Value);

                OpenXmlWorksheetPart worksheetPart = result.Document.Sheets[0].SdkWorksheetPart();
                OpenXmlAutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<OpenXmlAutoFilter>());
                Assert.Equal("A1:C4", autoFilter.Reference!.Value);
                List<OpenXmlFilterColumn> filterColumns = autoFilter.Elements<OpenXmlFilterColumn>().OrderBy(column => column.ColumnId?.Value ?? 0U).ToList();
                Assert.Equal(2, filterColumns.Count);
                Assert.Equal(new[] { "Open", "Pending" }, filterColumns[0].GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Filters>()!.Elements<OpenXmlFilter>().Select(filter => filter.Val!.Value).ToArray());
                OpenXmlCustomFilter lower = filterColumns[1].GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.CustomFilters>()!.Elements<OpenXmlCustomFilter>().First();
                OpenXmlCustomFilter upper = filterColumns[1].GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.CustomFilters>()!.Elements<OpenXmlCustomFilter>().Last();
                Assert.Equal(OpenXmlFilterOperatorValues.GreaterThanOrEqual, lower.Operator!.Value);
                Assert.Equal("10", lower.Val!.Value);
                Assert.Equal(OpenXmlFilterOperatorValues.LessThanOrEqual, upper.Operator!.Value);
                Assert.Equal("20", upper.Val!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetDataValidations() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Validation");
                    sheet.Cell(1, 2).Value("Status");
                    sheet.Cell(1, 3).Value("Quantity");
                    sheet.Cell(1, 4).Value("Discount");
                    sheet.Cell(1, 5).Value("Start");

                    sheet.Range("B2:B5").Validation().List(new[] { "Open", "Closed", "Pending" });
                    sheet.SetDataValidationMessages("B2:B5", new ExcelDataValidationMessageOptions {
                        PromptTitle = "Status",
                        Prompt = "Pick a status.",
                        ErrorTitle = "Invalid status",
                        Error = "Use one of the listed statuses.",
                        ErrorStyle = ExcelDataValidationErrorStyle.Warning,
                        SuppressDropDown = true
                    });
                    sheet.Range("C2:C5").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10, errorTitle: "Invalid quantity", errorMessage: "Use 1-10.");
                    sheet.Range("D2:D5").Validation().Decimal(ExcelDataValidationOperator.GreaterThan, 5.5d, allowBlank: false, errorTitle: "Invalid discount", errorMessage: "Use a value greater than 5.5.");
                    sheet.Range("E2:E5").Validation().Time(ExcelDataValidationOperator.Equal, TimeSpan.FromHours(9), allowBlank: true, errorTitle: "Invalid time", errorMessage: "Use 09:00.");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsDataValidationCollectionRecord collection = Assert.Single(legacySheet.DataValidationCollections);
                Assert.Equal(4U, collection.DeclaredValidationCount);
                Assert.Equal(4, legacySheet.DataValidations.Count);

                LegacyXlsDataValidation listValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.List);
                Assert.Equal(new[] { "Open", "Closed", "Pending" }, listValidation.ListItems.ToArray());
                Assert.Equal("B2:B5", Assert.Single(listValidation.Ranges));
                Assert.True(listValidation.AllowBlank);
                Assert.True(listValidation.ShowInputMessage);
                Assert.True(listValidation.ShowErrorMessage);
                Assert.True(listValidation.SuppressDropDown);
                Assert.Equal(LegacyXlsDataValidationErrorStyle.Warning, listValidation.ErrorStyle);
                Assert.Equal("Status", listValidation.PromptTitle);
                Assert.Equal("Pick a status.", listValidation.Prompt);
                Assert.Equal("Invalid status", listValidation.ErrorTitle);

                LegacyXlsDataValidation wholeValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.WholeNumber);
                Assert.Equal(LegacyXlsDataValidationOperator.Between, wholeValidation.Operator);
                Assert.Equal("1", wholeValidation.Formula1);
                Assert.Equal("10", wholeValidation.Formula2);
                Assert.Equal("C2:C5", Assert.Single(wholeValidation.Ranges));

                LegacyXlsDataValidation decimalValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.Decimal);
                Assert.Equal(LegacyXlsDataValidationOperator.GreaterThan, decimalValidation.Operator);
                Assert.Equal("5.5", decimalValidation.Formula1);
                Assert.False(decimalValidation.AllowBlank);

                LegacyXlsDataValidation timeValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.Time);
                Assert.Equal(LegacyXlsDataValidationOperator.Equal, timeValidation.Operator);
                Assert.Equal(TimeSpan.FromHours(9).TotalDays.ToString(CultureInfo.InvariantCulture), timeValidation.Formula1);

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                ExcelDataValidation projectedList = Assert.Single(projectedSheet.GetDataValidations("B2:B5"));
                Assert.Equal(ExcelDataValidationType.List, projectedList.Type);
                Assert.Equal("\"Open,Closed,Pending\"", projectedList.Formula1);
                Assert.True(projectedList.SuppressDropDown);
                Assert.Equal(ExcelDataValidationErrorStyle.Warning, projectedList.ErrorStyle);

                ExcelDataValidation projectedWhole = Assert.Single(projectedSheet.GetDataValidations("C2:C5"));
                Assert.Equal(ExcelDataValidationType.Whole, projectedWhole.Type);
                Assert.Equal(ExcelDataValidationOperator.Between, projectedWhole.Operator);
                Assert.Equal("1", projectedWhole.Formula1);
                Assert.Equal("10", projectedWhole.Formula2);

                ExcelDataValidation projectedDecimal = Assert.Single(projectedSheet.GetDataValidations("D2:D5"));
                Assert.Equal(ExcelDataValidationType.Decimal, projectedDecimal.Type);
                Assert.Equal(ExcelDataValidationOperator.GreaterThan, projectedDecimal.Operator);
                Assert.Equal("5.5", projectedDecimal.Formula1);

                ExcelDataValidation projectedTime = Assert.Single(projectedSheet.GetDataValidations("E2:E5"));
                Assert.Equal(ExcelDataValidationType.Time, projectedTime.Type);
                Assert.Equal(ExcelDataValidationOperator.Equal, projectedTime.Operator);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_RebasesDataValidationFormulaReferencesToSqrefAnchor() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Validation");
                    sheet.Cell(1, 1).Value("Header");
                    sheet.Cell(2, 1).Value(1d);
                    sheet.Range("A2:A5").Validation().CustomFormula("A2>0");

                    document.Save(xlsOutputPath);
                }

                byte[] payload = Assert.Single(GetBiffRecordPayloads(xlsOutputPath, 0x01be));
                byte[] formulaTokens = ReadDataValidationFormulaTokens(payload, formulaIndex: 0);
                Assert.Contains((byte)0x4c, formulaTokens);
                Assert.DoesNotContain((byte)0x44, formulaTokens);

                int refOffset = Array.IndexOf(formulaTokens, (byte)0x4c);
                Assert.True(refOffset >= 0);
                Assert.Equal((ushort)0, ReadUInt16(formulaTokens, refOffset + 1));
                Assert.Equal((ushort)0xc000, ReadUInt16(formulaTokens, refOffset + 3));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetConditionalFormatting() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Conditions");
                    sheet.Cell(1, 2).Value("Amount");
                    sheet.Cell(2, 2).Value(8d);
                    sheet.Cell(3, 2).Value(12d);
                    sheet.Cell(1, 3).Value("Band");
                    sheet.Cell(2, 3).Value(3d);
                    sheet.Cell(3, 3).Value(7d);
                    sheet.Cell(1, 4).Value("Formula");
                    sheet.Cell(2, 4).Value(1d);
                    sheet.Cell(3, 4).Value(-1d);

                    sheet.Range("B2:B5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10");
                    sheet.Range("C2:C5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.Between, "1", "5");
                    sheet.Range("D2:D5").ConditionalFormat().Formula("D2>0");

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal(3, legacySheet.ConditionalFormattings.Count);

                LegacyXlsConditionalFormatting greaterThanRule = Assert.Single(legacySheet.ConditionalFormattings, rule =>
                    rule.Type == LegacyXlsConditionalFormattingType.CellIs
                    && rule.Operator == LegacyXlsConditionalFormattingOperator.GreaterThan);
                Assert.Equal("B2:B5", Assert.Single(greaterThanRule.Ranges));
                Assert.Equal("10", greaterThanRule.Formula1);
                Assert.Null(greaterThanRule.Formula2);

                LegacyXlsConditionalFormatting betweenRule = Assert.Single(legacySheet.ConditionalFormattings, rule =>
                    rule.Type == LegacyXlsConditionalFormattingType.CellIs
                    && rule.Operator == LegacyXlsConditionalFormattingOperator.Between);
                Assert.Equal("C2:C5", Assert.Single(betweenRule.Ranges));
                Assert.Equal("1", betweenRule.Formula1);
                Assert.Equal("5", betweenRule.Formula2);

                LegacyXlsConditionalFormatting expressionRule = Assert.Single(legacySheet.ConditionalFormattings, rule =>
                    rule.Type == LegacyXlsConditionalFormattingType.Formula);
                Assert.Equal("D2:D5", Assert.Single(expressionRule.Ranges));
                Assert.Equal("D2>0", expressionRule.Formula1);

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                ExcelConditionalFormat projectedGreaterThan = Assert.Single(projectedSheet.GetConditionalFormattingRules("B2:B5"));
                Assert.Equal(ExcelConditionalFormatType.CellIs, projectedGreaterThan.Type);
                Assert.Equal(ExcelConditionalFormattingOperator.GreaterThan, projectedGreaterThan.Operator);
                Assert.Equal(new[] { "10" }, projectedGreaterThan.Formulas);

                ExcelConditionalFormat projectedBetween = Assert.Single(projectedSheet.GetConditionalFormattingRules("C2:C5"));
                Assert.Equal(ExcelConditionalFormatType.CellIs, projectedBetween.Type);
                Assert.Equal(ExcelConditionalFormattingOperator.Between, projectedBetween.Operator);
                Assert.Equal(new[] { "1", "5" }, projectedBetween.Formulas);

                ExcelConditionalFormat projectedExpression = Assert.Single(projectedSheet.GetConditionalFormattingRules("D2:D5"));
                Assert.Equal(ExcelConditionalFormatType.Expression, projectedExpression.Type);
                Assert.Equal(new[] { "D2>0" }, projectedExpression.Formulas);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_RebasesConditionalFormattingFormulaReferencesToSqrefAnchor() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Conditions");
                    sheet.Cell(2, 1).Value(1d);
                    sheet.Range("A2:A5").ConditionalFormat().Formula("A2>0");

                    document.Save(xlsOutputPath);
                }

                byte[] payload = Assert.Single(GetBiffRecordPayloads(xlsOutputPath, 0x01b1));
                byte[] formulaTokens = ReadConditionalFormattingFormulaTokens(payload, formulaIndex: 0);
                Assert.Contains((byte)0x4c, formulaTokens);
                Assert.DoesNotContain((byte)0x44, formulaTokens);

                int refOffset = Array.IndexOf(formulaTokens, (byte)0x4c);
                Assert.True(refOffset >= 0);
                Assert.Equal((ushort)0, ReadUInt16(formulaTokens, refOffset + 1));
                Assert.Equal((ushort)0xc000, ReadUInt16(formulaTokens, refOffset + 3));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesWorksheetComments() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Comments");
                    sheet.Cell(1, 1).Value("Review");
                    sheet.Cell(2, 2).Value("Unicode");
                    sheet.AddComment(1, 1, "Review this cell", author: "Alice", initials: "AK");
                    sheet.AddComment(2, 2, "Zażółć note", author: "Żaneta");

                    document.Save(xlsOutputPath);
                }

                AssertWorkbookOpensViaExcelComWhenAvailable(
                    xlsOutputPath,
                    "The XLS workbook with multiple comments failed to open in desktop Excel.");
                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal(2, legacySheet.Comments.Count);
                byte[] drawingGroupPayload = Assert.Single(GetBiffRecordPayloads(xlsOutputPath, 0x00eb));
                Assert.True(drawingGroupPayload.Length > 8);
                IReadOnlyList<byte[]> drawingPayloads = GetBiffRecordPayloads(xlsOutputPath, 0x00ec);
                Assert.Equal(4, drawingPayloads.Count);
                AssertCommentDrawingInfo(drawingPayloads[0], expectedShapeCount: 3, expectedLastShapeId: 1026);
                Assert.Equal(8, drawingPayloads[1].Length);
                Assert.True(drawingPayloads[2].Length > 8);
                Assert.Equal(8, drawingPayloads[3].Length);
                AssertBiffRecordOccursBefore(xlsOutputPath, 0x0085, 0x00eb);
                AssertBiffRecordOccursBefore(xlsOutputPath, 0x00eb, 0x00fc);

                LegacyXlsComment firstLegacyComment = Assert.Single(legacySheet.Comments, comment => comment.Row == 1 && comment.Column == 1);
                Assert.Equal("Review this cell", firstLegacyComment.Text);
                Assert.Equal("Alice (AK)", firstLegacyComment.Author);
                Assert.True(firstLegacyComment.HasAnchor);

                LegacyXlsComment secondLegacyComment = Assert.Single(legacySheet.Comments, comment => comment.Row == 2 && comment.Column == 2);
                Assert.Equal("Zażółć note", secondLegacyComment.Text);
                Assert.Equal("Żaneta", secondLegacyComment.Author);
                Assert.True(secondLegacyComment.HasAnchor);

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                ExcelCommentInfo firstProjectedComment = Assert.Single(projectedSheet.GetComments(), comment => comment.CellReference == "A1");
                Assert.Equal("Review this cell", firstProjectedComment.Text);
                Assert.Equal("Alice (AK)", firstProjectedComment.Author);

                ExcelCommentInfo secondProjectedComment = Assert.Single(projectedSheet.GetComments(), comment => comment.CellReference == "B2");
                Assert.Equal("Zażółć note", secondProjectedComment.Text);
                Assert.Equal("Żaneta", secondProjectedComment.Author);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesRichTextWorksheetComments() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Rich Comments");
                    sheet.Cell(1, 1).Value("Review");
                    sheet.AddComment(
                        1,
                        1,
                        new[] {
                            new ExcelRichTextRun("Important ") {
                                Bold = true,
                                Color = global::OfficeIMO.OfficeColor.Parse("#123456"),
                                FontFamily = "Consolas",
                                FontSize = global::OfficeIMO.OfficeLength.Points(13D)
                            },
                            new ExcelRichTextRun("note") {
                                Italic = true,
                                Underline = true,
                                FontFamily = "Arial",
                                FontSize = global::OfficeIMO.OfficeLength.Points(11D)
                            }
                        },
                        author: "Alice",
                        initials: "AK");

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsComment legacyComment = Assert.Single(legacySheet.Comments);
                Assert.Equal("Important note", legacyComment.Text);
                Assert.Equal("Alice (AK)", legacyComment.Author);
                Assert.Equal(2, legacyComment.FormattingRuns.Count);

                ExcelCommentInfo projectedComment = Assert.Single(result.Document.Sheets[0].GetComments());
                Assert.Equal("Important note", projectedComment.Text);
                Assert.Equal("Alice (AK)", projectedComment.Author);
                Assert.Equal(2, projectedComment.RichTextRuns.Count);

                ExcelRichTextRun firstRun = projectedComment.RichTextRuns[0];
                Assert.Equal("Important ", firstRun.Text);
                Assert.True(firstRun.Bold);
                Assert.False(firstRun.Italic);
                Assert.Equal("FF123456", firstRun.Color?.ToArgbHex());
                Assert.Equal("Consolas", firstRun.FontFamily);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(13D), firstRun.FontSize);

                ExcelRichTextRun secondRun = projectedComment.RichTextRuns[1];
                Assert.Equal("note", secondRun.Text);
                Assert.False(secondRun.Bold);
                Assert.True(secondRun.Italic);
                Assert.True(secondRun.Underline);
                Assert.Equal("Arial", secondRun.FontFamily);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(11D), secondRun.FontSize);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesDefinedNamesAndPrintNames() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet names = document.AddSheet("Names");
                    ExcelSheet scoped = document.AddSheet("Scoped");
                    names.Cell(1, 1).Value("North");
                    names.Cell(2, 2).Value(125d);
                    scoped.Cell(3, 3).Value("Local");

                    document.SetNamedRange("SalesBlock", "'Names'!A1:B2", save: false);
                    document.SetNamedRange("LocalCell", "C3", scoped, save: false, hidden: true);
                    names.PageSetup.PrintArea = "A1:C5";
                    names.PageSetup.PrintTitles(firstRow: 1, lastRow: 2, firstColumn: 1, lastColumn: 2);

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                Assert.Equal(4, result.Workbook.DefinedNames.Count);

                LegacyXlsDefinedName globalName = Assert.Single(result.Workbook.DefinedNames, name => name.Name == "SalesBlock");
                Assert.Null(globalName.LocalSheetIndex);
                Assert.False(globalName.Hidden);
                Assert.False(globalName.BuiltIn);
                Assert.Equal("'Names'!$A$1:$B$2", globalName.Reference);

                LegacyXlsDefinedName localName = Assert.Single(result.Workbook.DefinedNames, name => name.Name == "LocalCell");
                Assert.Equal(1, localName.LocalSheetIndex);
                Assert.True(localName.Hidden);
                Assert.False(localName.BuiltIn);
                Assert.Equal("'Scoped'!$C$3", localName.Reference);

                LegacyXlsDefinedName printArea = Assert.Single(result.Workbook.DefinedNames, name => name.Name == "_xlnm.Print_Area");
                Assert.Equal(0, printArea.LocalSheetIndex);
                Assert.True(printArea.BuiltIn);
                Assert.Equal("'Names'!$A$1:$C$5", printArea.Reference);

                LegacyXlsDefinedName printTitles = Assert.Single(result.Workbook.DefinedNames, name => name.Name == "_xlnm.Print_Titles");
                Assert.Equal(0, printTitles.LocalSheetIndex);
                Assert.True(printTitles.BuiltIn);
                Assert.Equal("'Names'!$1:$2,'Names'!$A:$B", printTitles.Reference);

                Assert.Equal("'Names'!$A$1:$B$2", result.Document.GetNamedRangeText("SalesBlock"));
                Assert.Equal("$C$3", result.Document.GetNamedRangeText("LocalCell", result.Document.Sheets[1]));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalWorkbookFormulaReferences() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("ExternalRefs");
                    sheet.Cell(1, 1).Value(2d);
                    sheet.Cell(1, 1).Formula("'[Budget.xls]Other'!$A$1");
                    sheet.Cell(2, 1).Value(5d);
                    sheet.Cell(2, 1).Formula("SUM('[Budget.xls]Other'!$A$1:$B$2)");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference externalReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                Assert.Equal("Budget.xls", externalReference.Target);
                Assert.Equal(new[] { "Other" }, externalReference.SheetNames);

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                AssertNumericFormula(worksheet, 1, 2d, "'[Budget.xls]Other'!$A$1");
                AssertNumericFormula(worksheet, 2, 5d, "SUM('[Budget.xls]Other'!$A$1:$B$2)");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalDefinedNameFormulaReferences() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("ExternalNames");
                    sheet.Cell(1, 1).Value(0.25d);
                    sheet.Cell(1, 1).Formula("[Budget.xls]TaxRate");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference externalReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                Assert.Equal("Budget.xls", externalReference.Target);
                Assert.Equal(new[] { "Sheet1" }, externalReference.SheetNames);
                LegacyXlsExternalName externalName = Assert.Single(externalReference.ExternalNames);
                Assert.Equal("TaxRate", externalName.Name);
                Assert.Equal(LegacyXlsExternalNameBodyKind.ExternalDefinedName, externalName.BodyKind);

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                AssertNumericFormula(worksheet, 1, 0.25d, "'Budget.xls'!TaxRate");
                Assert.Contains(result.Workbook.FormulaTokenRecords, token =>
                    token.TokenName == "PtgNameX"
                    && token.OperandKind == "ExternalName");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSelfSupBookForInternal3DReferencesWithoutExternalLinks() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet first = document.AddSheet("First");
                    ExcelSheet second = document.AddSheet("Second");
                    second.Cell(1, 1).Value(42d);
                    first.Cell(1, 1).Value(42d);
                    first.Cell(1, 1).Formula("Second!A1");

                    document.Save(xlsOutputPath);
                }

                byte[] supBookPayload = Assert.Single(GetBiffRecordPayloads(xlsOutputPath, 0x01ae));
                Assert.Equal(4, supBookPayload.Length);
                Assert.Equal((ushort)2, ReadUInt16(supBookPayload, 0));
                Assert.Equal((ushort)0x0401, ReadUInt16(supBookPayload, 2));

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference selfReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.Self);
                Assert.Equal(2, selfReference.SheetCount);
                Assert.DoesNotContain(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets, sheet => sheet.Name == "First");
                AssertNumericFormula(worksheet, 1, 42d, "'Second'!A1");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_FormulaEncoder_UsesUnionBeforeIntersectionForReferenceOperators() {
            Assert.True(
                LegacyXlsFormulaEncoder.TryEncode("A1,B1 C1", LegacyXlsFormulaNameIndex.Empty, formulaSheetIndex: -1, out byte[] tokens, out string? reason),
                reason);

            Assert.Equal((byte)0x10, tokens[tokens.Length - 1]);
            Assert.Contains((byte)0x0f, tokens);
        }

        [Fact]
        public void LegacyXls_FormulaEncoder_HandlesNestedReferenceUnions() {
            string formula = "(A1)";
            for (int index = 0; index < 32; index++) formula = "(" + formula + ",B1)";

            Assert.True(LegacyXlsFormulaEncoder.TryEncode(formula, out byte[] tokens, out string? reason), reason);
            Assert.NotEmpty(tokens);
        }

        [Fact]
        public void LegacyXls_FormulaEncoder_RejectsExcessiveSyntacticNestingAtEveryEntry() {
            string formula = new string('(', 65) + "A1" + new string(')', 65);
            Assert.False(LegacyXlsFormulaEncoder.TryEncode(formula, out _, out string? formulaReason));
            Assert.Contains("nesting", formulaReason, StringComparison.OrdinalIgnoreCase);
            Assert.False(LegacyXlsFormulaEncoder.TryEncodeListSource(formula, LegacyXlsFormulaNameIndex.Empty,
                formulaSheetIndex: -1, out _, out string? listReason));
            Assert.Contains("nesting", listReason, StringComparison.OrdinalIgnoreCase);
            Assert.False(LegacyXlsFormulaEncoder.TryEncodeFormulaRecord(formula, LegacyXlsFormulaNameIndex.Empty,
                formulaSheetIndex: -1, out _, out _, out string? recordReason));
            Assert.Contains("nesting", recordReason, StringComparison.OrdinalIgnoreCase);
        }

        [Theory]
        [InlineData("B:C,D:E")]
        [InlineData("1:1 2:2")]
        public void LegacyXls_FormulaEncoder_RetainsWholeRowAndColumnReferenceTerms(string formula) {
            Assert.True(LegacyXlsFormulaEncoder.TryEncode(formula, out byte[] tokens, out string? reason), reason);
            Assert.NotEmpty(tokens);
        }

        [Fact]
        public void LegacyXls_FormulaEncoder_RejectsFlatOperatorAndOversizedTextInputs() {
            foreach (string formula in new[] {
                string.Join(",", Enumerable.Repeat("A1", 514)),
                string.Join("+", Enumerable.Repeat("1", 514))
            }) {
                Assert.False(LegacyXlsFormulaEncoder.TryEncode(formula, out _, out string? reason));
                Assert.Contains("operators", reason, StringComparison.OrdinalIgnoreCase);
            }
            Assert.False(LegacyXlsFormulaEncoder.TryEncode(new string('A', 131_073), out _, out string? lengthReason));
            Assert.Contains("characters", lengthReason, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksFutureFunctionAliasesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("function newer than BIFF8", (document, sheet) => {
                sheet.Cell(1, 1).Value("North");
                sheet.Cell(2, 1).Value("South");
                sheet.Cell(1, 2).Value(10d);
                sheet.Cell(2, 2).Value(20d);
                sheet.Cell(1, 3).Formula("_xlfn.LET(_xlpm.x,B1,_xlpm.x+B2)");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedFormulaTokenPayloadsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("formula token payload lengths outside BIFF8 limits", (document, sheet) => {
                string longLiteral = "\"" + new string('A', 255) + "\"";
                string formula = string.Join("&", Enumerable.Repeat(longLiteral, 260));

                sheet.Cell(1, 1).Value("cached text");
                ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(item => item.Reference == "A1");
                cell.CellFormula = new ExcelGridFormula(formula);
                sheet.MarkRequiresSavePreparation();
            }, formatLimit: true);
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSingleCellArrayFormula() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Array Formula");
                    sheet.Cell(1, 1).Value(2d);
                    sheet.Cell(2, 1).Value(3d);
                    sheet.Cell(3, 1).Value(5d);
                    sheet.SetArrayFormula("A3:A3", "A1+A2");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                AssertNumericFormula(worksheet, 3, 5d, "A1+A2");

                LegacyXlsArrayFormulaRecord arrayFormula = Assert.Single(worksheet.ArrayFormulaRecords);
                Assert.Equal("A3", arrayFormula.Range);
                Assert.Equal(1, arrayFormula.DeclaredCellCount);
                Assert.Equal(1, arrayFormula.MatchedFormulaCellCount);
                Assert.True(arrayFormula.FormulaTextProjected);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesMultiCellArrayFormulaWithCachedResults() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Array Formula");
                    sheet.Cell(1, 1).Value(2d);
                    sheet.Cell(2, 1).Value(3d);
                    sheet.Cell(1, 2).Value(5d);
                    sheet.SetArrayFormula("B1:B2", "SUM(A1:A2)");
                    sheet.Cell(2, 2).Value(5d);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                AssertArrayFormulaCell(worksheet, 1, 2, 5d, "SUM(A1:A2)");
                AssertArrayFormulaCell(worksheet, 2, 2, 5d, "SUM(A1:A2)");

                LegacyXlsArrayFormulaRecord arrayFormula = Assert.Single(worksheet.ArrayFormulaRecords);
                Assert.Equal("B1:B2", arrayFormula.Range);
                Assert.Equal(2, arrayFormula.DeclaredCellCount);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSharedFormulaRecords() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Shared Formula");
                    sheet.Cell(1, 1).Value(10d);
                    sheet.Cell(2, 1).Value(20d);
                    sheet.Cell(3, 1).Value(30d);
                    sheet.Cell(1, 2).Value(15d);
                    sheet.Cell(2, 2).Value(25d);
                    sheet.Cell(3, 2).Value(35d);
                    sheet.Cell(1, 2).Formula("A1+5");
                    sheet.Cell(2, 2).Formula("A2+5");
                    sheet.Cell(3, 2).Formula("A3+5");

                    ExcelGridCell sharedRoot = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B1", StringComparison.OrdinalIgnoreCase));
                    sharedRoot.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                    sharedRoot.CellFormula.SharedIndex = 0U;
                    sharedRoot.CellFormula.Reference = "B1:B3";

                    foreach (string reference in new[] { "B2", "B3" }) {
                        ExcelGridCell sharedFollower = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                            .Single(cell => string.Equals(cell.Reference, reference, StringComparison.OrdinalIgnoreCase));
                        sharedFollower.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                        sharedFollower.CellFormula.SharedIndex = 0U;
                        sharedFollower.CellFormula.Text = string.Empty;
                    }

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                AssertSharedFormulaCell(worksheet, 1, 15d, "A1+5");
                AssertSharedFormulaCell(worksheet, 2, 25d, "A2+5");
                AssertSharedFormulaCell(worksheet, 3, 35d, "A3+5");
                Assert.Equal(3, result.ImportReport.FormulaTokensByContext["SharedFormula"]);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_MaterializesSharedFormula3DReferences() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet data = document.AddSheet("Data");
                    data.Cell(1, 1).Value(10d);
                    data.Cell(2, 1).Value(20d);

                    ExcelSheet sheet = document.AddSheet("Shared Formula");
                    sheet.Cell(1, 2).Value(15d);
                    sheet.Cell(2, 2).Value(25d);
                    sheet.Cell(1, 2).Formula("Data!A1+5");
                    sheet.Cell(2, 2).Formula("Data!A2+5");

                    ExcelGridCell sharedRoot = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B1", StringComparison.OrdinalIgnoreCase));
                    sharedRoot.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                    sharedRoot.CellFormula.SharedIndex = 0U;
                    sharedRoot.CellFormula.Reference = "B1:B2";

                    ExcelGridCell sharedFollower = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B2", StringComparison.OrdinalIgnoreCase));
                    sharedFollower.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                    sharedFollower.CellFormula.SharedIndex = 0U;
                    sharedFollower.CellFormula.Text = string.Empty;

                    document.Save(xlsOutputPath);
                }

                Assert.Empty(GetBiffRecordPayloads(xlsOutputPath, 0x04bc));
                using ExcelDocument readback = ExcelDocument.Load(xlsOutputPath);
                ExcelSheet formulas = readback.GetSheet("Shared Formula");
                Assert.Equal("'Data'!A1+5", formulas.GetFormulaText(1, 2));
                Assert.Equal("'Data'!A2+5", formulas.GetFormulaText(2, 2));
                formulas.Calculate();
                Assert.Equal(15D, formulas.Cell(1, 2).GetValue<double>());
                Assert.Equal(25D, formulas.Cell(2, 2).GetValue<double>());
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSharedFormulaUseCountForWholeRange() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Shared Formula");
                    sheet.Cell(1, 1).Value(10d);
                    sheet.Cell(2, 1).Value(20d);

                    int[,] sharedCells = { { 1, 2 }, { 1, 3 }, { 2, 2 }, { 2, 3 } };
                    for (int i = 0; i < sharedCells.GetLength(0); i++) {
                        sheet.Cell(sharedCells[i, 0], sharedCells[i, 1]).Value(15d);
                        sheet.Cell(sharedCells[i, 0], sharedCells[i, 1]).Formula("A1+5");
                    }

                    ExcelGridCell sharedRoot = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B1", StringComparison.OrdinalIgnoreCase));
                    sharedRoot.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                    sharedRoot.CellFormula.SharedIndex = 0U;
                    sharedRoot.CellFormula.Reference = "B1:C2";

                    foreach (string reference in new[] { "C1", "B2", "C2" }) {
                        ExcelGridCell sharedFollower = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                            .Single(cell => string.Equals(cell.Reference, reference, StringComparison.OrdinalIgnoreCase));
                        sharedFollower.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                        sharedFollower.CellFormula.SharedIndex = 0U;
                        sharedFollower.CellFormula.Text = string.Empty;
                    }

                    document.Save(xlsOutputPath);
                }

                byte[] sharedFormulaPayload = Assert.Single(GetBiffRecordPayloads(xlsOutputPath, 0x04bc));
                Assert.Equal(4, sharedFormulaPayload[7]);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSharedFormulaRangesAboveBiffUseLimitAsCellFormulas() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Shared");
                    for (int row = 1; row <= 256; row++) {
                        sheet.Cell(row, 1).Value(row);
                        sheet.Cell(row, 2).Value(row + 5);
                        sheet.Cell(row, 2).Formula($"A{row}+5");
                    }

                    ExcelGridCell sharedRoot = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B1", StringComparison.OrdinalIgnoreCase));
                    sharedRoot.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                    sharedRoot.CellFormula.SharedIndex = 0U;
                    sharedRoot.CellFormula.Reference = "B1:B256";

                    foreach (ExcelGridCell sharedFollower in ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Where(cell => !string.Equals(cell.Reference, "B1", StringComparison.OrdinalIgnoreCase)
                            && cell.Reference?.StartsWith("B", StringComparison.OrdinalIgnoreCase) == true)) {
                        sharedFollower.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                        sharedFollower.CellFormula.SharedIndex = 0U;
                        sharedFollower.CellFormula.Text = string.Empty;
                    }

                    sheet.MarkRequiresSavePreparation();
                    document.Save(xlsOutputPath);
                }

                // BIFF8 shares a formula over at most 255 cells, so a larger range is written cell by cell without loss.
                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell last = Assert.Single(worksheet.Cells, cell => cell.Row == 256 && cell.Column == 2);
                Assert.True(last.IsFormula);
                Assert.Equal("A256+5", last.FormulaText);
                Assert.Equal(261d, Assert.IsType<double>(last.Value));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksSharedFormulaWithoutDefinitionBeforeWriting() {
            AssertNativeXlsSaveNotSupported("shared formula definition", (document, sheet) => {
                sheet.Cell(1, 1).Value(10d);
                sheet.Cell(1, 2).Value(15d);
                sheet.Cell(1, 2).Formula("A1+5");

                ExcelGridCell sharedFollower = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .Single(cell => string.Equals(cell.Reference, "B1", StringComparison.OrdinalIgnoreCase));
                sharedFollower.CellFormula!.FormulaType = ExcelFormulaKind.Shared;
                sharedFollower.CellFormula.SharedIndex = 0U;
                sharedFollower.CellFormula.Text = string.Empty;
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedFeatureFamiliesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("AutoFilter equality lists with more than two values", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Cell(3, 1).Value("Beta");
                sheet.Cell(4, 1).Value("Gamma");
                sheet.Range("A1:A2").AutoFilter();
                sheet.Range("A1:A2").AutoFilter().Column("Name").Equals(new[] { "Alpha", "Beta", "Gamma" });
            });

            AssertNativeXlsSaveNotSupported("conditional formatting visual or extension payloads", (document, sheet) => {
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(3, 1).Value(3d);
                sheet.Range("A1:A3").ConditionalFormat().ColorScale(global::OfficeIMO.OfficeColor.FromRgba(0xFF, 0x00, 0x00, 0xFF), global::OfficeIMO.OfficeColor.FromRgba(0x00, 0xFF, 0x00, 0xFF));
            });

            AssertNativeXlsSaveNotSupported("unsupported external hyperlink targets", (document, sheet) => {
                sheet.Cell(1, 1).Value("Script");
                AddExternalHyperlink(sheet, "A1", "javascript:alert(1)", UriKind.Absolute);
            });

            AssertNativeXlsSaveNotSupportedAfterPackageEdit("defined-name formulas outside the supported native XLS formula subset", (document, sheet) => {
                sheet.Cell(1, 1).Value("Named");
            }, (package, worksheetPart) => {
                DocumentFormat.OpenXml.Spreadsheet.Workbook workbook = package.WorkbookPart!.Workbook;
                workbook.DefinedNames ??= new DocumentFormat.OpenXml.Spreadsheet.DefinedNames();
                workbook.DefinedNames.Append(new DocumentFormat.OpenXml.Spreadsheet.DefinedName {
                    Name = "FormulaName",
                    Text = "SUM(SalesTable[Amount])"
                });
            });

            AssertNativeXlsSaveNotSupported("tables", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.AddTable("A1:A2", hasHeaderRow: true, name: "UnsupportedTable", ExcelTableStyle.TableStyleMedium2);
            });
        }

        private static void AssertLegacyXlsStreamCell(MemoryStream stream, int row, int column, string expectedValue) {
            stream.Position = 0;
            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(stream);
            LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
            LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == row && item.Column == column);
            Assert.Equal(expectedValue, Assert.IsType<string>(cell.Value));
        }

        private static LegacyXlsFont GetLegacyFont(LegacyXlsWorkbook workbook, ushort fontIndex) {
            int index = fontIndex < 4 ? fontIndex : fontIndex > 4 ? fontIndex - 1 : -1;
            Assert.InRange(index, 0, workbook.Fonts.Count - 1);
            return workbook.Fonts[index];
        }

        private static void AssertNumericFormula(LegacyXlsWorksheet worksheet, int row, double expectedValue, string expectedFormulaText, int? precision = null) {
            LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == row && item.Column == 1);
            Assert.True(cell.IsFormula);
            double actualValue = Assert.IsType<double>(cell.Value);
            if (precision.HasValue) {
                Assert.Equal(expectedValue, actualValue, precision.Value);
            } else {
                Assert.Equal(expectedValue, actualValue);
            }

            Assert.Equal(expectedFormulaText, cell.FormulaText);
        }

        private static void AssertTextFormula(LegacyXlsWorksheet worksheet, int row, string expectedValue, string expectedFormulaText) {
            LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == row && item.Column == 1);
            Assert.True(cell.IsFormula);
            Assert.Equal(LegacyXlsCellValueKind.Text, cell.Kind);
            Assert.Equal(expectedValue, Assert.IsType<string>(cell.Value));
            Assert.Equal(expectedFormulaText, cell.FormulaText);
        }

        private static void AssertBooleanFormula(LegacyXlsWorksheet worksheet, int row, bool expectedValue, string expectedFormulaText) {
            LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == row && item.Column == 1);
            Assert.True(cell.IsFormula);
            Assert.Equal(LegacyXlsCellValueKind.Boolean, cell.Kind);
            Assert.Equal(expectedValue, Assert.IsType<bool>(cell.Value));
            Assert.Equal(expectedFormulaText, cell.FormulaText);
        }

        private static void AssertSharedFormulaCell(LegacyXlsWorksheet worksheet, int row, double expectedValue, string expectedFormulaText) {
            LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == row && item.Column == 2);
            Assert.True(cell.IsFormula);
            Assert.Equal(expectedValue, Assert.IsType<double>(cell.Value));
            Assert.Equal(expectedFormulaText, cell.FormulaText);
        }

        private static void AssertArrayFormulaCell(LegacyXlsWorksheet worksheet, int row, int column, double expectedValue, string expectedFormulaText) {
            LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == row && item.Column == column);
            Assert.True(cell.IsFormula);
            Assert.Equal(expectedValue, Assert.IsType<double>(cell.Value));
            Assert.Equal(expectedFormulaText, cell.FormulaText);
        }

        private static byte[] ReadDataValidationFormulaTokens(byte[] payload, int formulaIndex) {
            Assert.True(formulaIndex == 0 || formulaIndex == 1);
            int offset = 4;
            for (int i = 0; i < 4; i++) {
                ushort characterCount = ReadUInt16(payload, offset);
                byte flags = payload[offset + 2];
                offset += 3 + (((flags & 0x01) != 0) ? characterCount * 2 : characterCount);
            }

            byte[] firstFormula = ReadDataValidationFormulaTokens(payload, ref offset);
            if (formulaIndex == 0) {
                return firstFormula;
            }

            return ReadDataValidationFormulaTokens(payload, ref offset);
        }

        private static byte[] ReadDataValidationFormulaTokens(byte[] payload, ref int offset) {
            ushort tokenLength = ReadUInt16(payload, offset);
            offset += 4;
            byte[] tokens = new byte[tokenLength];
            Buffer.BlockCopy(payload, offset, tokens, 0, tokens.Length);
            offset += tokenLength;
            return tokens;
        }

        private static byte[] ReadConditionalFormattingFormulaTokens(byte[] payload, int formulaIndex) {
            Assert.True(formulaIndex == 0 || formulaIndex == 1);
            ushort firstFormulaLength = ReadUInt16(payload, 2);
            ushort secondFormulaLength = ReadUInt16(payload, 4);
            // The formulas end the record, after a format of any length.
            int offset = payload.Length - firstFormulaLength - secondFormulaLength;
            if (formulaIndex == 1) {
                offset += firstFormulaLength;
            }

            ushort tokenLength = formulaIndex == 0 ? firstFormulaLength : secondFormulaLength;
            byte[] tokens = new byte[tokenLength];
            Buffer.BlockCopy(payload, offset, tokens, 0, tokens.Length);
            return tokens;
        }

        private static IReadOnlyList<byte[]> GetBiffRecordPayloads(string xlsPath, ushort recordType) {
            byte[] fileBytes = File.ReadAllBytes(xlsPath);
            byte[] workbookStream = ReadCompoundStream(fileBytes, "Workbook");

            var payloads = new List<byte[]>();
            int offset = 0;
            while (offset + 4 <= workbookStream.Length) {
                ushort type = ReadUInt16(workbookStream, offset);
                ushort length = ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                if (payloadOffset + length > workbookStream.Length) {
                    break;
                }

                if (type == recordType) {
                    byte[] payload = new byte[length];
                    Buffer.BlockCopy(workbookStream, payloadOffset, payload, 0, length);
                    payloads.Add(payload);
                }

                offset = payloadOffset + length;
            }

            return payloads;
        }

        private static void AssertBiffIndexMatchesDimensions(
            byte[] xlsBytes,
            uint expectedDataFirstRow,
            uint expectedDataRowAfterLast,
            uint expectedDimensionFirstRow,
            uint expectedDimensionRowAfterLast) {
            byte[] workbookStream = ReadCompoundStream(xlsBytes, "Workbook");
            byte[]? indexPayload = null;
            byte[]? dimensionsPayload = null;
            int defaultColumnWidthOffset = -1;
            var dbCellOffsets = new List<int>();
            int bofCount = 0;
            bool inFirstWorksheet = false;

            int offset = 0;
            while (offset + 4 <= workbookStream.Length) {
                ushort type = ReadUInt16(workbookStream, offset);
                ushort length = ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                Assert.True(payloadOffset + length <= workbookStream.Length);

                if (type == 0x0809) {
                    bofCount++;
                    inFirstWorksheet = bofCount == 2;
                } else if (inFirstWorksheet && type == 0x000a) {
                    break;
                } else if (inFirstWorksheet) {
                    if (type == 0x020b) {
                        indexPayload = new byte[length];
                        Buffer.BlockCopy(workbookStream, payloadOffset, indexPayload, 0, length);
                    } else if (type == 0x0055) {
                        defaultColumnWidthOffset = offset;
                    } else if (type == 0x0200) {
                        dimensionsPayload = new byte[length];
                        Buffer.BlockCopy(workbookStream, payloadOffset, dimensionsPayload, 0, length);
                    } else if (type == 0x00d7) {
                        dbCellOffsets.Add(offset);
                    }
                }

                offset = payloadOffset + length;
            }

            Assert.NotNull(indexPayload);
            Assert.NotNull(dimensionsPayload);
            Assert.True(defaultColumnWidthOffset >= 0, "The worksheet DefColWidth record was not found.");
            Assert.Equal(expectedDataFirstRow, ReadUInt32(indexPayload!, 4));
            Assert.Equal(expectedDataRowAfterLast, ReadUInt32(indexPayload!, 8));
            Assert.Equal((uint)defaultColumnWidthOffset, ReadUInt32(indexPayload!, 12));
            Assert.Equal(expectedDimensionFirstRow, ReadUInt32(dimensionsPayload!, 0));
            Assert.Equal(expectedDimensionRowAfterLast, ReadUInt32(dimensionsPayload!, 4));

            int expectedRowBlockCount = expectedDimensionRowAfterLast <= expectedDimensionFirstRow
                ? 0
                : checked((int)((expectedDimensionRowAfterLast - expectedDimensionFirstRow + 31U) / 32U));
            Assert.Equal(expectedRowBlockCount, dbCellOffsets.Count);
            Assert.Equal(16 + (expectedRowBlockCount * 4), indexPayload!.Length);
            for (int index = 0; index < dbCellOffsets.Count; index++) {
                Assert.Equal((uint)dbCellOffsets[index], ReadUInt32(indexPayload, 16 + (index * 4)));
            }
        }

        private static void AssertBiffRecordOccursBefore(string xlsPath, ushort beforeRecordType, ushort afterRecordType) {
            byte[] fileBytes = File.ReadAllBytes(xlsPath);
            byte[] workbookStream = ReadCompoundStream(fileBytes, "Workbook");

            int beforeOffset = -1;
            int afterOffset = -1;
            int offset = 0;
            while (offset + 4 <= workbookStream.Length) {
                ushort type = ReadUInt16(workbookStream, offset);
                ushort length = ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                if (payloadOffset + length > workbookStream.Length) {
                    break;
                }

                if (type == beforeRecordType && beforeOffset < 0) {
                    beforeOffset = offset;
                }

                if (type == afterRecordType && afterOffset < 0) {
                    afterOffset = offset;
                }

                offset = payloadOffset + length;
            }

            Assert.True(beforeOffset >= 0, $"BIFF record 0x{beforeRecordType:X4} was not found.");
            Assert.True(afterOffset >= 0, $"BIFF record 0x{afterRecordType:X4} was not found.");
            Assert.True(beforeOffset < afterOffset, $"BIFF record 0x{beforeRecordType:X4} should appear before 0x{afterRecordType:X4}.");
        }

        private static int GetBiffContentLength(byte[] workbookStream, int expectedEndOfFileRecords) {
            int endOfFileRecords = 0;
            int offset = 0;
            while (offset + 4 <= workbookStream.Length) {
                ushort type = ReadUInt16(workbookStream, offset);
                ushort length = ReadUInt16(workbookStream, offset + 2);
                int payloadOffset = offset + 4;
                Assert.True(payloadOffset + length <= workbookStream.Length);

                offset = payloadOffset + length;
                if (type == 0x000a) {
                    endOfFileRecords++;
                    if (endOfFileRecords == expectedEndOfFileRecords) {
                        return offset;
                    }
                }
            }

            throw new InvalidOperationException("The expected BIFF EOF records were not found.");
        }

        private static void AssertCompoundRootTreeContains(string xlsPath, params string[] expectedNames) {
            byte[] fileBytes = File.ReadAllBytes(xlsPath);
            IReadOnlyList<CompoundDirectoryEntry> entries = ReadFirstCompoundDirectorySector(fileBytes);
            CompoundDirectoryEntry root = Assert.Single(entries, entry => entry.ObjectType == 5);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            TraverseCompoundDirectoryTree(entries, root.ChildId, names, new HashSet<uint>());

            foreach (string expectedName in expectedNames) {
                Assert.Contains(expectedName, names);
            }
        }

        private static IReadOnlyList<CompoundDirectoryEntry> ReadFirstCompoundDirectorySector(byte[] fileBytes) {
            int sectorSize = 1 << ReadUInt16(fileBytes, 30);
            uint directorySector = ReadUInt32(fileBytes, 48);
            int directoryOffset = checked(512 + ((int)directorySector * sectorSize));
            Assert.True(directoryOffset >= 512 && directoryOffset + sectorSize <= fileBytes.Length);

            var entries = new List<CompoundDirectoryEntry>();
            for (int offset = directoryOffset; offset + 128 <= directoryOffset + sectorSize; offset += 128) {
                ushort nameLength = ReadUInt16(fileBytes, offset + 64);
                byte objectType = fileBytes[offset + 66];
                string name = objectType == 0 || nameLength < 2 || nameLength > 64
                    ? string.Empty
                    : System.Text.Encoding.Unicode.GetString(fileBytes, offset, nameLength - 2);
                entries.Add(new CompoundDirectoryEntry(
                    unchecked((uint)entries.Count),
                    name,
                    objectType,
                    ReadUInt32(fileBytes, offset + 68),
                    ReadUInt32(fileBytes, offset + 72),
                    ReadUInt32(fileBytes, offset + 76),
                    ReadUInt64(fileBytes, offset + 120)));
            }

            return entries;
        }

        private static void TraverseCompoundDirectoryTree(
            IReadOnlyList<CompoundDirectoryEntry> entries,
            uint entryId,
            HashSet<string> names,
            HashSet<uint> visited) {
            const uint freeSector = 0xffffffff;
            const uint endOfChain = 0xfffffffe;
            if (entryId == freeSector || entryId == endOfChain || entryId >= entries.Count || !visited.Add(entryId)) {
                return;
            }

            CompoundDirectoryEntry entry = entries[(int)entryId];
            TraverseCompoundDirectoryTree(entries, entry.LeftSiblingId, names, visited);
            if (entry.ObjectType != 0 && !string.IsNullOrEmpty(entry.Name)) {
                names.Add(entry.Name);
            }

            TraverseCompoundDirectoryTree(entries, entry.RightSiblingId, names, visited);
        }

        private static void AssertCommentDrawingInfo(byte[] drawingPayload, uint expectedShapeCount, uint expectedLastShapeId) {
            Assert.True(drawingPayload.Length >= 24);
            Assert.Equal((ushort)0xf002, ReadUInt16(drawingPayload, 2));
            const int drawingInfoOffset = 8;
            Assert.Equal((ushort)0xf008, ReadUInt16(drawingPayload, drawingInfoOffset + 2));
            Assert.Equal(8U, ReadUInt32(drawingPayload, drawingInfoOffset + 4));
            Assert.Equal(expectedShapeCount, ReadUInt32(drawingPayload, drawingInfoOffset + 8));
            Assert.Equal(expectedLastShapeId, ReadUInt32(drawingPayload, drawingInfoOffset + 12));
        }

        private static ushort ReadUInt16(byte[] bytes, int offset) {
            return unchecked((ushort)(bytes[offset] | (bytes[offset + 1] << 8)));
        }

        private static uint ReadUInt32(byte[] bytes, int offset) {
            return unchecked((uint)(bytes[offset]
                | (bytes[offset + 1] << 8)
                | (bytes[offset + 2] << 16)
                | (bytes[offset + 3] << 24)));
        }

        private static ulong ReadUInt64(byte[] bytes, int offset) {
            return ReadUInt32(bytes, offset) | ((ulong)ReadUInt32(bytes, offset + 4) << 32);
        }

        private readonly struct CompoundDirectoryEntry {
            internal CompoundDirectoryEntry(uint index, string name, byte objectType, uint leftSiblingId, uint rightSiblingId, uint childId, ulong streamSize) {
                Index = index;
                Name = name;
                ObjectType = objectType;
                LeftSiblingId = leftSiblingId;
                RightSiblingId = rightSiblingId;
                ChildId = childId;
                StreamSize = streamSize;
            }

            internal uint Index { get; }

            internal string Name { get; }

            internal byte ObjectType { get; }

            internal uint LeftSiblingId { get; }

            internal uint RightSiblingId { get; }

            internal uint ChildId { get; }

            internal ulong StreamSize { get; }
        }

        private static byte[] ReadCompoundStream(byte[] compoundBytes, string streamName) {
            Assert.True(
                OfficeCompoundFileReader.TryRead(compoundBytes, out OfficeCompoundFile? compoundFile, out string? error),
                error);
            Assert.True(compoundFile!.Streams.TryGetValue(streamName, out byte[]? stream), $"Compound stream '{streamName}' was not found.");
            return stream!;
        }

        private static void SetOpenXmlErrorCell(ExcelSheet sheet, string reference, string errorText) {
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(item => string.Equals(item.Reference, reference, StringComparison.OrdinalIgnoreCase));
            cell.ValueType = ExcelCellValueType.Error;
            cell.ValueText = errorText;
        }

        private static void SetOpenXmlDateCell(ExcelSheet sheet, string reference, string dateText) {
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(item => string.Equals(item.Reference, reference, StringComparison.OrdinalIgnoreCase));
            cell.ValueType = ExcelCellValueType.Date;
            cell.ValueText = dateText;
        }

        private static void AddExternalHyperlink(ExcelSheet sheet, string reference, string target, UriKind uriKind, string? tooltip = null) {
            // The hyperlink is attached without touching the cell value or style; the target keeps the given kind.
            Assert.True(Uri.TryCreate(target, uriKind, out _), $"'{target}' is not a {uriKind} URI.");
            sheet.AddExternalHyperlinkReference(reference, target, style: false, tooltip: string.IsNullOrWhiteSpace(tooltip) ? null : tooltip);
        }

        /// <param name="formatLimit">True when no valid .xls file can hold the content (a BIFF8 size limit), so the save throws <see cref="NotSupportedException"/> under any loss policy.</param>
        private static void AssertNativeXlsSaveNotSupported(string expectedMessagePart, Action<ExcelDocument, ExcelSheet> configure, bool formatLimit = false) {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using ExcelDocument document = ExcelDocument.Create(openXmlPath);
                ExcelSheet sheet = document.AddSheet("Unsupported");
                configure(document, sheet);

                Exception exception = formatLimit
                    ? Assert.Throws<NotSupportedException>(() => document.Save(xlsOutputPath))
                    : Assert.Throws<OfficeConversionException>(() => document.Save(xlsOutputPath));
                Assert.True(
                    exception.Message.Contains(expectedMessagePart, StringComparison.OrdinalIgnoreCase),
                    exception.Message);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        /// <summary>
        /// Like <see cref="AssertNativeXlsSaveNotSupported"/>, but applies <paramref name="edit"/> to a saved copy of the
        /// configured workbook and saves the reloaded result as XLS.
        /// </summary>
        private static void AssertNativeXlsSaveNotSupportedAfterPackageEdit(
            string expectedMessagePart,
            Action<ExcelDocument, ExcelSheet> configure,
            Action<DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, OpenXmlWorksheetPart> edit) {
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using ExcelDocument original = ExcelDocument.Create();
                ExcelSheet sheet = original.AddSheet("Unsupported");
                configure(original, sheet);
                using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original,
                    package => edit(package, GetWorksheetPartByName(package, "Unsupported")));

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(xlsOutputPath));
                Assert.True(
                    exception.Message.Contains(expectedMessagePart, StringComparison.OrdinalIgnoreCase),
                    exception.Message);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                TryDelete(xlsOutputPath);
            }
        }

        /// <summary>Applies <paramref name="edit"/> to a saved copy of <paramref name="document"/> and saves the reloaded result to <paramref name="path"/>.</summary>
        private static void SaveAfterPackageEdit(ExcelDocument document, string path, Action<DocumentFormat.OpenXml.Packaging.SpreadsheetDocument> edit) {
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, edit);
            edited.Save(path);
        }

        private static void AssertNativeXlsSignedSaveBlocked(Action<ExcelDocument, ExcelSheet> configure) {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using ExcelDocument document = ExcelDocument.Create(openXmlPath);
                ExcelSheet sheet = document.AddSheet("Signed");
                configure(document, sheet);

                ExcelSignedWorkbookMutationException exception = Assert.Throws<ExcelSignedWorkbookMutationException>(() =>
                    document.Save(xlsOutputPath));
                Assert.True(exception.SignatureInfo.HasSignatures);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        private static string FormatUnsupportedFeatures(IEnumerable<XlsUnsupportedFeature> features) {
            return string.Join(
                Environment.NewLine,
                features.Select(feature =>
                    $"{feature.Kind}|{feature.Code}|{feature.Description}|Sheet:{feature.SheetName ?? string.Empty}|Record:{feature.RecordType?.ToString("X4", CultureInfo.InvariantCulture) ?? string.Empty}|Detail:{feature.DetailCode ?? string.Empty}"));
        }
    }
}
