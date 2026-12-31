using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Compound;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        internal const int BiffMaxRecordDataLength = 8224;
        // What a current Excel writes for a new file: build 0x4f5a, year 0x07cd, version 8 as the highest and the last to save it.
        // Excel lays out the charts of a file that names an older version the old way, with a smaller plot area.
        private static readonly byte[] WorkbookGlobalsBof = { 0x00, 0x06, 0x05, 0x00, 0x5a, 0x4f, 0xcd, 0x07, 0xc1, 0x00, 0x02, 0x00, 0x06, 0x08, 0x00, 0x00 };
        private static readonly byte[] WorksheetBof = { 0x00, 0x06, 0x10, 0x00, 0xdb, 0x0b, 0xcc, 0x07, 0x41, 0x00, 0x00, 0x00, 0x06, 0x00, 0x00, 0x00 };

        internal static byte[] WriteWorkbook(ExcelDocument document) {
            ArgumentNullException.ThrowIfNull(document);

            return WithinWorkbookSizeLimit(int.MaxValue, () => BuildCompoundFile(document, BuildWorkbookStream(document)));
        }

        /// <summary>
        /// Runs a complete XLS write. Without a smaller output limit set by the caller, the only limit a sub-writer can reach
        /// is the in-memory one, so its output-limit error is reported as the BIFF8 size limit; a configured limit is <see cref="ExcelSaveOptions.MaxInMemoryPackageBytes"/>.
        /// </summary>
        internal static T WithinWorkbookSizeLimit<T>(long maximumBytes, Func<T> write) {
            try {
                return write();
            } catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) {
                throw maximumBytes >= int.MaxValue ? CreateWorkbookTooLargeException(exception)
                    : ExcelDocument.CreatePackageMaterializationLimitException(exception.Message, exception);
            }
        }

        internal static bool TryWriteDirectTabularWorkbook(
            ExcelDocument document,
            ExcelDirectTabularSource source,
            CancellationToken cancellationToken,
            out byte[] workbookBytes,
            Stream? destination = null) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(source);

            Stopwatch? stageWatch = document.Execution.OnTiming == null ? null : Stopwatch.StartNew();
            ExcelSheet? sheet = document.GetOrCreateDeferredDirectTabularSheet(source.SheetName);
            if (sheet == null) {
                workbookBytes = Array.Empty<byte>();
                return false;
            }
            if (!TryCreateDirectTabularPlan(source, document.DateSystem, cancellationToken, out DirectTabularPlan directPlan)) {
                workbookBytes = Array.Empty<byte>();
                return false;
            }
            using (directPlan) {
                ReportDirectWriteTiming(document, stageWatch, "Save.Xls.Direct.ExtractCells");

                // The workbook stream is built in memory with no caller limit, so a limit reached here is the BIFF8 one.
                using (DirectTabularWorkbookStream workbookStream = WithinWorkbookSizeLimit(int.MaxValue,
                           () => BuildDirectTabularWorkbookStream(document, sheet, source.UseCellValueNumberFormats, directPlan))) {
                    ReportDirectWriteTiming(document, stageWatch, "Save.Xls.Direct.BuildWorkbookStream");
                    if (destination == null) {
                        workbookBytes = WithinWorkbookSizeLimit(int.MaxValue, () => BuildCompoundFile(document, workbookStream));
                    } else {
                        WriteDirectCompoundFile(document, workbookStream, destination);
                        workbookBytes = Array.Empty<byte>();
                    }
                    ReportDirectWriteTiming(document, stageWatch, "Save.Xls.Direct.BuildCompoundFile");
                    return true;
                }
            }
        }

        private static void ReportDirectWriteTiming(
            ExcelDocument document,
            Stopwatch? stopwatch,
            string operation) {
            if (stopwatch == null) {
                return;
            }

            TimeSpan elapsed = stopwatch.Elapsed;
            stopwatch.Restart();
            document.Execution.ReportTiming(operation, elapsed);
        }

        /// <summary>
        /// The workbook is too large for BIFF8: sheet positions are 32-bit and the version 3 compound stream that holds
        /// them is limited to 2 GiB. A workbook built in memory is also limited to the largest byte array.
        /// </summary>
        internal static NotSupportedException CreateWorkbookTooLargeException(Exception? innerException = null) =>
            OfficeBinaryWriteRefusal.Unwritable("The native XLS workbook stream exceeds the 2 GiB BIFF8 limit.", innerException);

        /// <summary>Writes a new compound file into one byte array, rejecting a workbook too large for it before writing.</summary>
        internal static byte[] WriteInMemoryCompoundFile(IReadOnlyList<OfficeCompoundStream> streams) {
            OfficeCompoundWriterLayout layout = OfficeCompoundWriterLayout.Create(streams);
            if (OfficeCompoundFileWriter.GetSerializedLength(layout) > int.MaxValue) throw CreateWorkbookTooLargeException();
            return OfficeCompoundFileWriter.Write(layout);
        }

        /// <summary>Buffers a workbook stream; reaching the in-memory size limit is reported as the BIFF8 limit.</summary>
        internal sealed class WorkbookStreamBuffer : OfficeBoundedMemoryStream {
            internal WorkbookStreamBuffer(long maximumBytes) : base(maximumBytes) { }

            protected override Exception CreateLimitException(long maximumBytes) =>
                maximumBytes >= int.MaxValue ? CreateWorkbookTooLargeException() : base.CreateLimitException(maximumBytes);
        }

        private static byte[] BuildCompoundFile(ExcelDocument document, byte[] workbookStream, long maximumBytes = int.MaxValue, Func<byte[], byte[]>? encryptAuxiliary = null) {
            return BuildCompoundFile(
                document,
                new OfficeCompoundStream(
                    GetWorkbookStreamName(document.LegacyXlsSourceCompoundFile),
                    workbookStream), maximumBytes, encryptAuxiliary);
        }

        private static byte[] BuildCompoundFile(
            ExcelDocument document,
            DirectTabularWorkbookStream workbookStream) {
            if (document.LegacyXlsSourceCompoundFile != null) {
                return BuildCompoundFile(document, workbookStream.ToArray());
            }

            byte[] buffer = workbookStream.Buffer;
            int length = checked((int)workbookStream.Length);
            return BuildCompoundFile(
                document,
                new OfficeCompoundStream(
                    GetWorkbookStreamName(sourceCompoundFile: null),
                    buffer,
                    length));
        }

        private static byte[] BuildCompoundFile(
            ExcelDocument document,
            OfficeCompoundStream workbookStream, long maximumBytes = int.MaxValue, Func<byte[], byte[]>? encryptAuxiliary = null) {
            IReadOnlyList<OfficeCompoundStream> propertyStreams = LegacyOlePropertySetWriter.CreateDocumentPropertyStreams(document);
            var streams = new List<OfficeCompoundStream>(propertyStreams.Count + 1) {
                workbookStream
            };
            streams.AddRange(propertyStreams);
            OfficeCompoundFile? sourceCompoundFile = document.LegacyXlsSourceCompoundFile;
            if (sourceCompoundFile == null) {
                if (maximumBytes >= int.MaxValue) return WriteInMemoryCompoundFile(streams);
                using var bounded = new OfficeBoundedMemoryStream(maximumBytes);
                OfficeCompoundFileWriter.Write(bounded, streams);
                return bounded.ToArray();
            }

            var replacements = streams.ToDictionary(stream => stream.Name, stream => stream.Bytes, StringComparer.OrdinalIgnoreCase);
            if (encryptAuxiliary != null) LegacyXlsCompoundEncryption.AddEncryptedAuxiliaryStreams(sourceCompoundFile, replacements, encryptAuxiliary);
            return OfficeCompoundFileWriter.Rewrite(sourceCompoundFile, replacements, maxOutputBytes: maximumBytes);
        }

        private static string GetWorkbookStreamName(OfficeCompoundFile? sourceCompoundFile) =>
            (sourceCompoundFile == null ? null : LegacyWorkbookStreamLocator.FindWorkbookStreamName(sourceCompoundFile.Streams)) ?? "Workbook";

        private static byte[] BuildWorkbookStream(ExcelDocument document, byte[]? filePass = null, long maximumBytes = int.MaxValue) {
            using ExcelDocument? simplified = LegacyXlsSimplifiedWorkbook.Create(document);
            return BuildWorkbookStream(simplified ?? document, document, filePass, maximumBytes);
        }

        /// <param name="document">The workbook to write: the saved one or its simplified copy.</param>
        /// <param name="source">The saved workbook, which owns the .xls file it may come from.</param>
        /// <param name="filePass">The encryption record, if the file is encrypted.</param>
        /// <param name="maximumBytes">The largest stream allowed.</param>
        private static byte[] BuildWorkbookStream(ExcelDocument document, ExcelDocument source, byte[]? filePass, long maximumBytes) {
            var sheets = document.Sheets.ToArray();
            if (sheets.Length == 0) {
                throw new InvalidOperationException("Native XLS saving requires at least one worksheet.");
            }

            LegacyXlsFontTable fontTable = LegacyXlsFontTable.Create(document);
            LegacyXlsExternSheetTable externSheetTable = LegacyXlsExternSheetTable.Create(document, sheets, addInFunctions: true);
            LegacyXlsFormulaNameIndex formulaNameIndex = LegacyXlsDefinedNameWriter.CreateFormulaNameIndex(document, sheets, externSheetTable);
            var sharedStringItems = new SharedStringLookup(document);
            OfficeXmlNode stylesheet = LegacyXlsWritePreflight.Inspect(document, sheets, sharedStringItems, fontTable, formulaNameIndex);
            if (HasOmissions) {
                // Leaving out an AutoFilter removes its built-in name, so the names formulas refer to move.
                formulaNameIndex = LegacyXlsDefinedNameWriter.CreateFormulaNameIndex(document, sheets, externSheetTable);
            }
            LegacyXlsStyleTable styleTable = LegacyXlsStyleTable.Create(stylesheet, sheets, fontTable);
            ReserveWorksheetTabColors(sheets, fontTable);
            var worksheetCells = new List<LegacyXlsCell>[sheets.Length];
            for (int i = 0; i < sheets.Length; i++) {
                worksheetCells[i] = ExtractCells(sheets[i], sharedStringItems, i, styleTable, document.DateSystem, formulaNameIndex, fontTable);
            }

            // Charts add fonts, colors and number formats, so they come before those tables are written.
            LegacyXlsDrawingTable drawings = LegacyXlsDrawingTable.Create(sheets, new LegacyXlsChartWriter.Resources(fontTable, styleTable, formulaNameIndex,
                sheets.Length, ExcelPartRef.Workbook(document).Theme.Root.Child(OfficeXmlNamespaces.DrawingML, "themeElements").Child(OfficeXmlNamespaces.DrawingML, "clrScheme")));
            LegacyXlsSharedStringTable sharedStrings = LegacyXlsSharedStringTable.Create(worksheetCells);
            const int main = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode workbook = ExcelPartRef.Workbook(document).Root;
            OfficeXmlNode workbookProperties = workbook.Child(main, "workbookPr");
            OfficeXmlNode calculation = workbook.Child(main, "calcPr");

            using var stream = new WorkbookStreamBuffer(maximumBytes);
            WriteRecord(stream, 0x0809, WorkbookGlobalsBof);
            if (filePass != null) WriteRecord(stream, 0x002f, filePass);
            WriteRecord(stream, 0x00e1, BuildUInt16Payload(1200));
            WriteRecord(stream, 0x00c1, BuildUInt16Payload(0));
            WriteRecord(stream, 0x00e2, Array.Empty<byte>());
            WriteWorkbookFileSharingRecords(stream, document);
            WriteRecord(stream, 0x0042, BuildUInt16Payload(1200));
            WriteRecord(stream, 0x0161, BuildUInt16Payload(0));
            WriteRecord(stream, 0x013d, BuildSheetTabIdsPayload(document, sheets));
            WriteRecord(stream, 0x009c, BuildUInt16Payload(14));
            string? workbookCodeName = workbookProperties.Attribute("codeName");
            if (!string.IsNullOrWhiteSpace(workbookCodeName) && BuildCodeNamePayload(null, workbookCodeName!) is byte[] workbookCodeNamePayload) {
                WriteRecord(stream, 0x01ba, workbookCodeNamePayload);
            }

            if (source.LegacyXlsSourceCompoundFile != null
                && source.LegacyXlsCompoundFeatures.Any(feature =>
                    feature.Kind == XlsCompoundFeatureRecordKind.VbaProject)) {
                WriteRecord(stream, 0x00d3, Array.Empty<byte>());
            }

            WriteWorkbookProtectionRecords(stream, document);
            foreach (byte[] windowPayload in BuildWindow1Payloads(workbook, sheets)) {
                WriteRecord(stream, 0x003d, windowPayload);
            }
            WriteWorkbookOptionRecords(stream, workbookProperties);
            WriteRecord(stream, 0x0022, BuildUInt16Payload(
                document.DateSystem == ExcelDateSystem.NineteenFour ? (ushort)1 : (ushort)0));
            WriteWorkbookCalculationSettingsRecords(stream, calculation);
            WriteWorkbookPostCalculationOptionRecords(stream, workbookProperties);

            foreach (byte[] fontPayload in fontTable.FontRecords) {
                WriteRecord(stream, 0x0031, fontPayload);
            }

            foreach (byte[] formatPayload in styleTable.FormatRecords) {
                WriteRecord(stream, 0x041e, formatPayload);
            }

            foreach (byte[] cellFormatPayload in styleTable.CellFormatRecords) {
                WriteRecord(stream, 0x00e0, cellFormatPayload);
            }

            foreach (byte[] stylePayload in styleTable.StyleRecords) {
                WriteRecord(stream, 0x0293, stylePayload);
            }
            WriteRecord(stream, 0x0160, BuildUInt16Payload(0));

            if (!Omits(null, LegacyXlsWritePreflight.Codes.TableStyle)) {
                foreach (TableStyleRecord tableStyleRecord in CreateTableStyleRecords(stylesheet)) {
                    WriteRecord(stream, tableStyleRecord.RecordType, tableStyleRecord.Payload);
                }
            }

            byte[]? palettePayload = fontTable.PaletteRecord;
            if (palettePayload != null) {
                WriteRecord(stream, 0x0092, palettePayload);
            }

            var boundSheetPositions = new List<long>(sheets.Length);
            foreach (ExcelSheet sheet in sheets) {
                boundSheetPositions.Add(stream.Position);
                WriteRecord(stream, 0x0085, BuildBoundSheetPayload(0, sheet));
            }

            WriteRecord(stream, 0x008c, BuildCountryPayload());
            foreach (LegacyXlsExternSheetTable.SupportingLinkRecord supportingLinkRecord in externSheetTable.SupportingLinkRecords) {
                WriteRecord(stream, supportingLinkRecord.RecordType, supportingLinkRecord.Payload);
            }

            WriteRecord(stream, 0x0017, externSheetTable.Payload);
            if (LegacyXlsAutoFilterWriter.HasWorksheetAutoFilters(sheets) || LegacyXlsDefinedNameWriter.HasWorkbookDefinedNames(document)) {
                foreach (byte[] namePayload in LegacyXlsAutoFilterWriter.CreateDefinedNamePayloads(sheets)) {
                    WriteRecord(stream, 0x0018, namePayload);
                }

                foreach (byte[] namePayload in LegacyXlsDefinedNameWriter.CreateDefinedNamePayloads(document, sheets, formulaNameIndex)) {
                    WriteRecord(stream, 0x0018, namePayload);
                }
            }

            foreach (string futureFunction in formulaNameIndex.FutureFunctionNames) {
                WriteRecord(stream, 0x0018, LegacyXlsDefinedNameWriter.BuildFutureFunctionNamePayload(futureFunction));
            }

            foreach (ExcelSheet sheet in sheets) {
                if (Omits(sheet, LegacyXlsWritePreflight.Codes.DataConsolidation)) continue;
                foreach (byte[] dataConsolidationReferencePayload in LegacyXlsDataConsolidationWriter.CreateReferencePayloads(sheet)) {
                    WriteRecord(stream, 0x0051, dataConsolidationReferencePayload);
                }

                foreach (byte[] dataConsolidationNamePayload in LegacyXlsDataConsolidationWriter.CreateNamePayloads(sheet)) {
                    WriteRecord(stream, 0x0052, dataConsolidationNamePayload);
                }
            }

            WriteHeaderFooterPicture(stream, drawings.HeaderFooterGroupPayload, isGroup: true);
            if (drawings.GroupPayload.Length != 0) {
                WriteContinuedRecord(stream, 0x00eb, drawings.GroupPayload);
            }

            sharedStrings.WriteRecords(stream, maximumBytes: maximumBytes - stream.Position);
            WriteBookExtensionRecord(stream, workbookProperties);
            WriteRecord(stream, 0x000a, Array.Empty<byte>());

            for (int i = 0; i < sheets.Length; i++) {
                int sheetOffset = checked((int)stream.Position);
                WriteWorksheet(stream, calculation, sheets[i], i, worksheetCells[i], sharedStrings, styleTable, document.DateSystem, formulaNameIndex, fontTable, drawings[i]);

                long patchOffset = boundSheetPositions[i] + 4;
                long currentPosition = stream.Position;
                stream.Position = patchOffset;
                WriteUInt32(stream, unchecked((uint)sheetOffset));
                stream.Position = currentPosition;
            }
            return stream.ToArray();
        }

        private static void WriteWorksheet(
            Stream stream,
            OfficeXmlNode calculation,
            ExcelSheet sheet,
            int sheetIndex,
            List<LegacyXlsCell> cells,
            LegacyXlsSharedStringTable sharedStrings,
            LegacyXlsStyleTable styleTable,
            ExcelDateSystem dateSystem,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsFontTable fontTable,
            LegacyXlsDrawingTable.SheetDrawing drawing) {
            LegacyXlsWorksheetLayout layout = ExtractWorksheetLayout(sheet, styleTable, drawing.HeaderFooterPictures);
            LegacyXlsWorksheetRow[] worksheetRows = CreateWorksheetRows(cells, layout.Rows);
            LegacyXlsDimensions dimensions = GetWorksheetDimensions(cells, layout);
            WriteRecord(stream, 0x0809, WorksheetBof);
            WriteWorksheetCalculationRecords(stream, calculation, sheet);
            long indexRecordPosition = stream.Position;
            WriteRecord(stream, 0x020b, BuildWorksheetIndexPayload(cells, dimensions.RowBlockCount));
            WriteWorksheetCalculationSettingsRecords(stream, calculation);
            WritePageSetupRecords(stream, layout.PageSetup, layout.DefaultRowHeight, layout.DefaultRowsHidden);
            WriteWorksheetProtectionRecords(stream, layout.Protection);

            foreach (LegacyXlsColumnLayout column in layout.Columns) {
                WriteRecord(stream, 0x007d, BuildColInfoPayload(column));
            }

            long defaultColumnWidthPosition = stream.Position;
            WriteRecord(stream, 0x0055, BuildDefaultColumnWidthPayload(layout.DefaultColumnWidth ?? 8d));

            if (!Omits(sheet, LegacyXlsWritePreflight.Codes.Scenario)
                && LegacyXlsScenarioWriter.TryCreateScenarioManagerPayload(sheet, out byte[]? scenarioManagerPayload)) {
                WriteRecord(stream, 0x00ae, scenarioManagerPayload!);
                foreach (byte[] scenarioPayload in LegacyXlsScenarioWriter.CreateScenarioPayloads(sheet)) {
                    WriteRecord(stream, 0x00af, scenarioPayload);
                }
            }

            byte[]? sortPayload = Omits(sheet, LegacyXlsWritePreflight.Codes.Sort) ? null : LegacyXlsSortWriter.CreateSortPayload(sheet);
            if (sortPayload != null) {
                WriteRecord(stream, 0x0090, sortPayload);
            }

            if (LegacyXlsAutoFilterWriter.TryCreateAutoFilterInfoPayload(sheet, out byte[]? autoFilterInfoPayload)) {
                WriteRecord(stream, 0x009b, Array.Empty<byte>());
                WriteRecord(stream, 0x009d, autoFilterInfoPayload!);
                foreach (byte[] criteriaPayload in LegacyXlsAutoFilterWriter.CreateCriteriaPayloads(sheet, dateSystem)) {
                    WriteRecord(stream, 0x009e, criteriaPayload);
                }
            }

            WriteRecord(stream, 0x0200, BuildDimensionsPayload(dimensions));

            WriteWorksheetCellTable(
                stream,
                sheetIndex,
                worksheetRows,
                sharedStrings,
                dimensions,
                layout.DefaultRowHeight,
                indexRecordPosition,
                defaultColumnWidthPosition);

            WriteDrawing(stream, drawing);

            if (!Omits(sheet, LegacyXlsWritePreflight.Codes.DataConsolidation)
                && LegacyXlsDataConsolidationWriter.TryCreatePayload(sheet, out byte[]? dataConsolidationPayload) && dataConsolidationPayload != null) {
                WriteRecord(stream, 0x0050, dataConsolidationPayload);
            }

            foreach (LegacyXlsWorksheetView view in layout.Views) {
                WriteRecord(stream, 0x023e, BuildWindow2Payload(view));
            }

            if (layout.View.ZoomScale.HasValue) {
                WriteRecord(stream, 0x00a0, BuildZoomScalePayload(layout.View.ZoomScale.Value));
            }

            if (layout.View.PageLayoutView) {
                WriteRecord(stream, 0x088b, BuildPageLayoutViewPayload(layout.View.ZoomScale));
            }

            if (layout.View.FrozenRowCount > 0 || layout.View.FrozenColumnCount > 0) {
                WriteRecord(stream, 0x0041, BuildPanePayload(layout.View.FrozenColumnCount, layout.View.FrozenRowCount));
            } else if (layout.View.SplitPane.HasValue) {
                WriteRecord(stream, 0x0041, BuildPanePayload(layout.View.SplitPane.Value));
            }

            foreach (LegacyXlsSelection selection in layout.View.Selections) {
                WriteRecord(stream, 0x001d, BuildSelectionPayload(selection));
            }

            if (layout.View.Selections.Count == 0) {
                WriteRecord(stream, 0x001d, BuildDefaultSelectionPayload());
            }

            // The exact default width; the record before the cells only counts whole characters.
            if (GetExactDefaultColumnWidth(sheet) is double defaultWidth) {
                WriteRecord(stream, 0x0099, BuildUInt16Payload((ushort)Math.Round(defaultWidth * 256d)));
            }

            foreach (byte[] mergeChunk in BuildMergeCellsPayloads(layout.MergedRanges)) {
                WriteRecord(stream, 0x00e5, mergeChunk);
            }

            WriteWorksheetPhoneticInfoRecords(stream, sheet);

            IReadOnlyList<LegacyXlsConditionalFormattingWriter.ConditionalFormattingBlock> conditionalFormattingBlocks =
                Omits(sheet, LegacyXlsWritePreflight.Codes.ConditionalFormatting)
                    ? Array.Empty<LegacyXlsConditionalFormattingWriter.ConditionalFormattingBlock>()
                    : LegacyXlsConditionalFormattingWriter.CreateBlocks(sheet, sheetIndex, formulaNameIndex, fontTable);
            foreach (LegacyXlsConditionalFormattingWriter.ConditionalFormattingBlock conditionalFormattingBlock in conditionalFormattingBlocks) {
                WriteRecord(stream, 0x01b0, conditionalFormattingBlock.HeaderPayload);
                foreach (byte[] rulePayload in conditionalFormattingBlock.RulePayloads) {
                    WriteRecord(stream, 0x01b1, rulePayload);
                }

                foreach (byte[] extensionPayload in conditionalFormattingBlock.ExtensionPayloads) {
                    WriteRecord(stream, 0x087b, extensionPayload);
                }
            }

            IReadOnlyList<LegacyXlsHyperlinkWriter.LegacyXlsHyperlinkRecord> hyperlinkRecords = Omits(sheet, LegacyXlsWritePreflight.Codes.Hyperlink)
                ? Array.Empty<LegacyXlsHyperlinkWriter.LegacyXlsHyperlinkRecord>()
                : LegacyXlsHyperlinkWriter.CreateHyperlinkRecords(sheet);
            foreach (LegacyXlsHyperlinkWriter.LegacyXlsHyperlinkRecord hyperlinkRecord in hyperlinkRecords) {
                WriteRecord(stream, hyperlinkRecord.RecordType, hyperlinkRecord.Payload);
            }

            foreach ((ushort type, byte[] payload) in LegacyXlsDataValidationWriter.CreateRecords(sheet, sheetIndex, formulaNameIndex)) {
                WriteRecord(stream, type, payload);
            }

            string? worksheetCodeName = ExcelPartRef.Worksheet(sheet).Root.Child(ViewNamespace, "sheetPr").Attribute("codeName");
            if (!string.IsNullOrWhiteSpace(worksheetCodeName) && BuildCodeNamePayload(sheet, worksheetCodeName!) is byte[] worksheetCodeNamePayload) {
                WriteRecord(stream, 0x01ba, worksheetCodeNamePayload);
            }

            IReadOnlyList<byte[]> cellWatchPayloads = Omits(sheet, LegacyXlsWritePreflight.Codes.CellWatch)
                ? Array.Empty<byte[]>()
                : LegacyXlsCellWatchWriter.CreateCellWatchPayloads(sheet);
            foreach (byte[] cellWatchPayload in cellWatchPayloads) {
                WriteRecord(stream, 0x086c, cellWatchPayload);
            }

            if (TryCreateSheetExtensionPayload(sheet, fontTable, out byte[]? sheetExtensionPayload)) {
                WriteRecord(stream, 0x0862, sheetExtensionPayload!);
            }

            IReadOnlyList<byte[]> protectedRangePayloads = Omits(sheet, LegacyXlsWritePreflight.Codes.ProtectedRange)
                ? Array.Empty<byte[]>()
                : LegacyXlsProtectedRangeWriter.CreateProtectedRangePayloads(sheet);
            OfficeXmlNode sheetProtection = Omits(sheet, LegacyXlsWritePreflight.Codes.SheetProtection)
                ? default
                : ExcelPartRef.Worksheet(sheet).Root.Child(ViewNamespace, "sheetProtection");
            if (LegacyXlsWorksheetProtectionFeatureWriter.TryCreatePayload(sheetProtection, forceDefault: protectedRangePayloads.Count > 0, out byte[]? protectionFeaturePayload)) {
                WriteRecord(stream, 0x0867, protectionFeaturePayload!);
            }

            foreach (byte[] protectedRangePayload in protectedRangePayloads) {
                WriteRecord(stream, 0x0868, protectedRangePayload);
            }

            if (!Omits(sheet, LegacyXlsWritePreflight.Codes.IgnoredError)
                && LegacyXlsIgnoredErrorWriter.TryCreateHeaderPayload(sheet, out byte[]? ignoredErrorHeaderPayload)) {
                WriteRecord(stream, 0x0867, ignoredErrorHeaderPayload!);
                foreach (byte[] ignoredErrorPayload in LegacyXlsIgnoredErrorWriter.CreateIgnoredErrorPayloads(sheet)) {
                    WriteRecord(stream, 0x0868, ignoredErrorPayload);
                }
            }

            WriteRecord(stream, 0x000a, Array.Empty<byte>());
        }

        private static LegacyXlsWorksheetRow[] CreateWorksheetRows(
            IReadOnlyList<LegacyXlsCell> cells,
            IReadOnlyList<LegacyXlsRowLayout> rowLayouts) {
            var layoutsByRow = new Dictionary<ushort, LegacyXlsRowLayout>();
            foreach (LegacyXlsRowLayout layout in rowLayouts) {
                layoutsByRow[layout.Row] = layout;
            }

            var rows = new List<LegacyXlsWorksheetRow>();
            // The cells are sorted, so those of a row stand together.
            for (int first = 0, next; first < cells.Count; first = next) {
                ushort row = cells[first].Row;
                next = first + 1;
                while (next < cells.Count && cells[next].Row == row) next++;
                LegacyXlsRowLayout? layout = layoutsByRow.TryGetValue(row, out LegacyXlsRowLayout value)
                    ? value
                    : null;
                rows.Add(new LegacyXlsWorksheetRow(row, cells, first, next - first, layout));
                layoutsByRow.Remove(row);
            }

            foreach (LegacyXlsRowLayout layout in layoutsByRow.Values) {
                rows.Add(new LegacyXlsWorksheetRow(layout.Row, cells, 0, 0, layout));
            }

            rows.Sort(static (left, right) => left.Row.CompareTo(right.Row));
            return rows.ToArray();
        }

        private static byte[] BuildWorksheetIndexPayload(
            IReadOnlyList<LegacyXlsCell> cells,
            int dbCellCount) {
            byte[] payload = new byte[checked(16 + (dbCellCount * 4))];
            uint? firstDataRow = null;
            uint? lastDataRow = null;
            foreach (LegacyXlsCell cell in cells) {
                if (cell.Kind == LegacyXlsCellKind.Blank) {
                    continue;
                }

                firstDataRow = firstDataRow.HasValue ? Math.Min(firstDataRow.Value, cell.Row) : cell.Row;
                lastDataRow = lastDataRow.HasValue ? Math.Max(lastDataRow.Value, cell.Row) : cell.Row;
            }

            if (firstDataRow.HasValue && lastDataRow.HasValue) {
                WriteUInt32(payload, 4, firstDataRow.Value);
                WriteUInt32(payload, 8, checked(lastDataRow.Value + 1U));
            }
            return payload;
        }

        private static void WriteWorksheetCellTable(
            Stream stream,
            int sheetIndex,
            IReadOnlyList<LegacyXlsWorksheetRow> rows,
            LegacyXlsSharedStringTable sharedStrings,
            LegacyXlsDimensions dimensions,
            double? defaultRowHeight,
            long indexRecordPosition,
            long defaultColumnWidthPosition) {
            var dbCellPositions = new List<uint>(dimensions.RowBlockCount);
            int rowIndex = 0;
            for (int blockIndex = 0; blockIndex < dimensions.RowBlockCount; blockIndex++) {
                uint blockFirstRow = checked(dimensions.FirstRow + ((uint)blockIndex * DirectRowsPerDbCellBlock));
                uint blockRowAfterLast = Math.Min(
                    checked(blockFirstRow + DirectRowsPerDbCellBlock),
                    dimensions.RowAfterLast);
                int blockStart = rowIndex;
                while (rowIndex < rows.Count && rows[rowIndex].Row < blockRowAfterLast) {
                    rowIndex++;
                }
                int blockCount = rowIndex - blockStart;
                long firstRowPosition = stream.Position;
                for (int index = 0; index < blockCount; index++) {
                    LegacyXlsWorksheetRow row = rows[blockStart + index];
                    WriteRecord(stream, 0x0208, BuildRowPayload(row, defaultRowHeight));
                }

                var firstCellPositions = new List<long>(blockCount);
                for (int index = 0; index < blockCount; index++) {
                    LegacyXlsWorksheetRow row = rows[blockStart + index];
                    if (row.CellCount == 0) {
                        continue;
                    }

                    firstCellPositions.Add(stream.Position);
                    WriteCellRecords(stream, sheetIndex, row.Cells, row.FirstCell, row.CellCount, sharedStrings);
                }

                long dbCellPosition = stream.Position;
                dbCellPositions.Add(checked((uint)dbCellPosition));
                WriteRecord(stream, 0x00d7, BuildDbCellPayload(firstRowPosition, firstCellPositions, dbCellPosition));
            }

            PatchIndexRecord(stream, indexRecordPosition, defaultColumnWidthPosition, dbCellPositions);
        }

        private static void WriteCellRecords(
            Stream stream,
            int sheetIndex,
            IReadOnlyList<LegacyXlsCell> cells,
            int firstCell,
            int cellCount,
            LegacyXlsSharedStringTable sharedStrings) {
            byte[] fixedCellRecord = new byte[18];
            for (int cellIndex = firstCell; cellIndex < firstCell + cellCount; cellIndex++) {
                LegacyXlsCell cell = cells[cellIndex];
                switch (cell.Kind) {
                    case LegacyXlsCellKind.Blank:
                        WriteBlankCellRecord(stream, fixedCellRecord, cell.Row, cell.Column, cell.StyleIndex);
                        break;
                    case LegacyXlsCellKind.Number:
                        WriteNumberCellRecord(stream, fixedCellRecord, cell.Row, cell.Column, cell.NumberValue, cell.StyleIndex);
                        break;
                    case LegacyXlsCellKind.FormulaEmpty:
                        byte[] empty = BuildFormulaSpecialPayload(cell.Row, cell.Column, 3, 0, cell.StyleIndex, cell.FormulaTokens, cell.FormulaExtraData);
                        empty[14] |= 1; // Formula.fAlwaysCalc; bit 1 is reserved in BIFF8.
                        WriteRecord(stream, 0x0006, empty);
                        WriteFormulaFollowUpRecords(stream, cell);
                        break;
                    case LegacyXlsCellKind.FormulaNumber:
                        WriteRecord(stream, 0x0006, BuildFormulaNumberPayload(cell.Row, cell.Column, cell.NumberValue, cell.StyleIndex, cell.FormulaTokens, cell.FormulaExtraData));
                        WriteFormulaFollowUpRecords(stream, cell);
                        break;
                    case LegacyXlsCellKind.FormulaBoolean:
                        WriteRecord(stream, 0x0006, BuildFormulaBooleanPayload(cell.Row, cell.Column, cell.BooleanValue, cell.StyleIndex, cell.FormulaTokens, cell.FormulaExtraData));
                        WriteFormulaFollowUpRecords(stream, cell);
                        break;
                    case LegacyXlsCellKind.FormulaText:
                        WriteRecord(stream, 0x0006, BuildFormulaStringPayload(cell.Row, cell.Column, cell.StyleIndex, cell.FormulaTokens, cell.FormulaExtraData));
                        // [MS-XLS] 2.1.7.20.6 puts Array, Table and ShrFmla between the Formula record and its String record.
                        WriteFormulaFollowUpRecords(stream, cell);
                        WriteFormulaCachedStringRecords(stream, cell.TextValue ?? string.Empty);
                        break;
                    case LegacyXlsCellKind.FormulaError:
                        WriteRecord(stream, 0x0006, BuildFormulaErrorPayload(cell.Row, cell.Column, cell.ErrorValue, cell.StyleIndex, cell.FormulaTokens, cell.FormulaExtraData));
                        WriteFormulaFollowUpRecords(stream, cell);
                        break;
                    case LegacyXlsCellKind.Boolean:
                        WriteBoolErrorCellRecord(stream, fixedCellRecord, cell.Row, cell.Column, cell.BooleanValue ? (byte)1 : (byte)0, isError: false, cell.StyleIndex);
                        break;
                    case LegacyXlsCellKind.Error:
                        WriteBoolErrorCellRecord(stream, fixedCellRecord, cell.Row, cell.Column, cell.ErrorValue, isError: true, cell.StyleIndex);
                        break;
                    case LegacyXlsCellKind.Text:
                        WriteLabelSstCellRecord(stream, fixedCellRecord, cell.Row, cell.Column, cell.StyleIndex, sharedStrings.GetIndex(cell));
                        break;
                }
            }
        }

        private static List<LegacyXlsCell> ExtractCells(
            ExcelSheet sheet,
            SharedStringLookup sharedStrings,
            int sheetIndex,
            LegacyXlsStyleTable styleTable,
            ExcelDateSystem dateSystem,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsFontTable fontTable) {
            ExcelWorksheetGrid data = sheet.GetWorksheetGridIncludingPendingCells();
            var cells = new List<LegacyXlsCell>();
            // Cells in worksheet order go straight into the list; one out of order or stored twice needs them by coordinate.
            Dictionary<(ushort Row, ushort Column), LegacyXlsCell>? cellsByCoordinate = null;
            int lastPosition = -1;
            LegacyXlsSharedFormulaTable sharedFormulaTable = LegacyXlsSharedFormulaTable.Create(data, sheet, sheetIndex, formulaNameIndex);
            LegacyXlsArrayFormulaTable arrayFormulaTable = LegacyXlsArrayFormulaTable.Create(data, sheet, sheetIndex, formulaNameIndex);
            foreach (ExcelGridRow row in data.Rows) {
                uint rowIndex = row.RowIndex ?? 0U;
                int sequentialColumn = 1;
                foreach (ExcelSavedCell cell in ExcelSavedCell.Read(row)) {
                    ReadCellPosition(cell, rowIndex, sequentialColumn, out uint effectiveRow, out int effectiveColumn);

                    if (effectiveRow == 0 || effectiveColumn <= 0) {
                        sequentialColumn++;
                        continue;
                    }

                    if (effectiveRow > Biff8MaxRows || effectiveColumn > Biff8MaxColumns) {
                        LeaveOutBlankCellOutsideGrid(sheet, cell, effectiveRow, effectiveColumn, styleTable);
                        sequentialColumn = effectiveColumn + 1;
                        continue;
                    }

                    ushort legacyRow = checked((ushort)(effectiveRow - 1U));
                    ushort legacyColumn = checked((ushort)(effectiveColumn - 1));
                    var coordinate = (legacyRow, legacyColumn);
                    LegacyXlsCell? legacyCell = ConvertCell(sheet, sharedStrings, sheetIndex, cell, legacyRow, legacyColumn, styleTable, dateSystem, formulaNameIndex, sharedFormulaTable, arrayFormulaTable, fontTable);
                    int position = legacyRow * 256 + legacyColumn;
                    if (cellsByCoordinate == null) {
                        if (position > lastPosition) {
                            lastPosition = position;
                            if (legacyCell.HasValue) cells.Add(legacyCell.Value);
                            sequentialColumn = effectiveColumn + 1;
                            continue;
                        }
                        cellsByCoordinate = cells.ToDictionary(static item => (item.Row, item.Column));
                    }
                    if (legacyCell.HasValue) {
                        cellsByCoordinate[coordinate] = legacyCell.Value;
                    } else {
                        // A later empty, unstyled duplicate is still the last authored value.
                        // Remove any earlier cell instead of resurrecting stale content.
                        cellsByCoordinate.Remove(coordinate);
                    }

                    sequentialColumn = effectiveColumn + 1;
                }
            }

            if (cellsByCoordinate == null) return cells;
            cells.Clear();
            cells.AddRange(cellsByCoordinate.Values);
            cells.Sort(static (left, right) => {
                int rowComparison = left.Row.CompareTo(right.Row);
                return rowComparison != 0 ? rowComparison : left.Column.CompareTo(right.Column);
            });
            return cells;
        }

        private static LegacyXlsWorksheetLayout ExtractWorksheetLayout(ExcelSheet sheet, LegacyXlsStyleTable styleTable,
            LegacyXlsHeaderFooterPictureWriter.SheetPictures? headerFooterPictures) {
            var columns = new List<LegacyXlsColumnLayout>();
            IReadOnlyList<ExcelColumnInfo> columnDefinitions = sheet.GetColumnDefinitions();
            LeaveOutColumnFormattingOutsideGrid(sheet, columnDefinitions, styleTable);
            foreach (ExcelColumnInfo column in columnDefinitions) {
                if (column.StartIndex <= 0 || column.EndIndex < column.StartIndex || column.StartIndex > Biff8MaxColumns) {
                    continue;
                }

                ushort styleIndex = styleTable.GetBiffStyleIndex(column.StyleIndex);
                columns.Add(new LegacyXlsColumnLayout(
                    checked((ushort)(column.StartIndex - 1)),
                    checked((ushort)(Math.Min(column.EndIndex, Biff8MaxColumns) - 1)),
                    column.StoredWidth,
                    column.Hidden,
                    styleIndex,
                    column.OutlineLevel ?? 0,
                    column.Collapsed));
            }

            var rows = new List<LegacyXlsRowLayout>();
            foreach (ExcelRowInfo row in sheet.GetRowDefinitions()) {
                if (row.Index <= 0) {
                    continue;
                }

                if (row.Index > Biff8MaxRows) {
                    // Cells in the row were checked with the cells. An empty row only shows through its own format.
                    if (row.CustomFormat && styleTable.ShowsOnBlankCells(row.StyleIndex)) {
                        OmitFormattingOutsideGrid(sheet, $"{row.Index}:{row.Index}");
                    }
                    continue;
                }

                ushort styleIndex = styleTable.GetBiffStyleIndex(row.StyleIndex);
                rows.Add(new LegacyXlsRowLayout(
                    checked((ushort)(row.Index - 1)),
                    row.StoredHeight,
                    row.Hidden,
                    row.CustomHeight,
                    row.CustomFormat,
                    styleIndex,
                    row.OutlineLevel ?? 0,
                    row.Collapsed));
            }

            var mergedRanges = new List<LegacyXlsMergedRange>();
            foreach (ExcelMergedRangeInfo mergedRange in sheet.GetMergedRanges()) {
                if (mergedRange.StartRow <= 0 || mergedRange.StartColumn <= 0 || mergedRange.EndRow < mergedRange.StartRow || mergedRange.EndColumn < mergedRange.StartColumn) {
                    continue;
                }

                if (mergedRange.EndRow > Biff8MaxRows || mergedRange.EndColumn > Biff8MaxColumns) {
                    throw CreateOutsideGridException();
                }

                mergedRanges.Add(new LegacyXlsMergedRange(
                    checked((ushort)(mergedRange.StartRow - 1)),
                    checked((ushort)(mergedRange.StartColumn - 1)),
                    checked((ushort)(mergedRange.EndRow - 1)),
                    checked((ushort)(mergedRange.EndColumn - 1))));
            }

            ExcelWorksheetViewInfo viewInfo = sheet.ReadViewInfo();
            OfficeXmlNode sheetViews = ExcelPartRef.Worksheet(sheet).Root.Child(ViewNamespace, "sheetViews");
            IReadOnlyList<LegacyXlsWorksheetView> views = CreateWorksheetViews(sheet, viewInfo, sheetViews);

            LegacyXlsWorksheetPageSetup pageSetup = ExtractPageSetup(sheet, headerFooterPictures);
            LegacyXlsWorksheetProtection protection = ExtractWorksheetProtection(sheet);

            return new LegacyXlsWorksheetLayout(
                NormalizeDefaultColumnWidth(sheet.DefaultColumnWidth?.ToCharacters(sheet) ?? sheet.BaseColumnWidth),
                sheet.DefaultRowHeight?.ToPoints(),
                sheet.DefaultRowsHidden,
                columns,
                rows,
                mergedRanges,
                views,
                pageSetup,
                protection);
        }

        private static LegacyXlsCell? ConvertCell(
            ExcelSheet sheet,
            SharedStringLookup sharedStrings,
            int sheetIndex,
            ExcelSavedCell cell,
            ushort row,
            ushort column,
            LegacyXlsStyleTable styleTable,
            ExcelDateSystem dateSystem,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsSharedFormulaTable sharedFormulaTable,
            LegacyXlsArrayFormulaTable arrayFormulaTable,
            LegacyXlsFontTable fontTable,
            ushort? preservedStyleIndex = null) {
            string? dataType = ReadCellType(cell);
            OfficeXmlNode formula = cell.Formula;
            uint? authoredStyle = ReadCellStyleIndex(cell);
            ushort styleIndex = preservedStyleIndex ?? styleTable.GetBiffStyleIndex(authoredStyle);
            bool arrayMember = arrayFormulaTable.TryGetDefinition(row, column, out LegacyXlsArrayFormulaDefinition arrayDefinition)
                && (arrayDefinition.AnchorRow != row || arrayDefinition.AnchorColumn != column);
            if (!arrayMember && cell.TryGetStoredNumber(out double storedNumber)) {
                return LegacyXlsCell.Number(row, column, styleIndex, storedNumber);
            }
            string rawValue = ReadCellValueText(cell);

            // A formula BIFF8 can't hold is left out and the cell keeps its cached result as a value.
            if (formula.Exists && ConvertFormulaCell(sheet, sharedStrings, sheetIndex, cell, formula, row, column, styleIndex, dateSystem, formulaNameIndex, sharedFormulaTable, arrayFormulaTable) is LegacyXlsCell formulaCell) {
                return formulaCell;
            }

            if (arrayMember) {
                return ConvertCachedFormulaCell(sheet, cell, sharedStrings, row, column, styleIndex, dateSystem, BuildFormulaReferenceTokens(arrayDefinition.AnchorRow, arrayDefinition.AnchorColumn, arrayDefinition.IsDataTable), Array.Empty<byte>(), null, null, ToA1Address(row, column));
            }

            if (dataType == "b") {
                return LegacyXlsCell.Boolean(row, column, styleIndex, rawValue == "1" || rawValue.Equals("true", StringComparison.OrdinalIgnoreCase));
            }

            if (dataType == "e") {
                if (ExcelErrorCode.TryGetCode(rawValue, out byte errorCode)) {
                    return LegacyXlsCell.Error(row, column, styleIndex, errorCode);
                }

                OmitOrRefuse(LegacyXlsWritePreflight.Codes.CellValue, sheet, $"Native XLS saving does not support error value '{rawValue}' at {ToA1Address(row, column)}.", ToA1Address(row, column));
                return LegacyXlsCell.Blank(row, column, styleIndex);
            }

            if (dataType == "d") {
                if (TryParseOpenXmlDateSerial(rawValue, dateSystem, out double serial)) {
                    return LegacyXlsCell.Number(row, column, styleIndex, serial);
                }

                OmitOrRefuse(LegacyXlsWritePreflight.Codes.CellValue, sheet, $"Native XLS saving does not support date value '{rawValue}' at {ToA1Address(row, column)}.", ToA1Address(row, column));
                return LegacyXlsCell.Blank(row, column, styleIndex);
            }

            if (dataType is "n" or null) {
                if (string.IsNullOrEmpty(rawValue)) {
                    return authoredStyle.HasValue
                        ? LegacyXlsCell.Blank(row, column, styleIndex)
                        : null;
                }

                if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                    return LegacyXlsCell.Number(row, column, styleIndex, number);
                }
            }

            if (LegacyXlsRichTextCellWriter.TryGetCellRichTextRuns(
                cell,
                sharedStrings,
                fontTable,
                out string? richText,
                out IReadOnlyList<LegacyXlsTextFormattingRun> richTextRuns,
                out string? richTextReason)) {
                if (richTextRuns.Count > 0 && !string.IsNullOrEmpty(richText)) {
                    return LegacyXlsCell.Text(row, column, styleIndex, richText!, richTextRuns);
                }
            } else {
                // The cell keeps its text without the formatting BIFF8 can't hold.
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.RichText, sheet, $"Native XLS saving does not yet support {richTextReason} on worksheet '{sheet.Name}'. Save as .xlsx or remove this feature before saving as .xls.", ToA1Address(row, column));
            }

            string text = LegacyXlsRichTextCellWriter.GetCellText(cell, sharedStrings, dataType, rawValue);
            if (string.IsNullOrEmpty(text)) {
                if (dataType is "s" or "inlineStr" or "str") {
                    return LegacyXlsCell.Text(row, column, styleIndex, string.Empty);
                }

                return authoredStyle.HasValue
                    ? LegacyXlsCell.Blank(row, column, styleIndex)
                    : null;
            }

            EnsureSupportedLabelTextLength(text, ToA1Address(row, column));
            return LegacyXlsCell.Text(row, column, styleIndex, text);
        }

        /// <summary>The formula cell, or null when BIFF8 can't hold the formula and the save leaves it out.</summary>
        private static LegacyXlsCell? ConvertFormulaCell(
            ExcelSheet sheet,
            SharedStringLookup sharedStrings,
            int sheetIndex,
            ExcelSavedCell cell,
            OfficeXmlNode formula,
            ushort row,
            ushort column,
            ushort styleIndex,
            ExcelDateSystem dateSystem,
            LegacyXlsFormulaNameIndex formulaNameIndex,
            LegacyXlsSharedFormulaTable sharedFormulaTable,
            LegacyXlsArrayFormulaTable arrayFormulaTable) {
            string? formulaType = formula.Attribute("t");
            string formulaText = ReadCellScalarText(formula);
            string address = ToA1Address(row, column);
            byte[]? sharedFormulaPayload = null;
            bool isSharedFormula = formulaType == "shared";
            LegacyXlsSharedFormulaDefinition sharedDefinition = default;
            if (isSharedFormula) {
                if (!sharedFormulaTable.TryGetDefinition(formula.UInt32Attribute("si"), out sharedDefinition)) {
                    return OmitFormula($"Native XLS saving could not find a shared formula definition for {address}. Save as .xlsx or remove this formula before saving as .xls.");
                }

                formulaText = sharedDefinition.FormulaText;
                if (sharedDefinition.Payload.Length == 0) {
                    formulaText = sheet.TranslateSharedFormula(formulaText, row - sharedDefinition.AnchorRow, column - sharedDefinition.AnchorColumn,
                        references: sharedDefinition.References);
                    isSharedFormula = false;
                } else {
                    sharedFormulaPayload = sharedDefinition.AnchorRow == row && sharedDefinition.AnchorColumn == column
                        ? sharedDefinition.Payload
                        : null;
                }
            }

            bool isDataTable = formulaType == "dataTable";
            bool isArrayFormula = isDataTable || formulaType == "array";
            LegacyXlsArrayFormulaDefinition arrayDefinition = default;
            if (isArrayFormula && !arrayFormulaTable.TryGetDefinition(row, column, out arrayDefinition)) {
                return OmitFormula($"Native XLS saving could not find {(isDataTable ? "a data table" : "an array formula")} definition for {address}. Save as .xlsx or remove this formula before saving as .xls.");
            }

            byte[] tokens = Array.Empty<byte>();
            byte[] formulaExtraData = Array.Empty<byte>();
            string? reason = null;
            // The cells of a shared formula only point to it, and the table of shared formulas has encoded it already.
            if (!isDataTable && !isSharedFormula && !LegacyXlsFormulaEncoder.TryEncodeFormulaRecord(formulaText, formulaNameIndex, sheetIndex, out tokens, out formulaExtraData, out reason)) {
                return OmitFormula($"Native XLS saving does not yet support formula '{formulaText}' at {address}: {reason} Save as .xlsx or remove this formula before saving as .xls.");
            }

            byte[]? arrayFormulaPayload = null;
            if (isSharedFormula) {
                tokens = BuildFormulaReferenceTokens(sharedDefinition.AnchorRow, sharedDefinition.AnchorColumn);
                formulaExtraData = Array.Empty<byte>();
            }

            if (isArrayFormula) {
                arrayFormulaPayload = arrayDefinition.Payload;
                tokens = BuildFormulaReferenceTokens(arrayDefinition.AnchorRow, arrayDefinition.AnchorColumn, arrayDefinition.IsDataTable);
                formulaExtraData = Array.Empty<byte>();
            }

            EnsureSupportedFormulaRecordPayloadLength(tokens, formulaExtraData, address);
            return ConvertCachedFormulaCell(sheet, cell, sharedStrings, row, column, styleIndex, dateSystem, tokens, formulaExtraData, arrayFormulaPayload, sharedFormulaPayload, address);

            LegacyXlsCell? OmitFormula(string message) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.Formula, sheet, message, address);
                return null;
            }
        }

        internal static string? ReadCellType(ExcelSavedCell cell) {
            string? type = cell.TypeText;
            if (cell.IsStored) return type;
            return ExcelGridCell.ParseValueType(type).HasValue ? type : null;
        }

        internal static uint? ReadCellStyleIndex(ExcelSavedCell cell) {
            if (cell.IsStored) return cell.StoredStyle;
            if (cell.Markup.Attribute("s") is not string style) return null;
            return OfficeXmlViewValues.ParseUInt32(style)
                ?? throw new NotSupportedException($"Native XLS saving cannot parse cell style index '{style}'.");
        }

        /// <summary>The text of the cell's value, or empty without one.</summary>
        internal static string ReadCellValueText(ExcelSavedCell cell) =>
            cell.IsStored ? cell.ValueText : ReadCellScalarText(cell.Markup.Child(ViewNamespace, "v"));

        /// <summary>Reads where a cell is: its reference, or else the row it is in and the column after the cell before it.</summary>
        private static void ReadCellPosition(ExcelSavedCell cell, uint rowIndex, int sequentialColumn, out uint row, out int column) {
            row = rowIndex;
            column = sequentialColumn;
            if (cell.IsStored) {
                row = checked((uint)cell.Row);
                column = cell.Column;
            } else if (cell.Reference is { Length: > 0 } reference) {
                ParseCellReference(reference, out row, out column);
            }
        }

        internal sealed class SharedStringLookup {
            private readonly ExcelDocument _document;
            private readonly List<OfficeXmlNode> _items = new();
            private OfficeXmlNode _nextItem;
            private bool _started;
            private SharedStringCache? _text;

            internal SharedStringLookup(ExcelDocument document) => _document = document;

            internal OfficeXmlNode Find(string? indexText) {
                if (!ExcelSheet.TryParseCellTextSharedStringIndex(indexText, out int index) || index < 0) return default;
                if (!_started) {
                    OfficeXmlNode table = ExcelPartRef.Workbook(_document)
                        .FindWorkbookPart(ExcelReadWorkbookParts.SharedStrings).Root;
                    _nextItem = table.Child(ViewNamespace, "si");
                    _started = true;
                }

                // Rich-text validation only needs items that cells actually reference.
                while (_items.Count <= index && _nextItem.Exists) {
                    _items.Add(_nextItem);
                    _nextItem = _nextItem.NextSiblingNamed(ViewNamespace, "si");
                }

                return index < _items.Count ? _items[index] : default;
            }

            internal string GetText(string? indexText) {
                if (!ExcelSheet.TryParseCellTextSharedStringIndex(indexText, out int index)) return string.Empty;

                // The plain-text cache enforces the workbook's per-item and aggregate character limits.
                _text ??= SharedStringCache.Build(ExcelPartRef.Workbook(_document), new ExcelReaderOptions());
                return _text.Get(index) ?? string.Empty;
            }
        }

        // Formula and value elements contain scalar text, so extension children cannot contribute text.
        private static string ReadCellScalarText(OfficeXmlNode node) =>
            LegacyXlsRichTextCellWriter.ReadScalarText(node);

        private static void EnsureSupportedLabelTextLength(string text, string address) {
            if (text.Length > 32767) {
                throw OfficeBinaryWriteRefusal.Unwritable($"Native XLS saving does not yet support cell text lengths outside BIFF8 limits at {address}. Save as .xlsx or shorten this cell before saving as .xls.");
            }
        }

        private static void EnsureSupportedFormulaTextLength(string text, string address) {
            if (text.Length > 32767) {
                throw OfficeBinaryWriteRefusal.Unwritable($"Native XLS saving does not yet support cached formula text lengths outside BIFF8 limits at {address}. Save as .xlsx or shorten this cached result before saving as .xls.");
            }
        }

        private static void EnsureSupportedFormulaRecordPayloadLength(byte[] formulaTokens, byte[] formulaExtraData, string address) {
            EnsureSupportedFormulaPayloadLength(formulaTokens, formulaExtraData.Length, 22, "formula", address);
        }

        /// <summary>Whether a FORMULA record can hold these tokens, which it can't continue in another record.</summary>
        internal static bool FitsFormulaRecord(byte[] formulaTokens, byte[] formulaExtraData, out string? reason) {
            bool fits = formulaTokens.Length <= ushort.MaxValue && 22L + formulaTokens.Length + formulaExtraData.Length <= BiffMaxRecordDataLength;
            reason = fits ? null : "The formula is longer than one BIFF8 record.";
            return fits;
        }

        private static void EnsureSupportedArrayFormulaPayloadLength(byte[] formulaTokens, byte[] formulaExtraData, string address) {
            EnsureSupportedFormulaPayloadLength(formulaTokens, formulaExtraData.Length, fixedPayloadLength: 14, "array formula", address);
        }

        private static void EnsureSupportedSharedFormulaPayloadLength(byte[] formulaTokens, string address) {
            EnsureSupportedFormulaPayloadLength(formulaTokens, extraPayloadLength: 0, fixedPayloadLength: 10, "shared formula", address);
        }

        private static void EnsureSupportedFormulaPayloadLength(byte[] formulaTokens, int extraPayloadLength, int fixedPayloadLength, string context, string address) {
            if (formulaTokens.Length > ushort.MaxValue || fixedPayloadLength + (long)formulaTokens.Length + extraPayloadLength > BiffMaxRecordDataLength) {
                throw OfficeBinaryWriteRefusal.Unwritable($"Native XLS saving does not yet support {context} token payload lengths outside BIFF8 limits at {address}. Save as .xlsx or shorten this formula before saving as .xls.");
            }
        }

        private static bool TryParseOpenXmlDateSerial(string text, ExcelDateSystem dateSystem, out double serial) =>
            ExcelIsoDateText.TryGetSerial(text, dateSystem, out serial);

        private static string ToA1Address(ushort zeroBasedRow, ushort zeroBasedColumn) {
            int column = zeroBasedColumn + 1;
            var letters = new StringBuilder();
            while (column > 0) {
                column--;
                letters.Insert(0, (char)('A' + (column % 26)));
                column /= 26;
            }

            return letters + (zeroBasedRow + 1).ToString(CultureInfo.InvariantCulture);
        }

        private static bool TryParseFormulaRange(string? reference, out ushort firstRow, out ushort firstColumn, out ushort lastRow, out ushort lastColumn) {
            firstRow = firstColumn = lastRow = lastColumn = 0;
            if (string.IsNullOrWhiteSpace(reference)) {
                return false;
            }

            string normalizedReference = reference!.Trim().Replace("$", string.Empty);
            int r1;
            int c1;
            int r2;
            int c2;
            if (normalizedReference.IndexOf(':') < 0) {
                (r1, c1) = ExcelA1.ParseCellRef(normalizedReference);
                r2 = r1;
                c2 = c1;
            } else if (!ExcelA1.TryParseRange(normalizedReference, out r1, out c1, out r2, out c2)) {
                return false;
            }

            if (r1 <= 0 || c1 <= 0 || r2 > 65536 || c2 > 256) {
                return false;
            }

            firstRow = checked((ushort)(r1 - 1));
            firstColumn = checked((ushort)(c1 - 1));
            lastRow = checked((ushort)(r2 - 1));
            lastColumn = checked((ushort)(c2 - 1));
            return true;
        }

        private static void ParseCellReference(string reference, out uint row, out int column) {
            row = 0;
            column = 0;
            for (int i = 0; i < reference.Length; i++) {
                char ch = reference[i];
                if (ch >= 'A' && ch <= 'Z') {
                    column = checked(column * 26 + (ch - 'A' + 1));
                    continue;
                }

                if (ch >= 'a' && ch <= 'z') {
                    column = checked(column * 26 + (ch - 'a' + 1));
                    continue;
                }

                if (ch >= '0' && ch <= '9') {
                    row = checked(row * 10U + (uint)(ch - '0'));
                }
            }
        }

        private static void EnsureSingleCellArrayFormulaRange(string? reference, ushort row, ushort column, string address) {
            int expectedRow = row + 1;
            int expectedColumn = column + 1;
            if (string.IsNullOrWhiteSpace(reference)) {
                return;
            }

            string normalizedReference = reference!.Trim().Replace("$", string.Empty);
            int separator = normalizedReference.IndexOf(':');
            int firstRow;
            int firstColumn;
            int lastRow;
            int lastColumn;
            if (separator < 0) {
                (firstRow, firstColumn) = ExcelA1.ParseCellRef(normalizedReference);
                lastRow = firstRow;
                lastColumn = firstColumn;
            } else if (!ExcelA1.TryParseRange(normalizedReference, out firstRow, out firstColumn, out lastRow, out lastColumn)) {
                throw new NotSupportedException($"Native XLS saving does not support array formula range '{reference}' at {address}. Save as .xlsx or remove this formula before saving as .xls.");
            }

            if (firstRow == 0 || firstColumn == 0) {
                throw new NotSupportedException($"Native XLS saving does not support array formula range '{reference}' at {address}. Save as .xlsx or remove this formula before saving as .xls.");
            }

            if (firstRow != lastRow || firstColumn != lastColumn) {
                throw new NotSupportedException($"Native XLS saving supports single-cell array formulas only; multi-cell array formulas such as '{reference}' at {address} are not yet supported. Save as .xlsx or remove this formula before saving as .xls.");
            }

            if (firstRow != expectedRow || firstColumn != expectedColumn) {
                throw new NotSupportedException($"Native XLS saving requires array formula range '{reference}' to match formula cell {address}. Save as .xlsx or remove this formula before saving as .xls.");
            }
        }

        private static byte[] BuildBoundSheetPayload(int streamOffset, ExcelSheet sheet) =>
            BuildBoundSheetPayload(streamOffset, sheet.Name, sheet.VeryHidden ? (byte)2 : sheet.Hidden ? (byte)1 : (byte)0);

        private static byte[] BuildBoundSheetPayload(int streamOffset, string? name, byte visibility) {
            string sheetName = string.IsNullOrEmpty(name) ? "Sheet1" : name!;
            if (sheetName.Length > 31) {
                throw new NotSupportedException("Native XLS saving supports worksheet names up to 31 characters.");
            }

            byte[] nameBytes = EncodeShortUnicodeString(sheetName, out byte flags);
            byte[] payload = new byte[checked(8 + nameBytes.Length)];
            WriteUInt32(payload, 0, unchecked((uint)streamOffset));
            payload[4] = visibility;
            payload[5] = 0;
            payload[6] = checked((byte)sheetName.Length);
            payload[7] = flags;
            Buffer.BlockCopy(nameBytes, 0, payload, 8, nameBytes.Length);
            return payload;
        }

        private static LegacyXlsDimensions GetWorksheetDimensions(
            IReadOnlyList<LegacyXlsCell> cells,
            LegacyXlsWorksheetLayout layout) {
            uint? firstRow = null;
            uint? lastRow = null;
            ushort? firstColumn = null;
            ushort? lastColumn = null;

            foreach (LegacyXlsCell cell in cells) {
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, cell.Row, cell.Column);
            }

            foreach (LegacyXlsRowLayout row in layout.Rows) {
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, row.Row, 0);
            }

            foreach (LegacyXlsColumnLayout column in layout.Columns) {
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, 0, column.FirstColumn);
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, 0, column.LastColumn);
            }

            foreach (LegacyXlsMergedRange mergedRange in layout.MergedRanges) {
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, mergedRange.FirstRow, mergedRange.FirstColumn);
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, mergedRange.LastRow, mergedRange.LastColumn);
            }

            if (!firstRow.HasValue || !lastRow.HasValue || !firstColumn.HasValue || !lastColumn.HasValue) {
                return default;
            }

            return new LegacyXlsDimensions(
                firstRow.Value,
                checked(lastRow.Value + 1U),
                firstColumn.Value,
                checked((ushort)(lastColumn.Value + 1)));
        }

        private static LegacyXlsDimensions GetWorksheetDimensions(IReadOnlyList<LegacyXlsCell> cells) {
            uint? firstRow = null;
            uint? lastRow = null;
            ushort? firstColumn = null;
            ushort? lastColumn = null;
            foreach (LegacyXlsCell cell in cells) {
                IncludeDimension(ref firstRow, ref lastRow, ref firstColumn, ref lastColumn, cell.Row, cell.Column);
            }

            return firstRow.HasValue && lastRow.HasValue && firstColumn.HasValue && lastColumn.HasValue
                ? new LegacyXlsDimensions(
                    firstRow.Value,
                    checked(lastRow.Value + 1U),
                    firstColumn.Value,
                    checked((ushort)(lastColumn.Value + 1)))
                : default;
        }

        private static void IncludeDimension(ref uint? firstRow, ref uint? lastRow, ref ushort? firstColumn, ref ushort? lastColumn, ushort row, ushort column) {
            firstRow = firstRow.HasValue ? Math.Min(firstRow.Value, row) : row;
            lastRow = lastRow.HasValue ? Math.Max(lastRow.Value, row) : row;
            firstColumn = firstColumn.HasValue ? (ushort)Math.Min(firstColumn.Value, column) : column;
            lastColumn = lastColumn.HasValue ? (ushort)Math.Max(lastColumn.Value, column) : column;
        }

        private static byte[] BuildDimensionsPayload(LegacyXlsDimensions dimensions) {
            using var stream = new MemoryStream();
            WriteUInt32(stream, dimensions.FirstRow);
            WriteUInt32(stream, dimensions.RowAfterLast);
            WriteUInt16(stream, dimensions.FirstColumn);
            WriteUInt16(stream, dimensions.ColumnAfterLast);
            WriteUInt16(stream, 0);
            return stream.ToArray();
        }

        private static byte[] BuildBlankPayload(ushort row, ushort column, ushort styleIndex) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, row);
            WriteUInt16(stream, column);
            WriteUInt16(stream, styleIndex);
            return stream.ToArray();
        }

        private static byte[] BuildNumberPayload(ushort row, ushort column, double value, ushort styleIndex) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, row);
            WriteUInt16(stream, column);
            WriteUInt16(stream, styleIndex);
            byte[] number = BitConverter.GetBytes(value);
            stream.Write(number, 0, number.Length);
            return stream.ToArray();
        }

        private static byte[] BuildFormulaNumberPayload(ushort row, ushort column, double value, ushort styleIndex, byte[] formulaTokens, byte[] formulaExtraData) {
            byte[] payload = BuildFormulaPayload(row, column, styleIndex, formulaTokens, formulaExtraData);
            byte[] numberBytes = BitConverter.GetBytes(value);
            Buffer.BlockCopy(numberBytes, 0, payload, 6, numberBytes.Length);
            return payload;
        }

        private static byte[] BuildFormulaBooleanPayload(ushort row, ushort column, bool value, ushort styleIndex, byte[] formulaTokens, byte[] formulaExtraData) {
            byte[] payload = BuildFormulaSpecialPayload(row, column, 0x01, value ? (byte)1 : (byte)0, styleIndex, formulaTokens, formulaExtraData);
            return payload;
        }

        private static byte[] BuildFormulaStringPayload(ushort row, ushort column, ushort styleIndex, byte[] formulaTokens, byte[] formulaExtraData) {
            return BuildFormulaSpecialPayload(row, column, valueType: 0x00, value: 0, styleIndex, formulaTokens, formulaExtraData);
        }

        private static byte[] BuildFormulaErrorPayload(ushort row, ushort column, byte errorCode, ushort styleIndex, byte[] formulaTokens, byte[] formulaExtraData) {
            return BuildFormulaSpecialPayload(row, column, valueType: 0x02, value: errorCode, styleIndex, formulaTokens, formulaExtraData);
        }

        private static byte[] BuildFormulaSpecialPayload(ushort row, ushort column, byte valueType, byte value, ushort styleIndex, byte[] formulaTokens, byte[] formulaExtraData) {
            byte[] payload = BuildFormulaPayload(row, column, styleIndex, formulaTokens, formulaExtraData);
            payload[6] = valueType;
            payload[8] = value;
            WriteUInt16(payload, 12, 0xffff);
            return payload;
        }

        private static byte[] BuildFormulaPayload(ushort row, ushort column, ushort styleIndex, byte[] formulaTokens, byte[] formulaExtraData) {
            byte[] payload = new byte[checked(22 + formulaTokens.Length + formulaExtraData.Length)];
            WriteUInt16(payload, 0, row);
            WriteUInt16(payload, 2, column);
            WriteUInt16(payload, 4, styleIndex);
            WriteUInt16(payload, 20, checked((ushort)formulaTokens.Length));
            Buffer.BlockCopy(formulaTokens, 0, payload, 22, formulaTokens.Length);
            Buffer.BlockCopy(formulaExtraData, 0, payload, 22 + formulaTokens.Length, formulaExtraData.Length);
            return payload;
        }

        private static byte[] BuildFormulaReferenceTokens(ushort row, ushort column, bool dataTable = false) {
            byte[] tokens = new byte[5];
            tokens[0] = dataTable ? (byte)0x02 : (byte)0x01; // PtgTbl or PtgExp
            WriteUInt16(tokens, 1, row);
            WriteUInt16(tokens, 3, column);
            return tokens;
        }

        private static byte[] BuildArrayFormulaPayload(ushort row, ushort column, byte[] formulaTokens) {
            return BuildArrayFormulaPayload(row, column, row, column, formulaTokens, Array.Empty<byte>());
        }

        private static byte[] BuildArrayFormulaPayload(ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn, byte[] formulaTokens, byte[] formulaExtraData) {
            byte[] payload = new byte[checked(14 + formulaTokens.Length + formulaExtraData.Length)];
            WriteUInt16(payload, 0, firstRow);
            WriteUInt16(payload, 2, lastRow);
            payload[4] = checked((byte)firstColumn);
            payload[5] = checked((byte)lastColumn);
            WriteUInt16(payload, 12, checked((ushort)formulaTokens.Length));
            Buffer.BlockCopy(formulaTokens, 0, payload, 14, formulaTokens.Length);
            Buffer.BlockCopy(formulaExtraData, 0, payload, 14 + formulaTokens.Length, formulaExtraData.Length);
            return payload;
        }

        private static byte[] BuildSharedFormulaPayload(ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn, byte[] formulaTokens) {
            int cellCount = GetSharedFormulaCellCount(firstRow, firstColumn, lastRow, lastColumn);
            byte[] payload = new byte[checked(10 + formulaTokens.Length)];
            WriteUInt16(payload, 0, firstRow);
            WriteUInt16(payload, 2, lastRow);
            payload[4] = checked((byte)firstColumn);
            payload[5] = checked((byte)lastColumn);
            payload[7] = checked((byte)cellCount);
            WriteUInt16(payload, 8, checked((ushort)formulaTokens.Length));
            Buffer.BlockCopy(formulaTokens, 0, payload, 10, formulaTokens.Length);
            return payload;
        }

        private static int GetSharedFormulaCellCount(ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn) {
            int rowCount = checked(lastRow - firstRow + 1);
            int columnCount = checked(lastColumn - firstColumn + 1);
            return checked(rowCount * columnCount);
        }

        private static bool TryBuildSharedFormulaTokens(byte[] formulaTokens, ushort anchorRow, ushort anchorColumn, out byte[] sharedFormulaTokens) {
            return LegacyXlsFormulaEncoder.TryConvertReferencesToRelative(formulaTokens, anchorRow, anchorColumn, out sharedFormulaTokens);
        }

        private static byte[] BuildBoolErrPayload(ushort row, ushort column, bool value, ushort styleIndex) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, row);
            WriteUInt16(stream, column);
            WriteUInt16(stream, styleIndex);
            stream.WriteByte(value ? (byte)1 : (byte)0);
            stream.WriteByte(0);
            return stream.ToArray();
        }

        private static byte[] BuildErrorPayload(ushort row, ushort column, byte errorCode, ushort styleIndex) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, row);
            WriteUInt16(stream, column);
            WriteUInt16(stream, styleIndex);
            stream.WriteByte(errorCode);
            stream.WriteByte(1);
            return stream.ToArray();
        }

        private static byte[] BuildDefaultColumnWidthPayload(double width) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)Math.Round(width)));
            return stream.ToArray();
        }

        private static byte[] BuildDefaultRowHeightPayload(double height, bool hidden) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, hidden ? (ushort)0x0002 : (ushort)0x0000);
            WriteUInt16(stream, checked((ushort)Math.Round(height * 20d)));
            return stream.ToArray();
        }

        private static byte[] BuildColInfoPayload(LegacyXlsColumnLayout column) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, column.FirstColumn);
            WriteUInt16(stream, column.LastColumn);
            WriteUInt16(stream, checked((ushort)Math.Round((column.Width ?? 8.43d) * 256d)));
            WriteUInt16(stream, column.StyleIndex);
            ushort options = column.Hidden ? (ushort)0x0001 : (ushort)0x0000;
            options |= (ushort)((column.OutlineLevel & 0x07) << 8);
            if (column.Collapsed) {
                options |= 0x1000;
            }

            WriteUInt16(stream, options);
            WriteUInt16(stream, 0);
            return stream.ToArray();
        }

        // The height of a row without one of its own, as in a workbook with the usual 11-point font.
        private const double StandardRowHeightPoints = 15d;

        private static byte[] BuildRowPayload(LegacyXlsWorksheetRow row, double? defaultRowHeight) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, row.Row);
            WriteUInt16(stream, row.CellCount == 0 ? (ushort)0 : row.Cells[row.FirstCell].Column);
            WriteUInt16(stream, row.CellCount == 0
                ? (ushort)0
                : checked((ushort)(row.Cells[row.FirstCell + row.CellCount - 1].Column + 1)));
            WriteUInt16(stream, checked((ushort)Math.Round((row.Layout?.Height ?? defaultRowHeight ?? StandardRowHeightPoints) * 20d)));
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            ushort options = (ushort)(0x0100 | ((row.Layout?.OutlineLevel ?? 0) & 0x07));
            if (row.Layout?.Collapsed == true) {
                options |= 0x0010;
            }

            if (row.Layout?.Hidden == true) {
                options |= 0x0020;
            }

            if (row.Layout is LegacyXlsRowLayout layout && (layout.CustomHeight || layout.Height.HasValue)) {
                options |= 0x0040;
            }

            if (row.Layout?.CustomFormat == true) {
                options |= 0x0080;
            }

            WriteUInt16(stream, options);
            WriteUInt16(stream, row.Layout?.CustomFormat == true
                ? (ushort)(row.Layout.Value.StyleIndex & 0x0fff)
                : (ushort)0);
            return stream.ToArray();
        }

        private static byte[] BuildDbCellPayload(
            long firstRowPosition,
            IReadOnlyList<long> firstCellPositions,
            long dbCellPosition) {
            byte[] payload = new byte[checked(4 + (firstCellPositions.Count * 2))];
            if (firstCellPositions.Count == 0) {
                return payload;
            }

            WriteUInt32(payload, 0, checked((uint)(dbCellPosition - firstRowPosition)));
            long priorPosition = firstRowPosition + 20;
            for (int index = 0; index < firstCellPositions.Count; index++) {
                ushort offset = GetDbCellOffset(firstCellPositions[index] - priorPosition);
                WriteUInt16(payload, 4 + (index * 2), offset);
                priorPosition += offset;
            }
            return payload;
        }

        /// <summary>
        /// The distance from the previous row's first cell. A block always covers 32 rows, so a row that starts too far away for
        /// the two-byte field repeats the last position that fits, from which a reader finds it further on.
        /// </summary>
        private static ushort GetDbCellOffset(long distance) => distance > ushort.MaxValue ? (ushort)0 : checked((ushort)distance);

        private static void PatchIndexRecord(
            Stream stream,
            long indexRecordPosition,
            long defaultColumnWidthPosition,
            IReadOnlyList<uint> dbCellPositions) {
            long endPosition = stream.Position;
            stream.Position = indexRecordPosition + 4 + 12;
            WriteUInt32(stream, checked((uint)defaultColumnWidthPosition));
            for (int index = 0; index < dbCellPositions.Count; index++) {
                stream.Position = indexRecordPosition + 4 + 16 + (index * 4L);
                WriteUInt32(stream, dbCellPositions[index]);
            }
            stream.Position = endPosition;
        }

        private static IEnumerable<byte[]> BuildMergeCellsPayloads(IReadOnlyList<LegacyXlsMergedRange> ranges) {
            const int MaxRangesPerRecord = 1027;
            for (int offset = 0; offset < ranges.Count; offset += MaxRangesPerRecord) {
                int count = Math.Min(MaxRangesPerRecord, ranges.Count - offset);
                using var stream = new MemoryStream();
                WriteUInt16(stream, checked((ushort)count));
                for (int i = 0; i < count; i++) {
                    LegacyXlsMergedRange range = ranges[offset + i];
                    WriteUInt16(stream, range.FirstRow);
                    WriteUInt16(stream, range.LastRow);
                    WriteUInt16(stream, range.FirstColumn);
                    WriteUInt16(stream, range.LastColumn);
                }

                yield return stream.ToArray();
            }
        }

        private static LegacyXlsWorksheetPageSetup ExtractPageSetup(ExcelSheet sheet, LegacyXlsHeaderFooterPictureWriter.SheetPictures? pictures) {
            ExcelSheetPageSetup pageSetup = sheet.PageSetup;
            ExcelSheetPrintOptions printOptions = sheet.ReadPrintOptions();
            ExcelSheet.ExcelHeaderFooterInfo headerFooter = sheet.GetHeaderFooter();
            ExcelPartRef part = ExcelPartRef.Worksheet(sheet);
            OfficeXmlNode worksheet = part.Root;
            OfficeXmlNode storedPageSetup = worksheet.Child(ViewNamespace, "pageSetup");
            OfficeXmlNode sheetProperties = worksheet.Child(ViewNamespace, "sheetPr");
            OfficeXmlNode outlineProperties = sheetProperties.Child(ViewNamespace, "outlinePr");
            OfficeXmlNode headerFooterElement = worksheet.Child(ViewNamespace, "headerFooter");
            OfficeXmlNode printOptionsElement = worksheet.Child(ViewNamespace, "printOptions");
            bool fitToPage = sheetProperties.Child(ViewNamespace, "pageSetUpPr").BooleanAttribute("fitToPage") == true;
            if (Omits(sheet, LegacyXlsWritePreflight.Codes.HeaderFooter)) {
                headerFooter = new ExcelSheet.ExcelHeaderFooterInfo();
                headerFooterElement = default;
            } else if (pictures != null) {
                LegacyXlsHeaderFooterPictureWriter.RemoveUnsavedPictures(headerFooter, pictures);
            }
            bool pageBreaks = !Omits(sheet, LegacyXlsWritePreflight.Codes.PageBreak);

            return new LegacyXlsWorksheetPageSetup(
                pageSetup.PaperSizeCode is uint paper and > 0U and <= ushort.MaxValue ? (ushort)paper : null,
                pageSetup.Orientation,
                pageSetup.Margins?.Left.ToInches(),
                pageSetup.Margins?.Right.ToInches(),
                pageSetup.Margins?.Top.ToInches(),
                pageSetup.Margins?.Bottom.ToInches(),
                pageSetup.Margins?.HeaderDistance.ToInches(),
                pageSetup.Margins?.FooterDistance.ToInches(),
                // Rendering uses effective dimensions; serialization also retains
                // cached dimensions while manual scaling is active.
                storedPageSetup.UInt32Attribute("fitToWidth") ?? pageSetup.FitToWidth,
                storedPageSetup.UInt32Attribute("fitToHeight") ?? pageSetup.FitToHeight,
                pageSetup.Scale,
                pageSetup.PageOrder,
                fitToPage,
                printOptions.PrintGridLines,
                printOptions.PrintHeadings,
                printOptions.HorizontalCentered,
                printOptions.VerticalCentered,
                printOptionsElement.BooleanAttribute("gridLinesSet"),
                outlineProperties.BooleanAttribute("applyStyles"),
                outlineProperties.BooleanAttribute("summaryBelow"),
                outlineProperties.BooleanAttribute("summaryRight"),
                ExcelSheet.BuildHeaderFooterSections(headerFooter.HeaderLeft, headerFooter.HeaderCenter, headerFooter.HeaderRight),
                ExcelSheet.BuildHeaderFooterSections(headerFooter.FooterLeft, headerFooter.FooterCenter, headerFooter.FooterRight),
                ExcelSheet.BuildHeaderFooterSections(headerFooter.FirstHeaderLeft, headerFooter.FirstHeaderCenter, headerFooter.FirstHeaderRight),
                ExcelSheet.BuildHeaderFooterSections(headerFooter.FirstFooterLeft, headerFooter.FirstFooterCenter, headerFooter.FirstFooterRight),
                ExcelSheet.BuildHeaderFooterSections(headerFooter.EvenHeaderLeft, headerFooter.EvenHeaderCenter, headerFooter.EvenHeaderRight),
                ExcelSheet.BuildHeaderFooterSections(headerFooter.EvenFooterLeft, headerFooter.EvenFooterCenter, headerFooter.EvenFooterRight),
                headerFooter.DifferentFirstPage,
                headerFooter.DifferentOddAndEvenPages,
                headerFooterElement.BooleanAttribute("scaleWithDoc") ?? true,
                headerFooterElement.BooleanAttribute("alignWithMargins") ?? true,
                pageBreaks ? sheet.GetManualRowPageBreaks() : Array.Empty<int>(),
                pageBreaks ? sheet.GetManualColumnPageBreaks() : Array.Empty<int>(),
                Omits(sheet, LegacyXlsWritePreflight.Codes.PrinterSettings) ? null : ExtractPrinterSettingsPayload(part));
        }

        private static void WritePageSetupRecords(
            Stream stream,
            LegacyXlsWorksheetPageSetup pageSetup,
            double? defaultRowHeight,
            bool defaultRowsHidden) {
            WriteRecord(stream, 0x002a, BuildUInt16Payload(
                pageSetup.PrintHeadings == true ? (ushort)1 : (ushort)0));
            WriteRecord(stream, 0x002b, BuildUInt16Payload(
                pageSetup.PrintGridLines == true ? (ushort)1 : (ushort)0));
            WriteRecord(stream, 0x0082, BuildUInt16Payload(
                pageSetup.GridLinesSet == false ? (ushort)0 : (ushort)1));
            WriteRecord(stream, 0x0080, new byte[8]);
            WriteRecord(stream, 0x0225, BuildDefaultRowHeightPayload(
                defaultRowHeight ?? StandardRowHeightPoints,
                defaultRowsHidden));
            WriteRecord(stream, 0x0081, TryBuildWorksheetOptionsPayload(pageSetup, out byte[]? worksheetOptionsPayload)
                ? worksheetOptionsPayload!
                : BuildUInt16Payload(0x0104));
            WriteRecord(stream, 0x0014, string.IsNullOrEmpty(pageSetup.HeaderText)
                ? Array.Empty<byte>()
                : BuildUnicodeStringPayload(pageSetup.HeaderText!));
            WriteRecord(stream, 0x0015, string.IsNullOrEmpty(pageSetup.FooterText)
                ? Array.Empty<byte>()
                : BuildUnicodeStringPayload(pageSetup.FooterText!));
            WriteRecord(stream, 0x0083, BuildUInt16Payload(
                pageSetup.HorizontalCentered == true ? (ushort)1 : (ushort)0));
            WriteRecord(stream, 0x0084, BuildUInt16Payload(
                pageSetup.VerticalCentered == true ? (ushort)1 : (ushort)0));

            if (pageSetup.LeftMargin.HasValue) {
                WriteRecord(stream, 0x0026, BuildDoublePayload(pageSetup.LeftMargin.Value));
            }

            if (pageSetup.RightMargin.HasValue) {
                WriteRecord(stream, 0x0027, BuildDoublePayload(pageSetup.RightMargin.Value));
            }

            if (pageSetup.TopMargin.HasValue) {
                WriteRecord(stream, 0x0028, BuildDoublePayload(pageSetup.TopMargin.Value));
            }

            if (pageSetup.BottomMargin.HasValue) {
                WriteRecord(stream, 0x0029, BuildDoublePayload(pageSetup.BottomMargin.Value));
            }

            if (pageSetup.PrinterSettingsPayload != null) {
                WriteContinuedRecord(stream, 0x004d, pageSetup.PrinterSettingsPayload);
            }

            WriteRecord(stream, 0x00a1, pageSetup.HasSetupRecord
                ? BuildSetupPayload(pageSetup)
                : BuildDefaultDirectSetupPayload());

            if (pageSetup.HasHeaderFooterExtensionRecord) {
                WriteRecord(stream, 0x089c, BuildHeaderFooterExtensionPayload(pageSetup));
            }

            if (pageSetup.RowPageBreaks.Count > 0) {
                WriteRecord(stream, 0x001b, BuildHorizontalPageBreaksPayload(pageSetup.RowPageBreaks));
            }

            if (pageSetup.ColumnPageBreaks.Count > 0) {
                WriteRecord(stream, 0x001a, BuildVerticalPageBreaksPayload(pageSetup.ColumnPageBreaks));
            }
        }

        private static bool TryBuildWorksheetOptionsPayload(LegacyXlsWorksheetPageSetup pageSetup, out byte[]? payload) {
            ushort options = 0;
            bool hasExplicitOption = false;

            if (pageSetup.ApplyOutlineStyles.HasValue) {
                hasExplicitOption = true;
                if (pageSetup.ApplyOutlineStyles.Value) {
                    options |= 0x0020;
                }
            }

            if (pageSetup.SummaryRowsBelow.HasValue) {
                hasExplicitOption = true;
                if (pageSetup.SummaryRowsBelow.Value) {
                    options |= 0x0040;
                }
            }

            if (pageSetup.SummaryColumnsRight.HasValue) {
                hasExplicitOption = true;
                if (pageSetup.SummaryColumnsRight.Value) {
                    options |= 0x0080;
                }
            }

            if (pageSetup.FitToPage.HasValue) {
                hasExplicitOption = true;
                if (pageSetup.FitToPage.Value) {
                    options |= 0x0100;
                }
            }

            payload = hasExplicitOption ? BuildUInt16Payload(options) : null;
            return hasExplicitOption;
        }

        private static byte[]? ExtractPrinterSettingsPayload(ExcelPartRef worksheet) {
            ExcelPartRef printerSettings = worksheet.Parts.Select(relationship => relationship.Part)
                .FirstOrDefault(part => part.NormalizedRelationshipType == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "printerSettings");
            return printerSettings.Exists ? BuildPrinterSettingsPayload(printerSettings.ReadAllBytes()) : null;
        }

        private static void WriteWorkbookProtectionRecords(Stream stream, ExcelDocument document) {
            // BIFF8 workbook globals always carry the protection records; a save that leaves the protection out writes them unset.
            OfficeXmlNode protection = Omits(null, LegacyXlsWritePreflight.Codes.WorkbookProtection)
                ? default
                : ExcelPartRef.Workbook(document).Root.Child(ViewNamespace, "workbookProtection");
            WriteRecord(stream, 0x0019, BuildUInt16Payload(
                protection.BooleanAttribute("lockWindows") == true ? (ushort)1 : (ushort)0));
            WriteRecord(stream, 0x0012, BuildUInt16Payload(
                protection.BooleanAttribute("lockStructure") == true ? (ushort)1 : (ushort)0));
            ushort? passwordHash = ParseLegacyHashOrThrow(protection.Attribute("workbookPassword"), "workbook protection password");
            WriteRecord(stream, 0x0013, BuildUInt16Payload(passwordHash ?? 0));
            WriteRecord(stream, 0x01af, BuildUInt16Payload(
                protection.BooleanAttribute("lockRevision") == true ? (ushort)1 : (ushort)0));
            ushort? revisionPasswordHash = ParseLegacyHashOrThrow(protection.Attribute("revisionsPassword"), "workbook revision protection password");
            WriteRecord(stream, 0x01bc, BuildUInt16Payload(revisionPasswordHash ?? 0));
        }

        private static void WriteWorkbookFileSharingRecords(Stream stream, ExcelDocument document) {
            OfficeXmlNode fileSharing = Omits(null, LegacyXlsWritePreflight.Codes.WriteReservation)
                ? default
                : ExcelPartRef.Workbook(document).Root.Child(ViewNamespace, "fileSharing");
            if (fileSharing.IsNone) {
                WriteRecord(stream, 0x005c, BuildWriteAccessPayload("OfficeIMO"));
                return;
            }

            WriteRecord(stream, 0x005c, BuildWriteAccessPayload(fileSharing.Attribute("userName") ?? "OfficeIMO"));
            WriteRecord(stream, 0x005b, BuildFileSharingPayload(fileSharing));
        }

        private static byte[] BuildFileSharingPayload(OfficeXmlNode fileSharing) {
            ushort? passwordHash = ParseLegacyHashOrThrow(GetFileSharingReservationPassword(fileSharing), "write-reservation password");
            using var stream = new MemoryStream();
            WriteUInt16(stream, fileSharing.BooleanAttribute("readOnlyRecommended") == true ? (ushort)1 : (ushort)0);
            WriteUInt16(stream, passwordHash ?? 0);
            if (passwordHash.HasValue) {
                string userName = fileSharing.Attribute("userName") ?? string.Empty;
                if (userName.Length > 54) {
                    throw new NotSupportedException("Native XLS saving supports write-reservation user names up to 54 characters.");
                }

                byte[] userNamePayload = BuildUnicodeStringPayload(userName);
                stream.Write(userNamePayload, 0, userNamePayload.Length);
            } else {
                WriteUInt16(stream, 0);
            }

            return stream.ToArray();
        }

        private static byte[] BuildWriteAccessPayload(string userName) {
            if (userName.Length > 54) {
                throw new NotSupportedException("Native XLS saving supports write-reservation user names up to 54 characters.");
            }

            byte[] userNamePayload = BuildUnicodeStringPayload(userName);
            if (userNamePayload.Length > 112) {
                throw new NotSupportedException("Native XLS saving supports write-reservation user names up to 54 characters.");
            }

            byte[] payload = Enumerable.Repeat((byte)0x20, 112).ToArray();
            Buffer.BlockCopy(userNamePayload, 0, payload, 0, userNamePayload.Length);
            return payload;
        }

        private static string? GetFileSharingReservationPassword(OfficeXmlNode fileSharing) {
            foreach (OfficeXmlAttribute attribute in fileSharing.Attributes()) {
                if (string.Equals(attribute.LocalName, "reservationPassword", StringComparison.Ordinal)) {
                    return string.IsNullOrWhiteSpace(attribute.Value) ? null : attribute.Value;
                }
            }

            return null;
        }

        private static LegacyXlsWorksheetProtection ExtractWorksheetProtection(ExcelSheet sheet) {
            OfficeXmlNode protection = ExcelPartRef.Worksheet(sheet).Root.Child(ViewNamespace, "sheetProtection");
            if (protection.IsNone || Omits(sheet, LegacyXlsWritePreflight.Codes.SheetProtection)) {
                return LegacyXlsWorksheetProtection.None;
            }

            return new LegacyXlsWorksheetProtection(
                protection.BooleanAttribute("sheet") != false,
                ParseLegacyHashOrThrow(protection.Attribute("password"), "worksheet protection password"),
                protection.BooleanAttribute("objects"),
                protection.BooleanAttribute("scenarios"));
        }

        private static void WriteWorksheetProtectionRecords(Stream stream, LegacyXlsWorksheetProtection protection) {
            if (!protection.IsProtected) {
                return;
            }

            WriteRecord(stream, 0x0012, BuildUInt16Payload(1));
            if (protection.PasswordHash.HasValue) {
                WriteRecord(stream, 0x0013, BuildUInt16Payload(protection.PasswordHash.Value));
            }

            if (protection.ProtectObjects.HasValue) {
                WriteRecord(stream, 0x0063, BuildUInt16Payload(protection.ProtectObjects.Value ? (ushort)1 : (ushort)0));
            }

            if (protection.ProtectScenarios.HasValue) {
                WriteRecord(stream, 0x00dd, BuildUInt16Payload(protection.ProtectScenarios.Value ? (ushort)1 : (ushort)0));
            }
        }

        private static ushort? ParseLegacyHashOrThrow(string? value, string feature) {
            if (!string.IsNullOrWhiteSpace(value)
                && ushort.TryParse(value!.Trim(), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out ushort hash)) {
                return hash;
            }

            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }

            throw new NotSupportedException($"Native XLS saving does not support invalid {feature} hash '{value}'. Save as .xlsx or remove this protection before saving as .xls.");
        }

        private static byte[] BuildDoublePayload(double value) {
            byte[] bytes = BitConverter.GetBytes(value);
            if (!BitConverter.IsLittleEndian) {
                Array.Reverse(bytes);
            }

            return bytes;
        }

        private const ushort SetupWithoutPrinterSettings = 0x0004;

        private static byte[] BuildSetupPayload(LegacyXlsWorksheetPageSetup pageSetup) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, pageSetup.PaperSize ?? 0);
            WriteUInt16(stream, checked((ushort)(pageSetup.Scale ?? 100U)));
            WriteUInt16(stream, 1);
            WriteUInt16(stream, checked((ushort)(pageSetup.FitToWidth ?? 1U)));
            WriteUInt16(stream, checked((ushort)(pageSetup.FitToHeight ?? 1U)));

            ushort flags = 0;
            if (pageSetup.PageOrder == ExcelPageOrder.OverThenDown) {
                flags |= 0x0001;
            }

            if (!pageSetup.PaperSize.HasValue && !pageSetup.Scale.HasValue && !pageSetup.Orientation.HasValue) {
                // Paper size, scale and orientation were never set.
                flags |= SetupWithoutPrinterSettings;
            } else if (!pageSetup.Orientation.HasValue) {
                // No orientation chosen. Without the portrait flag, readers that skip the other one print landscape.
                flags |= 0x0042;
            } else if (pageSetup.Orientation == OfficePageOrientation.Portrait) {
                flags |= 0x0002;
            }

            WriteUInt16(stream, flags);
            WriteUInt16(stream, 300);
            WriteUInt16(stream, 300);
            WriteDouble(stream, pageSetup.HeaderMargin ?? 0.3d);
            WriteDouble(stream, pageSetup.FooterMargin ?? 0.3d);
            WriteUInt16(stream, 1);
            return stream.ToArray();
        }

        private static byte[] BuildPrinterSettingsPayload(byte[] printerSettingsBytes) {
            if (printerSettingsBytes.Length > ushort.MaxValue - 2) {
                throw new NotSupportedException("Native XLS saving supports BIFF printer settings payloads up to 65,533 bytes.");
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, 0);
            stream.Write(printerSettingsBytes, 0, printerSettingsBytes.Length);
            return stream.ToArray();
        }

        private static byte[] BuildUnicodeStringPayload(string text) {
            byte[] textBytes = EncodeUnicodeString(text, out byte flags);
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)text.Length));
            stream.WriteByte(flags);
            stream.Write(textBytes, 0, textBytes.Length);
            return stream.ToArray();
        }

        private static byte[] BuildHeaderFooterExtensionPayload(LegacyXlsWorksheetPageSetup pageSetup) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x089c);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0);
            stream.Write(new byte[16], 0, 16);

            ushort flags = 0;
            if (pageSetup.DifferentOddEvenHeaderFooter) {
                flags |= 0x0001;
            }

            if (pageSetup.DifferentFirstHeaderFooter) {
                flags |= 0x0002;
            }

            if (pageSetup.ScaleHeaderFooterWithDocument) {
                flags |= 0x0004;
            }

            if (pageSetup.AlignHeaderFooterWithMargins) {
                flags |= 0x0008;
            }

            string evenHeaderText = pageSetup.EvenHeaderText ?? string.Empty;
            string evenFooterText = pageSetup.EvenFooterText ?? string.Empty;
            string firstHeaderText = pageSetup.FirstHeaderText ?? string.Empty;
            string firstFooterText = pageSetup.FirstFooterText ?? string.Empty;

            WriteUInt16(stream, flags);
            WriteHeaderFooterExtensionLength(stream, evenHeaderText);
            WriteHeaderFooterExtensionLength(stream, evenFooterText);
            WriteHeaderFooterExtensionLength(stream, firstHeaderText);
            WriteHeaderFooterExtensionLength(stream, firstFooterText);
            WriteHeaderFooterExtensionStringBody(stream, evenHeaderText);
            WriteHeaderFooterExtensionStringBody(stream, evenFooterText);
            WriteHeaderFooterExtensionStringBody(stream, firstHeaderText);
            WriteHeaderFooterExtensionStringBody(stream, firstFooterText);
            return stream.ToArray();
        }

        private static void WriteHeaderFooterExtensionLength(Stream stream, string value) {
            if (value.Length > ushort.MaxValue) {
                throw new NotSupportedException("Native XLS saving supports header and footer variant text up to 65535 characters.");
            }

            WriteUInt16(stream, checked((ushort)value.Length));
        }

        private static void WriteHeaderFooterExtensionStringBody(Stream stream, string value) {
            if (value.Length == 0) {
                return;
            }

            byte[] textBytes = EncodeUnicodeString(value, out byte flags);
            stream.WriteByte(flags);
            stream.Write(textBytes, 0, textBytes.Length);
        }

        /// <summary>The code name record, or null when the name is too long for BIFF8 and the save leaves it out.</summary>
        private static byte[]? BuildCodeNamePayload(ExcelSheet? sheet, string codeName) {
            string trimmed = codeName.Trim();
            if (trimmed.Length == 0) {
                return Array.Empty<byte>();
            }

            if (trimmed.Length > 31) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.CodeName, sheet, $"Native XLS saving supports VBA object code names up to 31 characters; this workbook uses '{trimmed}'.");
                return null;
            }

            return BuildUnicodeStringPayload(trimmed);
        }

        private static byte[] BuildSheetTabIdsPayload(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets) {
            List<OfficeXmlNode> sheetElements = ExcelPartRef.Workbook(document).Root
                .Child(ViewNamespace, "sheets").Children(ViewNamespace, "sheet").ToList();
            using var stream = new MemoryStream();
            for (int i = 0; i < sheets.Count; i++) {
                uint sheetId = i < sheetElements.Count ? sheetElements[i].UInt32Attribute("sheetId") ?? 0U : 0U;
                ushort tabId = sheetId > 0U && sheetId <= ushort.MaxValue
                    ? checked((ushort)sheetId)
                    : checked((ushort)(i + 1));
                WriteUInt16(stream, tabId);
            }

            return stream.ToArray();
        }

        private static byte[] BuildHorizontalPageBreaksPayload(IReadOnlyList<int> rowPageBreaks) {
            if (rowPageBreaks.Count > 1026) {
                throw new NotSupportedException("Native XLS saving supports up to 1,026 manual row page breaks per worksheet.");
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)rowPageBreaks.Count));
            foreach (int row in rowPageBreaks) {
                if (row <= 0 || row > ushort.MaxValue) {
                    throw OfficeBinaryWriteRefusal.Unwritable("Native XLS saving supports row page breaks within the BIFF8 encodable worksheet row break limit of 65,535.");
                }

                WriteUInt16(stream, checked((ushort)row));
                WriteUInt16(stream, 0);
                WriteUInt16(stream, 255);
            }

            return stream.ToArray();
        }

        private static byte[] BuildVerticalPageBreaksPayload(IReadOnlyList<int> columnPageBreaks) {
            if (columnPageBreaks.Count > 255) {
                throw new NotSupportedException("Native XLS saving supports up to 255 manual column page breaks per worksheet.");
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)columnPageBreaks.Count));
            foreach (int column in columnPageBreaks) {
                if (column <= 0 || column >= 256) {
                    throw new NotSupportedException("Native XLS saving supports column page breaks before columns 2 through 255 in BIFF8 worksheets.");
                }

                WriteUInt16(stream, checked((ushort)column));
                WriteUInt16(stream, 0);
                WriteUInt16(stream, 65535);
            }

            return stream.ToArray();
        }

        /// <summary>
        /// The default column width the worksheet sets, with the padding of a cell. Without one, the whole characters of
        /// DefColWidth are enough: a program adds the padding itself.
        /// </summary>
        private static double? GetExactDefaultColumnWidth(ExcelSheet sheet) =>
            sheet.DefaultColumnWidth?.ToCharacters(sheet) is double width and > 0d and <= 255d ? width : null;

        private static double? NormalizeDefaultColumnWidth(double? width) {
            if (!width.HasValue) {
                return null;
            }

            double rounded = Math.Round(width.Value);
            return rounded > 0 && rounded <= 255 ? rounded : null;
        }

        private static byte[] BuildUInt16Payload(ushort value) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, value);
            return stream.ToArray();
        }

        private static byte[] EncodeShortUnicodeString(string text, out byte flags) {
            return EncodeUnicodeString(text, out flags);
        }

        private static byte[] EncodeUnicodeString(string text, out byte flags) {
            if (CanUseCompressedString(text)) {
                flags = 0;
                return Encoding.ASCII.GetBytes(text);
            }

            flags = 1;
            return Encoding.Unicode.GetBytes(text);
        }

        private static bool CanUseCompressedString(string text) {
            for (int i = 0; i < text.Length; i++) {
                if (text[i] > 0x7f) {
                    return false;
                }
            }

            return true;
        }

        private static void WriteRecord(Stream stream, ushort type, byte[] payload) =>
            WriteRecord(stream, type, payload, payload.Length);

        private static void WriteRecord(Stream stream, ushort type, byte[] payload, int length) {
            if (length > BiffMaxRecordDataLength) {
                throw OfficeBinaryWriteRefusal.Unwritable($"Native XLS saving does not yet support BIFF record 0x{type:X4} payload lengths outside BIFF8 limits. Save as .xlsx or remove this feature before saving as .xls.");
            }

            WriteUInt16(stream, type);
            WriteUInt16(stream, (ushort)length);
            stream.Write(payload, 0, length);
        }

        /// <summary>Writes a payload longer than one record as the record and as many Continue records as it takes.</summary>
        private static void WriteContinuedRecord(Stream stream, ushort type, byte[] payload) {
            int offset = 0;
            do {
                int length = Math.Min(payload.Length - offset, BiffMaxRecordDataLength);
                WriteUInt16(stream, offset == 0 ? type : (ushort)0x003c);
                WriteUInt16(stream, (ushort)length);
                stream.Write(payload, offset, length);
                offset += length;
            } while (offset < payload.Length);
        }

        private static void WriteBlankCellRecord(Stream stream, byte[] buffer, ushort row, ushort column, ushort styleIndex) {
            WriteFixedCellRecordHeader(buffer, 0x0201, payloadLength: 6, row, column, styleIndex);
            stream.Write(buffer, 0, 10);
        }

        private static void WriteNumberCellRecord(Stream stream, byte[] buffer, ushort row, ushort column, double value, ushort styleIndex) {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                // BIFF8 has no NaN or infinite number; Excel shows #NUM! (error 0x24) for such a result.
                WriteBoolErrorCellRecord(stream, buffer, row, column, 0x24, isError: true, styleIndex);
                return;
            }
            // A number with an exact RK form uses the shorter RK record, as Excel does.
            if (BiffRkNumberReader.TryEncodeRkNumber(value, out uint rk)) {
                WriteFixedCellRecordHeader(buffer, 0x027e, payloadLength: 10, row, column, styleIndex);
                WriteUInt32(buffer, 10, rk);
                stream.Write(buffer, 0, 14);
                return;
            }
            WriteFixedCellRecordHeader(buffer, 0x0203, payloadLength: 14, row, column, styleIndex);
            ulong bits = unchecked((ulong)BitConverter.DoubleToInt64Bits(value));
            WriteUInt32(buffer, 10, unchecked((uint)bits));
            WriteUInt32(buffer, 14, unchecked((uint)(bits >> 32)));
            stream.Write(buffer, 0, 18);
        }

        private static void WriteBoolErrorCellRecord(Stream stream, byte[] buffer, ushort row, ushort column, byte value, bool isError, ushort styleIndex) {
            WriteFixedCellRecordHeader(buffer, 0x0205, payloadLength: 8, row, column, styleIndex);
            buffer[10] = value;
            buffer[11] = isError ? (byte)1 : (byte)0;
            stream.Write(buffer, 0, 12);
        }

        private static void WriteLabelSstCellRecord(Stream stream, byte[] buffer, ushort row, ushort column, ushort styleIndex, uint sharedStringIndex) {
            WriteFixedCellRecordHeader(buffer, 0x00fd, payloadLength: 10, row, column, styleIndex);
            WriteUInt32(buffer, 10, sharedStringIndex);
            stream.Write(buffer, 0, 14);
        }

        private static void WriteFixedCellRecordHeader(byte[] buffer, ushort type, ushort payloadLength, ushort row, ushort column, ushort styleIndex) {
            WriteUInt16(buffer, 0, type);
            WriteUInt16(buffer, 2, payloadLength);
            WriteUInt16(buffer, 4, row);
            WriteUInt16(buffer, 6, column);
            WriteUInt16(buffer, 8, styleIndex);
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
            stream.WriteByte((byte)((value >> 16) & 0xff));
            stream.WriteByte((byte)((value >> 24) & 0xff));
        }

        private static void WriteDouble(Stream stream, double value) {
            byte[] bytes = BitConverter.GetBytes(value);
            if (!BitConverter.IsLittleEndian) {
                Array.Reverse(bytes);
            }

            stream.Write(bytes, 0, bytes.Length);
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value) {
#if NET8_0_OR_GREATER
            System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(offset, sizeof(ushort)), value);
#else
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
#endif
        }

        private static ushort ReadUInt16(byte[] buffer, int offset) {
            return (ushort)(buffer[offset] | (buffer[offset + 1] << 8));
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value) {
#if NET8_0_OR_GREATER
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(buffer.AsSpan(offset, sizeof(uint)), value);
#else
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
            buffer[offset + 2] = (byte)((value >> 16) & 0xff);
            buffer[offset + 3] = (byte)((value >> 24) & 0xff);
#endif
        }

        private static void WriteFormulaFollowUpRecords(Stream stream, LegacyXlsCell cell) {
            if (cell.ArrayFormulaPayload.Length > 0) {
                WriteRecord(stream, cell.FormulaTokens[0] == 0x02 ? (ushort)0x0236 : (ushort)0x0221, cell.ArrayFormulaPayload);
            }

            if (cell.SharedFormulaPayload.Length > 0) {
                WriteRecord(stream, 0x04bc, cell.SharedFormulaPayload);
            }
        }



        private sealed class LegacyXlsWorksheetLayout {
            internal LegacyXlsWorksheetLayout(
                double? defaultColumnWidth,
                double? defaultRowHeight,
                bool defaultRowsHidden,
                IReadOnlyList<LegacyXlsColumnLayout> columns,
                IReadOnlyList<LegacyXlsRowLayout> rows,
                IReadOnlyList<LegacyXlsMergedRange> mergedRanges,
                IReadOnlyList<LegacyXlsWorksheetView> views,
                LegacyXlsWorksheetPageSetup pageSetup,
                LegacyXlsWorksheetProtection protection) {
                DefaultColumnWidth = defaultColumnWidth;
                DefaultRowHeight = defaultRowHeight;
                DefaultRowsHidden = defaultRowsHidden;
                Columns = columns;
                Rows = rows;
                MergedRanges = mergedRanges;
                Views = views ?? throw new ArgumentNullException(nameof(views));
                PageSetup = pageSetup;
                Protection = protection;
            }

            internal double? DefaultColumnWidth { get; }

            internal double? DefaultRowHeight { get; }

            internal bool DefaultRowsHidden { get; }

            internal IReadOnlyList<LegacyXlsColumnLayout> Columns { get; }

            internal IReadOnlyList<LegacyXlsRowLayout> Rows { get; }

            internal IReadOnlyList<LegacyXlsMergedRange> MergedRanges { get; }

            internal IReadOnlyList<LegacyXlsWorksheetView> Views { get; }

            internal LegacyXlsWorksheetView View => Views.Count == 0
                ? throw new InvalidOperationException("A worksheet layout must contain at least one view.")
                : Views[0];

            internal LegacyXlsWorksheetPageSetup PageSetup { get; }

            internal LegacyXlsWorksheetProtection Protection { get; }
        }

        private readonly struct LegacyXlsColumnLayout {
            internal LegacyXlsColumnLayout(ushort firstColumn, ushort lastColumn, double? width, bool hidden, ushort styleIndex, byte outlineLevel, bool collapsed) {
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
                Width = width;
                Hidden = hidden;
                StyleIndex = styleIndex;
                OutlineLevel = outlineLevel;
                Collapsed = collapsed;
            }

            internal ushort FirstColumn { get; }

            internal ushort LastColumn { get; }

            internal double? Width { get; }

            internal bool Hidden { get; }

            internal ushort StyleIndex { get; }

            internal byte OutlineLevel { get; }

            internal bool Collapsed { get; }
        }

        private readonly struct LegacyXlsRowLayout {
            internal LegacyXlsRowLayout(ushort row, double? height, bool hidden, bool customHeight, bool customFormat, ushort styleIndex, byte outlineLevel, bool collapsed) {
                Row = row;
                Height = height;
                Hidden = hidden;
                CustomHeight = customHeight;
                CustomFormat = customFormat;
                StyleIndex = styleIndex;
                OutlineLevel = outlineLevel;
                Collapsed = collapsed;
            }

            internal ushort Row { get; }

            internal double? Height { get; }

            internal bool Hidden { get; }

            internal bool CustomHeight { get; }

            internal bool CustomFormat { get; }

            internal ushort StyleIndex { get; }

            internal byte OutlineLevel { get; }

            internal bool Collapsed { get; }
        }

        private sealed class LegacyXlsWorksheetRow {
            internal LegacyXlsWorksheetRow(
                ushort row,
                IReadOnlyList<LegacyXlsCell> cells,
                int firstCell,
                int cellCount,
                LegacyXlsRowLayout? layout) {
                Row = row;
                Cells = cells;
                FirstCell = firstCell;
                CellCount = cellCount;
                Layout = layout;
            }

            internal ushort Row { get; }

            /// <summary>The cells of the sheet. The row has <see cref="CellCount"/> of them from <see cref="FirstCell"/>.</summary>
            internal IReadOnlyList<LegacyXlsCell> Cells { get; }

            internal int FirstCell { get; }

            internal int CellCount { get; }

            internal LegacyXlsRowLayout? Layout { get; }
        }

        private readonly struct LegacyXlsDimensions {
            internal LegacyXlsDimensions(
                uint firstRow,
                uint rowAfterLast,
                ushort firstColumn,
                ushort columnAfterLast) {
                FirstRow = firstRow;
                RowAfterLast = rowAfterLast;
                FirstColumn = firstColumn;
                ColumnAfterLast = columnAfterLast;
            }

            internal uint FirstRow { get; }

            internal uint RowAfterLast { get; }

            internal ushort FirstColumn { get; }

            internal ushort ColumnAfterLast { get; }

            internal int RowBlockCount => RowAfterLast <= FirstRow
                ? 0
                : checked((int)((RowAfterLast - FirstRow + DirectRowsPerDbCellBlock - 1U) / DirectRowsPerDbCellBlock));
        }

        private readonly struct LegacyXlsMergedRange {
            internal LegacyXlsMergedRange(ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
            }

            internal ushort FirstRow { get; }

            internal ushort FirstColumn { get; }

            internal ushort LastRow { get; }

            internal ushort LastColumn { get; }
        }

        private readonly struct LegacyXlsWorksheetView {
            internal LegacyXlsWorksheetView(int frozenRowCount, int frozenColumnCount, bool showFormulas, bool showGridlines, bool showRowColumnHeadings, bool showZeroValues, bool rightToLeft, bool defaultGridColor, ushort gridLineColorIndex, bool showOutlineSymbols, bool tabSelected, bool pageBreakPreview, bool pageLayoutView, bool frozenWithoutSplit, LegacyXlsSplitPaneView? splitPane, uint? zoomScale, uint? zoomScaleNormal, LegacyXlsWindowTopLeftCell topLeftCell, IReadOnlyList<LegacyXlsSelection> selections) {
                FrozenRowCount = frozenRowCount;
                FrozenColumnCount = frozenColumnCount;
                ShowFormulas = showFormulas;
                ShowGridlines = showGridlines;
                ShowRowColumnHeadings = showRowColumnHeadings;
                ShowZeroValues = showZeroValues;
                RightToLeft = rightToLeft;
                DefaultGridColor = defaultGridColor;
                GridLineColorIndex = gridLineColorIndex;
                ShowOutlineSymbols = showOutlineSymbols;
                TabSelected = tabSelected;
                PageBreakPreview = pageBreakPreview;
                PageLayoutView = pageLayoutView;
                FrozenWithoutSplit = frozenWithoutSplit;
                SplitPane = splitPane;
                ZoomScale = zoomScale;
                ZoomScaleNormal = zoomScaleNormal;
                TopLeftCell = topLeftCell;
                Selections = selections ?? throw new ArgumentNullException(nameof(selections));
            }

            internal int FrozenRowCount { get; }

            internal int FrozenColumnCount { get; }

            internal bool ShowFormulas { get; }

            internal bool ShowGridlines { get; }

            internal bool ShowRowColumnHeadings { get; }

            internal bool ShowZeroValues { get; }

            internal bool RightToLeft { get; }

            internal bool DefaultGridColor { get; }

            internal ushort GridLineColorIndex { get; }

            internal bool ShowOutlineSymbols { get; }

            internal bool TabSelected { get; }

            internal bool PageBreakPreview { get; }

            internal bool PageLayoutView { get; }

            internal bool FrozenWithoutSplit { get; }

            internal LegacyXlsSplitPaneView? SplitPane { get; }

            internal uint? ZoomScale { get; }

            internal uint? ZoomScaleNormal { get; }

            internal LegacyXlsWindowTopLeftCell TopLeftCell { get; }

            internal IReadOnlyList<LegacyXlsSelection> Selections { get; }
        }

        private readonly struct LegacyXlsSplitPaneView {
            internal LegacyXlsSplitPaneView(ushort horizontalSplit, ushort verticalSplit, ushort topRow, ushort leftColumn, byte activePane) {
                HorizontalSplit = horizontalSplit;
                VerticalSplit = verticalSplit;
                TopRow = topRow;
                LeftColumn = leftColumn;
                ActivePane = activePane;
            }

            internal ushort HorizontalSplit { get; }

            internal ushort VerticalSplit { get; }

            internal ushort TopRow { get; }

            internal ushort LeftColumn { get; }

            internal byte ActivePane { get; }
        }

        private readonly struct LegacyXlsWindowTopLeftCell {
            internal LegacyXlsWindowTopLeftCell(ushort row, ushort column) {
                Row = row;
                Column = column;
            }

            internal ushort Row { get; }

            internal ushort Column { get; }
        }

        private sealed class LegacyXlsWorksheetPageSetup {
            internal LegacyXlsWorksheetPageSetup(
                ushort? paperSize,
                OfficePageOrientation? orientation,
                double? leftMargin,
                double? rightMargin,
                double? topMargin,
                double? bottomMargin,
                double? headerMargin,
                double? footerMargin,
                uint? fitToWidth,
                uint? fitToHeight,
                uint? scale,
                ExcelPageOrder? pageOrder,
                bool? fitToPage,
                bool? printGridLines,
                bool? printHeadings,
                bool? horizontalCentered,
                bool? verticalCentered,
                bool? gridLinesSet,
                bool? applyOutlineStyles,
                bool? summaryRowsBelow,
                bool? summaryColumnsRight,
                string? headerText,
                string? footerText,
                string? firstHeaderText,
                string? firstFooterText,
                string? evenHeaderText,
                string? evenFooterText,
                bool differentFirstHeaderFooter,
                bool differentOddEvenHeaderFooter,
                bool scaleHeaderFooterWithDocument,
                bool alignHeaderFooterWithMargins,
                IReadOnlyList<int> rowPageBreaks,
                IReadOnlyList<int> columnPageBreaks,
                byte[]? printerSettingsPayload) {
                PaperSize = paperSize;
                Orientation = orientation;
                LeftMargin = leftMargin;
                RightMargin = rightMargin;
                TopMargin = topMargin;
                BottomMargin = bottomMargin;
                HeaderMargin = headerMargin;
                FooterMargin = footerMargin;
                FitToWidth = fitToWidth;
                FitToHeight = fitToHeight;
                Scale = scale;
                PageOrder = pageOrder;
                FitToPage = fitToPage;
                PrintGridLines = printGridLines;
                PrintHeadings = printHeadings;
                HorizontalCentered = horizontalCentered;
                VerticalCentered = verticalCentered;
                GridLinesSet = gridLinesSet;
                ApplyOutlineStyles = applyOutlineStyles;
                SummaryRowsBelow = summaryRowsBelow;
                SummaryColumnsRight = summaryColumnsRight;
                HeaderText = headerText;
                FooterText = footerText;
                FirstHeaderText = firstHeaderText;
                FirstFooterText = firstFooterText;
                EvenHeaderText = evenHeaderText;
                EvenFooterText = evenFooterText;
                DifferentFirstHeaderFooter = differentFirstHeaderFooter;
                DifferentOddEvenHeaderFooter = differentOddEvenHeaderFooter;
                ScaleHeaderFooterWithDocument = scaleHeaderFooterWithDocument;
                AlignHeaderFooterWithMargins = alignHeaderFooterWithMargins;
                RowPageBreaks = rowPageBreaks;
                ColumnPageBreaks = columnPageBreaks;
                PrinterSettingsPayload = printerSettingsPayload;
            }

            internal ushort? PaperSize { get; }

            internal OfficePageOrientation? Orientation { get; }

            internal double? LeftMargin { get; }

            internal double? RightMargin { get; }

            internal double? TopMargin { get; }

            internal double? BottomMargin { get; }

            internal double? HeaderMargin { get; }

            internal double? FooterMargin { get; }

            internal uint? FitToWidth { get; }

            internal uint? FitToHeight { get; }

            internal uint? Scale { get; }

            internal ExcelPageOrder? PageOrder { get; }

            internal bool? FitToPage { get; }

            internal bool? PrintGridLines { get; }

            internal bool? PrintHeadings { get; }

            internal bool? HorizontalCentered { get; }

            internal bool? VerticalCentered { get; }

            internal bool? GridLinesSet { get; }

            internal bool? ApplyOutlineStyles { get; }

            internal bool? SummaryRowsBelow { get; }

            internal bool? SummaryColumnsRight { get; }

            internal string? HeaderText { get; }

            internal string? FooterText { get; }

            internal string? FirstHeaderText { get; }

            internal string? FirstFooterText { get; }

            internal string? EvenHeaderText { get; }

            internal string? EvenFooterText { get; }

            internal bool DifferentFirstHeaderFooter { get; }

            internal bool DifferentOddEvenHeaderFooter { get; }

            internal bool ScaleHeaderFooterWithDocument { get; }

            internal bool AlignHeaderFooterWithMargins { get; }

            internal IReadOnlyList<int> RowPageBreaks { get; }

            internal IReadOnlyList<int> ColumnPageBreaks { get; }

            internal byte[]? PrinterSettingsPayload { get; }

            internal bool HasHeaderFooterExtensionRecord =>
                DifferentFirstHeaderFooter
                || DifferentOddEvenHeaderFooter
                || !ScaleHeaderFooterWithDocument
                || !AlignHeaderFooterWithMargins
                || !string.IsNullOrEmpty(FirstHeaderText)
                || !string.IsNullOrEmpty(FirstFooterText)
                || !string.IsNullOrEmpty(EvenHeaderText)
                || !string.IsNullOrEmpty(EvenFooterText);

            internal bool HasSetupRecord =>
                PaperSize.HasValue
                || Orientation.HasValue
                || HeaderMargin.HasValue
                || FooterMargin.HasValue
                || FitToWidth.HasValue
                || FitToHeight.HasValue
                || Scale.HasValue
                || PageOrder.HasValue;
        }

        private readonly struct LegacyXlsWorksheetProtection {
            internal LegacyXlsWorksheetProtection(bool isProtected, ushort? passwordHash, bool? protectObjects, bool? protectScenarios) {
                IsProtected = isProtected;
                PasswordHash = passwordHash;
                ProtectObjects = protectObjects;
                ProtectScenarios = protectScenarios;
            }

            internal static LegacyXlsWorksheetProtection None { get; } = new LegacyXlsWorksheetProtection(false, null, null, null);

            internal bool IsProtected { get; }

            internal ushort? PasswordHash { get; }

            internal bool? ProtectObjects { get; }

            internal bool? ProtectScenarios { get; }
        }
    }
}
