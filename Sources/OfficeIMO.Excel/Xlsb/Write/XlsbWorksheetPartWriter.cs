using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Rewrites a worksheet cell table while preserving all records outside it and unknown in-table metadata.</summary>
    internal static partial class XlsbWorksheetPartWriter {
        private const int BrtRowHdr = 0;
        private const int BrtCellBlank = 1;
        private const int BrtCellRk = 2;
        private const int BrtCellError = 3;
        private const byte NonFiniteNumberErrorCode = 0x24; // #NUM!
        private const int BrtCellBool = 4;
        private const int BrtCellReal = 5;
        private const int BrtCellSt = 6;
        private const int BrtCellIsst = 7;
        private const int BrtFmlaString = 8;
        private const int BrtFmlaNum = 9;
        private const int BrtFmlaBool = 10;
        private const int BrtFmlaError = 11;
        private const int BrtCellRString = 62;
        private const int BrtBeginSheetData = 145;
        private const int BrtEndSheetData = 146;
        private const int BrtWsDim = 148;
        private const int BrtEndSheet = 130;
        private const int BrtMargins = 476;
        private const int BrtPrintOptions = 477;
        private const int BrtPageSetup = 478;
        private const int BrtBeginHeaderFooter = 479;
        private const int BrtEndHeaderFooter = 480;
        private const int BrtHLink = 494;
        private const int BrtBeginRowBreaks = 392;
        private const int BrtBeginColumnBreaks = 394;
        private const int BrtDrawing = 550;
        private const int BrtLegacyDrawing = 551;
        private const int BrtLegacyDrawingHeaderFooter = 552;
        private const int BrtBeginWebPublishItems = 554;
        private const int BrtBackgroundImage = 562;
        private const int BrtBeginDataValidations = 573;
        private const int BrtBeginSmartTags = 594;
        private const int BrtBeginCellWatches = 605;
        private const int BrtBigName = 625;
        private const int BrtBeginOleObjects = 638;
        private const int BrtBeginActiveXControls = 643;
        private const int BrtBeginCellIgnoreErrors = 648;
        private const int BrtBeginTableParts = 660;

        private static readonly byte[] DefaultRowProperties = {
            0x00, 0x00, 0x00, 0x00,
            0x2C, 0x01,
            0x00, 0x00, 0x00
        };

        internal static byte[] Create(
            ExcelSheet sheet,
            IReadOnlyList<XlsbWriteCell> cells,
            int cellFormatCount,
            IReadOnlyList<XlsbGeneratedRecord> hyperlinkRecords,
            XlsbSharedStringTable? sharedStrings = null, long maximumBytes = int.MaxValue, string? codeName = null,
            XlsbWorksheetFeatureRecords? features = null) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(cells);
            ArgumentNullException.ThrowIfNull(hyperlinkRecords);
            features ??= XlsbWorksheetFeatureRecords.Empty;

            XlsbWorksheetGeometryPlan geometry = null!;
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Layout, sheet,
                () => geometry = XlsbWorksheetGeometryPlan.Create(sheet, cells, cellFormatCount))) {
                geometry = XlsbWorksheetGeometryPlan.CellsOnly(sheet, cells);
            }

            IReadOnlyDictionary<int, IReadOnlyList<XlsbWriteCell>> cellsByRow = cells
                .GroupBy(cell => cell.Row - 1)
                .ToDictionary(group => group.Key, group => (IReadOnlyList<XlsbWriteCell>)group.OrderBy(cell => cell.Column).ToArray());
            int[] rowIndexes = cellsByRow.Keys.Concat(geometry.RowProperties.Keys).Distinct().OrderBy(row => row).ToArray();

            using var output = new ExcelMemoryLimitStream(maximumBytes);
            XlsbRecordWriter.Write(output, 129); // BrtBeginSheet
            OfficeXmlNode worksheetRoot = XlsbWorksheetMarkup.Root(sheet);
            WriteFeature(output, XlsbWriteLoss.Codes.SheetProperties, sheet, buffer => XlsbWorksheetPropertiesWriter.Write(buffer,
                XlsbWorksheetMarkup.Child(worksheetRoot, XlsbWorksheetPropertiesProjector.ElementName), sheet.Name, codeName));
            XlsbRecordWriter.Write(output, BrtWsDim, geometry.DimensionPayload);
            foreach (XlsbGeneratedRecord record in geometry.PrefixRecords) {
                XlsbRecordWriter.Write(output, record.Type, record.Payload);
            }
            XlsbRecordWriter.Write(output, BrtBeginSheetData);
            foreach (int rowIndex in rowIndexes) {
                cellsByRow.TryGetValue(rowIndex, out IReadOnlyList<XlsbWriteCell>? rowCells);
                geometry.RowProperties.TryGetValue(rowIndex, out byte[]? rowProperties);
                XlsbRecordWriter.Write(output, BrtRowHdr, CreateRowHeaderPayload(
                    rowIndex,
                    sourcePayload: null,
                    rowCells ?? Array.Empty<XlsbWriteCell>(),
                    rowProperties));
                if (rowCells == null) continue;
                foreach (XlsbWriteCell cell in rowCells) {
                    WriteCell(output, cell, sharedStrings);
                }
            }
            XlsbRecordWriter.Write(output, BrtEndSheetData);
            WriteFeature(output, XlsbWriteLoss.Codes.SheetProtection, sheet,
                buffer => XlsbWorksheetProtectionWriter.Write(buffer, XlsbWorksheetMarkup.Child(worksheetRoot, XlsbWorksheetProtectionProjector.ElementName)));
            WriteFeature(output, XlsbWriteLoss.Codes.AllowedEditRange, sheet,
                buffer => WriteRecords(buffer, XlsbProtectedRangeCodec.CreateRecords(worksheetRoot, sheet.Name)));
            WriteAnalysis(XlsbWorksheetAnalysisCodec.Scenarios);
            WriteFeature(output, XlsbWriteLoss.Codes.AutoFilter, sheet,
                buffer => XlsbWorksheetAutoFilterWriter.Write(buffer, XlsbWorksheetMarkup.Child(worksheetRoot, "autoFilter"), sheet));
            WriteFeature(output, XlsbWriteLoss.Codes.SortState, sheet,
                buffer => XlsbSortStateCodec.Write(buffer, XlsbSortStateCodec.Find(worksheetRoot), sheet));
            WriteAnalysis(XlsbWorksheetAnalysisCodec.Consolidation);
            WriteRecords(output, geometry.SuffixRecords);
            WriteFeature(output, XlsbWriteLoss.Codes.Layout, sheet,
                buffer => WriteRecords(buffer, XlsbPhoneticSettingsCodec.CreateRecords(worksheetRoot, sheet.Name)));
            WriteRecords(output, features.ConditionalFormatting);
            long endOfConditionalFormatting = features.ConditionalFormatting.Count == 0 ? -1L : output.Position;
            WriteRecords(output, features.DataValidations);
            WriteRecords(output, hyperlinkRecords);
            WriteFeature(output, XlsbWriteLoss.Codes.PrintSettings, sheet,
                buffer => XlsbWorksheetPrintSettingsWriter.Write(buffer, worksheetRoot, sheet.Name, features.PrinterSettingsRelationshipId));
            WriteRecords(output, features.PageBreaks);
            WriteAnalysis(XlsbWorksheetAnalysisCodec.CellWatches);
            WriteRecords(output, features.IgnoredErrors);
            WriteRecords(output, features.Drawings);
            WriteRecords(output, features.TableParts);
            if (features.FutureRecords.Count > 0 && output.Position == endOfConditionalFormatting) WriteDefaultPrintOptions(output);
            WriteRecords(output, features.FutureRecords);
            XlsbRecordWriter.Write(output, 130); // BrtEndSheet
            return output.ToArray();

            void WriteAnalysis(string element) => WriteFeature(output, Array.Find(XlsbWorksheetAnalysisCodec.Collections, item => item.Element == element).LossCode, sheet,
                buffer => WriteRecords(buffer, XlsbWorksheetAnalysisCodec.CreateRecords(worksheetRoot, element)));
        }

        /// <summary>
        /// Writes one worksheet feature directly when nothing collects loss; otherwise encodes it first, so a feature the
        /// save leaves out adds no partial records.
        /// </summary>
        private static void WriteFeature(Stream output, string code, ExcelSheet sheet, Action<Stream> write) {
            if (!XlsbWriteLoss.Collecting) {
                write(output);
                return;
            }
            using var buffer = new MemoryStream();
            if (XlsbWriteLoss.TryWrite(code, sheet, () => write(buffer))) buffer.WriteTo(output);
        }

        /// <summary>
        /// Writes one of a worksheet's records, given the type of the one before it. Excel can't open a worksheet in which future records
        /// follow an ordinary conditional formatting directly, so print options without any setting go between them, as Excel writes there itself.
        /// </summary>
        internal static void WriteNext(Stream output, ref int previousType, int type, byte[] payload) {
            if (NeedsSeparator(previousType, type)) WriteDefaultPrintOptions(output);
            XlsbRecordWriter.Write(output, type, payload);
            previousType = type;
        }

        internal static bool NeedsSeparator(int previousType, int type) =>
            type == XlsbFutureRecord.BrtFRTBegin && previousType == XlsbWorksheetConditionalFormattingWriter.BrtEndConditionalFormatting;

        private static void WriteDefaultPrintOptions(Stream output) => XlsbRecordWriter.Write(output, BrtPrintOptions, new byte[] { 0x10, 0x00 });

        private static void WriteRecords(Stream output, IReadOnlyList<XlsbGeneratedRecord> records) {
            foreach (XlsbGeneratedRecord record in records) {
                XlsbRecordWriter.Write(output, record.Type, record.Payload);
            }
        }

        internal static byte[] Rewrite(byte[] originalPart, IReadOnlyList<XlsbWriteCell> cells) =>
            Rewrite(
                originalPart,
                cells,
                Array.Empty<XlsbGeneratedRecord>(),
                rewriteHyperlinks: false);

        internal static byte[] Rewrite(
            byte[] originalPart,
            IReadOnlyList<XlsbWriteCell> cells,
            IReadOnlyList<XlsbGeneratedRecord> hyperlinkRecords,
            bool rewriteHyperlinks, long maximumBytes = int.MaxValue, XlsbWorksheetLayoutRewrite? layoutEdits = null) {
            ArgumentNullException.ThrowIfNull(originalPart);
            ArgumentNullException.ThrowIfNull(cells);
            ArgumentNullException.ThrowIfNull(hyperlinkRecords);

            IReadOnlyList<XlsbRecord> records;
            using (var input = new MemoryStream(originalPart, writable: false)) {
                records = XlsbRecordReader.ReadAll(input);
            }

            int beginIndex = FindSingleRecord(records, BrtBeginSheetData, "BrtBeginSheetData");
            int endIndex = FindSingleRecord(records, BrtEndSheetData, "BrtEndSheetData");
            if (endIndex <= beginIndex) {
                throw new InvalidDataException("The XLSB worksheet has an invalid sheet-data boundary order.");
            }

            cells = PrepareRetainedFormulaGroups(records, cells);
            var groupData = new HashSet<byte[]>(XlsbFormulaGroup.ReadGroups(records).Select(group => group.Data));
            records = records.Where(record => !groupData.Contains(record.Data)).ToArray();
            beginIndex = FindSingleRecord(records, BrtBeginSheetData, "BrtBeginSheetData");
            endIndex = FindSingleRecord(records, BrtEndSheetData, "BrtEndSheetData");
            XlsbSheetDataLayout layout = ParseSheetDataLayout(records, beginIndex + 1, endIndex);
            IReadOnlyDictionary<int, IReadOnlyList<XlsbWriteCell>> cellsByRow = cells
                .GroupBy(cell => cell.Row - 1)
                .ToDictionary(group => group.Key, group => (IReadOnlyList<XlsbWriteCell>)group.OrderBy(cell => cell.Column).ToArray());
            foreach (int row in layoutEdits?.RemovedRows ?? Enumerable.Empty<int>()) {
                if (!cellsByRow.ContainsKey(row)) layout.Rows.Remove(row);
            }
            IReadOnlyDictionary<int, byte[]> rowProperties = layoutEdits?.RowProperties ?? new Dictionary<int, byte[]>();
            int[] rowIndexes = layout.Rows.Keys.Concat(cellsByRow.Keys).Concat(rowProperties.Keys).Distinct().OrderBy(row => row).ToArray();
            byte[]? dimensionPayload = CreateDimensionPayload(records, cells, shrink: layoutEdits is { RemovedRows.Count: > 0 });
            int hyperlinkInsertionIndex = rewriteHyperlinks
                ? FindHyperlinkInsertionIndex(records, endIndex)
                : -1;

            byte[]? newRowProperties = CreateDefaultRowProperties(records, beginIndex);
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            for (int index = 0; index <= beginIndex; index++) {
                if (records[index].Type == BrtWsDim && dimensionPayload != null) {
                    XlsbRecordWriter.Write(output, BrtWsDim, dimensionPayload);
                } else {
                    WriteRecord(output, records[index]);
                }
            }

            foreach (XlsbRecord metadata in layout.PrefixRecords) {
                WriteRecord(output, metadata);
            }

            foreach (int rowIndex in rowIndexes) {
                layout.Rows.TryGetValue(rowIndex, out XlsbSourceRowBlock? sourceRow);
                cellsByRow.TryGetValue(rowIndex, out IReadOnlyList<XlsbWriteCell>? rowCells);
                if (!rowProperties.TryGetValue(rowIndex, out byte[]? properties)) properties = sourceRow == null ? newRowProperties : null;
                byte[] rowPayload = CreateRowHeaderPayload(rowIndex, sourceRow?.RowHeader.Data, rowCells ?? Array.Empty<XlsbWriteCell>(), properties);
                XlsbRecordWriter.Write(output, BrtRowHdr, rowPayload);

                if (sourceRow != null) {
                    WriteSourceRowContents(output, sourceRow, rowCells ?? Array.Empty<XlsbWriteCell>());
                } else if (rowCells != null) {
                    foreach (XlsbWriteCell cell in rowCells) WriteCell(output, cell);
                }
            }

            int previousType = BrtBeginSheetData;
            for (int index = endIndex; index < records.Count; index++) {
                if (rewriteHyperlinks && index == hyperlinkInsertionIndex) {
                    foreach (XlsbGeneratedRecord hyperlink in hyperlinkRecords) {
                        WriteNext(output, ref previousType, hyperlink.Type, hyperlink.Payload);
                    }
                }
                if (rewriteHyperlinks && records[index].Type == BrtHLink) continue;
                WriteNext(output, ref previousType, records[index].Type, records[index].Data);
            }

            return output.ToArray();
        }

        /// <summary>The properties of an added row: the worksheet's default height, or null when that is the format's own.</summary>
        private static byte[]? CreateDefaultRowProperties(IReadOnlyList<XlsbRecord> records, int beginSheetDataIndex) {
            const int BrtWsFmtInfo = 485;
            for (int index = 0; index < beginSheetDataIndex; index++) {
                if (records[index].Type != BrtWsFmtInfo || records[index].Data.Length != 12) continue;
                var properties = (byte[])DefaultRowProperties.Clone();
                properties[4] = records[index].Data[6];
                properties[5] = records[index].Data[7];
                return properties.SequenceEqual(DefaultRowProperties) ? null : properties;
            }
            return null;
        }

        private static int FindHyperlinkInsertionIndex(IReadOnlyList<XlsbRecord> records, int endSheetDataIndex) {
            int endSheetIndex = FindSingleRecord(records, BrtEndSheet, "BrtEndSheet");
            int firstHyperlinkIndex = -1;
            for (int index = 0; index < records.Count; index++) {
                if (records[index].Type != BrtHLink) continue;
                if (index <= endSheetDataIndex || index >= endSheetIndex) {
                    throw new InvalidDataException("The XLSB worksheet contains a BrtHLink record outside the supported worksheet-metadata region.");
                }
                if (firstHyperlinkIndex < 0) firstHyperlinkIndex = index;
            }
            if (firstHyperlinkIndex >= 0) return firstHyperlinkIndex;

            for (int index = endSheetDataIndex + 1; index < endSheetIndex; index++) {
                int type = records[index].Type;
                if (IsHyperlinkSuccessorRecord(type)) {
                    return index;
                }
            }
            return endSheetIndex;
        }

        private static bool IsHyperlinkSuccessorRecord(int type) =>
            type == BrtPrintOptions
            || type == BrtMargins
            || type == BrtPageSetup
            || type == BrtBeginHeaderFooter
            || type == BrtEndHeaderFooter
            || type == BrtBeginRowBreaks
            || type == BrtBeginColumnBreaks
            || type == BrtBigName
            || type == BrtBeginCellWatches
            || type == BrtBeginCellIgnoreErrors
            || type == BrtBeginSmartTags
            || type == BrtDrawing
            || type == BrtLegacyDrawing
            || type == BrtLegacyDrawingHeaderFooter
            || type == BrtBackgroundImage
            || type == BrtBeginOleObjects
            || type == BrtBeginActiveXControls
            || type == BrtBeginWebPublishItems
            || type == BrtBeginTableParts
            || type == BrtBeginDataValidations
            || type == BrtEndSheet;

        private static byte[] CreateRowHeaderPayload(
            int zeroBasedRow,
            byte[]? sourcePayload,
            IReadOnlyList<XlsbWriteCell> cells,
            byte[]? newProperties) {
            if (sourcePayload != null && sourcePayload.Length < 17) {
                throw new InvalidDataException($"The XLSB row header for row {zeroBasedRow + 1} is truncated.");
            }

            if (sourcePayload == null
                && newProperties == null
                && cells.Count > 0
                && (cells[0].Column - 1) / 1024 == (cells[cells.Count - 1].Column - 1) / 1024) {
                var compactPayload = new byte[25];
                WriteUInt32(compactPayload, 0, checked((uint)zeroBasedRow));
                Buffer.BlockCopy(DefaultRowProperties, 0, compactPayload, 4, DefaultRowProperties.Length);
                WriteUInt32(compactPayload, 13, 1);
                WriteUInt32(compactPayload, 17, checked((uint)(cells[0].Column - 1)));
                WriteUInt32(compactPayload, 21, checked((uint)(cells[cells.Count - 1].Column - 1)));
                return compactPayload;
            }

            var spans = ReadSourceSpans(sourcePayload, zeroBasedRow);
            foreach (IGrouping<int, XlsbWriteCell> group in cells.GroupBy(cell => (cell.Column - 1) / 1024)) {
                uint first = checked((uint)(group.Min(cell => cell.Column) - 1));
                uint last = checked((uint)(group.Max(cell => cell.Column) - 1));
                if (spans.TryGetValue(group.Key, out (uint First, uint Last) sourceSpan)) {
                    first = Math.Min(first, sourceSpan.First);
                    last = Math.Max(last, sourceSpan.Last);
                }
                spans[group.Key] = (first, last);
            }
            // Excel gives a row without cells a span too.
            if (spans.Count == 0) spans.Add(0, (0U, 0U));
            if (spans.Count > 16) {
                throw new InvalidDataException($"The XLSB row {zeroBasedRow + 1} requires {spans.Count} column spans, exceeding the BIFF12 limit of 16.");
            }

            using var payload = new MemoryStream(17 + spans.Count * 8);
            WriteUInt32(payload, checked((uint)zeroBasedRow));
            if (newProperties != null) {
                if (newProperties.Length != 9) throw new InvalidDataException("A generated XLSB row-property payload must contain 9 bytes.");
                payload.Write(newProperties, 0, newProperties.Length);
            } else if (sourcePayload != null) {
                payload.Write(sourcePayload, 4, 9);
            } else {
                payload.Write(DefaultRowProperties, 0, DefaultRowProperties.Length);
            }
            WriteUInt32(payload, checked((uint)spans.Count));
            foreach (KeyValuePair<int, (uint First, uint Last)> span in spans.OrderBy(pair => pair.Key)) {
                WriteUInt32(payload, span.Value.First);
                WriteUInt32(payload, span.Value.Last);
            }
            return payload.ToArray();
        }

        private static Dictionary<int, (uint First, uint Last)> ReadSourceSpans(byte[]? sourcePayload, int zeroBasedRow) {
            var spans = new Dictionary<int, (uint First, uint Last)>();
            if (sourcePayload == null) return spans;

            var cursor = new XlsbBinaryCursor(sourcePayload);
            cursor.Skip(13);
            uint count = cursor.ReadUInt32();
            if (count > 16 || cursor.Remaining != checked((int)count * 8)) {
                throw new InvalidDataException($"The XLSB row header for row {zeroBasedRow + 1} has an invalid column-span payload.");
            }
            for (uint index = 0; index < count; index++) {
                uint first = cursor.ReadUInt32();
                uint last = cursor.ReadUInt32();
                int segment = checked((int)(first / 1024U));
                if (first > last || last >= 16_384U || first / 1024U != last / 1024U || spans.ContainsKey(segment)) {
                    throw new InvalidDataException($"The XLSB row header for row {zeroBasedRow + 1} contains an invalid column span.");
                }
                spans.Add(segment, (first, last));
            }
            return spans;
        }

        /// <summary>The used range: the loaded one grown to hold every cell or, when rows went, the range of the cells.</summary>
        private static byte[]? CreateDimensionPayload(
            IReadOnlyList<XlsbRecord> records,
            IReadOnlyList<XlsbWriteCell> cells, bool shrink) {
            XlsbRecord? dimension = null;
            foreach (XlsbRecord record in records) {
                if (record.Type != BrtWsDim) continue;
                if (dimension != null) {
                    throw new InvalidDataException("The XLSB worksheet contains more than one BrtWsDim record.");
                }
                dimension = record;
            }

            if (dimension == null) return null;
            if (dimension.Data.Length != 16) {
                throw new InvalidDataException($"The XLSB BrtWsDim record has invalid payload length {dimension.Data.Length}.");
            }
            if (cells.Count == 0) return (byte[])dimension.Data.Clone();

            var cursor = new XlsbBinaryCursor(dimension.Data);
            uint firstRow = cursor.ReadUInt32();
            uint lastRow = cursor.ReadUInt32();
            uint firstColumn = cursor.ReadUInt32();
            uint lastColumn = cursor.ReadUInt32();
            uint cellFirstRow = checked((uint)(cells.Min(cell => cell.Row) - 1));
            uint cellLastRow = checked((uint)(cells.Max(cell => cell.Row) - 1));
            uint cellFirstColumn = checked((uint)(cells.Min(cell => cell.Column) - 1));
            uint cellLastColumn = checked((uint)(cells.Max(cell => cell.Column) - 1));
            bool hasSourceCells = !shrink && records.Any(record => IsCellRecord(record.Type));

            using var payload = new MemoryStream(16);
            WriteUInt32(payload, hasSourceCells ? Math.Min(firstRow, cellFirstRow) : cellFirstRow);
            WriteUInt32(payload, hasSourceCells ? Math.Max(lastRow, cellLastRow) : cellLastRow);
            WriteUInt32(payload, hasSourceCells ? Math.Min(firstColumn, cellFirstColumn) : cellFirstColumn);
            WriteUInt32(payload, hasSourceCells ? Math.Max(lastColumn, cellLastColumn) : cellLastColumn);
            return payload.ToArray();
        }

        private static XlsbSheetDataLayout ParseSheetDataLayout(IReadOnlyList<XlsbRecord> records, int start, int end) {
            var prefix = new List<XlsbRecord>();
            var rows = new Dictionary<int, XlsbSourceRowBlock>();
            XlsbSourceRowBlock? current = null;
            for (int index = start; index < end; index++) {
                XlsbRecord record = records[index];
                if (record.Type == BrtRowHdr) {
                    var cursor = new XlsbBinaryCursor(record.Data);
                    int rowIndex = cursor.ReadInt32();
                    if (rowIndex < 0 || rowIndex >= 1_048_576 || rows.ContainsKey(rowIndex)) {
                        throw new InvalidDataException($"The XLSB worksheet contains invalid or duplicate row index {rowIndex}.");
                    }

                    current = new XlsbSourceRowBlock(record);
                    rows.Add(rowIndex, current);
                } else if (current == null) {
                    if (IsCellRecord(record.Type)) {
                        throw new InvalidDataException("The XLSB worksheet contains a cell record before its row header.");
                    }

                    prefix.Add(record);
                } else {
                    if (IsCellRecord(record.Type)) {
                        current.AddCell(record, ReadCellColumn(record));
                    } else {
                        current.AddPreserved(record);
                    }
                }
            }

            return new XlsbSheetDataLayout(prefix, rows);
        }

        private static void WriteSourceRowContents(
            Stream output,
            XlsbSourceRowBlock sourceRow,
            IReadOnlyList<XlsbWriteCell> rowCells) {
            int nextCell = 0;
            var metadata = new List<XlsbRecord>();
            for (int itemIndex = 0; itemIndex < sourceRow.Items.Count; itemIndex++) {
                XlsbSourceRowItem item = sourceRow.Items[itemIndex];
                if (sourceRow.LastCellItemIndex >= 0
                    && itemIndex > sourceRow.LastCellItemIndex
                    && nextCell < rowCells.Count) {
                    while (nextCell < rowCells.Count) WriteCell(output, rowCells[nextCell++]);
                }

                if (!item.Column.HasValue) {
                    if (item.IsCellMetadata) metadata.Add(item.Record);
                    else WriteRecord(output, item.Record);
                    continue;
                }

                int sourceColumn = item.Column.Value;
                while (nextCell < rowCells.Count && rowCells[nextCell].Column < sourceColumn) {
                    WriteCell(output, rowCells[nextCell++]);
                }
                if (nextCell < rowCells.Count && rowCells[nextCell].Column == sourceColumn) {
                    XlsbWriteCell cell = rowCells[nextCell++];
                    // Metadata describes the source cell, so it goes when that cell was removed or replaced.
                    // WriteCell writes the dynamic array marker of a cell it encodes again itself.
                    bool marked = cell.SourceRecordData == null && cell.CellMetadataIndex != 0U;
                    if (cell.KeepsSourceMetadata) {
                        foreach (XlsbRecord record in metadata)
                            if (record.Type == XlsbCellMetadata.BrtCellMeta ? !marked : !cell.ReplacesValueMetadata) WriteRecord(output, record);
                    }
                    WriteCell(output, cell);
                }
                metadata.Clear();
            }

            while (nextCell < rowCells.Count) WriteCell(output, rowCells[nextCell++]);
        }

        private static int ReadCellColumn(XlsbRecord record) {
            if (record.Data.Length < 4) {
                throw new InvalidDataException($"The XLSB cell record {record.Type} is truncated.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            uint zeroBasedColumn = cursor.ReadUInt32();
            if (zeroBasedColumn >= 16_384U) {
                throw new InvalidDataException($"The XLSB cell record {record.Type} has invalid column index {zeroBasedColumn}.");
            }
            return checked((int)zeroBasedColumn + 1);
        }

        // BrtCellRString (MS-XLSB 2.4.328): Cell, then a RichStr with fRichStr set, the text and its StrRun array.
        private static void WriteRichTextCell(Stream output, XlsbWriteCell cell, string text, XlsbTextRun[] runs) {
            WriteSimpleCellHeader(output, BrtCellRString, checked(17 + text.Length * 2 + runs.Length * 4), cell);
            output.WriteByte(0x01);
            WriteWideString(output, text);
            WriteUInt32(output, checked((uint)runs.Length));
            foreach (XlsbTextRun run in runs) {
                WriteUInt16(output, run.Start);
                WriteUInt16(output, run.Font);
            }
        }

        private static void WriteCell(Stream output, XlsbWriteCell cell, XlsbSharedStringTable? sharedStrings = null) {
            if (cell.SourceRecordType.HasValue && cell.SourceRecordData != null) {
                if (cell.ReplacesValueMetadata && cell.ValueMetadataIndex != 0U)
                    XlsbRecordWriter.Write(output, XlsbCellMetadata.BrtValueMeta, XlsbCellMetadata.CellMetadata(cell.ValueMetadataIndex));
                XlsbRecordWriter.Write(output, cell.SourceRecordType.Value, cell.SourceRecordData);
                if (cell.FormulaGroup != null) XlsbRecordWriter.Write(output, cell.FormulaGroup.Type, cell.FormulaGroup.Payload);
                return;
            }

            if (cell.CellMetadataIndex != 0U)
                XlsbRecordWriter.Write(output, XlsbCellMetadata.BrtCellMeta, XlsbCellMetadata.CellMetadata(cell.CellMetadataIndex));
            if (cell.ValueMetadataIndex != 0U)
                XlsbRecordWriter.Write(output, XlsbCellMetadata.BrtValueMeta, XlsbCellMetadata.CellMetadata(cell.ValueMetadataIndex));

            switch (cell.Kind) {
                case XlsbWriteCellKind.Blank:
                    WriteSimpleCellHeader(output, BrtCellBlank, payloadLength: 8, cell);
                    return;
                case XlsbWriteCellKind.Number:
                    double number = OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(cell.Value, System.Globalization.CultureInfo.InvariantCulture);
                    if (double.IsNaN(number) || double.IsInfinity(number)) {
                        // XLSB has no NaN or infinite number; Excel shows #NUM! for such a result.
                        WriteSimpleCellHeader(output, BrtCellError, payloadLength: 9, cell);
                        output.WriteByte(NonFiniteNumberErrorCode);
                        return;
                    }
                    if (BiffRkNumberReader.TryEncodeRkNumber(number, out uint rk)) {
                        WriteSimpleCellHeader(output, BrtCellRk, payloadLength: 12, cell);
                        WriteUInt32(output, rk);
                        return;
                    }
                    WriteSimpleCellHeader(output, BrtCellReal, payloadLength: 16, cell);
                    WriteDouble(output, number);
                    return;
                case XlsbWriteCellKind.Text:
                    string text = (string?)cell.Value ?? string.Empty;
                    if (cell.TextRuns != null) {
                        WriteRichTextCell(output, cell, text, cell.TextRuns);
                        return;
                    }
                    if (sharedStrings != null) {
                        WriteSimpleCellHeader(output, BrtCellIsst, payloadLength: 12, cell);
                        WriteUInt32(output, checked((uint)sharedStrings.GetOrAdd(text)));
                        return;
                    }
                    int textPayloadLength = checked(12 + (text.Length * 2));
                    WriteSimpleCellHeader(output, BrtCellSt, textPayloadLength, cell);
                    WriteWideString(output, text);
                    return;
                case XlsbWriteCellKind.Boolean:
                    WriteSimpleCellHeader(output, BrtCellBool, payloadLength: 9, cell);
                    output.WriteByte((bool)cell.Value! ? (byte)1 : (byte)0);
                    return;
                case XlsbWriteCellKind.Error:
                    WriteSimpleCellHeader(output, BrtCellError, payloadLength: 9, cell);
                    output.WriteByte((byte)cell.Value!);
                    return;
            }

            using var payload = new MemoryStream();
            WriteUInt32(payload, checked((uint)(cell.Column - 1)));
            WriteUInt32(payload, cell.StyleIndex & 0x00FFFFFFU);
            int recordType;
            switch (cell.Kind) {
                case XlsbWriteCellKind.FormulaNumber:
                    recordType = BrtFmlaNum;
                    WriteDouble(payload, OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(cell.Value, System.Globalization.CultureInfo.InvariantCulture));
                    WriteFormula(payload, cell.FormulaPayload);
                    break;
                case XlsbWriteCellKind.FormulaText:
                    recordType = BrtFmlaString;
                    WriteWideString(payload, (string?)cell.Value ?? string.Empty);
                    WriteFormula(payload, cell.FormulaPayload);
                    break;
                case XlsbWriteCellKind.FormulaBoolean:
                    recordType = BrtFmlaBool;
                    payload.WriteByte((bool)cell.Value! ? (byte)1 : (byte)0);
                    WriteFormula(payload, cell.FormulaPayload);
                    break;
                case XlsbWriteCellKind.FormulaError:
                    recordType = BrtFmlaError;
                    payload.WriteByte((byte)cell.Value!);
                    WriteFormula(payload, cell.FormulaPayload);
                    break;
                default:
                    throw new InvalidOperationException($"Unsupported XLSB write cell kind {cell.Kind}.");
            }

            XlsbRecordWriter.Write(output, recordType, payload.ToArray());
            if (cell.FormulaGroup != null) XlsbRecordWriter.Write(output, cell.FormulaGroup.Type, cell.FormulaGroup.Payload);
        }

        private static void WriteSimpleCellHeader(Stream output, int recordType, int payloadLength, XlsbWriteCell cell) {
            XlsbRecordWriter.WriteHeader(output, recordType, payloadLength);
            WriteUInt32(output, checked((uint)(cell.Column - 1)));
            WriteUInt32(output, cell.StyleIndex & 0x00FFFFFFU);
        }

        private static void WriteFormula(Stream payload, byte[]? formulaPayload) {
            byte[] bytes = formulaPayload ?? throw new InvalidOperationException("Formula cell has no preserved BIFF12 formula payload.");
            payload.Write(bytes, 0, bytes.Length);
        }

        private static void WriteWideString(Stream stream, string value) {
            WriteUInt32(stream, checked((uint)value.Length));
            for (int index = 0; index < value.Length; index++) {
                ushort character = value[index];
                stream.WriteByte((byte)character);
                stream.WriteByte((byte)(character >> 8));
            }
        }

        private static void WriteDouble(Stream stream, double value) {
            ulong bits = unchecked((ulong)BitConverter.DoubleToInt64Bits(value));
            WriteUInt32(stream, unchecked((uint)bits));
            WriteUInt32(stream, unchecked((uint)(bits >> 32)));
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value) {
            buffer[offset] = (byte)value;
            buffer[offset + 1] = (byte)(value >> 8);
            buffer[offset + 2] = (byte)(value >> 16);
            buffer[offset + 3] = (byte)(value >> 24);
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }

        private static void WriteRecord(Stream stream, XlsbRecord record) =>
            XlsbRecordWriter.Write(stream, record.Type, record.Data);

        private static int FindSingleRecord(IReadOnlyList<XlsbRecord> records, int recordType, string recordName) {
            int found = -1;
            for (int index = 0; index < records.Count; index++) {
                if (records[index].Type != recordType) continue;
                if (found >= 0) throw new InvalidDataException($"The XLSB worksheet contains more than one {recordName} record.");
                found = index;
            }

            if (found < 0) throw new InvalidDataException($"The XLSB worksheet does not contain a {recordName} record.");
            return found;
        }

        /// <summary>The formula cells of a worksheet part and the offset where its cell table ends.</summary>
        internal static (HashSet<(uint Row, uint Column)> Formulas, int End) FindPositions(byte[] part) {
            var formulas = new HashSet<(uint Row, uint Column)>();
            uint row = 0U;
            using var input = new MemoryStream(part, writable: false);
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(input)) {
                if (record.Type == BrtEndSheetData) return (formulas, checked((int)record.Offset));
                if (record.Type == BrtRowHdr) row = BitConverter.ToUInt32(record.Data, 0);
                else if (record.Type is >= BrtFmlaString and <= BrtFmlaError) formulas.Add((row, BitConverter.ToUInt32(record.Data, 0)));
            }
            return (formulas, part.Length);
        }

        private static bool IsCellRecord(int recordType) {
            return (recordType >= BrtCellBlank && recordType <= BrtFmlaError)
                || recordType == BrtCellRString;
        }

        private sealed class XlsbSheetDataLayout {
            internal XlsbSheetDataLayout(List<XlsbRecord> prefixRecords, Dictionary<int, XlsbSourceRowBlock> rows) {
                PrefixRecords = prefixRecords;
                Rows = rows;
            }

            internal IReadOnlyList<XlsbRecord> PrefixRecords { get; }

            internal Dictionary<int, XlsbSourceRowBlock> Rows { get; }
        }

        private sealed class XlsbSourceRowBlock {
            internal XlsbSourceRowBlock(XlsbRecord rowHeader) {
                RowHeader = rowHeader;
            }

            internal XlsbRecord RowHeader { get; }

            internal List<XlsbSourceRowItem> Items { get; } = new List<XlsbSourceRowItem>();

            internal int LastCellItemIndex { get; private set; } = -1;

            internal void AddCell(XlsbRecord record, int column) {
                if (LastCellItemIndex >= 0) {
                    int previousColumn = Items[LastCellItemIndex].Column!.Value;
                    if (column <= previousColumn) {
                        throw new InvalidDataException("The XLSB worksheet row contains duplicate or out-of-order cell records.");
                    }
                }

                Items.Add(new XlsbSourceRowItem(record, column));
                LastCellItemIndex = Items.Count - 1;
            }

            internal void AddPreserved(XlsbRecord record) =>
                Items.Add(new XlsbSourceRowItem(record, column: null));
        }

        private sealed class XlsbSourceRowItem {
            internal XlsbSourceRowItem(XlsbRecord record, int? column) {
                Record = record;
                Column = column;
            }

            internal XlsbRecord Record { get; }

            internal int? Column { get; }

            /// <summary>BrtCellMeta or BrtValueMeta, which describe the cell record that follows.</summary>
            internal bool IsCellMetadata => Record.Type is XlsbCellMetadata.BrtCellMeta or XlsbCellMetadata.BrtValueMeta;
        }
    }
}
