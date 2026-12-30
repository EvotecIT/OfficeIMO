using OfficeIMO.Excel.OpenXml;
using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const long PivotFieldScanAllowance = 10_000_000L;
        private const long PivotRecordScanAllowance = 1_000_000L;

        /// <summary>
        /// Refuses a source range that is almost entirely empty: past a fixed allowance, the cells to read may be eight times
        /// the cells the range stores, so real data of any size passes. Saved records read every column, which counts once
        /// the fields to read alone are many.
        /// </summary>
        private void ValidatePivotFieldScan(int firstDataRow, int lastDataRow, IReadOnlyList<bool> collectFieldValues, int firstColumn, int lastColumn, int generatedFieldCount,
            bool savesRecords, IExcelSheetTabularRowSource? deferredSource) {
            long rows = Math.Max(0L, (long)lastDataRow - firstDataRow + 1L);
            int fields = generatedFieldCount + collectFieldValues.Count(static collect => collect);
            long scanCells = rows * fields;
            if (savesRecords && scanCells > PivotRecordScanAllowance) scanCells = Math.Max(scanCells, rows * (lastColumn - firstColumn + 1L));
            if (scanCells <= PivotFieldScanAllowance) return;

            long allowed = Math.Max(PivotFieldScanAllowance, 8L * (deferredSource == null
                ? CountStoredCells(firstDataRow, firstColumn, lastDataRow, lastColumn, CancellationToken.None)
                : CountValues(deferredSource, firstDataRow - 2, lastDataRow - 2, firstColumn - 1, lastColumn - 1, (scanCells + 7) / 8)));
            if (scanCells > allowed) {
                throw new InvalidOperationException($"The pivot table would read {scanCells} cells, more than the {allowed} allowed for the values its source range holds. "
                    + "Use a source range without the empty rows and columns" + (savesRecords ? ", or turn off SaveSourceData." : "."));
            }
        }

        /// <summary>How many values part of a table holds that is not in the worksheet yet. Stops at the number that is enough.
        /// Past 64 cells for each value that is needed, it reads rows spread evenly over the table and scales their count.</summary>
        internal static long CountValues(IExcelSheetTabularRowSource source, int firstRow, int lastRow, int firstColumn, int lastColumn, long enough) {
            long count = 0;
            long rows = (long)lastRow - firstRow + 1, readable = enough * 64 / (lastColumn - firstColumn + 1) + 1;
            long step = (rows + readable - 1) / readable;
            for (long row = firstRow; row <= lastRow && count < enough; row += step) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    if (source.GetValue((int)row, column) is not (null or DBNull)) count += step;
                }
            }
            return count;
        }

        private List<PivotFieldValues> BuildPivotFieldValueMap(int fieldCount, int firstDataRow, int lastDataRow, int firstColumn,
            IReadOnlyDictionary<int, ExcelPivotGrouping> groupingMap, IReadOnlyList<bool>? sharedItemFields = null, bool describeOthers = false) {
            var collectors = new PivotFieldCollector?[fieldCount];
            var fieldGroupings = new ExcelPivotGrouping?[fieldCount];
            var fieldsToCollect = new List<int>(fieldCount);
            for (int field = 0; field < fieldCount; field++) {
                groupingMap.TryGetValue(field, out fieldGroupings[field]);
                bool sharedItems = sharedItemFields == null || sharedItemFields[field];
                if (sharedItems || describeOthers) {
                    collectors[field] = new PivotFieldCollector(sharedItems);
                    fieldsToCollect.Add(field);
                }
            }

            if (fieldsToCollect.Count > 0) {
                for (int row = firstDataRow; row <= lastDataRow; row++) {
                    for (int i = 0; i < fieldsToCollect.Count; i++) {
                        int field = fieldsToCollect[i];
                        int column = firstColumn + field;
                        var grouping = fieldGroupings[field];
                        collectors[field]!.Add(GetPivotFieldValue(row, column, grouping));
                    }
                }
            }

            var maps = new List<PivotFieldValues>(fieldCount);
            for (int field = 0; field < fieldCount; field++) {
                maps.Add(collectors[field]?.ToValues() ?? new PivotFieldValues(Array.Empty<PivotFieldValue>()));
            }

            return maps;
        }

        private List<PivotFieldValues> BuildPivotFieldValueMap(IExcelSheetTabularRowSource source, int fieldCount, int firstDataRow, int lastDataRow, int firstColumn,
            IReadOnlyList<bool>? sharedItemFields = null, bool describeOthers = false) {
            var collectors = new PivotFieldCollector?[fieldCount];
            var fieldsToCollect = new List<int>(fieldCount);
            for (int field = 0; field < fieldCount; field++) {
                bool sharedItems = sharedItemFields == null || sharedItemFields[field];
                if (sharedItems || describeOthers) {
                    collectors[field] = new PivotFieldCollector(sharedItems);
                    fieldsToCollect.Add(field);
                }
            }

            int firstSourceRow = firstDataRow - 2;
            int lastSourceRow = lastDataRow - 2;
            int sourceColumnOffset = firstColumn - 1;
            object?[]? flatValues = null;
            int flatColumnCount = 0;
            if (source.TryGetFlatValues(out var sourceFlatValues, out int sourceFlatColumnCount)
                && sourceFlatColumnCount >= sourceColumnOffset + fieldCount) {
                flatValues = sourceFlatValues;
                flatColumnCount = sourceFlatColumnCount;
            }

            if (fieldsToCollect.Count > 0) {
                for (int row = firstSourceRow; row <= lastSourceRow; row++) {
                    object?[]? rowValues = null;
                    bool hasBufferedRow = flatValues == null
                        && source.TryGetBufferedRow(row, out rowValues)
                        && rowValues != null
                        && rowValues.Length >= sourceColumnOffset + fieldCount;
                    for (int i = 0; i < fieldsToCollect.Count; i++) {
                        int field = fieldsToCollect[i];
                        int sourceColumnIndex = sourceColumnOffset + field;
                        object? rawValue = flatValues != null
                            ? flatValues[row * flatColumnCount + sourceColumnIndex]
                            : hasBufferedRow
                                ? rowValues![sourceColumnIndex]
                                : source.GetValue(row, sourceColumnIndex);
                        collectors[field]!.Add(GetPivotFieldValue(NormalizePivotRowSourceValue(rawValue)));
                    }
                }
            }

            var maps = new List<PivotFieldValues>(fieldCount);
            for (int field = 0; field < fieldCount; field++) {
                maps.Add(collectors[field]?.ToValues() ?? new PivotFieldValues(Array.Empty<PivotFieldValue>()));
            }

            return maps;
        }

        private List<PivotFieldValues> BuildGeneratedPivotFieldValueMap(
            IReadOnlyList<GeneratedPivotGroupingField> generatedFields,
            int firstDataRow,
            int lastDataRow,
            int firstColumn) {
            var maps = new List<PivotFieldValues>(generatedFields.Count);
            foreach (var generatedField in generatedFields) {
                if (generatedField.NativeGrouping != null) {
                    maps.Add(generatedField.NativeGrouping.Labels);
                    continue;
                }
                var values = new List<PivotFieldValue>();
                var seen = new HashSet<PivotFieldValue>();
                int column = firstColumn + generatedField.SourceIndex;
                for (int row = firstDataRow; row <= lastDataRow; row++) {
                    var value = GetGeneratedPivotDateFieldValue(row, column, generatedField);
                    if (seen.Add(value)) {
                        values.Add(value);
                    }
                }

                maps.Add(new PivotFieldValues(values));
            }

            return maps;
        }

        // A record holds the source columns only; grouped and calculated fields are not stored in the records.
        private PivotXml.PivotCacheRecords BuildPivotCacheRecords(
            int fieldCount,
            int firstDataRow,
            int lastDataRow,
            int firstColumn,
            IReadOnlyDictionary<int, ExcelPivotGrouping> groupingMap,
            IReadOnlyList<PivotFieldValues> fieldValueMap,
            IReadOnlyList<bool> sharedItemFields) {
            int recordCount = Math.Max(0, lastDataRow - firstDataRow + 1);
            var records = new PivotXml.PivotCacheRecords { Count = (uint)recordCount };
            var lookups = BuildPivotRecordSharedItemLookups(fieldValueMap, sharedItemFields);

            for (int row = firstDataRow; row <= lastDataRow; row++) {
                var record = new PivotXml.PivotCacheRecord();
                for (int field = 0; field < fieldCount; field++) {
                    groupingMap.TryGetValue(field, out var grouping);
                    record.Append(CreatePivotCacheRecordItem(GetPivotFieldValue(row, firstColumn + field, grouping), lookups[field]));
                }
                records.Append(record);
            }

            return records;
        }

        private void WritePivotCacheRecords(
            ExcelPartRef cacheRecordsPart,
            IExcelSheetTabularRowSource source,
            int fieldCount,
            int firstDataRow,
            int lastDataRow,
            int firstColumn,
            IReadOnlyList<PivotFieldValues> fieldValueMap,
            IReadOnlyList<bool> sharedItemFields) {
            int recordCount = Math.Max(0, lastDataRow - firstDataRow + 1);
            var lookups = BuildPivotRecordSharedItemLookups(fieldValueMap, sharedItemFields);
            int firstSourceRow = firstDataRow - 2;
            int lastSourceRow = lastDataRow - 2;
            int sourceColumnOffset = firstColumn - 1;
            object?[]? flatValues = null;
            int flatColumnCount = 0;
            if (source.TryGetFlatValues(out var sourceFlatValues, out int sourceFlatColumnCount)
                && sourceFlatColumnCount >= sourceColumnOffset + fieldCount) {
                flatValues = sourceFlatValues;
                flatColumnCount = sourceFlatColumnCount;
            }

            using (var stream = cacheRecordsPart.OpenPivotRecordsForWrite())
            using (var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), 65536)) {
                writer.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                writer.Write("<pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"");
                writer.Write(recordCount.ToString(CultureInfo.InvariantCulture));
                writer.Write("\">");
                for (int row = firstSourceRow; row <= lastSourceRow; row++) {
                    writer.Write("<r>");
                    object?[]? rowValues = null;
                    bool hasBufferedRow = flatValues == null
                        && source.TryGetBufferedRow(row, out rowValues)
                        && rowValues != null
                        && rowValues.Length >= sourceColumnOffset + fieldCount;
                    for (int field = 0; field < fieldCount; field++) {
                        int sourceColumnIndex = sourceColumnOffset + field;
                        object? rawValue = flatValues != null
                            ? flatValues[row * flatColumnCount + sourceColumnIndex]
                            : hasBufferedRow
                                ? rowValues![sourceColumnIndex]
                                : source.GetValue(row, sourceColumnIndex);
                        WritePivotCacheRecordItemXml(
                            writer,
                            GetPivotFieldValue(NormalizePivotRowSourceValue(rawValue)),
                            lookups[field]);
                    }
                    writer.Write("</r>");
                }

                writer.Write("</pivotCacheRecords>");
            }

        }

        private static object? NormalizePivotRowSourceValue(object? value)
            => value == DBNull.Value ? null : value;

        private static Dictionary<PivotFieldValue, uint>?[] BuildPivotRecordSharedItemLookups(
            IReadOnlyList<PivotFieldValues> fieldValueMap,
            IReadOnlyList<bool>? sharedItemFields) {
            var lookups = new Dictionary<PivotFieldValue, uint>?[fieldValueMap.Count];
            for (int field = 0; field < fieldValueMap.Count; field++) {
                if (sharedItemFields != null
                    && (field < 0 || field >= sharedItemFields.Count || !sharedItemFields[field])) {
                    continue;
                }

                var items = fieldValueMap[field].Items;
                if (items.Count == 0) {
                    continue;
                }

                var lookup = new Dictionary<PivotFieldValue, uint>();
                for (int itemIndex = 0; itemIndex < items.Count; itemIndex++) {
                    lookup[items[itemIndex]] = (uint)itemIndex;
                }

                lookups[field] = lookup;
            }

            return lookups;
        }

        private static void WritePivotCacheRecordItemXml(TextWriter writer, PivotFieldValue value, IReadOnlyDictionary<PivotFieldValue, uint>? sharedItems) {
            if (sharedItems != null && sharedItems.TryGetValue(value, out uint index)) {
                writer.Write("<x v=\"");
                writer.Write(index.ToString(CultureInfo.InvariantCulture));
                writer.Write("\"/>");
                return;
            }

            switch (value.Kind) {
                case PivotFieldValueKind.Blank:
                    writer.Write("<m/>");
                    break;
                case PivotFieldValueKind.Boolean:
                    writer.Write(value.Boolean!.Value ? "<b v=\"1\"/>" : "<b v=\"0\"/>");
                    break;
                case PivotFieldValueKind.Number:
                    writer.Write("<n v=\"");
                    writer.Write(value.Text);
                    writer.Write("\"/>");
                    break;
                case PivotFieldValueKind.Date:
                    writer.Write("<d v=\"");
                    WriteXmlAttributeEscaped(writer, value.Text);
                    writer.Write("\"/>");
                    break;
                case PivotFieldValueKind.Error:
                    writer.Write("<e v=\"");
                    WriteXmlAttributeEscaped(writer, value.Text);
                    writer.Write("\"/>");
                    break;
                default:
                    writer.Write("<s v=\"");
                    WriteXmlAttributeEscaped(writer, value.Text);
                    writer.Write("\"/>");
                    break;
            }
        }

        private static void WriteXmlAttributeEscaped(TextWriter writer, string value) {
            for (int i = 0; i < value.Length; i++) {
                char current = value[i];
                switch (current) {
                    case '&':
                        writer.Write("&amp;");
                        break;
                    case '<':
                        writer.Write("&lt;");
                        break;
                    case '"':
                        writer.Write("&quot;");
                        break;
                    case '\r':
                        writer.Write("&#xD;");
                        break;
                    case '\n':
                        writer.Write("&#xA;");
                        break;
                    case '\t':
                        writer.Write("&#x9;");
                        break;
                    default:
                        if (char.IsHighSurrogate(current)) {
                            if (i + 1 < value.Length && char.IsLowSurrogate(value[i + 1])) {
                                writer.Write(current);
                                writer.Write(value[++i]);
                            }

                            break;
                        }

                        if (char.IsLowSurrogate(current)) {
                            break;
                        }

                        if (IsLegalXmlChar(current)) {
                            writer.Write(current);
                        }
                        break;
                }
            }
        }

        private static bool IsLegalXmlChar(char value)
            => value == 0x9
               || value == 0xA
               || value == 0xD
               || (value >= 0x20 && value <= 0xD7FF)
               || (value >= 0xE000 && value <= 0xFFFD);

        private static PivotXml.Element CreatePivotCacheRecordItem(PivotFieldValue value, IReadOnlyDictionary<PivotFieldValue, uint>? sharedItems) {
            if (sharedItems != null && sharedItems.TryGetValue(value, out uint index)) {
                return new PivotXml.FieldItem { Val = index };
            }

            return value.Kind switch {
                PivotFieldValueKind.Blank => new PivotXml.MissingItem(),
                PivotFieldValueKind.Boolean => new PivotXml.BooleanItem { Val = value.Boolean!.Value },
                PivotFieldValueKind.Number => new PivotXml.NumberItem { Val = value.Number!.Value },
                PivotFieldValueKind.Date => new PivotXml.DateTimeItem { Val = value.Date!.Value },
                PivotFieldValueKind.Error => new PivotXml.ErrorItem { Val = value.Text },
                _ => new PivotXml.StringItem { Val = value.Text }
            };
        }

    }
}
