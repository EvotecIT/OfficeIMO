using System.Globalization;
using System.Data;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static partial class DirectDataSetWorkbookWriter {
            private static void WriteTable(
                ExcelPackageArchive archive,
                DirectDataSetSheetModel sheet,
                string? range = null) {
                int columnCount = sheet.Table.ColumnCount;
                string reference = range ?? sheet.Range;
                var builder = new StringBuilder(512 + (columnCount * 72));
                string sheetIndexText = InvariantNumberText.Get(sheet.Index);
                builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                builder.Append("<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"");
                builder.Append(sheetIndexText);
                builder.Append("\" name=\"");
                AppendEscaped(builder, sheet.TableName!);
                builder.Append("\" displayName=\"");
                AppendEscaped(builder, sheet.TableName!);
                builder.Append("\" ref=\"");
                AppendEscaped(builder, reference);
                builder.Append("\" headerRowCount=\"");
                builder.Append(sheet.IncludeHeaderRow ? "1" : "0");
                builder.Append("\" totalsRowShown=\"0\">");
                if (sheet.IncludeAutoFilter && sheet.IncludeHeaderRow) {
                    builder.Append("<autoFilter ref=\"");
                    AppendEscaped(builder, reference);
                    builder.Append("\"/>");
                }

                builder.Append("<tableColumns count=\"");
                builder.Append(InvariantNumberText.Get(columnCount));
                builder.Append("\">");
                for (int i = 0; i < columnCount; i++) {
                    string columnIndexText = InvariantNumberText.Get(i + 1);
                    builder.Append("<tableColumn id=\"");
                    builder.Append(columnIndexText);
                    builder.Append("\" name=\"");
                    string columnName = sheet.Table.GetColumnName(i);
                    if (string.IsNullOrWhiteSpace(columnName)) {
                        builder.Append("Column");
                        builder.Append(columnIndexText);
                    } else {
                        AppendEscaped(builder, Utilities.ExcelSanitizer.EncodeTableColumnName(columnName));
                    }

                    builder.Append("\"/>");
                }

                builder.Append("</tableColumns><tableStyleInfo");
                if (sheet.TableStyle != ExcelTableStyle.None) {
                    builder.Append(" name=\"");
                    builder.Append(sheet.TableStyle.ToString());
                    builder.Append('"');
                }
                builder.Append(" showFirstColumn=\"");
                builder.Append(sheet.FirstColumn ? "1" : "0");
                builder.Append("\" showLastColumn=\"");
                builder.Append(sheet.LastColumn ? "1" : "0");
                builder.Append("\" showRowStripes=\"");
                builder.Append(sheet.BandedRows ? "1" : "0");
                builder.Append("\" showColumnStripes=\"");
                builder.Append(sheet.BandedColumns ? "1" : "0");
                builder.Append("\"/></table>");
                WriteTextEntry(archive, "xl/tables/table" + sheetIndexText + ".xml", builder.ToString());
            }

            internal enum DirectCellValueKind {
                Object,
                Formula,
                String,
                Boolean,
                DateTime,
                DateTimeOffset,
                TimeSpan,
                Double,
                Float,
                Decimal,
                SByte,
                Byte,
                Int16,
                UInt16,
                Int32,
                UInt32,
                Int64,
                UInt64,
#if NET6_0_OR_GREATER
                DateOnly,
                TimeOnly
#endif
            }

            internal sealed class DirectStylePlan {
                private const string DateTimeFormatCode = "yyyy-mm-dd hh:mm";
                private const string TimeFormatCode = "[h]:mm:ss";
                private readonly Dictionary<string, string> _styleAttributeByFormat;

                internal DirectWorkbookCellStyles? WorkbookStyles { get; private set; }

                private DirectStylePlan(List<string> customNumberFormats, Dictionary<string, string> styleAttributeByFormat, ExcelTabularStylePlan? tabularStyles) {
                    CustomNumberFormats = customNumberFormats;
                    _styleAttributeByFormat = styleAttributeByFormat;
                    TabularStyles = tabularStyles;
                }

                internal IReadOnlyList<string> CustomNumberFormats { get; }

                internal ExcelTabularStylePlan? TabularStyles { get; }

                internal static DirectStylePlan Create(DirectDataSetWorkbookModel model) {
                    var customNumberFormats = new List<string>();
                    var styleAttributeByFormat = new Dictionary<string, string>(StringComparer.Ordinal);
                    styleAttributeByFormat[DateTimeFormatCode] = DateStyleAttribute;
                    styleAttributeByFormat[TimeFormatCode] = TimeStyleAttribute;
                    for (int sheetIndex = 0; sheetIndex < model.Sheets.Count; sheetIndex++) {
                        var formats = model.Sheets[sheetIndex].ColumnNumberFormats;
                        if (formats != null) {
                            for (int i = 0; i < formats.Count; i++) {
                                AddCustomNumberFormat(formats[i], customNumberFormats, styleAttributeByFormat);
                            }
                        }

                        var overlayCells = model.Sheets[sheetIndex].Metadata?.OverlayCells;
                        if (overlayCells != null) {
                            for (int i = 0; i < overlayCells.Count; i++) {
                                if (overlayCells[i].IsDeleted) {
                                    continue;
                                }

                                AddCustomNumberFormat(overlayCells[i].NumberFormat, customNumberFormats, styleAttributeByFormat);
                            }
                        }
                    }

                    return new DirectStylePlan(customNumberFormats, styleAttributeByFormat, model.TabularStyles) { WorkbookStyles = model.WorkbookStyles };
                }

                private static void AddCustomNumberFormat(string? format, List<string> customNumberFormats, Dictionary<string, string> styleAttributeByFormat) {
                    if (string.IsNullOrWhiteSpace(format) || styleAttributeByFormat.ContainsKey(format!)) {
                        return;
                    }

                    string styleAttribute = " s=\"" + InvariantNumberText.Get(5 + customNumberFormats.Count) + "\"";
                    styleAttributeByFormat.Add(format!, styleAttribute);
                    customNumberFormats.Add(format!);
                }

                internal string? GetStyleAttribute(string numberFormat)
                    => _styleAttributeByFormat.TryGetValue(numberFormat, out string? styleAttribute)
                        ? styleAttribute
                        : null;
            }

            internal sealed class ExtendedDirectWritePlan {
                internal ExtendedDirectWritePlan(
                    DirectDataSetWorkbookModel model,
                    DirectStylePlan stylePlan,
                    DirectColumnWritePlan[] columnWritePlans,
                    DirectSharedStringTable? sharedStrings) {
                    Model = model;
                    StylePlan = stylePlan;
                    ColumnWritePlans = columnWritePlans;
                    SharedStrings = sharedStrings;
                }

                internal DirectDataSetWorkbookModel Model { get; }

                internal DirectStylePlan StylePlan { get; }

                internal DirectColumnWritePlan[] ColumnWritePlans { get; }

                internal DirectSharedStringTable? SharedStrings { get; }

                internal bool HasSharedStrings => SharedStrings != null;
            }

            internal readonly struct DirectColumnWritePlan {
                internal DirectColumnWritePlan(DirectCellValueKind[] cellValueKinds, string?[]? styleAttributes, bool[]? valueStyleColumns) {
                    CellValueKinds = cellValueKinds;
                    StyleAttributes = styleAttributes;
                    ValueStyleColumns = valueStyleColumns;
                }

                internal DirectCellValueKind[] CellValueKinds { get; }

                internal string?[]? StyleAttributes { get; }

                internal bool[]? ValueStyleColumns { get; }
            }

            internal sealed partial class DirectSharedStringTable {
                private const int MinimumStringReferences = 512;
                private const int MinimumDuplicateReferences = 128;
                private const int MinimumDuplicateCharacters = 4096;
                private const int MaximumSeenOnceCandidates = 8192;
#if NET
                private const int UniqueHeavyPresizeCandidates = 256;
                private const int UniqueHeavyPresizeHeadroom = 64;
#endif
                private const int MinimumEarlyUniqueHeavyStringReferences = 16384;
                private const long MinimumDuplicateCharacterShareNumerator = 3L;
                private const long MinimumDuplicateCharacterShareDenominator = 5L;
                private const int MaximumProbeComparisons = 8;
                private const int MaximumProbeWarmupCandidates = 128;
                private readonly Dictionary<string, int> _indexes;

                private sealed class LongStringProbeComparer : IEqualityComparer<string> {
                    internal int Comparisons { get; private set; }

                    public bool Equals(string? left, string? right) {
                        if (ReferenceEquals(left, right)) return true;
                        Comparisons++;
                        return StringComparer.Ordinal.Equals(left, right);
                    }

                    public int GetHashCode(string value) {
                        if (value.Length <= 256) return StringComparer.Ordinal.GetHashCode(value);
                        unchecked {
                            uint hash = 2166136261u;
                            hash = (hash ^ (uint)value.Length) * 16777619u;
                            for (int index = 0; index < 12; index++)
                                hash = (hash ^ value[index]) * 16777619u;
                            int middle = value.Length / 2 - 6;
                            for (int index = middle; index < middle + 12; index++)
                                hash = (hash ^ value[index]) * 16777619u;
                            for (int index = value.Length - 12; index < value.Length; index++)
                                hash = (hash ^ value[index]) * 16777619u;
                            return (int)hash;
                        }
                    }
                }

                private DirectSharedStringTable(Dictionary<string, int> indexes, string[] values, int totalStringReferences) {
                    _indexes = indexes;
                    Values = values;
                    TotalStringReferences = totalStringReferences;
                }

                internal IReadOnlyList<string> Values { get; }

                internal int TotalStringReferences { get; private set; }

                internal bool TryGetIndex(string value, out int index) {
                    if (_streamingValues != null) return TryCollectIndex(value, out index);
                    if (_indexes.TryGetValue(value, out int stored) && stored < 0) {
                        index = ~stored;
                        return true;
                    }

                    index = 0;
                    return false;
                }

                // Mostly unique text fills the counts up to their cap only to write the text inline, so the counts of such a
                // save serve the next one.
                private const int MaximumSpareCounts = MaximumSeenOnceCandidates * 2;
                private static Dictionary<string, int>? _spareCounts;

                internal static DirectSharedStringTable? Create(DirectDataSetWorkbookModel model, IReadOnlyList<DirectColumnWritePlan> columnWritePlans, CancellationToken ct) {
                    if (!CanReachMinimumStringReferences(model, columnWritePlans)) {
                        return null;
                    }

                    Dictionary<string, int> counts = Interlocked.Exchange(ref _spareCounts, null) ?? new Dictionary<string, int>(StringComparer.Ordinal);
                    DirectSharedStringTable? table = Create(model, columnWritePlans, counts, ct);
                    if ((table == null || table._indexes != counts) && counts.Count <= MaximumSpareCounts) {
                        counts.Clear();
                        _spareCounts = counts;
                    }

                    return table;
                }

                private static DirectSharedStringTable? Create(DirectDataSetWorkbookModel model, IReadOnlyList<DirectColumnWritePlan> columnWritePlans,
                    Dictionary<string, int> stringCounts, CancellationToken ct) {
                    LongStringProbeComparer? probeComparer = null;
                    bool probeAbandoned = false;
#if NET
                    bool fillsSeenOnceCandidates = CountPossibleStringReferences(model, columnWritePlans) >= MinimumEarlyUniqueHeavyStringReferences;
#endif
                    int totalStringReferences = 0;
                    int duplicateReferences = 0;
                    int sharedValueCount = 0;
                    int seenOnceCount = 0;
                    long totalStringCharacters = 0L;
                    long duplicateCharacters = 0L;
                    bool canCancel = ct.CanBeCanceled;
                    for (int sheetIndex = 0; sheetIndex < model.Sheets.Count; sheetIndex++) {
                        var sheet = model.Sheets[sheetIndex];
                        if (sheet.Table.TryGetExactDictionaryRows(out _)
                            || sheet.Table.TryGetDictionaryRows(out _)
                            || sheet.Table.TryGetLegacyDictionaryRows(out _)) {
                            return null;
                        }

                        int columnCount = sheet.Table.ColumnCount;
                        if (sheet.IncludeHeaderRow) {
                            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                                NoteString(sheet.Table.GetColumnName(columnIndex), forceShared: true);
                            }
                        }

                        int[]? stringColumnIndexes = CreateSharedStringCandidateColumnIndexes(columnWritePlans[sheetIndex]);
                        if (stringColumnIndexes == null) {
                            continue;
                        }

                        int rowCount = sheet.Table.RowCount;
                        int stringColumnCount = stringColumnIndexes.Length;
                        if (sheet.Table.CellValueBuffer is { } cellValueBuffer) {
                            foreach (string text in cellValueBuffer.EnumerateText()) {
                                NoteString(text);
                                if ((totalStringReferences & 1023) == 0) {
                                    if (canCancel) {
                                        ct.ThrowIfCancellationRequested();
                                    }

                                    if (ShouldAbandonSharedStrings()) {
                                        return null;
                                    }
                                }
                            }
                        } else if (sheet.Table.TryGetBufferedRows(out DirectBufferedRows bufferedRows)) {
                            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                                if (canCancel) {
                                    ct.ThrowIfCancellationRequested();
                                }

                                object?[] bufferedRow = bufferedRows[rowIndex];
                                for (int stringColumnIndex = 0; stringColumnIndex < stringColumnCount; stringColumnIndex++) {
                                    int columnIndex = stringColumnIndexes[stringColumnIndex];
                                    if (bufferedRow[columnIndex] is string text) {
                                        NoteString(text);
                                    }
                                }

                                if (ShouldAbandonSharedStrings()) {
                                    return null;
                                }
                            }
                        } else if (sheet.Table.HasSourceRows) {
                            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                                if (canCancel) {
                                    ct.ThrowIfCancellationRequested();
                                }

                                DataRow sourceRow = sheet.Table.GetSourceRow(rowIndex)!;
                                for (int stringColumnIndex = 0; stringColumnIndex < stringColumnCount; stringColumnIndex++) {
                                    int columnIndex = stringColumnIndexes[stringColumnIndex];
                                    if (sourceRow[columnIndex] is string text) {
                                        NoteString(text);
                                    }
                                }

                                if (ShouldAbandonSharedStrings()) {
                                    return null;
                                }
                            }
                        } else if (sheet.Table.TryGetExactDictionaryRows(out var exactDictionaryRows)) {
                            string[] columnNames = sheet.Table.CreateColumnNameArray();
                            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                                if (canCancel) {
                                    ct.ThrowIfCancellationRequested();
                                }

                                Dictionary<string, object?> row = exactDictionaryRows[rowIndex];
                                for (int stringColumnIndex = 0; stringColumnIndex < stringColumnCount; stringColumnIndex++) {
                                    int columnIndex = stringColumnIndexes[stringColumnIndex];
                                    if (row.TryGetValue(columnNames[columnIndex], out object? value)
                                        && value is string text) {
                                        NoteString(text);
                                    }
                                }

                                if (ShouldAbandonSharedStrings()) {
                                    return null;
                                }
                            }
                        } else if (sheet.Table.TryGetDictionaryRows(out var dictionaryRows)) {
                            string[] columnNames = sheet.Table.CreateColumnNameArray();
                            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                                if (canCancel) {
                                    ct.ThrowIfCancellationRequested();
                                }

                                IReadOnlyDictionary<string, object?> row = dictionaryRows[rowIndex];
                                for (int stringColumnIndex = 0; stringColumnIndex < stringColumnCount; stringColumnIndex++) {
                                    int columnIndex = stringColumnIndexes[stringColumnIndex];
                                    if (row.TryGetValue(columnNames[columnIndex], out object? value)
                                        && value is string text) {
                                        NoteString(text);
                                    }
                                }

                                if (ShouldAbandonSharedStrings()) {
                                    return null;
                                }
                            }
                        } else if (sheet.Table.TryGetLegacyDictionaryRows(out _)) {
                            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                                if (canCancel) {
                                    ct.ThrowIfCancellationRequested();
                                }

                                for (int stringColumnIndex = 0; stringColumnIndex < stringColumnCount; stringColumnIndex++) {
                                    int columnIndex = stringColumnIndexes[stringColumnIndex];
                                    if (sheet.Table.GetValue(rowIndex, columnIndex) is string text) {
                                        NoteString(text);
                                    }
                                }

                                if (ShouldAbandonSharedStrings()) {
                                    return null;
                                }
                            }
                        } else {
                            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                                if (canCancel) {
                                    ct.ThrowIfCancellationRequested();
                                }

                                for (int stringColumnIndex = 0; stringColumnIndex < stringColumnCount; stringColumnIndex++) {
                                    int columnIndex = stringColumnIndexes[stringColumnIndex];
                                    if (sheet.Table.GetValue(rowIndex, columnIndex) is string text) {
                                        NoteString(text);
                                    }
                                }

                                if (ShouldAbandonSharedStrings()) {
                                    return null;
                                }
                            }
                        }
                    }

                    if (totalStringReferences < MinimumStringReferences || sharedValueCount == 0) {
                        return null;
                    }

                    if (duplicateReferences < MinimumDuplicateReferences && duplicateCharacters < MinimumDuplicateCharacters) {
                        return null;
                    }

                    var values = new string[sharedValueCount];
                    int nextIndex = 0;
                    int sharedStringReferences = 0;
                    foreach (var entry in stringCounts) {
                        int referenceCount = entry.Value < 0 ? -entry.Value : entry.Value;
                        if (referenceCount == 1 && entry.Value > 0) {
                            continue;
                        }

                        CoerceValueHelper.ValidateSharedStringLength(entry.Key, "value");
                        values[nextIndex] = entry.Key;
                        sharedStringReferences += referenceCount;
                        nextIndex++;
                    }

                    // The counts become the lookup: a shared value's entry takes its index, complemented, and a value
                    // seen once keeps its positive count, so the table needs no second dictionary.
                    for (int index = 0; index < values.Length; index++) {
                        stringCounts[values[index]] = ~index;
                    }

                    return new DirectSharedStringTable(stringCounts, values, sharedStringReferences);

                    void NoteString(string text, bool forceShared = false) {
                        if (probeComparer != null && probeComparer.Comparisons >= MaximumProbeComparisons) {
                            stringCounts = new Dictionary<string, int>(stringCounts, StringComparer.Ordinal);
                            probeComparer = null;
                            probeAbandoned = true;
                        } else if (probeComparer == null && !probeAbandoned && text.Length > 256
                            && stringCounts.Count <= MaximumProbeWarmupCandidates) {
                            // Start the cheap long-string probe only near the
                            // beginning, so short-string exports keep their usual
                            // hash path and a late long cell avoids a large rehash.
                            probeComparer = new LongStringProbeComparer();
                            stringCounts = new Dictionary<string, int>(stringCounts, probeComparer);
                        }
                        totalStringReferences++;
                        totalStringCharacters += text.Length;
#if NET
                        ref int count = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrNullRef(stringCounts, text);
                        if (!System.Runtime.CompilerServices.Unsafe.IsNullRef(ref count)) {
#else
                        if (stringCounts.TryGetValue(text, out int count)) {
#endif
                            if (count == 1) {
                                seenOnceCount--;
                                sharedValueCount++;
                            }

                            count += count > 0 ? 1 : -1;
#if !NET
                            stringCounts[text] = count;
#endif

                            duplicateReferences++;
                            duplicateCharacters += text.Length;
                            return;
                        }

                        if (forceShared) {
                            stringCounts.Add(text, -1);
                            sharedValueCount++;
                            return;
                        }

                        if (seenOnceCount >= MaximumSeenOnceCandidates) {
                            return;
                        }

                        stringCounts.Add(text, 1);
                        seenOnceCount++;
#if NET
                        // In a workbook large enough to reach the abandon check, text that is nearly all unique so far
                        // usually fills the capped candidates, so grow once to that cap instead of through each doubling.
                        if (seenOnceCount == UniqueHeavyPresizeCandidates && sharedValueCount * 4 < seenOnceCount
                            && fillsSeenOnceCandidates) {
                            stringCounts.EnsureCapacity(MaximumSeenOnceCandidates + UniqueHeavyPresizeHeadroom);
                        }
#endif
                    }

                    bool ShouldAbandonSharedStrings() {
                        return totalStringReferences >= MinimumEarlyUniqueHeavyStringReferences
                            && seenOnceCount >= MaximumSeenOnceCandidates
                            && duplicateCharacters * MinimumDuplicateCharacterShareDenominator < totalStringCharacters * MinimumDuplicateCharacterShareNumerator;
                    }
                }

#if NET
                private static long CountPossibleStringReferences(DirectDataSetWorkbookModel model, IReadOnlyList<DirectColumnWritePlan> columnWritePlans) {
                    long possibleStringReferences = 0L;
                    for (int sheetIndex = 0; sheetIndex < model.Sheets.Count; sheetIndex++) {
                        var sheet = model.Sheets[sheetIndex];
                        if (sheet.IncludeHeaderRow) {
                            possibleStringReferences += sheet.Table.ColumnCount;
                        }

                        int[]? stringColumnIndexes = CreateSharedStringCandidateColumnIndexes(columnWritePlans[sheetIndex]);
                        if (stringColumnIndexes != null) {
                            possibleStringReferences += (long)sheet.Table.RowCount * stringColumnIndexes.Length;
                        }
                    }

                    return possibleStringReferences;
                }
#endif

                private static bool CanReachMinimumStringReferences(DirectDataSetWorkbookModel model, IReadOnlyList<DirectColumnWritePlan> columnWritePlans) {
                    long possibleStringReferences = 0L;
                    for (int sheetIndex = 0; sheetIndex < model.Sheets.Count; sheetIndex++) {
                        var sheet = model.Sheets[sheetIndex];
                        int columnCount = sheet.Table.ColumnCount;
                        if (sheet.IncludeHeaderRow) {
                            possibleStringReferences += columnCount;
                        }

                        int[]? stringColumnIndexes = CreateSharedStringCandidateColumnIndexes(columnWritePlans[sheetIndex]);
                        if (stringColumnIndexes != null) {
                            int rowCount = sheet.Table.RowCount;
                            possibleStringReferences += (long)rowCount * stringColumnIndexes.Length;
                        }

                        if (possibleStringReferences >= MinimumStringReferences) {
                            return true;
                        }
                    }

                    return false;
                }

                private static int[]? CreateSharedStringCandidateColumnIndexes(DirectColumnWritePlan columnWritePlan) {
                    DirectCellValueKind[] kinds = columnWritePlan.CellValueKinds;
                    bool[]? valueStyleColumns = columnWritePlan.ValueStyleColumns;
                    int[]? indexes = null;
                    int count = 0;
                    for (int i = 0; i < kinds.Length; i++) {
                        bool canContainString = kinds[i] == DirectCellValueKind.String
                            || valueStyleColumns?[i] == true;
                        if (!canContainString) {
                            continue;
                        }

                        indexes ??= new int[kinds.Length];
                        indexes[count++] = i;
                    }

                    if (indexes == null) {
                        return null;
                    }

                    if (count == indexes.Length) {
                        return indexes;
                    }

                    Array.Resize(ref indexes, count);
                    return indexes;
                }
            }

            private static string? GetStyleAttribute(DirectCellValueKind cellValueKind, bool useCellValueNumberFormats) {
                switch (cellValueKind) {
                    case DirectCellValueKind.DateTime:
                    case DirectCellValueKind.DateTimeOffset:
                        return useCellValueNumberFormats ? CellValueDateStyleAttribute : DateStyleAttribute;
                    case DirectCellValueKind.TimeSpan:
                        return useCellValueNumberFormats ? CellValueTimeStyleAttribute : TimeStyleAttribute;
#if NET6_0_OR_GREATER
                    case DirectCellValueKind.DateOnly:
                        return useCellValueNumberFormats ? CellValueDateStyleAttribute : DateStyleAttribute;
                    case DirectCellValueKind.TimeOnly:
                        return useCellValueNumberFormats ? CellValueTimeStyleAttribute : TimeStyleAttribute;
#endif
                    default:
                        return null;
                }
            }
        }

    }
}
