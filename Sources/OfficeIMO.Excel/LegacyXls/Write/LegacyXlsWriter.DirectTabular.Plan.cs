using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static bool TryCreateDirectTabularPlan(
            ExcelDirectTabularSource source,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken,
            out DirectTabularPlan plan) {
            IExcelSheetTabularRowSource rows = source.Rows;
            int rowOffset = source.IncludeHeaderRow ? 1 : 0;
            int totalRows = checked(rows.RowCount + rowOffset);
            int columnCount = rows.ColumnCount;
            if (totalRows > Biff8MaxRows || columnCount > Biff8MaxColumns) {
                throw CreateOutsideGridException();
            }

            var firstColumns = new ushort[totalRows];
            for (int row = 0; row < firstColumns.Length; row++) {
                firstColumns[row] = ushort.MaxValue;
            }
            var lastColumns = new ushort[totalRows];
            var nonEmptyCellCounts = new ushort[totalRows];
            LegacyXlsDirectSharedStringBuilder sharedStrings = LeaseDirectSharedStrings();
            bool releaseSharedStrings = true;
            int cellSlotCount = checked(totalRows * columnCount);
            int cachedCellSlotCount = cellSlotCount <= DirectMaximumCachedCellSlots
                ? cellSlotCount
                : 0;
            ulong[] rowFingerprints = cachedCellSlotCount == 0
                ? new ulong[totalRows]
                : Array.Empty<ulong>();
            byte[] cellKinds = Array.Empty<byte>();
            ulong[] cellPayloads = Array.Empty<ulong>();
            if (cachedCellSlotCount != 0) RentDirectCellCaches(cachedCellSlotCount, out cellKinds, out cellPayloads);
            bool returnCellCache = cachedCellSlotCount != 0;
            object?[]? flatValues = rows.TryGetFlatValues(out object?[] candidateValues, out int flatColumnCount)
                && flatColumnCount == columnCount
                && candidateValues.Length == checked(rows.RowCount * columnCount)
                    ? candidateValues
                    : null;
            ExcelTabularCellValues? typedCells = flatValues == null ? ExcelDocument.GetTypedTabularCells(rows) : null;
            if (typedCells != null && (typedCells.ColumnCount != columnCount || typedCells.RowCount != rows.RowCount)) typedCells = null;
            int nonEmptyCellCount = 0;
            bool hasDates = false;
            uint? firstDataRow = null;
            uint? lastDataRow = null;

            try {
                if (source.IncludeHeaderRow) {
                    ulong rowFingerprint = DirectRowFingerprintOffset;
                    for (int column = 0; column < columnCount; column++) {
                        int cellSlot = column;
                        uint sharedStringIndex = sharedStrings.Add(rows.GetColumnName(column));
                        if (cachedCellSlotCount != 0) {
                            cellKinds[cellSlot] = (byte)ExcelDirectTabularValueKind.Text;
                            cellPayloads[cellSlot] = sharedStringIndex;
                        }
                        AddDirectCellFingerprint(
                            ref rowFingerprint,
                            ExcelDirectTabularValueKind.Text,
                            sharedStringIndex);
                        IncludeDirectCell(firstColumns, lastColumns, 0, checked((ushort)column));
                        nonEmptyCellCounts[0]++;
                        nonEmptyCellCount++;
                    }
                    if (cachedCellSlotCount == 0) rowFingerprints[0] = rowFingerprint;
                    if (columnCount != 0) {
                        firstDataRow = 0;
                        lastDataRow = 0;
                    }
                }

                bool canCancel = cancellationToken.CanBeCanceled;
                for (int row = 0; row < rows.RowCount; row++) {
                    if (canCancel && (row & 1023) == 0) {
                        cancellationToken.ThrowIfCancellationRequested();
                    }

                    int directRow = row + rowOffset;
                    ulong rowFingerprint = DirectRowFingerprintOffset;
                    object?[]? bufferedRow = flatValues == null
                        && typedCells == null
                        && rows.TryGetBufferedRow(row, out object?[]? candidateRow)
                        && candidateRow?.Length == columnCount
                            ? candidateRow
                            : null;
                    for (int column = 0; column < columnCount; column++) {
                        ExcelDirectTabularValue value = typedCells != null
                            ? typedCells.Normalize((row * columnCount) + column, dateSystem, source.PreserveMissingValues)
                            : ExcelDirectTabularValue.Normalize(
                                flatValues != null
                                    ? flatValues[checked((row * columnCount) + column)]
                                    : bufferedRow != null
                                        ? bufferedRow[column]
                                        : rows.GetValue(row, column),
                                dateSystem,
                                source.PreserveMissingValues);
                        if (value.Kind == ExcelDirectTabularValueKind.Unsupported) {
                            plan = null!;
                            return false;
                        }

                        hasDates |= value.Kind == ExcelDirectTabularValueKind.DateTime;
                        int cellSlot = checked((directRow * columnCount) + column);
                        ulong payload = value.Kind switch {
                            ExcelDirectTabularValueKind.Text => sharedStrings.Add(value.Text ?? string.Empty),
                            ExcelDirectTabularValueKind.Boolean => value.Boolean ? 1UL : 0UL,
                            ExcelDirectTabularValueKind.Number or ExcelDirectTabularValueKind.DateTime => unchecked((ulong)BitConverter.DoubleToInt64Bits(value.Number)),
                            _ => 0UL
                        };
                        if (cachedCellSlotCount != 0) {
                            cellKinds[cellSlot] = (byte)value.Kind;
                            cellPayloads[cellSlot] = payload;
                        }
                        if (cachedCellSlotCount == 0) {
                            AddDirectCellFingerprint(ref rowFingerprint, value.Kind, payload);
                        }
                        if (value.Kind == ExcelDirectTabularValueKind.Empty) {
                            continue;
                        }

                        nonEmptyCellCount++;
                        nonEmptyCellCounts[directRow]++;
                        IncludeDirectCell(firstColumns, lastColumns, directRow, checked((ushort)column));
                        uint dataRow = checked((uint)directRow);
                        firstDataRow = firstDataRow.HasValue ? Math.Min(firstDataRow.Value, dataRow) : dataRow;
                        lastDataRow = lastDataRow.HasValue ? Math.Max(lastDataRow.Value, dataRow) : dataRow;
                    }
                    if (cachedCellSlotCount == 0) rowFingerprints[directRow] = rowFingerprint;
                }

                LegacyXlsDimensions dimensions = totalRows == 0 || columnCount == 0
                    ? default
                    : new LegacyXlsDimensions(0, checked((uint)totalRows), 0, checked((ushort)columnCount));
                if (totalRows != 0 && columnCount != 0) {
                    IncludeDirectCell(firstColumns, lastColumns, 0, 0);
                    IncludeDirectCell(
                        firstColumns,
                        lastColumns,
                        totalRows - 1,
                        checked((ushort)(columnCount - 1)));
                }

                int populatedRowCount = 0;
                for (int row = 0; row < firstColumns.Length; row++) {
                    if (firstColumns[row] != ushort.MaxValue) populatedRowCount++;
                }
                long estimatedCapacity = checked(
                    16_384L
                    + ((long)(nonEmptyCellCount + 2) * 18L)
                    + ((long)populatedRowCount * 22L)
                    + ((long)dimensions.RowBlockCount * 8L)
                    + sharedStrings.EstimatedSerializedBytes);
                int workbookStreamCapacity = estimatedCapacity >= int.MaxValue
                    ? int.MaxValue
                    : checked((int)estimatedCapacity);

                plan = new DirectTabularPlan(
                    totalRows,
                    columnCount,
                    cachedCellSlotCount,
                    cellKinds,
                    cellPayloads,
                    firstColumns,
                    lastColumns,
                    nonEmptyCellCounts,
                    rowFingerprints,
                    dimensions,
                    firstDataRow,
                    lastDataRow,
                    nonEmptyCellCount,
                    populatedRowCount,
                    workbookStreamCapacity,
                    sharedStrings,
                    rows,
                    flatValues,
                    typedCells,
                    rowOffset,
                    source.PreserveMissingValues,
                    dateSystem,
                    hasDates,
                    cancellationToken) { DateColumnWidths = source.DateColumnWidths };
                returnCellCache = false;
                releaseSharedStrings = false;
                return true;
            } finally {
                if (returnCellCache) {
                    ReturnDirectCellCaches(cellKinds, cellPayloads, cachedCellSlotCount);
                }
                if (releaseSharedStrings) {
                    ReleaseDirectSharedStrings(sharedStrings);
                }
            }
        }

        // Like the cell caches, one cleared shared-string workspace is kept for the next direct save, so its
        // dictionary and entry arrays are not allocated again for every workbook.
        private static LegacyXlsDirectSharedStringBuilder? _retainedDirectSharedStrings;

        private static LegacyXlsDirectSharedStringBuilder LeaseDirectSharedStrings() =>
            Interlocked.Exchange(ref _retainedDirectSharedStrings, null) ?? new LegacyXlsDirectSharedStringBuilder();

        /// <summary>Clears the workspace's text before keeping it; a workspace above the reuse bound is dropped.</summary>
        private static void ReleaseDirectSharedStrings(LegacyXlsDirectSharedStringBuilder sharedStrings) {
            if (sharedStrings.ClearForReuse()) {
                Interlocked.CompareExchange(ref _retainedDirectSharedStrings, sharedStrings, null);
            }
        }

        // One cleared set of cell caches is kept for the next save. The shared array pool would release arrays
        // this large under memory pressure and trim them on the finalizer thread, so every save would allocate
        // them again; caches above the bound are left to the garbage collector instead of being retained.
        private const int MaximumRetainedCellSlots = 262_144;
        private static DirectCellCaches? _retainedCellCaches;

        private sealed class DirectCellCaches(byte[] kinds, ulong[] payloads) {
            internal byte[] Kinds { get; } = kinds;
            internal ulong[] Payloads { get; } = payloads;
        }

        private static void RentDirectCellCaches(int slots, out byte[] kinds, out ulong[] payloads) {
            DirectCellCaches? retained = Interlocked.Exchange(ref _retainedCellCaches, null);
            if (retained != null && retained.Kinds.Length >= slots) {
                kinds = retained.Kinds;
                payloads = retained.Payloads;
                return;
            }
            kinds = new byte[slots];
            payloads = new ulong[slots];
        }

        /// <summary>Clears the slots a save used, then keeps the caches for the next save when they are within the bound.</summary>
        private static void ReturnDirectCellCaches(byte[] kinds, ulong[] payloads, int usedSlots) {
            if (kinds.Length == 0 || kinds.Length > MaximumRetainedCellSlots) return;
            Array.Clear(kinds, 0, usedSlots);
            Array.Clear(payloads, 0, usedSlots);
            Interlocked.CompareExchange(ref _retainedCellCaches, new DirectCellCaches(kinds, payloads), null);
        }
        private static void IncludeDirectCell(
            ushort[] firstColumns,
            ushort[] lastColumns,
            int row,
            ushort column) {
            if (firstColumns[row] == ushort.MaxValue) {
                firstColumns[row] = column;
                lastColumns[row] = column;
                return;
            }

            if (column < firstColumns[row]) firstColumns[row] = column;
            if (column > lastColumns[row]) lastColumns[row] = column;
        }

        private const ulong DirectRowFingerprintOffset = 14695981039346656037UL;
        private const ulong DirectRowFingerprintPrime = 1099511628211UL;

        private static void AddDirectCellFingerprint(
            ref ulong fingerprint,
            ExcelDirectTabularValueKind kind,
            ulong payload) {
            fingerprint = unchecked((fingerprint ^ (byte)kind) * DirectRowFingerprintPrime);
            fingerprint = unchecked((fingerprint ^ payload) * DirectRowFingerprintPrime);
        }

        private sealed class DirectTabularPlan : IDisposable {
            private readonly LegacyXlsDirectSharedStringBuilder _sharedStringWorkspace;
            private int _disposed;

            internal DirectTabularPlan(
                int totalRows,
                int columnCount,
                int cellSlotCount,
                byte[] cellKinds,
                ulong[] cellPayloads,
                ushort[] firstColumns,
                ushort[] lastColumns,
                ushort[] nonEmptyCellCounts,
                ulong[] rowFingerprints,
                LegacyXlsDimensions dimensions,
                uint? firstDataRow,
                uint? lastDataRow,
                int nonEmptyCellCount,
                int populatedRowCount,
                int workbookStreamCapacity,
                LegacyXlsDirectSharedStringBuilder sharedStrings,
                IExcelSheetTabularRowSource rows,
                object?[]? flatValues,
                ExcelTabularCellValues? typedCells,
                int rowOffset,
                bool preserveMissingValues,
                ExcelDateSystem dateSystem,
                bool hasDates,
                CancellationToken cancellationToken) {
                TotalRows = totalRows;
                ColumnCount = columnCount;
                CellSlotCount = cellSlotCount;
                CellKinds = cellKinds;
                CellPayloads = cellPayloads;
                FirstColumns = firstColumns;
                LastColumns = lastColumns;
                NonEmptyCellCounts = nonEmptyCellCounts;
                RowFingerprints = rowFingerprints;
                Dimensions = dimensions;
                FirstDataRow = firstDataRow;
                LastDataRow = lastDataRow;
                NonEmptyCellCount = nonEmptyCellCount;
                PopulatedRowCount = populatedRowCount;
                WorkbookStreamCapacity = workbookStreamCapacity;
                _sharedStringWorkspace = sharedStrings;
                // The table borrows the workspace's entry buffer; both are released together on disposal.
                SharedStrings = sharedStrings.Build(reuseEntries: true);
                Rows = rows;
                FlatValues = flatValues;
                TypedCells = typedCells;
                RowOffset = rowOffset;
                PreserveMissingValues = preserveMissingValues;
                DateSystem = dateSystem;
                HasDates = hasDates;
                CancellationToken = cancellationToken;
            }

            internal int TotalRows { get; }
            internal int ColumnCount { get; }
            internal int CellSlotCount { get; }
            internal bool HasCachedCells => CellSlotCount != 0;
            internal byte[] CellKinds { get; }
            internal ulong[] CellPayloads { get; }
            internal ushort[] FirstColumns { get; }
            internal ushort[] LastColumns { get; }
            internal ushort[] NonEmptyCellCounts { get; }
            internal ulong[] RowFingerprints { get; }
            internal LegacyXlsDimensions Dimensions { get; }
            internal uint? FirstDataRow { get; }
            internal uint? LastDataRow { get; }
            internal int NonEmptyCellCount { get; }
            internal int PopulatedRowCount { get; }
            internal int WorkbookStreamCapacity { get; }
            internal LegacyXlsSharedStringTable SharedStrings { get; }
            internal IExcelSheetTabularRowSource Rows { get; }
            internal object?[]? FlatValues { get; }
            internal ExcelTabularCellValues? TypedCells { get; }
            internal int RowOffset { get; }
            internal bool PreserveMissingValues { get; }
            internal ExcelDateSystem DateSystem { get; }
            internal bool HasDates { get; }
            internal ushort DateStyleIndex { get; set; }
            internal double[]? DateColumnWidths { get; init; }
            internal CancellationToken CancellationToken { get; }

            internal void ThrowIfCancellationRequested(int row) {
                if (CancellationToken.CanBeCanceled && (row & 1023) == 0) {
                    CancellationToken.ThrowIfCancellationRequested();
                }
            }

            public void Dispose() {
                if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
                if (CellSlotCount != 0) ReturnDirectCellCaches(CellKinds, CellPayloads, CellSlotCount);
                ReleaseDirectSharedStrings(_sharedStringWorkspace);
            }
        }

        private static void PrepareUncachedDirectRow(
            DirectTabularPlan plan,
            int directRow,
            Span<byte> rowKinds,
            Span<ulong> rowPayloads) {
            plan.ThrowIfCancellationRequested(directRow);
            int firstColumn = int.MaxValue;
            int lastColumn = -1;
            int nonEmptyCellCount = 0;
            ulong rowFingerprint = DirectRowFingerprintOffset;
            int sourceRow = directRow - plan.RowOffset;
            object?[]? bufferedRow = sourceRow >= 0
                && plan.FlatValues == null
                && plan.TypedCells == null
                && plan.Rows.TryGetBufferedRow(sourceRow, out object?[]? candidateRow)
                && candidateRow?.Length == plan.ColumnCount
                    ? candidateRow
                    : null;

            for (int column = 0; column < plan.ColumnCount; column++) {
                ExcelDirectTabularValue value;
                if (sourceRow < 0) {
                    value = ExcelDirectTabularValue.Normalize(plan.Rows.GetColumnName(column));
                } else if (plan.TypedCells != null) {
                    value = plan.TypedCells.Normalize((sourceRow * plan.ColumnCount) + column, plan.DateSystem, plan.PreserveMissingValues);
                } else {
                    object? rawValue = plan.FlatValues != null
                        ? plan.FlatValues[checked((sourceRow * plan.ColumnCount) + column)]
                        : bufferedRow != null
                            ? bufferedRow[column]
                            : plan.Rows.GetValue(sourceRow, column);
                    value = ExcelDirectTabularValue.Normalize(rawValue, plan.DateSystem, plan.PreserveMissingValues);
                }

                if (value.Kind == ExcelDirectTabularValueKind.Unsupported) {
                    throw new InvalidOperationException("The direct XLS tabular source changed after validation.");
                }

                rowKinds[column] = (byte)value.Kind;
                rowPayloads[column] = value.Kind switch {
                    ExcelDirectTabularValueKind.Text => GetValidatedDirectSharedStringIndex(
                        plan.SharedStrings,
                        value.Text ?? string.Empty),
                    ExcelDirectTabularValueKind.Boolean => value.Boolean ? 1UL : 0UL,
                    ExcelDirectTabularValueKind.Number or ExcelDirectTabularValueKind.DateTime => unchecked((ulong)BitConverter.DoubleToInt64Bits(value.Number)),
                    _ => 0UL
                };
                AddDirectCellFingerprint(ref rowFingerprint, value.Kind, rowPayloads[column]);
                if (value.Kind == ExcelDirectTabularValueKind.Empty) continue;

                nonEmptyCellCount++;
                if (firstColumn == int.MaxValue) firstColumn = column;
                lastColumn = column;
            }

            if (directRow == 0 && plan.ColumnCount != 0) {
                firstColumn = Math.Min(firstColumn, 0);
                lastColumn = Math.Max(lastColumn, 0);
            }
            if (directRow == plan.TotalRows - 1 && plan.ColumnCount != 0) {
                firstColumn = Math.Min(firstColumn, plan.ColumnCount - 1);
                lastColumn = Math.Max(lastColumn, plan.ColumnCount - 1);
            }

            ushort expectedFirstColumn = firstColumn == int.MaxValue
                ? ushort.MaxValue
                : checked((ushort)firstColumn);
            ushort expectedLastColumn = lastColumn < 0 ? (ushort)0 : checked((ushort)lastColumn);
            if (nonEmptyCellCount != plan.NonEmptyCellCounts[directRow]
                || expectedFirstColumn != plan.FirstColumns[directRow]
                || expectedLastColumn != plan.LastColumns[directRow]
                || rowFingerprint != plan.RowFingerprints[directRow]) {
                throw new InvalidOperationException("The direct XLS tabular source changed after validation.");
            }
        }

        private static uint GetValidatedDirectSharedStringIndex(
            LegacyXlsSharedStringTable sharedStrings,
            string text) {
            if (sharedStrings.TryGetDirectIndex(text, out uint index)) return index;
            throw new InvalidOperationException("The direct XLS tabular source changed after validation.");
        }

        private static void ValidateUncachedDirectRow(DirectTabularPlan plan, int directRow) {
            Span<byte> rowKinds = stackalloc byte[256];
            Span<ulong> rowPayloads = stackalloc ulong[256];
            PrepareUncachedDirectRow(plan, directRow, rowKinds, rowPayloads);
        }

    }
}
