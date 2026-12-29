namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        /// <summary>
        /// Enumerates cells from the indexed UTF-8 worksheet source used by the tabular readers.
        /// A worksheet that source declines keeps the XML reader route.
        /// </summary>
        private bool TryCreateEnumerateCellsUtf8Source(
            CancellationToken ct,
            out ExcelUtf8RangeRowSource? source,
            out int firstRow,
            out int lastRow,
            out int firstOrdinal,
            out int lastOrdinal,
            out int declaredFirstColumn) {
            source = null;
            firstRow = lastRow = firstOrdinal = lastOrdinal = declaredFirstColumn = 0;
            if (_opt.CellValueConverter != null
                || !ReferenceEquals(_opt.Culture, System.Globalization.CultureInfo.InvariantCulture)) {
                return false;
            }

            try {
                if (!ExcelUtf8RangeRowSource.TryCreateForUsedRange(this, ct, out source, out declaredFirstColumn)) return false;
            } catch (Exception ex) when (ex is NotSupportedException or InvalidDataException or System.Xml.XmlException or FormatException) {
                // Shared-formula followers, invalid references and malformed XML keep the XML
                // route, which reports them the way cell enumeration always has.
                source = null;
                return false;
            }

            if (!source!.TryGetUsedBounds(out firstRow, out int firstColumn, out lastRow, out int lastColumn)) {
                source.Dispose();
                source = null;
                return false;
            }

            if (!source.CellsFitWithinRange || firstColumn < declaredFirstColumn) {
                // A worksheet without a dimension is proposed from its first row; a later row that starts further
                // left falls outside it. The scan still found the real bounds, so index exactly those.
                source.Dispose();
                source = null;
                if (!TryCreateEnumerateCellsUtf8Source(firstRow, lastRow, firstColumn, lastColumn, ct, out source)) return false;
                declaredFirstColumn = firstColumn;
            }

            firstOrdinal = firstColumn - declaredFirstColumn;
            lastOrdinal = lastColumn - declaredFirstColumn;
            return true;
        }

        private bool TryCreateEnumerateCellsUtf8Source(
            int firstRow,
            int lastRow,
            int firstColumn,
            int lastColumn,
            CancellationToken ct,
            out ExcelUtf8RangeRowSource? source) {
            source = null;
            try {
                if (!ExcelUtf8RangeRowSource.TryCreate(this, firstRow, lastRow, firstColumn, lastColumn - firstColumn + 1, ct, out source)) return false;
            } catch (Exception ex) when (ex is NotSupportedException or InvalidDataException or System.Xml.XmlException or FormatException) {
                source = null;
                return false;
            }
            if (source!.CellsFitWithinRange) return true;
            source.Dispose();
            source = null;
            return false;
        }

        private IEnumerable<ExcelCellValueInfo> EnumerateCellsUtf8(
            ExcelUtf8RangeRowSource source,
            int firstRow,
            int lastRow,
            int firstOrdinal,
            int lastOrdinal,
            int declaredFirstColumn,
            CancellationToken ct) {
            long returned = 0;
            bool declined = false;
            using (source) {
                bool canCancel = ct.CanBeCanceled;
                for (int row = firstRow; row <= lastRow; row++) {
                    if (canCancel) ct.ThrowIfCancellationRequested();
                    if (!TrySelectRowOrDecline(source, row, ct, out declined)) {
                        if (declined) break;
                        continue;
                    }

                    for (int ordinal = source.NextPresentOrdinal(firstOrdinal, lastOrdinal); ordinal >= 0;
                         ordinal = source.NextPresentOrdinal(ordinal + 1, lastOrdinal)) {
                        if (source.TryReadCellValue(ordinal, out object? value)) {
                            returned++;
                            yield return new ExcelCellValueInfo(row, ordinal + declaredFirstColumn, value);
                        }
                    }
                }
                if (!declined) TrySelectRowOrDecline(source, row: null, ct, out declined);
            }

            if (!declined) yield break;
            // Content behind the rows returned so far needs the XML reader, which goes on after the same cells.
            // Those all lie within the declared dimension. Single-pass reading returns a row before it reports a
            // cell outside the dimension, so such a cell comes now.
            int firstColumn = declaredFirstColumn + firstOrdinal, lastColumn = declaredFirstColumn + lastOrdinal;
            foreach (ExcelCellValueInfo cell in EnumerateCellsXmlFast(ct)) {
                if (returned > 0 && cell.Row >= firstRow && cell.Row <= lastRow
                    && cell.Column >= firstColumn && cell.Column <= lastColumn) returned--;
                else yield return cell;
            }
        }

        /// <summary>
        /// Selects a row, or checks the rest of the worksheet when <paramref name="row"/> is null. A large worksheet is
        /// checked while its rows are read, so it can turn out to need the XML reader after some were returned.
        /// </summary>
        private static bool TrySelectRowOrDecline(ExcelUtf8RangeRowSource source, int? row, CancellationToken ct, out bool declined) {
            declined = false;
            try {
                if (row is int index) return source.SelectRow(index, ct, ct);
                source.CompleteStreaming(ct);
            } catch (Exception exception) when (IsDeclinedByUtf8Source(exception)) {
                declined = true;
            }
            return false;
        }

        /// <summary>Failures after which the XML reader takes the worksheet and reports what is wrong with it.</summary>
        private static bool IsDeclinedByUtf8Source(Exception exception) =>
            exception is NotSupportedException or InvalidDataException or System.Xml.XmlException or FormatException
                or ExcelUtf8RangeRowSource.RowBatchHandoverException && !ExcelReadLimitFailure.Is(exception);
    }
}
