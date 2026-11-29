using System.Runtime.CompilerServices;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private CellFormatCacheRevision? _cellValueStyleRevision;
        private long _cellValueStyleRevisionNumber;

        private sealed class CellFormatCacheRevision {
            internal static readonly ConditionalWeakTable<object, CellFormatCacheRevision> ByTable = new();
            internal long Number;
        }

        private static CellFormatCacheRevision CellFormatRevision(object table) =>
            CellFormatCacheRevision.ByTable.GetValue(table, static _ => new CellFormatCacheRevision());

        internal static void InvalidateAutomaticCellFormatCaches(object table) => CellFormatRevision(table).Number++;

        private CellFormatCacheRevision? GetCurrentCellFormatCacheRevision() =>
            _excelDocument.GetWorkbookStyleIdentity() is object table ? CellFormatRevision(table) : null;

        /// <summary>Reuses automatic number formats only while their shared base table is unchanged.</summary>
        private uint GetAutomaticNumberFormatStyleIndex(uint baseStyleIndex, bool duration) {
            RefreshAutomaticCellFormatCaches();
            if (baseStyleIndex == 0U) {
                uint? cached = duration ? _cellValueDefaultDurationStyleIndex : _cellValueDefaultDateStyleIndex;
                if (cached.HasValue) return cached.Value;
            } else {
                Dictionary<uint, uint>? indexes = duration ? _cellValueDurationStyleIndexes : _cellValueDateStyleIndexes;
                if (indexes != null && indexes.TryGetValue(baseStyleIndex, out uint cached)) return cached;
            }

            uint index = baseStyleIndex != 0U && HasMatchingTemporalNumberFormat(baseStyleIndex, duration)
                ? baseStyleIndex
                : GetOrCreateBuiltInNumberFormatStyleIndex(baseStyleIndex, duration ? 46U : 14U);
            // Creating the first automatic format can also create the shared format table.
            RefreshAutomaticCellFormatCaches();
            if (duration) {
                if (baseStyleIndex == 0U) _cellValueDefaultDurationStyleIndex = index;
                else (_cellValueDurationStyleIndexes ??= new Dictionary<uint, uint>())[baseStyleIndex] = index;
            } else {
                if (baseStyleIndex == 0U) _cellValueDefaultDateStyleIndex = index;
                else (_cellValueDateStyleIndexes ??= new Dictionary<uint, uint>())[baseStyleIndex] = index;
            }
            return index;
        }

        /// <summary>
        /// Excel keeps a cell's own date format when a date is entered, and its time format for a time, so a
        /// template's <c>yyyy-mm-dd</c> column is not replaced by the built-in short date.
        /// </summary>
        private bool HasMatchingTemporalNumberFormat(uint styleIndex, bool duration) {
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_excelDocument));
            OfficeXmlNode format = ExcelStylesheet.StyleEntry(stylesheet, "cellXfs", "xf", styleIndex);
            if (format.IsNone) return false;
            uint numberFormatId = ReadLayoutUInt32(format, "numFmtId") ?? 0U;
            if (numberFormatId == 0U) return false;
            ExcelSerialDateStyle style = ExcelNumberFormatClassifier.ClassifySerialDateStyle(numberFormatId, ExcelStylesheet.NumberFormatCode(stylesheet, numberFormatId));
            return style == (duration ? ExcelSerialDateStyle.Time : ExcelSerialDateStyle.Calendar);
        }

        /// <summary>Discards automatic date/time formats after a shared format replacement or rollback.</summary>
        private void RefreshAutomaticCellFormatCaches() {
            CellFormatCacheRevision? revision = GetCurrentCellFormatCacheRevision();
            long number = revision?.Number ?? 0;
            if (ReferenceEquals(_cellValueStyleRevision, revision) && _cellValueStyleRevisionNumber == number) return;
            _cellValueStyleRevision = revision;
            _cellValueStyleRevisionNumber = number;
            _cellValueDateStyleIndexes = null;
            _cellValueDurationStyleIndexes = null;
            _cellValueDefaultDateStyleIndex = null;
            _cellValueDefaultDurationStyleIndex = null;
        }

    }
}
