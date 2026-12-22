using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    internal readonly struct DirectFormulaCellValue {
        internal DirectFormulaCellValue(string formula, string? formulaXml = null, string? cachedValue = null, bool calculateCell = false) {
            Formula = formula;
            FormulaXml = formulaXml;
            CachedValue = cachedValue;
            CalculateCell = calculateCell;
        }

        internal string Formula { get; }

        internal string? FormulaXml { get; }

        internal string? CachedValue { get; }

        /// <summary>Whether Excel calculates the cell when it opens the workbook, as after a structural edit.</summary>
        internal bool CalculateCell { get; }

        public override string ToString() => Formula;
    }

    internal readonly struct DirectTypedCellValue {
        internal DirectTypedCellValue(string dataType, string? value, string? inlineStringXml = null) {
            DataType = dataType;
            Value = value;
            InlineStringXml = inlineStringXml;
        }

        internal string DataType { get; }

        internal string? Value { get; }

        internal string? InlineStringXml { get; }
    }

    public partial class ExcelSheet {
        internal const int CellValuePlainStringPromotionSharedStringCount = 4096;
        private const int CellValueSharedStringIndexCacheLimit = 256;
        internal const int PendingDirectCellValueMinimumCellCount = 128;
        private static readonly bool EnablePendingDirectCellValueBuffer = true;
        private static readonly bool MirrorPendingDirectCellValueBufferToWorksheet = false;
        private static readonly DateTime CellValueExcelMinimumSupportedDate = DateTime.FromOADate(2d);
        private Dictionary<uint, uint>? _cellValueDateStyleIndexes;
        private Dictionary<uint, uint>? _cellValueDurationStyleIndexes;
        private Dictionary<string, CellValueSharedStringIndexCacheEntry>? _cellValueSharedStringIndexCache;
        private OfficeXmlNode _cellValueSharedStringTable;
        private uint? _cellValueDefaultDateStyleIndex;
        private uint? _cellValueDefaultDurationStyleIndex;
        private ExcelCellValueBuffer? _pendingCellValueDirectSaveBuffer;
        private int _pendingCellValueDirectSaveThreadId;
        private bool _disablePendingCellValueDirectSaveBuffer;
        private bool _materializingPendingCellValueDirectSaveBuffer;
        private bool _hasCellValueDomWrites;
        private ExcelGridCell? _styleScratchCell;
    }
}
