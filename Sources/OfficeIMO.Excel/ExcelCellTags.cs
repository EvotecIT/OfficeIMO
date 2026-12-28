using System.Text;

namespace OfficeIMO.Excel {
    /// <summary>
    /// The tags of a cell as spreadsheet writers write them. Used as a struct type argument, so the usual tags without a
    /// prefix stay constants in the code that compares them.
    /// </summary>
    internal interface IExcelCellTags {
        /// <summary>The bytes the prefix adds to each tag.</summary>
        int PrefixLength { get; }
        ReadOnlySpan<byte> CellOpen { get; }
        ReadOnlySpan<byte> CellClose { get; }
        ReadOnlySpan<byte> FormulaOpen { get; }
        ReadOnlySpan<byte> FormulaClose { get; }
        ReadOnlySpan<byte> ValueOpen { get; }
        ReadOnlySpan<byte> ValueClose { get; }
    }

    internal readonly struct ExcelUnprefixedCellTags : IExcelCellTags {
        public int PrefixLength => 0;
        public ReadOnlySpan<byte> CellOpen => "<c r=\""u8;
        public ReadOnlySpan<byte> CellClose => "</c>"u8;
        public ReadOnlySpan<byte> FormulaOpen => "<f>"u8;
        public ReadOnlySpan<byte> FormulaClose => "</f>"u8;
        public ReadOnlySpan<byte> ValueOpen => "<v>"u8;
        public ReadOnlySpan<byte> ValueClose => "</v>"u8;
    }

    /// <summary>The tags of a sheet that prefixes the spreadsheet namespace, as ClosedXML and the Open XML SDK do.</summary>
    internal readonly struct ExcelPrefixedCellTags : IExcelCellTags {
        private readonly byte[] _cellOpen, _cellClose, _formulaOpen, _formulaClose, _valueOpen, _valueClose;

        internal ExcelPrefixedCellTags(string prefix) {
            Prefix = prefix;
            PrefixLength = Encoding.UTF8.GetByteCount(prefix) + 1;
            _cellOpen = Encoding.UTF8.GetBytes("<" + prefix + ":c r=\"");
            _cellClose = Encoding.UTF8.GetBytes("</" + prefix + ":c>");
            _formulaOpen = Encoding.UTF8.GetBytes("<" + prefix + ":f>");
            _formulaClose = Encoding.UTF8.GetBytes("</" + prefix + ":f>");
            _valueOpen = Encoding.UTF8.GetBytes("<" + prefix + ":v>");
            _valueClose = Encoding.UTF8.GetBytes("</" + prefix + ":v>");
        }

        /// <summary>The prefix, or null in a default instance.</summary>
        internal string? Prefix { get; }
        public int PrefixLength { get; }
        public ReadOnlySpan<byte> CellOpen => _cellOpen;
        public ReadOnlySpan<byte> CellClose => _cellClose;
        public ReadOnlySpan<byte> FormulaOpen => _formulaOpen;
        public ReadOnlySpan<byte> FormulaClose => _formulaClose;
        public ReadOnlySpan<byte> ValueOpen => _valueOpen;
        public ReadOnlySpan<byte> ValueClose => _valueClose;
    }
}
