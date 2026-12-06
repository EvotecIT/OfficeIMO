namespace OfficeIMO.Excel {
    /// <summary>The <c>t</c> attribute of a stored cell; <see cref="Absent"/> leaves it out.</summary>
    internal enum ExcelStoredCellType : byte {
        Absent,
        SharedString,
        String,
        Number,
        Boolean,
        Error
    }

    /// <summary>
    /// A cell kept outside the DOM: its column, style, <c>t</c> attribute and value text. A formula cell keeps its
    /// formula text instead, with no type, value or formula attributes; it reads as a cell without a value.
    /// </summary>
    internal struct ExcelStoredCell {
        private const byte TypeMask = 0x07;
        private const byte HasStyleFlag = 0x08;
        private const byte HasValueFlag = 0x10;
        private const byte HasFormulaFlag = 0x20;

        internal ExcelStoredCell(int column, uint style, bool hasStyle, ExcelStoredCellType type, string? value) {
            Column = column;
            Style = style;
            Kind = (byte)((byte)type | (hasStyle ? HasStyleFlag : 0) | (value != null ? HasValueFlag : 0));
            _text = value;
        }

        private ExcelStoredCell(int column, uint style, byte kind, string? text) {
            Column = column;
            Style = style;
            Kind = kind;
            _text = text;
        }

        /// <summary>A cell holding only a formula: <c>&lt;c r s&gt;&lt;f&gt;text&lt;/f&gt;&lt;/c&gt;</c>.</summary>
        internal static ExcelStoredCell Formula(int column, uint style, bool hasStyle, string text) =>
            new ExcelStoredCell(column, style, (byte)(HasFormulaFlag | (hasStyle ? HasStyleFlag : 0)), text);

        internal int Column;
        internal uint Style;
        internal byte Kind;
        private string? _text;

        /// <summary>The value text; a formula cell has none.</summary>
        internal readonly string? Value => HasFormula ? null : _text;

        internal readonly string? FormulaText => HasFormula ? _text : null;

        internal readonly ExcelStoredCellType Type => (ExcelStoredCellType)(Kind & TypeMask);

        internal readonly bool HasStyle => (Kind & HasStyleFlag) != 0;

        internal readonly bool HasValue => (Kind & HasValueFlag) != 0;

        internal readonly bool HasFormula => (Kind & HasFormulaFlag) != 0;

        /// <summary>The same cell with another style.</summary>
        internal readonly ExcelStoredCell WithStyle(uint style, bool hasStyle) =>
            new ExcelStoredCell(Column, style, (byte)((Kind & ~HasStyleFlag) | (hasStyle ? HasStyleFlag : 0)), _text);
        private static readonly string[] TypeNames = { string.Empty, "s", "str", "n", "b", "e" };

        internal readonly ExcelCellValueType? ValueType => Type switch {
            ExcelStoredCellType.SharedString => ExcelCellValueType.SharedString,
            ExcelStoredCellType.String => ExcelCellValueType.String,
            ExcelStoredCellType.Number => ExcelCellValueType.Number,
            ExcelStoredCellType.Boolean => ExcelCellValueType.Boolean,
            ExcelStoredCellType.Error => ExcelCellValueType.Error,
            _ => null
        };

        internal static string TypeName(ExcelStoredCellType type) => TypeNames[(int)type];

        internal static bool TryGetType(string? name, out ExcelStoredCellType type) {
            for (int index = 1; index < TypeNames.Length; index++) {
                if (string.Equals(TypeNames[index], name, StringComparison.Ordinal)) {
                    type = (ExcelStoredCellType)index;
                    return true;
                }
            }
            type = ExcelStoredCellType.Absent;
            return name == null;
        }
    }
}
