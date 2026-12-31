namespace OfficeIMO.Excel {
    /// <summary>The <c>t</c> attribute of a stored cell; <see cref="Absent"/> leaves it out.</summary>
    internal enum ExcelStoredCellType : byte {
        Absent,
        SharedString,
        String,
        Number,
        Boolean,
        Error,
        /// <summary>Plain text kept in the cell's own <c>is</c> element, with nothing beside its one <c>t</c> element.</summary>
        InlineString
    }

    /// <summary>
    /// A cell kept outside the DOM: its column, style, <c>t</c> attribute and value text. A formula cell keeps its
    /// formula text instead, with no type, value or formula attributes; it reads as a cell without a value.
    /// </summary>
    /// <remarks>
    /// A value whose text is the invariant spelling of its number is kept as the number, which costs no string; its text is
    /// spelled when asked for. Column, style and flags share eight bytes, so a cell takes 24 bytes.
    /// </remarks>
    internal struct ExcelStoredCell {
        private const byte TypeMask = 0x07;
        private const byte HasStyleFlag = 0x08;
        private const byte HasValueFlag = 0x10;
        private const byte HasFormulaFlag = 0x20;
        private const byte HasNumberFlag = 0x40;
        private const byte PreservesSpaceFlag = 0x80;

        internal ExcelStoredCell(int column, uint style, bool hasStyle, ExcelStoredCellType type, string? value) {
            _column = checked((ushort)column);
            Style = style;
            Kind = (byte)((byte)type | (hasStyle ? HasStyleFlag : 0) | (value != null ? HasValueFlag : 0));
            _text = value;
            _number = 0D;
        }

        /// <summary>A cell whose value text is <see cref="InvariantNumberText.Get(double)"/> of a finite <paramref name="number"/>.</summary>
        internal ExcelStoredCell(int column, uint style, bool hasStyle, ExcelStoredCellType type, double number) {
            _column = checked((ushort)column);
            Style = style;
            Kind = (byte)((byte)type | (hasStyle ? HasStyleFlag : 0) | HasValueFlag | HasNumberFlag);
            _text = null;
            // Negative zero is spelled 0, so it reads back as zero.
            _number = number == 0D ? 0D : number;
        }

        private ExcelStoredCell(int column, uint style, byte kind, string? text, double number) {
            _column = checked((ushort)column);
            Style = style;
            Kind = kind;
            _text = text;
            _number = number;
        }

        /// <summary>A cell holding only a formula: <c>&lt;c r s&gt;&lt;f&gt;text&lt;/f&gt;&lt;/c&gt;</c>.</summary>
        internal static ExcelStoredCell Formula(int column, uint style, bool hasStyle, string text) =>
            new ExcelStoredCell(column, style, (byte)(HasFormulaFlag | (hasStyle ? HasStyleFlag : 0)), text, 0D);

        /// <summary>A cell holding only <c>&lt;is&gt;&lt;t&gt;text&lt;/t&gt;&lt;/is&gt;</c>; <paramref name="preservesSpace"/> keeps the <c>xml:space</c> attribute of <c>t</c>.</summary>
        internal static ExcelStoredCell Inline(int column, uint style, bool hasStyle, string text, bool preservesSpace) =>
            new ExcelStoredCell(column, style, (byte)((byte)ExcelStoredCellType.InlineString | HasValueFlag
                | (hasStyle ? HasStyleFlag : 0) | (preservesSpace ? PreservesSpaceFlag : 0)), text, 0D);

        private readonly string? _text;
        private readonly double _number;
        internal uint Style;
        private ushort _column;
        internal byte Kind;

        internal int Column {
            readonly get => _column;
            set => _column = checked((ushort)value);
        }

        /// <summary>The value text, or the text of an inline string, as the XML spells it; a formula cell has none.</summary>
        internal readonly string? Value => (Kind & (HasFormulaFlag | HasNumberFlag)) == 0 ? _text
            : HasFormula ? null : InvariantNumberText.Get(_number);

        /// <summary>Gets the number behind <see cref="Value"/> when the cell keeps it as one; its text is the number's invariant spelling.</summary>
        internal readonly bool TryGetNumber(out double number) {
            number = _number;
            return (Kind & HasNumberFlag) != 0;
        }

        internal readonly string? FormulaText => HasFormula ? _text : null;

        internal readonly ExcelStoredCellType Type => (ExcelStoredCellType)(Kind & TypeMask);

        /// <summary>Whether <see cref="Value"/> is cell text, whose <c>_xHHHH_</c> escapes a reader decodes.</summary>
        internal readonly bool IsEscapedText => Type is ExcelStoredCellType.String or ExcelStoredCellType.InlineString;

        internal readonly bool PreservesSpace => (Kind & PreservesSpaceFlag) != 0;

        internal readonly bool HasStyle => (Kind & HasStyleFlag) != 0;

        internal readonly bool HasValue => (Kind & HasValueFlag) != 0;

        internal readonly bool HasFormula => (Kind & HasFormulaFlag) != 0;

        /// <summary>The same cell with another style.</summary>
        internal readonly ExcelStoredCell WithStyle(uint style, bool hasStyle) =>
            new ExcelStoredCell(Column, style, (byte)((Kind & ~HasStyleFlag) | (hasStyle ? HasStyleFlag : 0)), _text, _number);

        /// <summary>A value cell written with an explicit <c>t</c> attribute, as shared strings, text, numbers, booleans and errors are.</summary>
        internal static ExcelStoredCell Create(int column, uint? style, ExcelCellValueType type, string? value) => type switch {
            ExcelCellValueType.SharedString => new ExcelStoredCell(column, style ?? 0U, style.HasValue, ExcelStoredCellType.SharedString, value),
            ExcelCellValueType.String => new ExcelStoredCell(column, style ?? 0U, style.HasValue, ExcelStoredCellType.String, value),
            ExcelCellValueType.Number => new ExcelStoredCell(column, style ?? 0U, style.HasValue, ExcelStoredCellType.Number, value),
            ExcelCellValueType.Boolean => new ExcelStoredCell(column, style ?? 0U, style.HasValue, ExcelStoredCellType.Boolean, value),
            ExcelCellValueType.Error => new ExcelStoredCell(column, style ?? 0U, style.HasValue, ExcelStoredCellType.Error, value),
            _ => throw new ArgumentOutOfRangeException(nameof(type), type, "The cell type needs markup.")
        };

        private static readonly string[] TypeNames = { string.Empty, "s", "str", "n", "b", "e", "inlineStr" };

        internal readonly ExcelCellValueType? ValueType => Type switch {
            ExcelStoredCellType.SharedString => ExcelCellValueType.SharedString,
            ExcelStoredCellType.String => ExcelCellValueType.String,
            ExcelStoredCellType.Number => ExcelCellValueType.Number,
            ExcelStoredCellType.Boolean => ExcelCellValueType.Boolean,
            ExcelStoredCellType.Error => ExcelCellValueType.Error,
            ExcelStoredCellType.InlineString => ExcelCellValueType.InlineString,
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
