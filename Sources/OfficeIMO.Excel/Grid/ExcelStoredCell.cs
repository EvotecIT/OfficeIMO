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

    /// <summary>A plain cell kept outside the DOM: its column, style, <c>t</c> attribute and value text.</summary>
    internal struct ExcelStoredCell {
        private const byte TypeMask = 0x07;
        private const byte HasStyleFlag = 0x08;
        private const byte HasValueFlag = 0x10;

        internal ExcelStoredCell(int column, uint style, bool hasStyle, ExcelStoredCellType type, string? value) {
            Column = column;
            Style = style;
            Kind = (byte)((byte)type | (hasStyle ? HasStyleFlag : 0) | (value != null ? HasValueFlag : 0));
            Value = value;
        }

        internal int Column;
        internal uint Style;
        internal byte Kind;
        internal string? Value;

        internal ExcelStoredCellType Type => (ExcelStoredCellType)(Kind & TypeMask);

        internal bool HasStyle => (Kind & HasStyleFlag) != 0;

        internal bool HasValue => (Kind & HasValueFlag) != 0;
        private static readonly string[] TypeNames = { string.Empty, "s", "str", "n", "b", "e" };

        internal ExcelCellValueType? ValueType => Type switch {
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
