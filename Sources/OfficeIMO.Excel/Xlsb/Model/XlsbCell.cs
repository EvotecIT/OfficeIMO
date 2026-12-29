namespace OfficeIMO.Excel.Xlsb.Model {
    internal sealed class XlsbCell {
        internal XlsbCell(int row, int column, XlsbCellValueKind kind, object? value, uint styleIndex) {
            Row = row;
            Column = column;
            Kind = kind;
            Value = value;
            StyleIndex = styleIndex;
        }

        internal int Row { get; }

        internal int Column { get; }

        internal XlsbCellValueKind Kind { get; }

        internal object? Value { get; }

        internal uint StyleIndex { get; }

        internal string? FormulaText { get; set; }

        /// <summary>Formatting runs of rich cell text, or null for plain text.</summary>
        internal XlsbTextRun[]? TextRuns { get; set; }

        /// <summary>Whether BrtCellMeta marks this cell as the anchor of a dynamic array.</summary>
        internal bool IsDynamicArray { get; set; }

        /// <summary>The one-based position in <see cref="XlsbWorkbook.CarriedRichValues"/> or else <see cref="XlsbWorkbook.RichErrors"/> of what the cell shows instead of the stored value; 0 for none.</summary>
        internal uint RichValueIndex { get; set; }

        internal byte[]? FormulaBytes { get; set; }

        /// <summary>Gets the complete formula payload following the cached result, including flags and extra data.</summary>
        internal byte[]? FormulaPayloadBytes { get; set; }

        /// <summary>Gets whether the formula has an empty result and is marked to be calculated, as one saved without a result is.</summary>
        internal bool AwaitsCalculation => Value is "" && FormulaPayloadBytes is { Length: > 0 } payload && (payload[0] & 0x02) != 0;

        /// <summary>Gets the original BIFF12 cell record type for preservation-aware rewriting.</summary>
        internal int SourceRecordType { get; set; }

        /// <summary>Gets the original BIFF12 cell record payload for preservation-aware rewriting.</summary>
        internal byte[]? SourceRecordData { get; set; }
    }
}
