namespace OfficeIMO.Excel.Xlsb.Write;

internal static partial class XlsbWorksheetPartWriter {
    /// <summary>Streams the cell table; the optional BrtWsDim is omitted for an unknown-length source.</summary>
    internal sealed class StreamingRowSink : ExcelTabularRowSink {
        private readonly XlsbDirectRecordWriter _writer;
        private readonly int _columns;
        private readonly ExcelStreamingFormulas _formulas;

        internal StreamingRowSink(Stream output, int columns, double[]? dateColumnWidths, ExcelStreamingFormulas formulas) {
            _formulas = formulas;
            _columns = columns;
            _writer = new XlsbDirectRecordWriter(output);
            _writer.WriteRecord(129); // BrtBeginSheet
            WriteDirectColumnWidths(_writer, dateColumnWidths);
            _writer.WriteRecord(BrtBeginSheetData);
        }

        internal override void BeginRow(int oneBasedRow) =>
            WriteDirectRowHeader(_writer, oneBasedRow - 1, _columns);
        internal override void EndRow() { }
        internal override void WriteText(string value) {
            CoerceValueHelper.ValidateSharedStringLength(value, nameof(value));
            _writer.WriteTextCell(BrtCellSt, Column, value);
        }
        internal override void WriteNumber(double value) => _writer.WriteNumberCell(BrtCellReal, Column, value, Style);
        internal override void WriteBoolean(bool value) => _writer.WriteBooleanCell(BrtCellBool, Column, value);
        internal override void WriteBlank() {
            _writer.WriteHeader(BrtCellBlank, 8);
            _writer.WriteUInt32(checked((uint)Column));
            _writer.WriteUInt32(Style);
        }
        internal override byte[]? EncodeFormula(string formula, int row, int column) {
            if (!_formulas.TryEncode(formula, row, column, out byte[] encoded, out _)) return null;
            encoded[0] |= 2; // fAlwaysCalc: the result is empty until Excel calculates the formula.
            return encoded;
        }
        internal override void WriteFormula(byte[] encoded) {
            _writer.WriteHeader(BrtFmlaString, checked(12 + encoded.Length));
            _writer.WriteUInt32(checked((uint)Column));
            _writer.WriteUInt32(Style);
            _writer.WriteUInt32(0U); // empty result text
            _writer.WriteBytes(encoded);
        }
        internal override void Complete() {
            _writer.WriteRecord(BrtEndSheetData);
            _writer.WriteRecord(BrtEndSheet);
            _writer.Flush();
        }
        public override void Dispose() => _writer.Dispose();
    }
}
