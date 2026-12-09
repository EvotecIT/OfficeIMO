using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Names the authored object a paint finding belongs to. A table cell's name is formatted only when a finding
    /// is reported, since most cells report none.
    /// </summary>
    private readonly struct PaintDiagnosticSource {
        private readonly string? _name;
        private readonly int _row, _column;

        private PaintDiagnosticSource(string? name, int row, int column) {
            _name = name;
            _row = row;
            _column = column;
        }

        public static implicit operator PaintDiagnosticSource(string name) => new(name, 0, 0);

        internal static PaintDiagnosticSource TableCell(int row, int column) => new(null, row, column);

        public override string ToString() => _name ??
            "PdfTableCell[" + _row.ToString(CultureInfo.InvariantCulture) + "," + _column.ToString(CultureInfo.InvariantCulture) + "]";
    }
}
