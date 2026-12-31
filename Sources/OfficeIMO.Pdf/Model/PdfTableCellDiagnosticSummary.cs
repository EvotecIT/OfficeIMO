namespace OfficeIMO.Pdf;

/// <summary>The source cell a table cell diagnostic belongs to, such as a worksheet cell.</summary>
internal readonly struct PdfTableCellDiagnosticAddress {
    internal PdfTableCellDiagnosticAddress(string scope, int row, int column) {
        Scope = scope ?? string.Empty;
        Row = row;
        Column = column;
    }

    /// <summary>The grid the cell belongs to, such as a worksheet name.</summary>
    internal string Scope { get; }

    /// <summary>One-based source row.</summary>
    internal int Row { get; }

    /// <summary>One-based source column.</summary>
    internal int Column { get; }
}

/// <summary>One summarized finding: a contiguous rectangle of source cells that share a code.</summary>
internal sealed class PdfTableCellDiagnosticRange {
    internal PdfTableCellDiagnosticRange(string code, string scope, int firstRow, int firstColumn, int lastRow, int lastColumn,
        int cellCount, IReadOnlyList<(int Row, int Column)> samples, string firstMessage,
        PdfLayoutDiagnosticKind kind, OfficeDiagnosticSeverity severity) {
        Code = code; Scope = scope; FirstRow = firstRow; FirstColumn = firstColumn; LastRow = lastRow; LastColumn = lastColumn;
        CellCount = cellCount; Samples = samples; FirstMessage = firstMessage; Kind = kind; Severity = severity;
    }

    internal string Code { get; }
    internal string Scope { get; }
    internal int FirstRow { get; }
    internal int FirstColumn { get; }
    internal int LastRow { get; }
    internal int LastColumn { get; }
    internal int CellCount { get; }
    internal IReadOnlyList<(int Row, int Column)> Samples { get; }
    internal string FirstMessage { get; }
    internal PdfLayoutDiagnosticKind Kind { get; }
    internal OfficeDiagnosticSeverity Severity { get; }
}

/// <summary>
/// Collects clipped table cell findings by source cell and reports each code once per contiguous rectangle of
/// cells, instead of once per cell. The owning converter formats the reported ranges.
/// </summary>
internal abstract class PdfTableCellDiagnosticSummary {
    internal const int SampleCount = 3;

    /// <summary>The findings of accepted layouts.</summary>
    internal PdfTableCellDiagnosticFindings Findings { get; } = new();

    /// <summary>Codes whose per-cell occurrences this summary replaces.</summary>
    internal static bool Summarizes(string code) =>
        string.Equals(code, "table-cell-content-clipped", StringComparison.Ordinal)
        || string.Equals(code, "table-cell-paint-clipped", StringComparison.Ordinal)
        || string.Equals(code, "table-cell-canvas-clip-paint-clipped", StringComparison.Ordinal);

    /// <summary>Returns the collected findings as ranges and starts over, so a later write reports its own findings.</summary>
    internal IReadOnlyList<PdfTableCellDiagnosticRange> Complete() {
        var ranges = new List<PdfTableCellDiagnosticRange>();
        foreach (PdfTableCellDiagnosticFindings.Group group in Findings.Groups) {
            // Ranges are reported in reading order of their first cell.
            foreach (var rectangle in CreateRectangles(group.Cells).OrderBy(item => item.FirstRow).ThenBy(item => item.FirstColumn)) {
                // Rectangles are filled, so the first cells in reading order are the samples.
                var samples = new List<(int Row, int Column)>(SampleCount);
                for (int row = rectangle.FirstRow; row <= rectangle.LastRow && samples.Count < SampleCount; row++)
                    for (int column = rectangle.FirstColumn; column <= rectangle.LastColumn && samples.Count < SampleCount; column++)
                        samples.Add((row, column));
                ranges.Add(new PdfTableCellDiagnosticRange(group.Code, group.Scope, rectangle.FirstRow, rectangle.FirstColumn,
                    rectangle.LastRow, rectangle.LastColumn, rectangle.Count, samples, group.Messages[samples[0]], group.Kind, group.Severity));
            }
        }
        Findings.Clear();
        return ranges;
    }

    /// <summary>Text that names a range for the report's location.</summary>
    internal abstract string FormatSource(PdfTableCellDiagnosticRange range);

    /// <summary>Text that tells the reader what happened in the range.</summary>
    internal abstract string FormatMessage(PdfTableCellDiagnosticRange range);

    /// <summary>
    /// Splits cells into rectangles: runs of consecutive rows within a column, then neighbouring columns with
    /// the same run joined into one rectangle. Every cell belongs to exactly one rectangle.
    /// </summary>
    internal static IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn, int Count)> CreateRectangles(
        IEnumerable<(int Row, int Column)> cells) {
        var runs = new List<(int Column, int FirstRow, int LastRow)>();
        foreach (var column in cells.GroupBy(cell => cell.Column).OrderBy(group => group.Key)) {
            int start = -1, previous = -1;
            foreach (int row in column.Select(cell => cell.Row).OrderBy(row => row)) {
                if (start >= 0 && row == previous + 1) { previous = row; continue; }
                if (start >= 0) runs.Add((column.Key, start, previous));
                start = previous = row;
            }
            if (start >= 0) runs.Add((column.Key, start, previous));
        }
        var rectangles = new List<(int FirstRow, int FirstColumn, int LastRow, int LastColumn, int Count)>();
        // Open rectangles keyed by row span; a run extends one only from the immediately preceding column.
        var open = new Dictionary<(int FirstRow, int LastRow), int>();
        int currentColumn = int.MinValue;
        var next = new Dictionary<(int FirstRow, int LastRow), int>();
        foreach (var run in runs) {
            if (run.Column != currentColumn) {
                bool adjacent = run.Column == currentColumn + 1;
                open = adjacent ? next : new Dictionary<(int, int), int>();
                next = new Dictionary<(int, int), int>();
                currentColumn = run.Column;
            }
            var span = (run.FirstRow, run.LastRow);
            int rows = run.LastRow - run.FirstRow + 1;
            if (open.TryGetValue(span, out int index)) {
                var rectangle = rectangles[index];
                rectangles[index] = (rectangle.FirstRow, rectangle.FirstColumn, rectangle.LastRow, run.Column, rectangle.Count + rows);
                next[span] = index;
            } else {
                rectangles.Add((run.FirstRow, run.Column, run.LastRow, run.Column, rows));
                next[span] = rectangles.Count - 1;
            }
        }
        return rectangles;
    }
}

/// <summary>Clipped table cells by code and scope. A long table can clip a cell in every row, so a cell costs little more than its place.</summary>
internal sealed class PdfTableCellDiagnosticFindings {
    private readonly Dictionary<(string Code, string Scope), Group> _groups = new();
    private readonly List<Group> _order = new();

    /// <summary>The findings by code and scope, in the order these were first seen.</summary>
    internal IReadOnlyList<Group> Groups => _order;

    internal void Record(string code, PdfTableCellDiagnosticAddress address, string? message,
        PdfLayoutDiagnosticKind kind, OfficeDiagnosticSeverity severity) {
        if (!_groups.TryGetValue((code, address.Scope), out Group? group)) {
            group = new Group(code, address.Scope, kind, severity);
            _groups.Add((code, address.Scope), group);
            _order.Add(group);
        }
        // The first report for a cell is its finding; a later pass over the same cell adds nothing.
        if (!group.Cells.Add((address.Row, address.Column))) return;
        // A range quotes its first cell, which has no clipped cell above it.
        if (message != null && !group.Cells.Contains((address.Row - 1, address.Column))) group.Messages.Add((address.Row, address.Column), message);
    }

    /// <summary>Adds these findings to others in the order they were recorded.</summary>
    internal void AddTo(PdfTableCellDiagnosticFindings target) {
        foreach (Group group in _order)
            foreach ((int Row, int Column) cell in group.Cells)
                target.Record(group.Code, new PdfTableCellDiagnosticAddress(group.Scope, cell.Row, cell.Column),
                    group.Messages.TryGetValue(cell, out string? message) ? message : null, group.Kind, group.Severity);
    }

    internal void Clear() {
        _groups.Clear();
        _order.Clear();
    }

    internal sealed class Group {
        internal Group(string code, string scope, PdfLayoutDiagnosticKind kind, OfficeDiagnosticSeverity severity) {
            Code = code; Scope = scope; Kind = kind; Severity = severity;
        }

        internal string Code { get; }
        internal string Scope { get; }
        internal PdfLayoutDiagnosticKind Kind { get; }
        internal OfficeDiagnosticSeverity Severity { get; }
        internal HashSet<(int Row, int Column)> Cells { get; } = new();
        /// <summary>The messages of cells that can be the first of a range.</summary>
        internal Dictionary<(int Row, int Column), string> Messages { get; } = new();
    }
}
