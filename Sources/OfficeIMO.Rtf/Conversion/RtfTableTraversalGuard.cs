namespace OfficeIMO.Rtf;

/// <summary>
/// Enforces the semantic table nesting boundary shared by RTF conversion surfaces.
/// </summary>
internal static class RtfTableTraversalGuard {
    internal const int MaxDepth = 64;
    private const long MaxMissingCells = 2_000_000;

    internal static void ValidateDocument(RtfDocument document) {
        ArgumentNullException.ThrowIfNull(document);

        var pending = new Stack<TableFrame>();
        PushTables(document.Blocks, 1, pending);
        foreach (RtfSection section in document.Sections) {
            PushTables(section.Blocks, 1, pending);
        }

        while (pending.Count > 0) {
            TableFrame frame = pending.Pop();
            EnsureDepth(frame.Depth);
            foreach (RtfTableRow row in frame.Table.Rows) {
                foreach (RtfTableCell cell in row.Cells) {
                    PushTables(cell.Blocks, frame.Depth + 1, pending);
                }
            }
        }
    }

    internal static void EnsureDepth(int depth) {
        if (depth <= MaxDepth) return;

        throw new InvalidDataException(
            $"RTF table nesting depth exceeded the supported maximum of {MaxDepth}.");
    }

    /// <summary>
    /// Rejects a table whose rows are so uneven that filling them to one width would take far more room than the table
    /// itself. The cells a table really has do not count.
    /// </summary>
    internal static void EnsureGridSize(RtfTable table) {
        long cells = 0;
        long columns = 0;
        foreach (RtfTableRow row in table.Rows) {
            cells += row.Cells.Count;
            columns = Math.Max(columns, row.Cells.Count);
        }
        EnsureGridSize(columns, table.Rows.Count, cells);
    }

    /// <summary>The same limit for a grid made from cell edges, which can have many more columns than any row has cells.</summary>
    internal static void EnsureGridSize(long columns, long rows, long cells) {
        if (columns * rows - cells > MaxMissingCells)
            throw new InvalidDataException($"RTF table rows leave out more than the supported maximum of {MaxMissingCells} cells.");
    }

    private static void PushTables(IReadOnlyList<IRtfBlock> blocks, int depth, Stack<TableFrame> pending) {
        for (int index = blocks.Count - 1; index >= 0; index--) {
            if (blocks[index] is RtfTable table) {
                pending.Push(new TableFrame(table, depth));
            }
        }
    }

    private readonly struct TableFrame {
        internal TableFrame(RtfTable table, int depth) {
            Table = table;
            Depth = depth;
        }

        internal RtfTable Table { get; }

        internal int Depth { get; }
    }
}
