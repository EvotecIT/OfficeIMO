namespace OfficeIMO.Pdf;

/// <summary>
/// Represents a structured, normalized view of a logical PDF table for downstream extraction surfaces.
/// </summary>
public sealed class PdfLogicalTableData {
    internal PdfLogicalTableData(
        PdfLogicalTableStructure structure,
        PdfLogicalTableDiagnostics diagnostics,
        IReadOnlyList<IReadOnlyList<string>> rows,
        IReadOnlyList<bool> numericColumns,
        bool truncated) {
        Structure = structure;
        Diagnostics = diagnostics;
        Columns = structure.Columns;
        Rows = rows;
        NumericColumns = SnapshotNumericColumns(numericColumns);
        ColumnProfiles = BuildColumnProfiles(Columns, Rows);
        ValueProfiles = PdfLogicalTableValueAnalysis.Analyze(Columns, Rows);
        TotalRowCount = structure.TotalBodyRowCount;
        Truncated = truncated;
    }

    /// <summary>Established schema and body-row boundaries used to build this table data.</summary>
    public PdfLogicalTableStructure Structure { get; }

    /// <summary>Confidence and geometry diagnostics for the detected source table.</summary>
    public PdfLogicalTableDiagnostics Diagnostics { get; }

    /// <summary>Structurally established column names, or empty names when the schema is unknown.</summary>
    public IReadOnlyList<string> Columns { get; }

    /// <summary>Body rows padded or trimmed to the inferred column count.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Rows { get; }

    /// <summary>Numeric body-column flags aligned to <see cref="Columns"/>.</summary>
    public IReadOnlyList<bool> NumericColumns { get; }

    /// <summary>Inferred column profiles aligned to <see cref="Columns"/>.</summary>
    public IReadOnlyList<PdfLogicalTableColumnProfile> ColumnProfiles { get; }

    /// <summary>Culture-invariant rich value profiles aligned to <see cref="Columns"/>.</summary>
    public IReadOnlyList<PdfLogicalTableValueProfile> ValueProfiles { get; }

    /// <summary>
    /// Merged cells with their row in <see cref="Rows"/>, or -1 for the header row. Several header rows are joined into
    /// one, whose cells have no place in the source, and rows past the last one of <see cref="Rows"/> can be covered.
    /// A table joined from several pages has none.
    /// </summary>
    internal IReadOnlyList<PdfTableCellSpan> CellSpans { get; init; } = Array.Empty<PdfTableCellSpan>();

    /// <summary>Total body/data row count before any extraction cap was applied.</summary>
    public int TotalRowCount { get; }

    /// <summary>True when <see cref="Rows"/> contains fewer rows than <see cref="TotalRowCount"/>.</summary>
    public bool Truncated { get; }

    /// <summary>
    /// Reports whether the normalized table column has a numeric profile.
    /// </summary>
    /// <param name="columnIndex">Zero-based column index.</param>
    /// <returns>
    /// True when the column profile is numeric, or when every body value is an amount with a currency symbol or
    /// code such as "31,80 PLN"; otherwise false.
    /// </returns>
    public bool IsNumericColumn(int columnIndex) {
        if (columnIndex < 0 || columnIndex >= ColumnProfiles.Count) return false;
        return ColumnProfiles[columnIndex].IsNumeric ||
            columnIndex < NumericColumns.Count && NumericColumns[columnIndex];
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<bool> SnapshotNumericColumns(IReadOnlyList<bool> numericColumns) {
        var copy = new bool[numericColumns.Count];
        for (int i = 0; i < numericColumns.Count; i++) {
            copy[i] = numericColumns[i];
        }

        return Array.AsReadOnly(copy);
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfLogicalTableColumnProfile> BuildColumnProfiles(
        IReadOnlyList<string> columns,
        IReadOnlyList<IReadOnlyList<string>> rows) {
        var profiles = new PdfLogicalTableColumnProfile[columns.Count];
        for (int columnIndex = 0; columnIndex < columns.Count; columnIndex++) {
            int nonEmptyCount = 0;
            int numericCount = 0;
            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                IReadOnlyList<string> row = rows[rowIndex];
                string value = columnIndex < row.Count ? row[columnIndex] : string.Empty;
                if (string.IsNullOrWhiteSpace(value)) {
                    continue;
                }

                nonEmptyCount++;
                if (PdfLogicalTableAnalysis.LooksLikeNumericValue(value)) {
                    numericCount++;
                }
            }

            PdfLogicalTableColumnKind kind = GetColumnKind(nonEmptyCount, numericCount);
            profiles[columnIndex] = new PdfLogicalTableColumnProfile(
                columnIndex,
                columns[columnIndex],
                kind,
                nonEmptyCount,
                numericCount,
                GetConfidence(kind, nonEmptyCount, numericCount));
        }

        return Array.AsReadOnly(profiles);
    }

    private static PdfLogicalTableColumnKind GetColumnKind(int nonEmptyCount, int numericCount) {
        if (nonEmptyCount == 0) {
            return PdfLogicalTableColumnKind.Empty;
        }

        if (numericCount == nonEmptyCount) {
            return PdfLogicalTableColumnKind.Numeric;
        }

        return numericCount == 0 ? PdfLogicalTableColumnKind.Text : PdfLogicalTableColumnKind.Mixed;
    }

    private static double GetConfidence(PdfLogicalTableColumnKind kind, int nonEmptyCount, int numericCount) {
        if (kind == PdfLogicalTableColumnKind.Empty || nonEmptyCount == 0) {
            return 0d;
        }

        int matchingCount = kind == PdfLogicalTableColumnKind.Numeric
            ? numericCount
            : kind == PdfLogicalTableColumnKind.Text
                ? nonEmptyCount - numericCount
                : Math.Max(numericCount, nonEmptyCount - numericCount);
        return (double)matchingCount / nonEmptyCount;
    }
}
