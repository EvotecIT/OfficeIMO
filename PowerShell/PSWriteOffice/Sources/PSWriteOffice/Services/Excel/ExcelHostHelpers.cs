using System.Data;
using System.Globalization;
using System.Management.Automation;
using OfficeIMO.Excel;

namespace PSWriteOffice.Services.Excel;

/// <summary>Small conversions the Excel cmdlets share: cell addresses, sheets, tables and reader headers.</summary>
internal static class ExcelHostHelpers
{
    /// <summary>Parses an A1 cell address into one-based row and column numbers.</summary>
    public static (int Row, int Column) ParseCellAddress(string address)
    {
        if (string.IsNullOrWhiteSpace(address)) throw new PSArgumentException("The cell address cannot be empty.");
        var (row, column) = ExcelA1.ParseCellRef(address.Trim());
        if (row <= 0 || column <= 0) throw new PSArgumentException($"Address '{address}' is not a valid A1 reference.");
        return (row, column);
    }

    /// <summary>Resolves a cell from an A1 address or from row and column numbers.</summary>
    public static (int Row, int Column) ResolveCellAddress(int? row, int? column, string? address)
    {
        if (!string.IsNullOrWhiteSpace(address)) return ParseCellAddress(address!);
        if (!row.HasValue || !column.HasValue) throw new PSArgumentException("Specify either -Address or both -Row and -Column.");
        return (row.Value, column.Value);
    }

    /// <summary>Returns the named sheet, adding it when missing; without a name, the last sheet or a new default sheet.</summary>
    public static ExcelSheet GetOrAddSheet(ExcelDocument document, string? name, ExcelSheetNameValidationMode validationMode)
    {
        if (!string.IsNullOrWhiteSpace(name)) return document.GetOrAddSheet(name!, validationMode);
        var sheets = document.Sheets;
        return sheets.Count == 0 ? document.AddSheet() : sheets[sheets.Count - 1];
    }

    /// <summary>Returns the A1 range of the table with this name or display name on the sheet, or null.</summary>
    public static string? TryGetTableRange(ExcelSheet sheet, string tableName) =>
        sheet.GetTables().FirstOrDefault(candidate =>
            string.Equals(candidate.Name, tableName, StringComparison.OrdinalIgnoreCase)
            || string.Equals(candidate.DisplayName, tableName, StringComparison.OrdinalIgnoreCase))?.Range;

    /// <summary>The number format Excel uses for a preset.</summary>
    public static string NumberFormat(ExcelNumberPreset preset, int decimals = 2, CultureInfo? culture = null) =>
        ExcelColumnFormatRule.FromPreset("Value", preset, decimals, culture).ResolveNumberFormat();

    /// <summary>Column names for a data reader: blank names become ColumnN and repeated names get a numbered suffix.</summary>
    public static string[] ReaderHeaders(IDataReader reader)
    {
        var headers = new string[reader.FieldCount];
        var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int index = 0; index < headers.Length; index++)
        {
            string name;
            try { name = reader.GetName(index); } catch (Exception) { name = string.Empty; }
            name = string.IsNullOrWhiteSpace(name) ? "Column" + (index + 1).ToString(CultureInfo.InvariantCulture) : name.Trim();
            if (seen.TryGetValue(name, out int count))
            {
                seen[name] = ++count;
                name += " (" + count.ToString(CultureInfo.InvariantCulture) + ")";
            }
            else seen[name] = 1;
            headers[index] = name;
        }
        return headers;
    }

    /// <summary>Whether .NET runs without culture data, so culture-aware parsing falls back to invariant rules.</summary>
    public static bool IsGlobalizationInvariant()
    {
        if (AppContext.TryGetSwitch("System.Globalization.Invariant", out bool invariant) && invariant) return true;
        string? value = Environment.GetEnvironmentVariable("DOTNET_SYSTEM_GLOBALIZATION_INVARIANT");
        return string.Equals(value, "1", StringComparison.Ordinal) || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Adds a table that, without a header row, uses Excel's default Column1, Column2 names rather than the source names.</summary>
    public static ExcelTable AddTable(ExcelSheet sheet, DataTable data, ExcelTableOptions options, int row, int column)
    {
        if (options.IncludeHeaderRow) return sheet.AddTable(data, options, row, column);
        var original = data.Columns.Cast<DataColumn>().Select(dataColumn => dataColumn.ColumnName).ToArray();
        try
        {
            for (int index = 0; index < original.Length; index++) data.Columns[index].ColumnName = "\u0001" + index.ToString(CultureInfo.InvariantCulture);
            for (int index = 0; index < original.Length; index++) data.Columns[index].ColumnName = "Column" + (index + 1).ToString(CultureInfo.InvariantCulture);
            return sheet.AddTable(data, options, row, column);
        }
        finally
        {
            for (int index = 0; index < original.Length; index++) data.Columns[index].ColumnName = "\u0001" + index.ToString(CultureInfo.InvariantCulture);
            for (int index = 0; index < original.Length; index++) data.Columns[index].ColumnName = original[index];
        }
    }

    /// <summary>Indexes of the columns to keep: those named in <paramref name="property"/> in its order (all when empty), less <paramref name="exclude"/>.</summary>
    public static int[] SelectColumns(IReadOnlyList<string> columns, string[]? property, string[]? exclude)
    {
        static string[] Clean(string[]? names) => names?.Where(name => !string.IsNullOrWhiteSpace(name)).Select(name => name.Trim()).ToArray() ?? Array.Empty<string>();
        string[] included = Clean(property);
        var excluded = new HashSet<string>(Clean(exclude), StringComparer.OrdinalIgnoreCase);
        IEnumerable<int> indexes = Enumerable.Range(0, columns.Count).Where(index => !excluded.Contains(columns[index]));
        if (included.Length == 0) return indexes.ToArray();
        int Rank(int index) => Array.FindIndex(included, name => string.Equals(name, columns[index], StringComparison.OrdinalIgnoreCase));
        return indexes.Where(index => Rank(index) >= 0).OrderBy(Rank).ToArray();
    }

    /// <summary>Removes the data table columns that the name-based overload leaves out and puts the rest in its order.</summary>
    public static DataTable SelectColumns(DataTable table, string[]? property, string[]? exclude)
    {
        if (property is not { Length: > 0 } && exclude is not { Length: > 0 }) return table;
        string[] names = table.Columns.Cast<DataColumn>().Select(column => column.ColumnName).ToArray();
        int[] selected = SelectColumns(names, property, exclude);
        var keep = new HashSet<string>(selected.Select(index => names[index]), StringComparer.OrdinalIgnoreCase);
        foreach (DataColumn column in table.Columns.Cast<DataColumn>().ToArray())
            if (!keep.Contains(column.ColumnName)) table.Columns.Remove(column);
        for (int ordinal = 0; ordinal < selected.Length; ordinal++) table.Columns[names[selected[ordinal]]]!.SetOrdinal(ordinal);
        return table;
    }
}
