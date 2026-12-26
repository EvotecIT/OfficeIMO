using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// Where the defined names and table columns of the loaded workbook are in the saved one. Native formulas refer to both by
/// position, so formulas that keep their records have to follow them.
/// </summary>
internal sealed class XlsbReferenceMap {
    private const byte PtgList = 0x18, ListToken = 0x19;

    /// <param name="document">The workbook being saved.</param>
    /// <param name="source">The workbook as it was loaded.</param>
    /// <param name="bindings">The sheets of the workbook being saved.</param>
    /// <param name="kept">Edited content that stays as it was loaded.</param>
    internal XlsbReferenceMap(ExcelDocument document, XlsbWorkbook source, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings, XlsbKeptContent kept) {
        foreach (ExcelLegacySheetBindings.Binding binding in bindings) {
            if (binding.Original == null || source.Sheets[binding.Original.NativeIndex] is not { Tables.Count: > 0 } loaded || kept.Contains(binding.Name, XlsbWriteLoss.Codes.Table)) continue;
            foreach (var (part, table) in XlsbWorksheetTableProjector.Pair(document.Sheets.First(sheet => sheet.Name == binding.Name), loaded)) Add(table, part.Root);
        }
    }

    /// <summary>The new one-based position of every loaded name, or null for a removed one.</summary>
    internal Dictionary<uint, uint?> Names { get; } = new();

    private bool _movesNames;

    /// <summary>The new position of every loaded column, or -1 for a removed one, by the id of each table whose loaded columns moved.</summary>
    internal Dictionary<uint, int[]> TableColumns { get; } = new();

    /// <summary>The tables with removed or renamed columns and the loaded names of those columns.</summary>
    internal List<(string Table, string[] Columns)> ChangedColumnNames { get; } = new();

    /// <summary>Whether any kept formula can need a change.</summary>
    internal bool HasMoves => _movesNames || TableColumns.Count != 0;

    /// <summary>Assigns each of the loaded names its position among the names that stay.</summary>
    internal void BindNames(int count, Func<int, bool> removes) {
        uint kept = 0;
        for (int index = 0; index < count; index++) Names[checked((uint)index + 1)] = removes(index) ? null : ++kept;
        _movesNames = kept != count;
    }

    private void Add(XlsbTable table, OfficeXmlNode current) {
        List<OfficeXmlNode> before = Columns(table.Definition), after = Columns(current);
        var positions = new Dictionary<uint, int>();
        for (int index = 0; index < after.Count; index++) {
            // The table writer refuses columns without an id of their own.
            if (XlsbWorkbookMarkup.ReadUInt32(after[index], "id") is not uint id || positions.ContainsKey(id)) return;
            positions.Add(id, index);
        }
        var moved = new int[before.Count];
        var names = new List<string>();
        for (int index = 0; index < moved.Length; index++) {
            moved[index] = XlsbWorkbookMarkup.ReadUInt32(before[index], "id") is uint id && positions.TryGetValue(id, out int position) ? position : -1;
            if (moved[index] < 0 || before[index].Attribute("name") != after[moved[index]].Attribute("name")) names.Add(table.Columns[index]);
        }
        if (moved.Where(static (position, index) => position != index).Any()) TableColumns[table.Id] = moved;
        if (names.Count != 0) ChangedColumnNames.Add((table.DisplayName, names.ToArray()));
    }

    private static List<OfficeXmlNode> Columns(OfficeXmlNode table) => XlsbWorksheetMarkup.Child(table, "tableColumns")
        .Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn").ToList();

    /// <summary>Points the names and table columns in a kept formula to their new positions.</summary>
    internal void Rewrite(byte[] bytes, int start, int length) {
        if (_movesNames) XlsbFormulaTokenScanner.RewriteNames(bytes, start, length, Names);
        if (TableColumns.Count == 0) return;
        XlsbFormulaTokenScanner.Visit(bytes, start, length, (_, token, operand) => {
            if (!TryReadColumns(bytes, token, operand, out uint table, out int first, out int last) || !TableColumns.TryGetValue(table, out int[]? moved)
                || last >= moved.Length || first > last) return;
            // The table writer refuses to remove a column that a kept formula uses, so what is left here gets replaced.
            int from = moved[first], to = moved[last];
            if (from < 0 || to < 0) return;
            WriteUInt16(bytes, operand + 9, from);
            WriteUInt16(bytes, operand + 11, to);
        });
    }

    /// <summary>Reads the table and the first and last column that a PtgList names (MS-XLSB 2.5.98.52), if it names columns of this workbook.</summary>
    internal static bool TryReadColumns(byte[] bytes, byte token, int operand, out uint table, out int first, out int last) {
        table = 0;
        first = last = 0;
        if (token != PtgList || bytes[operand] != ListToken) return false;
        // After the sheet reference: bits 0-1 say whether columns are named, bit 12 an invalid area and bit 13 another workbook.
        int flags = bytes[operand + 3] | bytes[operand + 4] << 8;
        if ((flags & 0x03) == 0 || (flags & 0x3000) != 0) return false;
        table = XlsbFormulaTokenScanner.ReadUInt32(bytes, operand + 5);
        first = bytes[operand + 9] | bytes[operand + 10] << 8;
        // The last column has no meaning for a single one.
        last = (flags & 0x03) == 1 ? first : bytes[operand + 11] | bytes[operand + 12] << 8;
        return true;
    }

    private static void WriteUInt16(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
    }
}
