namespace OfficeIMO.Excel {
    /// <summary>What a converted source file says about its pages that a workbook cannot hold. It is not saved.</summary>
    internal sealed class ExcelSourceLayout {
        internal ExcelSourceLayout(double columnDigitWidth) => ColumnDigitWidth = columnDigitWidth;

        /// <summary>
        /// The digit width in pixels that column widths were stored with. They stand for lengths of the source file, so
        /// printing keeps those lengths instead of scaling the columns with the printed font.
        /// </summary>
        internal double ColumnDigitWidth { get; }

        /// <summary>Whether pages without content print as well.</summary>
        internal bool KeepsBlankPages { get; set; }

        /// <summary>The last row and column that print, for sheets where fills or borders run on beyond them.</summary>
        internal Dictionary<string, (int Row, int Column)> PrintedEnds { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The sheets that are left out when the whole workbook is printed.</summary>
        internal HashSet<string> UnprintedSheets { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Follows a sheet to its new name, or forgets it when it was removed.</summary>
        internal void Rename(string name, string? newName) {
            bool ends = PrintedEnds.TryGetValue(name, out (int Row, int Column) end);
            PrintedEnds.Remove(name);
            bool unprinted = UnprintedSheets.Remove(name);
            if (newName == null) return;
            if (ends) PrintedEnds[newName] = end;
            if (unprinted) UnprintedSheets.Add(newName);
        }
    }
}
