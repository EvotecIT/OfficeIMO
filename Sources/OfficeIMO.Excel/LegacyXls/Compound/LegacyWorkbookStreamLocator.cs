namespace OfficeIMO.Excel.LegacyXls.Compound {
    internal static class LegacyWorkbookStreamLocator {
        internal static byte[]? FindWorkbookStream(IReadOnlyDictionary<string, byte[]> streams) =>
            FindWorkbookStreamName(streams) is string name ? streams[name] : null;

        /// <summary>
        /// The name of the stream the workbook is read from. A file saved for both Excel 95 and 97 has a BIFF5 "Book"
        /// next to the BIFF8 "Workbook", so a save has to replace the same stream the load chose.
        /// </summary>
        internal static string? FindWorkbookStreamName(IReadOnlyDictionary<string, byte[]> streams) {
            if (streams.ContainsKey("Workbook")) return "Workbook";
            if (streams.ContainsKey("Book")) return "Book";

            foreach (var item in streams) {
                if (string.Equals(item.Key, "Workbook", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(item.Key, "Book", StringComparison.OrdinalIgnoreCase)) {
                    return item.Key;
                }
            }

            return null;
        }
    }
}
