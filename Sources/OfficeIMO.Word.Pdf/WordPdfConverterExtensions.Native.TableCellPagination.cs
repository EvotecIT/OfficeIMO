namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private readonly record struct NativeParagraphPaginationDefaults(bool? KeepTogether, bool? KeepWithNext, bool? WidowControl) {
            public NativeParagraphPaginationDefaults Merge(OfficeXmlNode properties) => new(
                properties.WChild("keepLines").OnOff() ?? KeepTogether,
                properties.WChild("keepNext").OnOff() ?? KeepWithNext,
                properties.WChild("widowControl").OnOff() ?? WidowControl);

            public NativeParagraphPaginationDefaults Inherit(NativeParagraphPaginationDefaults inherited) => new(
                KeepTogether ?? inherited.KeepTogether, KeepWithNext ?? inherited.KeepWithNext, WidowControl ?? inherited.WidowControl);
        }

        /// <summary>Resolves cell paragraph rules after applying the document's table layout compatibility mode.</summary>
        private static NativeParagraphPaginationDefaults ResolveNativeCellParagraphPagination(WordParagraph paragraph,
            NativeParagraphStyleDefaults paragraphDefaults, NativeDocumentDefaults documentDefaults, NativeTableStyleDefaults tableDefaults) {
            // Word's binary and pre-2013 layout modes do not apply paragraph pagination
            // controls inside cells. Keep the stored flags intact in the Word model.
            return UsesModernNativeWordLayout(paragraph._document)
                ? ResolveNativeStoredCellParagraphPagination(paragraph, paragraphDefaults, documentDefaults, tableDefaults) : new(false, false, false);
        }

        private static NativeParagraphPaginationDefaults ResolveNativeStoredCellParagraphPagination(WordParagraph paragraph,
            NativeParagraphStyleDefaults paragraphDefaults, NativeDocumentDefaults documentDefaults, NativeTableStyleDefaults tableDefaults) {
            OfficeXmlNode defaults = WordConverterNodes.DocumentDefaultsNode(paragraph._document).WChild("pPrDefault").WChild("pPr");
            var inherited = new NativeParagraphPaginationDefaults(false, false, documentDefaults.ParagraphWidowControl).Merge(defaults);
            var resolved = paragraphDefaults.StylePagination.Inherit(tableDefaults.ParagraphPagination).Inherit(inherited);
            OfficeXmlNode direct = paragraph.Node().WChild("pPr");
            return new(direct.WChild("keepLines").OnOff() ?? resolved.KeepTogether,
                direct.WChild("keepNext").OnOff() ?? resolved.KeepWithNext,
                direct.WChild("widowControl").OnOff() ?? resolved.WidowControl);
        }

        /// <summary>
        /// The rows Word keeps with the row after them: those whose first paragraph, content controls looked through, is kept with
        /// the next one. Every layout mode keeps such rows, also those that ignore the setting between the paragraphs of a cell.
        /// </summary>
        private static bool[]? GetNativeTableRowKeeps(WordTable table, TableLayout layout, NativeDocumentDefaults documentDefaults, NativeTableStyleDefaults tableDefaults) {
            int rowCount = layout.Rows.Count;
            int columnCount = GetNativeTableColumnCount(layout);
            int headerCount = GetNativeTableVisualHeaderRowCount(table, rowCount, GetNativeTableRepeatedHeaderRowCount(table, rowCount));
            int footerStart = table.ConditionalFormattingLastRow == true && rowCount > headerCount ? rowCount - 1 : rowCount;
            bool[] keeps = layout.Rows.Select((row, index) => {
                if (row.FirstOrDefault() is not { } cell ||
                    EnumerateNativeTableCellElements(cell).FirstOrDefault() is not WordParagraph paragraph) return false;
                NativeTableStyleDefaults cellDefaults = GetNativeTableCellStyleDefaults(table, tableDefaults, index,
                    GetNativeTableRowStartColumn(layout, index), GetNativeCellColumnSpan(cell), columnCount, headerCount, footerStart);
                return ResolveNativeStoredCellParagraphPagination(paragraph, GetNativeParagraphStyleDefaults(paragraph), documentDefaults, cellDefaults).KeepWithNext == true;
            }).ToArray();
            return keeps.Contains(true) ? keeps : null;
        }
    }
}
