using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Sets a literal or theme-based worksheet tab color.</summary>
        /// <param name="color">A literal RGBA color, native theme role or status color.</param>
        /// <remarks>Native theme roles follow later workbook theme edits; status roles are written as literals.</remarks>
        [PowerForge.Fluent.FluentMutator]
        internal void SetTabColor(OfficeColor color) {
            uint? theme = OfficeOpenXmlThemeColorResolver.GetSpreadsheetThemeColorIndex(color.ThemeSlot);
            OfficeTheme? palette = _excelDocument.ColorTheme;
            string? rgb = theme.HasValue ? null : (palette != null ? color.Resolve(palette) : color).ToArgbHex();
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode properties = WorksheetMetadataRoot.GetOrPrependChild(spreadsheet, "sheetPr");
                OfficeXmlNode current = properties.Child(spreadsheet, "tabColor");
                OfficeXmlNode replacement = properties.CreateElement(spreadsheet, "tabColor");
                replacement.SetUInt32Attribute("theme", theme);
                replacement.SetAttribute("rgb", rgb);
                properties.InsertBefore(replacement, current.Exists ? current : properties.FirstChild);
                current.Remove();
            });
        }

        /// <summary>Clears the worksheet tab color.</summary>
        public void ClearTabColor() {
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode properties = WorksheetMetadataRoot.Child(spreadsheet, "sheetPr");
                if (properties.IsNone) return;
                properties.Child(spreadsheet, "tabColor").Remove();
                if (properties.FirstChild.Exists || properties.HasAttributes) return;

                // Element traversal skips comments and processing instructions. Keep those with the sheet properties.
                byte[] markup = properties.OuterXml();
                OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
                if (tree.FirstChildOf(tree.Root) == OfficeXmlTree.NoNode) properties.Remove();
            });
        }
    }
}
