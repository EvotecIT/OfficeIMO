using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects and validates preservation-owned XLSB worksheet geometry.</summary>
    internal static class XlsbWorksheetGeometryProjector {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        internal static void Apply(ExcelSheet targetSheet, XlsbSheet sourceSheet) {
            ArgumentNullException.ThrowIfNull(targetSheet);
            ArgumentNullException.ThrowIfNull(sourceSheet);

            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(targetSheet);
            worksheet.RemoveChildren(Spreadsheet, "sheetViews");
            XlsbWorksheetGeometryMarkup.WriteBeforeGrid(worksheet, sourceSheet);
            ApplyRows(targetSheet.GetOrCreateSheetData(), sourceSheet.Rows);
            XlsbWorksheetGeometryMarkup.WriteMerges(worksheet, sourceSheet.MergedRanges);

            targetSheet.EnsureWorksheetElementOrder(save: false);
            targetSheet.SaveWorksheetMetadata();
        }

        /// <summary>The worksheet views, default sizes, columns and merged cells that the loaded worksheet projects, without tab selection.</summary>
        internal static OfficeXmlNode CreateLoaded(XlsbSheet source) {
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "worksheet");
            var loaded = new OfficeXmlNode(tree, tree.Root);
            XlsbWorksheetGeometryMarkup.WriteBeforeGrid(loaded, source, tabSelected: false);
            XlsbWorksheetGeometryMarkup.WriteMerges(loaded, source.MergedRanges);
            return loaded;
        }

        /// <summary>Compares the views apart from the selected tab, which the rewrite takes from the workbook.</summary>
        internal static bool MatchesViews(OfficeXmlNode worksheet, OfficeXmlNode loaded) {
            List<OfficeXmlNode> views = worksheet.Children(Spreadsheet, "sheetViews").ToList();
            OfficeXmlNode loadedViews = loaded.Child(Spreadsheet, "sheetViews");
            OfficeXmlNode view = views.Count == 1 ? WithoutTabSelection(views[0]) : default;
            return ExcelSheet.IsNeutralSheetViews(loadedViews) && (views.Count == 0 || views.Count == 1 && ExcelSheet.IsNeutralSheetViews(view))
                || views.Count == 1 && XlsbProjectionXmlComparer.SameContent(view, loadedViews);
        }

        /// <summary>Whether a row still has the height, format and outline settings it was loaded with; a new row has none.</summary>
        internal static bool MatchesRow(ExcelGridRow row, XlsbRowInfo? source) {
            var loaded = new ExcelGridRow { RowIndex = row.RowIndex };
            ApplyRowMetadata(loaded, source);
            ExcelGridRow metadata = (ExcelGridRow)row.Clone();
            ExcelGridMarkup.ClearChildren(metadata.Markup);
            return XlsbProjectionXmlComparer.SameContent(metadata.Markup, loaded.Markup);
        }

        private static OfficeXmlNode WithoutTabSelection(OfficeXmlNode views) {
            OfficeXmlNode copy = views.Clone(preserveMarkup: true);
            foreach (OfficeXmlNode view in copy.Children(Spreadsheet, "sheetView")) view.RemoveAttribute("tabSelected");
            return copy;
        }

        private static void ApplyRows(ExcelWorksheetGrid sheetData, IReadOnlyList<XlsbRowInfo> sourceRows) {
            var rows = sheetData.Rows
                .Where(row => row.RowIndex is > 0U)
                .ToDictionary(row => checked((int)row.RowIndex!.Value));
            foreach (XlsbRowInfo source in sourceRows) {
                if (!rows.TryGetValue(source.Row, out ExcelGridRow? row)) {
                    row = new ExcelGridRow(source.Row);
                    sheetData.Append(row);
                    rows.Add(source.Row, row);
                }
                ApplyRowMetadata(row, source);
            }

            ExcelGridRow[] ordered = sheetData.Rows
                .OrderBy(row => row.RowIndex ?? uint.MaxValue)
                .ToArray();
            sheetData.ClearRows();
            foreach (ExcelGridRow row in ordered) sheetData.Append(row);
        }

        private static void ApplyRowMetadata(ExcelGridRow row, XlsbRowInfo? source) {
            if (source == null) return;
            if (source.StoresHeight) row.Height = source.HeightTwips / 20D;
            if (source.CustomHeight) row.CustomHeight = true;
            if (source.Hidden) row.Hidden = true;
            if (source.OutlineLevel != 0) row.OutlineLevel = source.OutlineLevel;
            if (source.Collapsed) row.Collapsed = true;
            if (source.CustomFormat) {
                row.StyleIndex = source.StyleIndex;
                row.CustomFormat = true;
            }
            if (source.ThickTop) row.Markup.SetBooleanAttribute("thickTop", true);
            if (source.ThickBottom) row.Markup.SetBooleanAttribute("thickBot", true);
            if (source.Phonetic) row.Markup.SetBooleanAttribute("ph", true);
        }
    }
}
