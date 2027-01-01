using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>The first row of the pivot table that each column was fitted to while tables were rendered.</summary>
        internal Dictionary<(string Sheet, int Column), int> RenderedPivotColumns { get; } = new();
    }

    public partial class ExcelSheet {
        /// <summary>
        /// Writes the page fields above a view, each with its name and the item it shows. Cells that hold something keep it.
        /// </summary>
        private void WriteRenderedPivotPages(PivotMaterializationPlan plan) {
            PivotXml.PageField[] pages = plan.Definition.PageFields?.Elements<PivotXml.PageField>().ToArray() ?? Array.Empty<PivotXml.PageField>();
            int top = plan.Top - 1 - pages.Length;
            // Page fields arranged in several columns are left out.
            if (pages.Length == 0 || top < 1 || plan.Definition.Location?.RowPageCount is uint rows && rows != pages.Length) return;
            PivotXml.CacheField[] cacheFields = plan.Cache.CacheFields!.Elements<PivotXml.CacheField>().ToArray();
            PivotXml.PivotField[] fields = plan.Definition.PivotFields!.Elements<PivotXml.PivotField>().ToArray();
            for (int index = 0; index < pages.Length; index++) {
                int field = pages[index].Field!.Value, row = top + index;
                if (GetCellValueSnapshot(TryGetExistingCell(row, plan.Left)).Kind != ExcelCellDataKind.Blank
                    || GetCellValueSnapshot(TryGetExistingCell(row, plan.Left + 1)).Kind != ExcelCellDataKind.Blank) continue;
                string caption = PivotLookupAttribute(fields[field], "name");
                CellValue(row, plan.Left, caption.Length > 0 ? caption : cacheFields[field].Name ?? string.Empty);
                if (plan.PageItems.TryGetValue(field, out ExcelCellData? item)) CellValue(row, plan.Left + 1, item.Value);
                else CellValue(row, plan.Left + 1, fields[field].Items?.Elements<PivotXml.Item>().Any(candidate => candidate.Hidden == true) == true ? "(Multiple Items)" : "(All)");
            }
        }

        /// <summary>
        /// Indents the labels of a compact view and fits its columns to it, as Excel does when it refreshes one. Cells outside
        /// the view, such as a title above it, do not widen a column.
        /// </summary>
        private void FitRenderedPivotColumns(PivotMaterializationPlan plan, CancellationToken token) {
            foreach ((int row, int level) in plan.IndentedLabels) CellIndent(plan.Top + row, plan.Left, Math.Min(level, MaximumIndent));
            if (plan.Definition.UseAutoFormatting == false || plan.Definition.ApplyWidthHeightFormats == false) return;

            int dataRow = (int)(plan.Definition.Location?.FirstDataRow ?? 1U);
            var measurer = new AutoFitWidthMeasurer(
                AutoFitStyleCatalog.Read(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_excelDocument))), GetWorkbookDefaultFontInfo());
            var textContext = CreateAutoFitTextContext();
            for (int column = 0; column <= plan.Right - plan.Left; column++) {
                double width = 0D;
                for (int row = 0; row <= plan.Bottom - plan.Top; row++) {
                    token.ThrowIfCancellationRequested();
                    if (plan.Values[row, column] == null) continue;
                    ExcelGridCell cell = GetCell(plan.Top + row, plan.Left + column);
                    string text = GetCellAutoFitText(cell, textContext);
                    bool total = row == plan.Bottom - plan.Top;
                    // The captions of the axes carry a button for their filter.
                    bool button = row < dataRow && column <= (plan.Definition.Location?.FirstDataColumn ?? 1U)
                        && (row == dataRow - 1 && column < plan.Definition.Location?.FirstDataColumn || row == 0 && dataRow > 1 && column > 0);
                    width = Math.Max(width, measurer.MeasureHeader(text, cell.StyleIndex ?? 0U, row < dataRow || total, button, pivot: true));
                }
                // Where tables share columns, Excel leaves them as wide as the first one needs.
                var key = (Name, plan.Left + column);
                if (width <= 0D || _excelDocument.RenderedPivotColumns.TryGetValue(key, out int first) && first < plan.Top) continue;
                _excelDocument.RenderedPivotColumns[key] = plan.Top;
                SetColumnWidthCore(plan.Left + column, width);
            }
        }
    }
}
