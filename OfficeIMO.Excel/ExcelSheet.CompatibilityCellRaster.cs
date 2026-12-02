using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    internal void ApplyCompatibilityCellRaster(
        IReadOnlyList<string> argbPixels,
        int width,
        int height) {
        ArgumentNullException.ThrowIfNull(argbPixels);
        if (width <= 0 || width > 256) throw new ArgumentOutOfRangeException(nameof(width));
        if (height <= 0 || height > 65536) throw new ArgumentOutOfRangeException(nameof(height));
        if (argbPixels.Count != checked(width * height)) {
            throw new ArgumentException("Cell-raster pixel count does not match its dimensions.", nameof(argbPixels));
        }

        WriteLock(() => {
            var styleByColor = _excelDocument.EditCellStyles(styles => {
                var indexes = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
                foreach (string color in argbPixels.Distinct(StringComparer.OrdinalIgnoreCase)) {
                    indexes[color] = styles.DeriveFill(0U, styles.SolidFill(new ExcelStyleColor("rgb", color)));
                }
                return indexes;
            });

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode columns = GetWorksheetColumns(insertAtStart: false);
            foreach (OfficeXmlNode previous in columns.Children(spreadsheet, "col").ToList()) previous.Remove();
            OfficeXmlNode columnLayout = AppendColumn(columns, NewColumn(columns, 1U, (uint)width));
            columnLayout.SetDoubleAttribute("width", 0.42D);
            columnLayout.SetBooleanAttribute("customWidth", true);
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            grid.ClearRows();

            for (int rowIndex = 0; rowIndex < height; rowIndex++) {
                ExcelGridRow row = grid.AppendRow();
                row.RowIndex = (uint)(rowIndex + 1);
                row.Height = 2.25D;
                row.CustomHeight = true;
                int rowOffset = rowIndex * width;
                for (int columnIndex = 0; columnIndex < width; columnIndex++) {
                    string color = argbPixels[rowOffset + columnIndex];
                    ExcelGridCell cell = row.AppendCell(ExcelA1.CellReference(rowIndex + 1, columnIndex + 1));
                    cell.StyleIndex = styleByColor[color];
                }
            }

            OfficeXmlNode view = WorksheetMetadataRoot.Child(spreadsheet, "sheetViews").Child(spreadsheet, "sheetView");
            if (view.Exists) view.SetBooleanAttribute("showGridLines", false);
            SaveWorksheetMetadata();
        });
    }
}
