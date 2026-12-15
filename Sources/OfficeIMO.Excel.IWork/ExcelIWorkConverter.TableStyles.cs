using OfficeIMO.IWork;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel.IWork;

public static partial class ExcelIWorkConverter {
    private static IEnumerable<IWorkParagraphStyle> TableParagraphStyles(IWorkTable table) =>
        new[] { table.TextStyles.Body, table.TextStyles.HeaderRow, table.TextStyles.HeaderColumn, table.TextStyles.FooterRow }
            .Concat(table.Cells.Select(cell => cell.ParagraphStyle)).Where(style => style != null).Cast<IWorkParagraphStyle>();

    private static bool HasTableFillDefaults(IWorkTable table) =>
        table.FillStyles.Body != null || table.FillStyles.HeaderRow != null
        || table.FillStyles.HeaderColumn != null || table.FillStyles.FooterRow != null || table.FillStyles.BandedBody != null;

    private static bool HasTableDefaultStyles(IWorkTable table) =>
        TableParagraphStyles(table).Any() || HasTableFillDefaults(table) || table.HasBorderDeclarations || table.HasDefaultVerticalAlignment;

    private static void ApplyTableStyles(ExcelSheet sheet, IWorkTable table, CancellationToken token) {
        if (!HasTableDefaultStyles(table)) return;
        for (int row = 1; row <= table.RowCount; row++) {
            token.ThrowIfCancellationRequested();
            for (int column = 1; column <= table.ColumnCount; column++) {
                if (table.GetFill(row, column)?.Color is { } fill) sheet.Cell(row, column).FillColor(fill);
                var borders = table.GetBorders(row, column);
                if (borders.Left.HasValue || borders.Top.HasValue || borders.Right.HasValue || borders.Bottom.HasValue)
                    ApplyTableBorders(sheet.Cell(row, column), borders);
                if (table.GetVerticalAlignment(row, column) is { } vertical) sheet.Cell(row, column).VerticalAlignment(vertical switch {
                    OfficeTextVerticalAlignment.Top => ExcelVerticalAlignment.Top,
                    OfficeTextVerticalAlignment.Center => ExcelVerticalAlignment.Center,
                    _ => ExcelVerticalAlignment.Bottom
                });
                if (table.GetParagraphStyle(row, column) is not { } style) continue;
                ExcelCell cell = sheet.Cell(row, column);
                IWorkTextStyle text = style.TextStyle;
                if (text.Bold.HasValue) cell.Bold(text.Bold.Value);
                if (text.Italic.HasValue) sheet.Cell(row, column).Italic(text.Italic.Value);
                if (text.Underline.HasValue) sheet.Cell(row, column).Underline(text.Underline.Value);
                if (text.Strikethrough.HasValue) sheet.Cell(row, column).Strikethrough(text.Strikethrough.Value);
                if (text.FontSizePoints.HasValue) cell.FontSize(global::OfficeIMO.OfficeLength.Points(text.FontSizePoints.Value));
                if (!string.IsNullOrWhiteSpace(text.FontName)) cell.FontFamily(text.FontName!);
                if (text.Color is { } textColor) cell.FontColor(textColor);
                if (style.Alignment is { } alignment) sheet.Cell(row, column).HorizontalAlignment(alignment switch {
                    OfficeAlignment.Center => ExcelHorizontalAlignment.Center,
                    OfficeAlignment.Right => ExcelHorizontalAlignment.Right,
                    OfficeAlignment.Justify => ExcelHorizontalAlignment.Justify,
                    OfficeAlignment.Start => OfficeTextElements.ResolveBaseDirection(table.GetCell(row, column)?.CachedDisplayText ?? string.Empty)
                        == OfficeTextDirection.RightToLeft ? ExcelHorizontalAlignment.Right : ExcelHorizontalAlignment.General,
                    _ => ExcelHorizontalAlignment.Left
                });
            }
        }
    }

    private static bool HasUnsupportedTableTextStyle(IWorkParagraphStyle style) =>
        style.TextStyle.BackgroundColor != null || style.TextStyle.Color is { A: < byte.MaxValue }
        || style.TextStyle.CharacterTrackingEm.GetValueOrDefault() != 0
        || style.FirstLineIndentPoints.GetValueOrDefault() != 0 || style.LeftIndentPoints.GetValueOrDefault() != 0
        || style.RightIndentPoints.GetValueOrDefault() != 0 || style.SpaceBeforePoints.GetValueOrDefault() != 0
        || style.TabStops?.Count > 0 || style.LineSpacingMultiplier is double spacing && spacing != 1
        || style.SpaceAfterPoints.GetValueOrDefault() != 0 || style.PageBreakBefore == true
        || style.KeepWithNext == true || style.KeepLinesTogether == true;
}
