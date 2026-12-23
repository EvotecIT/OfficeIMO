using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

public static partial class ExcelHtmlConverterExtensions {
    /// <summary>
    /// Resolved worksheet presentation for one exported table window: the same display text,
    /// table-style header fills and conditional formats the visual exporters use.
    /// </summary>
    private sealed class SemanticCellPresentation {
        private readonly Dictionary<long, ExcelVisualCell> _cells;
        private readonly Dictionary<long, ExcelVisualConditionalDataBar> _dataBars;

        private SemanticCellPresentation(Dictionary<long, ExcelVisualCell> cells, Dictionary<long, ExcelVisualConditionalDataBar> dataBars) {
            _cells = cells;
            _dataBars = dataBars;
        }

        internal bool TryGetCell(int row, int column, out ExcelVisualCell cell) => _cells.TryGetValue(Key(row, column), out cell!);

        internal bool TryGetDataBar(int row, int column, out ExcelVisualConditionalDataBar bar) => _dataBars.TryGetValue(Key(row, column), out bar!);

        private static long Key(int row, int column) => ((long)row << 20) | (uint)column;

        internal static SemanticCellPresentation? TryCreate(ExcelSheet sheet, int firstRow, int firstColumn, int rowCount, int columnCount,
            IList<HtmlDiagnostic> diagnostics, CultureInfo? culture) {
            if (rowCount <= 0 || columnCount <= 0) return null;
            var options = new ExcelImageExportOptions {
                HiddenContent = ExcelHiddenContent.RowsAndColumns,
                Content = ExcelImageExportContent.ConditionalFormatting,
                Culture = culture
            };
            if ((long)rowCount * columnCount > options.MaxRenderedCells) return null;
            string range = ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(firstRow + rowCount - 1, firstColumn + columnCount - 1);
            ExcelRangeVisualInfo snapshot;
            try {
                snapshot = ExcelRangeVisualSnapshotBuilder.Build(sheet, range, options);
            } catch (Exception exception) when (exception is InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch }) {
                return null;
            } catch (ArgumentException) {
                return null;
            }
            foreach (OfficeDiagnostic diagnostic in snapshot.Diagnostics) {
                if (diagnostic.Code == ExcelImageExportDiagnosticCodes.MergedCellBorderOmitted)
                    diagnostics.Add(ToHtmlDiagnostic(diagnostic, 1));
            }

            var cells = new Dictionary<long, ExcelVisualCell>(snapshot.Cells.Count);
            foreach (ExcelVisualCell cell in snapshot.Cells) cells[Key(cell.Row, cell.Column)] = cell;
            var bars = new Dictionary<long, ExcelVisualConditionalDataBar>();
            foreach (ExcelVisualConditionalDataBar bar in snapshot.ConditionalDataBars) bars[Key(bar.Row, bar.Column)] = bar;
            return new SemanticCellPresentation(cells, bars);
        }
    }

    /// <summary>Box-level CSS for a semantic cell: resolved borders, fill, data bar and spreadsheet alignment.</summary>
    private static string? CreateCellBoxCss(ExcelCellStyleInfo style, ExcelVisualCellValueKind? valueKind, ExcelVisualConditionalDataBar? dataBar) {
        var css = new StringBuilder();
        if (style.Border is ExcelCellBorderInfo border) {
            AppendCellBorderCss(css, "top", border.Top);
            AppendCellBorderCss(css, "right", border.Right);
            AppendCellBorderCss(css, "bottom", border.Bottom);
            AppendCellBorderCss(css, "left", border.Left);
        }
        string? fill = ResolveCellFillHex(style);
        if (fill != null) AppendCss(css, "background-color", "#" + fill);
        if (dataBar != null && ToCssHex(dataBar.ColorArgb) is string barColor) {
            double start = Clamp01(dataBar.StartRatio) * 100D;
            double end = Clamp01(dataBar.StartRatio + dataBar.Ratio) * 100D;
            string Percent(double value) => value.ToString("0.##", CultureInfo.InvariantCulture) + "%";
            AppendCss(css, "background-image", "linear-gradient(90deg,transparent " + Percent(start) + ",#" + barColor + " " + Percent(start) + ",#" + barColor + " " + Percent(end) + ",transparent " + Percent(end) + ")");
        }

        AppendCss(css, "text-align", ResolveTextAlign(style.HorizontalAlignmentToken, valueKind));
        AppendCss(css, "vertical-align", style.VerticalAlignmentToken switch {
            "top" => "top",
            "center" => "middle",
            "bottom" => "bottom",
            _ => null
        });
        if (style.WrapText) AppendCss(css, "white-space", "pre-wrap");
        if (style.Indent is uint indent && indent > 0U) {
            AppendCss(css, "padding-left", (indent * 9U).ToString(CultureInfo.InvariantCulture) + "pt");
        }

        return css.Length == 0 ? null : css.ToString();
    }

    private static string? ResolveTextAlign(string? horizontal, ExcelVisualCellValueKind? valueKind) {
        switch (horizontal) {
            case "left":
            case "fill":
                return "left";
            case "center":
            case "centerContinuous":
                return "center";
            case "right":
                return "right";
            case "justify":
            case "distributed":
                return "justify";
        }

        // Excel's General alignment: numbers and dates to the right, logical and error values centred.
        return valueKind switch {
            ExcelVisualCellValueKind.Number or ExcelVisualCellValueKind.Date => "right",
            ExcelVisualCellValueKind.Boolean or ExcelVisualCellValueKind.Error => "center",
            _ => "left"
        };
    }

    private static string? ResolveCellFillHex(ExcelCellStyleInfo style) {
        if (style.FillPatternToken == null) return null;
        if (style.FillPatternToken == "gradient") return ToCssHex(style.FillGradientStartColorArgb);
        if (style.FillPatternToken == "solid") return style.FillColorHex ?? ToCssHex(style.FillPatternForegroundColorArgb);
        // Pattern fills are approximated by their dominant foreground colour.
        return ToCssHex(style.FillPatternForegroundColorArgb) ?? style.FillColorHex;
    }

    /// <summary>Reports background simplification without changing authored text colours to conceal it.</summary>
    private static void ReportCssFillFidelity(ExcelCellStyleInfo style, int row, int column, CellFidelityDiagnostics diagnostics) {
        string? pattern = style.FillPatternToken;
        if (string.IsNullOrWhiteSpace(pattern) || pattern == "none" || pattern == "solid") return;
        diagnostics.Add(HtmlConversionDiagnosticCodes.ContentApproximated,
            pattern == "gradient" ? "The gradient cell fill is represented by its first colour."
                : "The patterned cell fill is represented by a flat foreground colour.",
            row, column, "fill", OfficeConversionLossKind.Approximation);
    }

    private static string? ToCssHex(string? argb) {
        if (string.IsNullOrWhiteSpace(argb)) return null;
        string value = argb!.Trim().TrimStart('#');
        if (value.Length == 8) value = value.Substring(2);
        return value.Length == 6 ? value.ToUpperInvariant() : null;
    }

    private static double Clamp01(double value) => double.IsNaN(value) ? 0D : Math.Max(0D, Math.Min(1D, value));
}
