using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static void RenderTable(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointTable table, double x, double y, double width, double height, int slideNumber, PowerPointPdfExportOptions options,
        double? slideWidth = null, double? slideHeight = null, bool hasAncestorPageClip = false) {
        EnsureTableExportSize(table);
        if (table.RowCount == 0 || table.ColumnCount == 0) {
            AddWarning(options, slideNumber, "empty-table", "Skipped an empty PowerPoint table.", lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        // PowerPoint draws a table at its grid size (column widths, row heights growing with content), not at
        // its graphic-frame size. Map the grid through the frame's scale so group transforms still apply.
        (width, height) = ResolveTableGridSize(table, width, height);
        string? fallbackFontFamily = string.IsNullOrWhiteSpace(options.PdfOptions.FontFamily)
            ? ResolveTableDefaultFontFamily(table)
            : null;
        PdfCore.PdfTableStyle style = CreateTableStyle(table, options);
        double bodyFontSize = style.FontSize?.ToPoints() ?? options.PdfOptions.DefaultFontSize.ToPoints();
        var rowCells = Enumerable.Range(0, table.RowCount).Select(_ => new List<PdfCore.PdfTableCell>()).ToArray();
        foreach (var anchor in table.EnumerateAnchorCells()) {
            options.CancellationToken.ThrowIfCancellationRequested();
            int rowIndex = anchor.Row;
            double fallbackFontSize = rowIndex < style.HeaderRowCount ? style.HeaderFontSize?.ToPoints() ?? bodyFontSize
                : rowIndex >= table.RowCount - style.FooterRowCount ? style.FooterFontSize?.ToPoints() ?? bodyFontSize : bodyFontSize;
            IReadOnlyList<OfficeXmlNode> tableDefaults = options.PdfOptions?.HasExplicitDefaultTableStyle == true
                ? Array.Empty<OfficeXmlNode>()
                : CreateTableTextDefaults(table, rowIndex, anchor.Column);
            rowCells[rowIndex].Add(CreatePdfTableCell(anchor.Cell, fallbackFontFamily, fallbackFontSize,
                style.LineHeight ?? 1.2D, slideNumber, options, tableDefaults));
        }
        // Empty cells keep the grid of a damaged table whose rows end early.
        if (table.CountMissingCells() is { } missingCells) {
            for (int row = 0; row < missingCells.Length; row++) {
                for (int missing = 0; missing < missingCells[row]; missing++) rowCells[row].Add(new PdfCore.PdfTableCell(string.Empty));
            }
        }
        var rows = rowCells.Select(row => row.ToArray()).ToList();

        double authoredHeight = height;
        height = FitTableRows(table, rows, style, width, height, slideNumber, options);
        bool reportedCellOverflow = height > authoredHeight + .001D
            && ReportTableSlideOverflow(x, y, width, height, slideWidth, slideHeight, slideNumber, options);
        try {
            Action<PdfCore.PdfPageCanvas> render = target => target.Table(rows, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), style, table.Rotation ?? 0D, diagnostic => {
                if (reportedCellOverflow || diagnostic.Kind != PdfCore.PdfLayoutDiagnosticKind.ClippedContent) {
                    return;
                }

                reportedCellOverflow = true;
                AddWarning(
                    options,
                    slideNumber,
                    "table-cell-overflow",
                    "PowerPoint table cell text was clipped because the PDF table render pass found more text than fits a mapped cell.",
                    new PdfCore.PdfLayoutDiagnostic(
                        PdfCore.PdfLayoutDiagnosticKind.ClippedContent,
                        "PowerPointTableCell",
                        diagnostic.Message,
                        global::OfficeIMO.OfficeLength.Points((diagnostic.X?.ToPoints()) ?? x),
                        global::OfficeIMO.OfficeLength.Points((diagnostic.Y?.ToPoints()) ?? y),
                        global::OfficeIMO.OfficeLength.Points((diagnostic.Width?.ToPoints()) ?? width),
                        global::OfficeIMO.OfficeLength.Points((diagnostic.Height?.ToPoints()) ?? height)));
            });
            if (reportedCellOverflow && !hasAncestorPageClip) {
                canvas.Clip(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(slideWidth!.Value), global::OfficeIMO.OfficeLength.Points(slideHeight!.Value), render);
            } else {
                render(canvas);
            }
        } catch (Exception ex) {
            AddLayoutWarning(
                options,
                slideNumber,
                "unsupported-table",
                "Skipped a PowerPoint table because it could not be rendered as a PDF table: " + ex.Message,
                PdfCore.PdfLayoutDiagnosticKind.SkippedContent,
                "PowerPointTable",
                "The PowerPoint table could not be rendered by the fixed-position PDF table renderer.",
                x,
                y,
                width,
                height);
        }
    }

    private static void EnsureTableExportSize(PptCore.PowerPointTable table) {
        int rows = table.RowCount;
        int columns = table.ColumnCount;
        if (rows > 4096 || columns > 4096 || (long)rows * columns > 100000L)
            throw new System.IO.InvalidDataException("PowerPoint table export exceeds the supported limit of 4096 rows, 4096 columns or 100000 cells.");
    }

    private static PdfCore.PdfTableCell CreatePdfTableCell(
        PptCore.PowerPointTableCell cell,
        string? fallbackFontFamily,
        double fallbackFontSize,
        double fallbackLineHeight,
        int slideNumber,
        PowerPointPdfExportOptions options,
        IReadOnlyList<OfficeXmlNode> tableDefaults) {
        (int rowSpan, int columnSpan) = cell.Merge;
        IReadOnlyList<PdfCore.PdfTableCellParagraph> paragraphs = CreatePdfTableCellParagraphs(cell,
            fallbackFontFamily, fallbackFontSize, fallbackLineHeight, slideNumber, options, tableDefaults);
        var runs = new List<PdfCore.PdfTextRun>();
        foreach (PdfCore.PdfTableCellParagraph paragraph in paragraphs) {
            if (runs.Count > 0) runs.Add(PdfCore.PdfTextRun.LineBreak());
            runs.AddRange(paragraph.Runs);
        }
        if (runs.Count == 0) {
            runs.Add(CreatePdfTableCellTextRun(cell, cell.Text ?? string.Empty, fallbackFontFamily));
        }
        return new PdfCore.PdfTableCell(runs, paragraphs, Math.Max(1, columnSpan), rowSpan: Math.Max(1, rowSpan));
    }

    private static void AppendPdfTableCellParagraphRuns(
        List<PdfCore.PdfTextRun> runs,
        OfficeXmlNode paragraph,
        PptCore.PowerPointTableCell cell,
        string? fallbackFontFamily,
        double fallbackFontSize,
        int slideNumber,
        PowerPointPdfExportOptions options,
        IReadOnlyList<OfficeXmlNode> tableDefaults) {
        foreach (OfficeXmlNode child in paragraph.Children()) {
            if (PptCore.PowerPointEquationText.IsEquation(child)) {
                runs.Add(CreatePdfTableCellTextRun(cell, paragraph, default, PptCore.PowerPointEquationText.Read(child),
                    fallbackFontFamily, slideNumber, options, tableDefaults, fallbackFontSize, displayCase: false));
            }
            if (child.NamespaceId != DrawingNamespace) continue;
            OfficeXmlNode properties = child.Child(DrawingNamespace, "rPr");
            switch (child.LocalName) {
                case "r":
                    foreach (OfficeXmlNode text in child.Children(DrawingNamespace, "t")) {
                        runs.Add(CreatePdfTableCellTextRun(cell, paragraph, properties, text.InnerText,
                            fallbackFontFamily, slideNumber, options, tableDefaults, fallbackFontSize));
                    }
                    break;
                case "br":
                    runs.Add(CreatePdfTableCellTextRun(cell, paragraph, properties, "\n",
                        fallbackFontFamily, slideNumber, options, tableDefaults, fallbackFontSize));
                    break;
                case "fld":
                    string textValue = child.ChildText(DrawingNamespace, "t") ?? child.InnerText;
                    if (textValue.Length != 0) {
                        runs.Add(CreatePdfTableCellTextRun(cell, paragraph, properties, textValue,
                            fallbackFontFamily, slideNumber, options, tableDefaults, fallbackFontSize));
                    }
                    break;
            }
        }
    }

    private static PdfCore.PdfTextRun CreatePdfTableCellTextRun(PptCore.PowerPointTableCell cell, string text, string? fallbackFontFamily) {
        string? fontFamily = cell.FontFamily ?? fallbackFontFamily;
        return new PdfCore.PdfTextRun(
            text,
            bold: cell.Bold,
            italic: cell.Italic,
            color: ReadRunColor(cell, cell.Runs.Select(run => run.PropertiesElement)),
            fontSize: ((double?)(cell.FontSize?.ToPoints()) is double physicalLength9 ? global::OfficeIMO.OfficeLength.Points(physicalLength9) : (global::OfficeIMO.OfficeLength?)null),
            standardFont: MapFont(fontFamily),
            fontFamily: fontFamily);
    }

    private static PdfCore.PdfTableStyle CreateTableStyle(PptCore.PowerPointTable table, PowerPointPdfExportOptions options) {
        PdfCore.PdfTableStyle style = CreateBaseTableStyle(options);
        bool includePresentationTableStyle = options.PdfOptions?.HasExplicitDefaultTableStyle != true;
        style.HeaderRowCount = table.FirstRow ? 1 : 0;
        style.RepeatHeaderRowCount = style.HeaderRowCount == 0 ? 0 : style.HeaderRowCount;
        style.FooterRowCount = table.LastRow ? 1 : 0;
        style.BandedRowFill = table.BandedRows ? style.BandedRowFill : null;
        style.ColumnWidths = (CreateColumnWidths(table, table.Width.ToPoints())) is { } lengths8013 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths8013, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
        style.RowMinHeights = (CreateRowHeights(table, table.Height.ToPoints())) is { } lengths8094 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths8094, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
        Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? cellFills = CreateTableCellFills(table, includePresentationTableStyle);
        if (cellFills != null) {
            style.CellFills = MergeTableCellMap(style.CellFills, cellFills);
        }

        Dictionary<(int Row, int Column), PdfCore.PdfCellPadding>? cellPaddings = CreateTableCellPaddings(table);
        if (cellPaddings != null) {
            style.CellPaddings = MergeTableCellMap(style.CellPaddings, cellPaddings);
        }

        Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>? cellAlignments = CreateTableCellAlignments(table);
        if (cellAlignments != null) {
            style.CellAlignments = MergeTableCellMap(style.CellAlignments, cellAlignments);
        }

        Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>? cellVerticalAlignments = CreateTableCellVerticalAlignments(table);
        if (cellVerticalAlignments != null) {
            style.CellVerticalAlignments = MergeTableCellMap(style.CellVerticalAlignments, cellVerticalAlignments);
        }

        Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? cellBorders = CreateTableCellBorders(table, includePresentationTableStyle);
        if (cellBorders != null) {
            style.CellBorders = MergeTableCellMap(style.CellBorders, cellBorders);
        }

        return style;
    }

    private static PdfCore.PdfTableStyle CreateBaseTableStyle(PowerPointPdfExportOptions options) {
        PdfCore.PdfTableStyle? configuredStyle = options.PdfOptions?.HasExplicitDefaultTableStyle == true
            ? options.PdfOptions.DefaultTableStyle
            : null;
        if (configuredStyle != null) {
            PdfCore.PdfTableStyle configured = configuredStyle.Clone();
            configured.CentersCompleteLineBoxes = true;
            return configured;
        }

        var style = new PdfCore.PdfTableStyle {
            HeaderFill = null,
            FooterFill = null,
            BandedRowFill = null,
            TextColor = global::OfficeIMO.OfficeColor.Black,
            HeaderBold = false,
            FooterBold = false,
            LineHeight = 1.2D,
            CentersCompleteLineBoxes = true
        };
        // Every anchor cell receives its resolved presentation borders. A PDF
        // preset grid would paint over them and restore explicitly hidden edges.
        style.BorderColor = null;
        style.FontSize = global::OfficeIMO.OfficeLength.Points(PptCore.PowerPointTextDefaults.DefaultFontSizePoints);
        style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(PptCore.PowerPointTextDefaults.DefaultFontSizePoints);
        // DrawingML tcPr defaults: 0.1in on each side and 0.05in above/below.
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(7.2D);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(7.2D);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(3.6D);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(3.6D);
        return style;
    }

    private static Dictionary<(int Row, int Column), T> MergeTableCellMap<T>(IReadOnlyDictionary<(int Row, int Column), T>? baseline, Dictionary<(int Row, int Column), T> overlay) {
        var merged = baseline == null
            ? new Dictionary<(int Row, int Column), T>()
            : baseline.ToDictionary(entry => entry.Key, entry => entry.Value);
        foreach (KeyValuePair<(int Row, int Column), T> item in overlay) {
            merged[item.Key] = item.Value;
        }

        return merged;
    }

    private static List<double?> CreateColumnWidths(PptCore.PowerPointTable table, double tableWidth) {
        var widths = new List<double?>(table.ColumnCount);
        double fallbackWidth = table.ColumnCount > 0 ? tableWidth / table.ColumnCount : tableWidth;
        for (int column = 0; column < table.ColumnCount; column++) {
            double width = (table.GetColumnWidth(column)).ToPoints();
            widths.Add(width > 0D ? width : fallbackWidth);
        }

        return widths;
    }

    private static List<double?> CreateRowHeights(PptCore.PowerPointTable table, double tableHeight) {
        var heights = new List<double?>(table.RowCount);
        double fallbackHeight = table.RowCount > 0 ? tableHeight / table.RowCount : tableHeight;
        for (int row = 0; row < table.RowCount; row++) {
            double height = (table.GetRowHeight(row)).ToPoints();
            heights.Add(height > 0D ? height : fallbackHeight);
        }

        return heights;
    }

    private static Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? CreateTableCellFills(PptCore.PowerPointTable table, bool includePresentationTableStyle) {
        var fills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
        ForEachTableAnchorCell(table, (row, column, cell) => {
            if (includePresentationTableStyle) {
                OfficeColor fill = PptCore.PowerPointSlideImageRenderer.ResolveTableCellFillColorForExport(table, cell, row, column);
                if (fill.A > 0) {
                    fills[(row, column)] = fill;
                }

                return;
            }

            if (cell.Element.Child(DrawingNamespace, "tcPr").Child(DrawingNamespace, "solidFill").Exists) {
                OfficeColor fill = PptCore.PowerPointSlideImageRenderer.ResolveTableCellFillColorForExport(table, cell, row, column);
                if (fill.A > 0) fills[(row, column)] = fill;
            }
        });

        return fills.Count == 0 ? null : fills;
    }

    private static global::OfficeIMO.OfficeLength? NonNegative(global::OfficeIMO.OfficeLength? length) =>
        length?.ToEmus() < 0 ? global::OfficeIMO.OfficeLength.Points(0D) : length;

    private static Dictionary<(int Row, int Column), PdfCore.PdfCellPadding>? CreateTableCellPaddings(PptCore.PowerPointTable table) {
        var paddings = new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding>();
        ForEachTableAnchorCell(table, (row, column, cell) => {
            if (cell.PaddingLeft.HasValue || cell.PaddingRight.HasValue || cell.PaddingTop.HasValue || cell.PaddingBottom.HasValue) {
                paddings[(row, column)] = new PdfCore.PdfCellPadding {
                    Left = NonNegative(cell.PaddingLeft),
                    Right = NonNegative(cell.PaddingRight),
                    Top = NonNegative(cell.PaddingTop),
                    Bottom = NonNegative(cell.PaddingBottom)
                };
            }
        });

        return paddings.Count == 0 ? null : paddings;
    }

    private static Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>? CreateTableCellAlignments(PptCore.PowerPointTable table) {
        var alignments = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>();
        ForEachTableAnchorCell(table, (row, column, cell) => {
            global::OfficeIMO.OfficeAlignment? align = MapColumnAlign(cell.HorizontalAlignment);
            if (align.HasValue) {
                alignments[(row, column)] = align.Value;
            }
        });

        return alignments.Count == 0 ? null : alignments;
    }

    private static Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>? CreateTableCellVerticalAlignments(PptCore.PowerPointTable table) {
        var alignments = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>();
        ForEachTableAnchorCell(table, (row, column, cell) => {
            global::OfficeIMO.OfficeTextVerticalAlignment? align = MapVerticalAlign(cell.VerticalAlignment);
            if (align.HasValue) {
                alignments[(row, column)] = align.Value;
            }
        });

        return alignments.Count == 0 ? null : alignments;
    }

    private static Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? CreateTableCellBorders(PptCore.PowerPointTable table, bool includePresentationTableStyle) {
        var borders = new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
        ForEachTableAnchorCell(table, (row, column, cell) => {
            if (includePresentationTableStyle) {
                OfficeBorderBox border = PptCore.PowerPointSlideImageRenderer.ResolveTableCellBordersForExport(table, cell, row, column);
                borders[(row, column)] = CreatePdfTableCellBorder(border);
                return;
            }

            OfficeColor? directBorder = cell.Element.Child(DrawingNamespace, "tcPr").Child(DrawingNamespace, "lnL").Child(DrawingNamespace, "solidFill").Exists
                ? PptCore.PowerPointSlideImageRenderer.ResolveTableCellBordersForExport(table, cell, row, column).Left?.Color
                : null;
            if (directBorder.HasValue && directBorder.Value.A > 0) {
                borders[(row, column)] = new PdfCore.PdfCellBorder {
                    Color = directBorder.Value,
                    Width = global::OfficeIMO.OfficeLength.Points(0.75D)
                };
            }
        });

        return borders.Count == 0 ? null : borders;
    }

    private static PdfCore.PdfCellBorder CreatePdfTableCellBorder(OfficeBorderBox border) {
        return new PdfCore.PdfCellBorder {
            Color = null,
            Width = global::OfficeIMO.OfficeLength.Points(0D),
            LeftBorder = CreatePdfTableCellBorderSide(border.Left),
            TopBorder = CreatePdfTableCellBorderSide(border.Top),
            RightBorder = CreatePdfTableCellBorderSide(border.Right),
            BottomBorder = CreatePdfTableCellBorderSide(border.Bottom),
            DiagonalDownBorder = CreatePdfTableCellBorderSide(border.DiagonalDown),
            DiagonalUpBorder = CreatePdfTableCellBorderSide(border.DiagonalUp),
            DiagonalDown = border.DiagonalDown.HasValue,
            DiagonalUp = border.DiagonalUp.HasValue
        };
    }

    private static PdfCore.PdfCellBorderSide? CreatePdfTableCellBorderSide(OfficeBorderSide? side) {
        if (!side.HasValue) {
            return null;
        }

        OfficeBorderSide value = side.Value;
        return new PdfCore.PdfCellBorderSide {
            Color = value.IsVisible ? value.Color : null,
            Width = value.Width,
            DashStyle = value.DashStyle,
            LineStyle = value.LineKind == OfficeBorderLineKind.Double
                ? PdfCore.PdfCellBorderLineStyle.TwoLine
                : PdfCore.PdfCellBorderLineStyle.Standard
        };
    }

    private static void ForEachTableAnchorCell(PptCore.PowerPointTable table, Action<int, int, PptCore.PowerPointTableCell> action) {
        foreach (var anchor in table.EnumerateAnchorCells()) action(anchor.Row, anchor.Column, anchor.Cell);
    }

    private static (double Width, double Height) ResolveTableGridSize(PptCore.PowerPointTable table, double width, double height) {
        long frameWidth = table.Width.ToEmus(), frameHeight = table.Height.ToEmus();
        long gridWidth = 0, gridHeight = 0;
        for (int c = 0; c < table.ColumnCount; c++) gridWidth += table.GetColumnWidth(c).ToEmus();
        for (int r = 0; r < table.RowCount; r++) gridHeight += table.GetRowHeight(r).ToEmus();
        double resolvedWidth = gridWidth > 0 && frameWidth > 0 ? width * gridWidth / frameWidth : width;
        double resolvedHeight = gridHeight > 0 && frameHeight > 0 ? height * gridHeight / frameHeight : height;
        return (resolvedWidth, resolvedHeight);
    }
}
