using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static PdfCore.PdfTableStyle CreateTableStyle(ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup, IReadOnlyList<int> rowIndexes, int headerRowCount, ExcelCellStyleInfo?[,]? styles, ConditionalFillData? conditionalFills, SheetCellReferences? cellReferences, IReadOnlyList<ExcelTableVisual> structuredTables, ColumnLayoutData? columnWidths, RowLayoutData? rowHeights, int columnOffset = 0, int exportedColumns = 0) {
            int exportedRows = rowIndexes.Count;
            int headerRows = Math.Min(headerRowCount, exportedRows);
            PdfCore.PdfTableStyle tableStyle = CreateBaseTableStyle(options);
            tableStyle.HeaderRowCount = headerRows;
            tableStyle.CellHeaderScopes = CreateStructuredTableHeaderScopes(cellReferences, structuredTables, rowIndexes, columnOffset, exportedColumns);
            tableStyle.RepeatHeaderRowCount = headerRows == 0 ? null : headerRows;

            if (columnWidths != null) {
                List<double> widthWeights = columnWidths.WidthWeights.Skip(columnOffset).Take(exportedColumns).ToList();
                tableStyle.ColumnWidthWeights = widthWeights.Count == 0 ? columnWidths.WidthWeights : widthWeights;
                if (ExcelPageSetupGeometry.HasFitToPageScale(pageSetup) && pageSetup?.FitToWidth is uint fitToWidth && fitToWidth > 0U) {
                    tableStyle.MaxWidth = global::OfficeIMO.OfficeLength.Points(CalculateFitToWidthMaxWidth(options, pageSetup));
                } else if (pageSetup?.Scale is uint scale && scale > 0U && scale < 100U) {
                    double approximateWidth = CalculateChunkApproximateWidth(columnWidths, columnOffset, exportedColumns);
                    tableStyle.MaxWidth = global::OfficeIMO.OfficeLength.Points(Math.Max(24D, approximateWidth * scale / 100D));
                }
            }

            if (rowHeights != null) {
                tableStyle.RowMinHeights = (rowIndexes
                    .Select(row => row >= 0 && row < rowHeights.MinHeights.Count ? rowHeights.MinHeights[row] : null)
                    .ToList()) is { } lengths1849 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths1849, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
            }

            ApplyFitToHeight(tableStyle, options, pageSetup, rowIndexes, rowHeights);

            Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? cellFills = CreateCellFills(styles, conditionalFills, cellReferences, structuredTables, rowIndexes, columnOffset, exportedColumns);
            if (cellFills != null) {
                tableStyle.CellFills = cellFills;
            }

            Dictionary<(int Row, int Column), PdfCore.PdfCellDataBar>? cellDataBars = CreateCellDataBars(conditionalFills, rowIndexes, columnOffset, exportedColumns);
            if (cellDataBars != null) {
                tableStyle.CellDataBars = cellDataBars;
            }

            Dictionary<(int Row, int Column), PdfCore.PdfCellIcon>? cellIcons = options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.FlowTable
                ? CreateCellIcons(conditionalFills, rowIndexes, columnOffset, exportedColumns)
                : null;
            if (cellIcons != null) {
                tableStyle.CellIcons = cellIcons;
                tableStyle.CellPaddings = CreateIconCellPaddings(cellIcons, tableStyle.CellPaddings, tableStyle.EffectiveCellPaddingLeft);
            }

            Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>? cellAlignments = CreateCellAlignments(styles, rowIndexes, columnOffset, exportedColumns);
            if (cellAlignments != null) {
                tableStyle.CellAlignments = cellAlignments;
            }

            Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>? cellVerticalAlignments = CreateCellVerticalAlignments(styles, rowIndexes, columnOffset, exportedColumns);
            if (cellVerticalAlignments != null) {
                tableStyle.CellVerticalAlignments = cellVerticalAlignments;
            }

            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? cellBorders = CreateCellBorders(styles, cellReferences, structuredTables, rowIndexes, columnOffset, exportedColumns);
            if (cellBorders != null) {
                tableStyle.CellBorders = cellBorders;
            }

            return tableStyle;
        }

        private static PdfCore.PdfTableStyle CreateBaseTableStyle(ExcelPdfExportOptions options) {
            PdfCore.PdfTableStyle? configuredStyle = options.PdfOptions?.HasExplicitDefaultTableStyle == true
                ? options.PdfOptions.DefaultTableStyle
                : null;
            if (configuredStyle != null) {
                PdfCore.PdfTableStyle configured = configuredStyle.Clone();
                configured.CentersCompleteLineBoxes = true;
                return configured;
            }

            return new PdfCore.PdfTableStyle {
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4),
                CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(3),
                CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(3),
                HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(230, 238, 247),
                HeaderTextColor = global::OfficeIMO.OfficeColor.FromRgb(31, 78, 121),
                BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                CentersCompleteLineBoxes = true
            };
        }

        private static double CalculateChunkApproximateWidth(ColumnLayoutData columnWidths, int columnOffset, int exportedColumns) {
            if (exportedColumns <= 0 || columnOffset <= 0 && exportedColumns >= columnWidths.WidthWeights.Count) {
                return columnWidths.ApproximateWidthPoints;
            }

            double totalWeight = columnWidths.WidthWeights.Sum();
            double chunkWeight = columnWidths.WidthWeights.Skip(columnOffset).Take(exportedColumns).Sum();
            if (totalWeight <= 0D || chunkWeight <= 0D) {
                return columnWidths.ApproximateWidthPoints;
            }

            return columnWidths.ApproximateWidthPoints * chunkWeight / totalWeight;
        }

        private static void ApplyFitToHeight(PdfCore.PdfTableStyle tableStyle, ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup, IReadOnlyList<int> rowIndexes, RowLayoutData? rowHeights) {
            if (!IsFitToHeight(pageSetup) || rowIndexes.Count == 0) {
                return;
            }

            double targetHeight = CalculateFitToHeightMaxHeight(options, pageSetup);
            double defaultFontSize = GetDefaultTableFontSize(options);
            List<double> currentHeights = CreateApproximateRowHeights(tableStyle, rowIndexes, rowHeights, defaultFontSize);
            double currentHeight = currentHeights.Sum();
            if (currentHeight <= targetHeight || currentHeight <= 0D) {
                return;
            }

            double scale = Math.Max(0.05D, targetHeight / currentHeight);
            // Flow tables must retain enough height for their laid-out text. A fixed
            // worksheet height can be smaller than a line box plus table padding.
            tableStyle.RowMinHeights = (currentHeights
                .Select(height => (double?)Math.Max(1D, height * scale))
                .ToList()) is { } lengths7041 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths7041, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;

            tableStyle.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(tableStyle.EffectiveCellPaddingTop * scale);
            tableStyle.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(tableStyle.EffectiveCellPaddingBottom * scale);
            double bodyFontSize = tableStyle.FontSize?.ToPoints() ?? defaultFontSize;
            tableStyle.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleFontSize(tableStyle.FontSize?.ToPoints(), defaultFontSize, scale));
            tableStyle.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(ScaleFontSize(tableStyle.HeaderFontSize?.ToPoints(), bodyFontSize, scale));
            tableStyle.FooterFontSize = global::OfficeIMO.OfficeLength.Points(ScaleFontSize(tableStyle.FooterFontSize?.ToPoints(), bodyFontSize, scale));
            tableStyle.MinRowHeight *= scale;
        }

        private static bool IsFitToHeight(ExcelSheetPageSetup? pageSetup) {
            return pageSetup?.FitToHeight is uint fitToHeight && fitToHeight > 0U;
        }

        private static double CalculateFitToHeightMaxHeight(ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup) {
            global::OfficeIMO.OfficePageSize pageSize = GetEffectivePageSize(options, pageSetup);
            global::OfficeIMO.OfficeInsets margins = GetEffectiveMargins(options, pageSetup);
            double pageContentHeight = Math.Max(24D, pageSize.Height.ToPoints() - margins.Top.ToPoints() - margins.Bottom.ToPoints());
            uint fitToHeight = pageSetup?.FitToHeight ?? 1U;
            return pageContentHeight * Math.Max(1U, fitToHeight);
        }

        private static List<double> CreateApproximateRowHeights(PdfCore.PdfTableStyle tableStyle, IReadOnlyList<int> rowIndexes, RowLayoutData? rowHeights, double defaultFontSize) {
            var heights = new List<double>(rowIndexes.Count);
            double fallbackHeight = GetDefaultApproximateRowHeight(tableStyle, defaultFontSize);
            for (int i = 0; i < rowIndexes.Count; i++) {
                int row = rowIndexes[i];
                double? configuredHeight = rowHeights != null && row >= 0 && row < rowHeights.MinHeights.Count
                    ? rowHeights.MinHeights[row]
                    : null;
                heights.Add(Math.Max(1D, configuredHeight ?? fallbackHeight));
            }

            return heights;
        }

        private static double GetDefaultApproximateRowHeight(PdfCore.PdfTableStyle tableStyle, double defaultFontSize) {
            double fontSize = tableStyle.FontSize?.ToPoints() ?? defaultFontSize;
            double lineHeight = tableStyle.LineHeight.HasValue ? fontSize * tableStyle.LineHeight.Value : fontSize * 1.4D;
            return Math.Max(tableStyle.MinRowHeight.ToPoints(), lineHeight + tableStyle.EffectiveCellPaddingTop + tableStyle.EffectiveCellPaddingBottom);
        }

        private static double? ScaleOptional(double? value, double scale) {
            return value.HasValue ? Math.Max(0D, value.Value * scale) : null;
        }

        private static double GetDefaultTableFontSize(ExcelPdfExportOptions options) {
            return options.PdfOptions?.DefaultFontSize.ToPoints() ?? 11D;
        }

        private static double ScaleFontSize(double? value, double defaultFontSize, double scale) {
            return Math.Max(0.1D, (value ?? defaultFontSize) * scale);
        }

        private static double CalculateFitToWidthMaxWidth(ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup) {
            global::OfficeIMO.OfficePageSize pageSize = GetEffectivePageSize(options, pageSetup);
            global::OfficeIMO.OfficeInsets margins = GetEffectiveMargins(options, pageSetup);
            return Math.Max(24D, pageSize.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints());
        }

        private static global::OfficeIMO.OfficePageSize GetEffectivePageSize(ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup) {
            if (options.PageSize.HasValue) {
                global::OfficeIMO.OfficePageSize pageSize = options.PageSize.Value;
                if (pageSetup?.Orientation == OfficePageOrientation.Landscape) {
                    return pageSize.Landscape();
                }

                if (pageSetup?.Orientation == OfficePageOrientation.Portrait) {
                    return pageSize.Portrait();
                }

                return pageSize;
            }

            if (options.HasExplicitPdfPageSizeConfiguration) {
                return options.PdfOptions!.PageSetup.Size;
            }

            OfficePageSize officePageSize = ExcelPageSetupGeometry.ResolvePageSize(pageSetup, OfficePageSizes.Letter);
            return new global::OfficeIMO.OfficePageSize(officePageSize.Width,officePageSize.Height);
        }

        private static global::OfficeIMO.OfficeInsets GetEffectiveMargins(ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup) {
            if (options.Margins.HasValue) {
                return options.Margins.Value;
            }

            if (pageSetup?.Margins != null) {
                return ToPdfMargins(pageSetup.Margins);
            }

            if (options.PdfOptions?.HasExplicitMargins == true) {
                return options.PdfOptions.Margins;
            }

            return ExcelNormalMargins;
        }

        /// <summary>Excel's Normal margins: 0.7 in left and right, 0.75 in top and bottom.</summary>
        private static readonly global::OfficeIMO.OfficeInsets ExcelNormalMargins = new global::OfficeIMO.OfficeInsets(OfficeLength.Inches(0.7D), OfficeLength.Inches(0.75D), OfficeLength.Inches(0.7D), OfficeLength.Inches(0.75D));

        /// <summary>Excel's Normal header and footer margin, in inches.</summary>
        private const double ExcelNormalHeaderFooterMarginInches = 0.3D;

        private static ExcelCellStyleInfo? GetCellStyle(ExcelCellStyleInfo?[,]? styles, int row, int column) {
            if (styles == null || row >= styles.GetLength(0) || column >= styles.GetLength(1)) {
                return null;
            }

            return styles[row, column];
        }

        private static ExcelHyperlinkInfo? GetHyperlink(ExcelHyperlinkInfo?[,]? hyperlinks, int row, int column) {
            if (hyperlinks == null || row >= hyperlinks.GetLength(0) || column >= hyperlinks.GetLength(1)) {
                return null;
            }

            return hyperlinks[row, column];
        }

        private static Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? CreateCellFills(ExcelCellStyleInfo?[,]? styles, ConditionalFillData? conditionalFills, SheetCellReferences? cellReferences, IReadOnlyList<ExcelTableVisual> structuredTables, IReadOnlyList<int> rowIndexes, int columnOffset = 0, int exportedColumns = 0) {
            if (styles == null && conditionalFills == null && structuredTables.Count == 0) {
                return null;
            }

            int columnEnd = exportedColumns > 0 ? columnOffset + exportedColumns : int.MaxValue;
            Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? fills = null;
            if (cellReferences != null && structuredTables.Count > 0) {
                int columns = Math.Min(columnEnd, cellReferences.ColumnCount);
                for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                    int row = rowIndexes[localRow];
                    if (row < 0 || row >= cellReferences.RowCount) {
                        continue;
                    }

                    for (int column = columnOffset; column < columns; column++) {
                        ExcelTableCellVisual? tableVisual = GetStructuredTableCellVisual(structuredTables, cellReferences, row, column);
                        global::OfficeIMO.OfficeColor? fill = ToPdfColor(tableVisual?.Fill);
                        if (fill.HasValue) {
                            fills ??= new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
                            fills[(localRow, column - columnOffset)] = fill.Value;
                        }
                    }
                }
            }

            if (styles != null) {
                int columns = Math.Min(columnEnd, styles.GetLength(1));
                for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                    int row = rowIndexes[localRow];
                    if (row < 0 || row >= styles.GetLength(0)) {
                        continue;
                    }

                    for (int column = columnOffset; column < columns; column++) {
                        global::OfficeIMO.OfficeColor? fill = ToPdfColor(styles[row, column]?.FillColorHex);
                        if (fill.HasValue) {
                            fills ??= new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
                            fills[(localRow, column - columnOffset)] = fill.Value;
                        }
                    }
                }
            }

            if (conditionalFills != null) {
                foreach (KeyValuePair<(int Row, int Column), string> conditionalFill in conditionalFills.FillColors) {
                    int localRow = FindLocalRowIndex(rowIndexes, conditionalFill.Key.Row);
                    if (localRow < 0 ||
                        conditionalFill.Key.Column < columnOffset ||
                        conditionalFill.Key.Column >= columnEnd) {
                        continue;
                    }

                    global::OfficeIMO.OfficeColor? fill = ToPdfColor(conditionalFill.Value);
                    if (fill.HasValue) {
                        fills ??= new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
                        fills[(localRow, conditionalFill.Key.Column - columnOffset)] = fill.Value;
                    }
                }
            }

            return fills;
        }

        private static Dictionary<(int Row, int Column), PdfCore.PdfCellDataBar>? CreateCellDataBars(ConditionalFillData? conditionalFills, IReadOnlyList<int> rowIndexes, int columnOffset = 0, int exportedColumns = 0) {
            if (conditionalFills == null || conditionalFills.DataBars.Count == 0) {
                return null;
            }

            int columnEnd = exportedColumns > 0 ? columnOffset + exportedColumns : int.MaxValue;
            Dictionary<(int Row, int Column), PdfCore.PdfCellDataBar>? dataBars = null;
            foreach (KeyValuePair<(int Row, int Column), ExcelDataBar> conditionalDataBar in conditionalFills.DataBars) {
                int localRow = FindLocalRowIndex(rowIndexes, conditionalDataBar.Key.Row);
                if (localRow < 0 ||
                    conditionalDataBar.Key.Column < columnOffset ||
                    conditionalDataBar.Key.Column >= columnEnd) {
                    continue;
                }

                ExcelDataBar bar = conditionalDataBar.Value;
                dataBars ??= new Dictionary<(int Row, int Column), PdfCore.PdfCellDataBar>();
                dataBars[(localRow, conditionalDataBar.Key.Column - columnOffset)] = new PdfCore.PdfCellDataBar {
                    Color = bar.Color,
                    EndColor = bar.EndColor,
                    FadesLeft = bar.GrowsLeft,
                    StartRatio = bar.StartRatio,
                    Ratio = bar.Ratio,
                    BorderColor = bar.BorderColor,
                    AxisColor = bar.AxisColor,
                    AxisRatio = bar.AxisRatio
                };
            }

            return dataBars;
        }

        private static Dictionary<(int Row, int Column), PdfCore.PdfCellIcon>? CreateCellIcons(ConditionalFillData? conditionalFills, IReadOnlyList<int> rowIndexes, int columnOffset = 0, int exportedColumns = 0) {
            if (conditionalFills == null || conditionalFills.Icons.Count == 0) {
                return null;
            }

            int columnEnd = exportedColumns > 0 ? columnOffset + exportedColumns : int.MaxValue;
            Dictionary<(int Row, int Column), PdfCore.PdfCellIcon>? icons = null;
            foreach (KeyValuePair<(int Row, int Column), ConditionalIconCell> conditionalIcon in conditionalFills.Icons) {
                if (conditionalIcon.Value.Kind == OfficeConditionalIconKind.None) continue;
                int localRow = FindLocalRowIndex(rowIndexes, conditionalIcon.Key.Row);
                if (localRow < 0 ||
                    conditionalIcon.Key.Column < columnOffset ||
                    conditionalIcon.Key.Column >= columnEnd) {
                    continue;
                }

                icons ??= new Dictionary<(int Row, int Column), PdfCore.PdfCellIcon>();
                icons[(localRow, conditionalIcon.Key.Column - columnOffset)] = new PdfCore.PdfCellIcon {
                    Kind = GetLegacyConditionalIconShape(conditionalIcon.Value.Kind),
                    Color = GetLegacyConditionalIconColor(conditionalIcon.Value.Icon),
                    Size = global::OfficeIMO.OfficeLength.Points(8D),
                    HorizontalAlignment = global::OfficeIMO.OfficeHorizontalAlignment.Left
                };
            }

            return icons;
        }

        private static Dictionary<(int Row, int Column), PdfCore.PdfCellPadding> CreateIconCellPaddings(IReadOnlyDictionary<(int Row, int Column), PdfCore.PdfCellIcon> icons, IReadOnlyDictionary<(int Row, int Column), PdfCore.PdfCellPadding>? existingPaddings, double defaultLeftPadding) {
            var paddings = existingPaddings == null
                ? new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding>()
                : existingPaddings.ToDictionary(entry => entry.Key, entry => entry.Value);

            foreach (KeyValuePair<(int Row, int Column), PdfCore.PdfCellIcon> icon in icons) {
                if (!paddings.TryGetValue(icon.Key, out PdfCore.PdfCellPadding? padding)) {
                    padding = new PdfCore.PdfCellPadding();
                } else {
                    padding = padding.Clone();
                }

                double iconAndGapWidth = icon.Value.Size.ToPoints() + 4D;
                padding.Left = global::OfficeIMO.OfficeLength.Points((padding.Left?.ToPoints() ?? defaultLeftPadding) + iconAndGapWidth);
                icon.Value.OffsetX = global::OfficeIMO.OfficeLength.Points(-iconAndGapWidth);
                paddings[icon.Key] = padding;
            }

            return paddings;
        }

        private static Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>? CreateCellAlignments(ExcelCellStyleInfo?[,]? styles, IReadOnlyList<int> rowIndexes, int columnOffset = 0, int exportedColumns = 0) {
            if (styles == null) {
                return null;
            }

            int columnEnd = exportedColumns > 0 ? columnOffset + exportedColumns : styles.GetLength(1);
            int columns = Math.Min(columnEnd, styles.GetLength(1));
            Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>? alignments = null;
            for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                int row = rowIndexes[localRow];
                if (row < 0 || row >= styles.GetLength(0)) {
                    continue;
                }

                for (int column = columnOffset; column < columns; column++) {
                    global::OfficeIMO.OfficeAlignment? alignment = ToPdfHorizontalAlignment(styles[row, column]?.HorizontalAlignmentToken);
                    if (alignment.HasValue) {
                        alignments ??= new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeAlignment>();
                        alignments[(localRow, column - columnOffset)] = alignment.Value;
                    }
                }
            }

            return alignments;
        }

        private static Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>? CreateCellVerticalAlignments(ExcelCellStyleInfo?[,]? styles, IReadOnlyList<int> rowIndexes, int columnOffset = 0, int exportedColumns = 0) {
            if (styles == null) {
                return null;
            }

            int columnEnd = exportedColumns > 0 ? columnOffset + exportedColumns : styles.GetLength(1);
            int columns = Math.Min(columnEnd, styles.GetLength(1));
            Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>? alignments = null;
            for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                int row = rowIndexes[localRow];
                if (row < 0 || row >= styles.GetLength(0)) {
                    continue;
                }

                for (int column = columnOffset; column < columns; column++) {
                    global::OfficeIMO.OfficeTextVerticalAlignment? alignment = ToPdfVerticalAlignment(styles[row, column]?.VerticalAlignmentToken);
                    if (alignment.HasValue) {
                        alignments ??= new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>();
                        alignments[(localRow, column - columnOffset)] = alignment.Value;
                    }
                }
            }

            return alignments;
        }

        private static Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? CreateCellBorders(ExcelCellStyleInfo?[,]? styles, SheetCellReferences? cellReferences, IReadOnlyList<ExcelTableVisual> structuredTables, IReadOnlyList<int> rowIndexes, int columnOffset = 0, int exportedColumns = 0) {
            if (styles == null && structuredTables.Count == 0) {
                return null;
            }

            int referenceColumns = cellReferences?.ColumnCount ?? 0;
            int styleColumns = styles?.GetLength(1) ?? 0;
            int columnEnd = exportedColumns > 0 ? columnOffset + exportedColumns : Math.Max(referenceColumns, styleColumns);
            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>? borders = null;
            if (cellReferences != null && structuredTables.Count > 0) {
                int columns = Math.Min(columnEnd, cellReferences.ColumnCount);
                for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                    int row = rowIndexes[localRow];
                    if (row < 0 || row >= cellReferences.RowCount) {
                        continue;
                    }

                    for (int column = columnOffset; column < columns; column++) {
                        ExcelTableCellVisual? tableVisual = GetStructuredTableCellVisual(structuredTables, cellReferences, row, column);
                        global::OfficeIMO.OfficeColor? color = ToPdfColor(tableVisual?.Border);
                        if (color.HasValue) {
                            borders ??= new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
                            borders[(localRow, column - columnOffset)] = new PdfCore.PdfCellBorder {
                                Color = color.Value,
                                Width = OfficeLength.Points(0.35D),
                                Top = tableVisual!.BorderTop,
                                Right = tableVisual.BorderRight,
                                Bottom = tableVisual.BorderBottom,
                                Left = tableVisual.BorderLeft
                            };
                        } else if (tableVisual is { } lines && (lines.TopEdge ?? lines.RightEdge ?? lines.BottomEdge ?? lines.LeftEdge) != null) {
                            borders ??= new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
                            borders[(localRow, column - columnOffset)] = new PdfCore.PdfCellBorder {
                                Top = lines.TopEdge != null, Right = lines.RightEdge != null, Bottom = lines.BottomEdge != null, Left = lines.LeftEdge != null,
                                TopBorder = ToPdfBorderSide(lines.TopEdge),
                                RightBorder = ToPdfBorderSide(lines.RightEdge),
                                BottomBorder = ToPdfBorderSide(lines.BottomEdge),
                                LeftBorder = ToPdfBorderSide(lines.LeftEdge)
                            };
                        }
                    }
                }
            }

            if (styles != null) {
                int columns = Math.Min(columnEnd, styles.GetLength(1));
                for (int localRow = 0; localRow < rowIndexes.Count; localRow++) {
                    int row = rowIndexes[localRow];
                    if (row < 0 || row >= styles.GetLength(0)) {
                        continue;
                    }

                    for (int column = columnOffset; column < columns; column++) {
                        PdfCore.PdfCellBorder? border = ToPdfCellBorder(styles[row, column]?.Border);
                        if (border != null) {
                            borders ??= new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
                            borders[(localRow, column - columnOffset)] = border;
                        }
                    }
                }
            }

            return borders;
        }

        private static PdfCore.PdfCellBorderSide? ToPdfBorderSide(ExcelTableEdge? edge) =>
            ToPdfColor(edge?.Color) is { } color ? new PdfCore.PdfCellBorderSide { Color = color, Width = OfficeLength.Points(edge!.Width) } : null;

        private static int FindLocalRowIndex(IReadOnlyList<int> rowIndexes, int row) {
            for (int index = 0; index < rowIndexes.Count; index++) {
                if (rowIndexes[index] == row) {
                    return index;
                }
            }

            return -1;
        }

        private static global::OfficeIMO.OfficeAlignment? ToPdfHorizontalAlignment(string? alignment) {
            if (string.IsNullOrWhiteSpace(alignment)) {
                return null;
            }

            switch (alignment!.Trim().ToLowerInvariant()) {
                case "left":
                    return global::OfficeIMO.OfficeAlignment.Left;
                case "center":
                case "centercontinuous":
                    return global::OfficeIMO.OfficeAlignment.Center;
                case "right":
                    return global::OfficeIMO.OfficeAlignment.Right;
                default:
                    return null;
            }
        }

        private static global::OfficeIMO.OfficeTextVerticalAlignment? ToPdfVerticalAlignment(string? alignment) {
            if (string.IsNullOrWhiteSpace(alignment)) {
                return null;
            }

            switch (alignment!.Trim().ToLowerInvariant()) {
                // Several lines are spread over the height of the cell, and a single line stands where it does here.
                case "top":
                case "justify":
                    return global::OfficeIMO.OfficeTextVerticalAlignment.Top;
                case "center":
                case "distributed":
                    return global::OfficeIMO.OfficeTextVerticalAlignment.Center;
                case "bottom":
                    return global::OfficeIMO.OfficeTextVerticalAlignment.Bottom;
                default:
                    return null;
            }
        }

        private static PdfCore.PdfCellBorder? ToPdfCellBorder(ExcelCellBorderInfo? border) {
            if (border == null) {
                return null;
            }

            PdfCore.PdfCellBorderSide? left = ToPdfCellBorderSide(border.Left);
            PdfCore.PdfCellBorderSide? right = ToPdfCellBorderSide(border.Right);
            PdfCore.PdfCellBorderSide? top = ToPdfCellBorderSide(border.Top);
            PdfCore.PdfCellBorderSide? bottom = ToPdfCellBorderSide(border.Bottom);
            PdfCore.PdfCellBorderSide? diagonal = ToPdfCellBorderSide(border.Diagonal);
            bool hasDiagonalUp = border.DiagonalUp && diagonal != null;
            bool hasDiagonalDown = border.DiagonalDown && diagonal != null;
            if (left == null && right == null && top == null && bottom == null && !hasDiagonalUp && !hasDiagonalDown) {
                return null;
            }

            return new PdfCore.PdfCellBorder {
                Color = null,
                TopBorder = top,
                RightBorder = right,
                BottomBorder = bottom,
                LeftBorder = left,
                DiagonalUp = hasDiagonalUp,
                DiagonalDown = hasDiagonalDown,
                DiagonalUpBorder = hasDiagonalUp ? diagonal : null,
                DiagonalDownBorder = hasDiagonalDown ? diagonal : null
            };
        }

        private static PdfCore.PdfCellBorderSide? ToPdfCellBorderSide(ExcelBorderSideInfo? side) {
            if (side == null) {
                return null;
            }

            double width = ToPdfBorderWidth(side.Style);
            if (width <= 0) {
                return null;
            }

            return new PdfCore.PdfCellBorderSide {
                Color = ToPdfColor(side.ColorArgb) ?? global::OfficeIMO.OfficeColor.FromRgb(0, 0, 0),
                Width = global::OfficeIMO.OfficeLength.Points(width),
                DashStyle = ToPdfBorderDashStyle(side.Style),
                LineStyle = ToPdfBorderLineStyle(side.Style)
            };
        }

        private static double ToPdfBorderWidth(string? style) {
            if (string.IsNullOrWhiteSpace(style)) {
                return 0D;
            }

            switch (style!.Trim().ToLowerInvariant()) {
                case "none":
                    return 0D;
                case "hair":
                    return 0.25D;
                case "medium":
                case "mediumdashdot":
                case "mediumdashdotdot":
                case "mediumdashed":
                    return 1.25D;
                case "thick":
                case "double":
                    return 2D;
                default:
                    return 0.5D;
            }
        }

        private static OfficeIMO.Drawing.OfficeStrokeDashStyle ToPdfBorderDashStyle(string? style) {
            if (string.IsNullOrWhiteSpace(style)) {
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;
            }

            switch (style!.Trim().ToLowerInvariant()) {
                case "dashed":
                case "mediumdashed":
                    return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash;
                case "dotted":
                    return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot;
                case "dashdot":
                case "dashdotdot":
                case "mediumdashdot":
                case "mediumdashdotdot":
                case "slantdashdot":
                    return OfficeIMO.Drawing.OfficeStrokeDashStyle.DashDot;
                default:
                    return OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;
            }
        }

        private static PdfCore.PdfCellBorderLineStyle ToPdfBorderLineStyle(string? style) {
            string? normalized = style?.Trim();
            return !string.IsNullOrWhiteSpace(normalized) &&
                   string.Equals(normalized, "double", StringComparison.OrdinalIgnoreCase)
                ? PdfCore.PdfCellBorderLineStyle.TwoLine
                : PdfCore.PdfCellBorderLineStyle.Standard;
        }

        private static global::OfficeIMO.OfficeColor? ToPdfColor(string? hex) {
            if (string.IsNullOrWhiteSpace(hex)) {
                return null;
            }

            string value = hex!.Trim();
            if (value.StartsWith("#", StringComparison.Ordinal)) {
                value = value.Substring(1);
            }

            if (value.Length == 8) {
                value = value.Substring(2);
            }

            if (value.Length != 6 ||
                !byte.TryParse(value.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r) ||
                !byte.TryParse(value.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g) ||
                !byte.TryParse(value.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b)) {
                return null;
            }

            return global::OfficeIMO.OfficeColor.FromRgb(r, g, b);
        }

    }
}
