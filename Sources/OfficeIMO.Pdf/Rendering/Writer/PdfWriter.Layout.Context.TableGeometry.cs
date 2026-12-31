namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Width-bound table geometry shared by ordinary flow and retained note fragments.</summary>
        private sealed class PreparedTableGeometry {
            public PreparedTableGeometry(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
                double[] widths, double width, double cornerRadius, Dictionary<int, PreparedCellFlow[]>? cellFlows = null,
                Dictionary<(int Row, int Column), PreparedCellFlow>? spanFlows = null) {
                Table = table; Style = style; Rows = rows; Widths = widths; Width = width; CornerRadius = cornerRadius;
                CellFlows = cellFlows ?? new(); SpanFlows = spanFlows ?? new();
            }
            public TableBlock Table { get; }
            public PdfTableStyle Style { get; }
            public PreparedFlowTableRows Rows { get; }
            public double[] Widths { get; }
            public int Columns => Widths.Length;
            public double Width { get; }
            public double CornerRadius { get; }
            public double Gap => GetTableCellSpacing(Style);
            public Dictionary<int, PreparedCellFlow[]> CellFlows { get; }
            /// <summary>The ordered blocks of merged cells, which the rows below their first one also hold.</summary>
            public Dictionary<(int Row, int Column), PreparedCellFlow> SpanFlows { get; }
        }

        /// <summary>An accepted physical row slice, including its measured box rather than an additive line estimate.</summary>
        private sealed class TableRowSlice {
            public TableRowSlice(int row, int startLine, int lineCount, double height, bool isHeader, bool repeated = false) {
                Row = row; StartLine = startLine; LineCount = lineCount; Height = height; IsHeader = isHeader; IsRepeatedHeader = repeated;
            }
            public int Row { get; }
            public int StartLine { get; }
            public int LineCount { get; }
            public double Height { get; }
            public bool IsHeader { get; }
            public bool IsRepeatedHeader { get; }
            public double GapAfter { get; set; }
            public Dictionary<(int Row, int Column), int>? CompletedSpans { get; set; }
            public Dictionary<int, NoteFlowFragment?>? CellFragments { get; set; }
            public bool CompletesCellRow { get; set; }
        }

        private PreparedTableGeometry PrepareTableGeometry(TableBlock table, PdfTableStyle style,
            double frameWidth, bool logicalTopBoundary = true, bool logicalBottomBoundary = true) {
            cancellationToken.ThrowIfCancellationRequested();
            MeasureCellDrawings(table);
            style = FitSetRowHeightsToPage(table, ResolveContainedTableWidth(style, frameWidth));
            int columns = GetTableColumnCount(table);
            ValidateFlowTable(table, style, columns);
            var columnLayout = ResolveTableColumnLayout(table, currentOpts, style, columns, frameWidth,
                GetTableBodyFontSize(style, currentOpts.DefaultFontSize.ToPoints()), style.HeaderRowCount,
                table.Rows.Count - style.FooterRowCount);
            double gap = GetTableCellSpacing(style);
            var rows = PrepareFlowTableRows(table, style, columns, columnLayout.Widths, gap, gap,
                style.HeaderRowCount, table.Rows.Count - style.FooterRowCount);
            var spanFlows = new Dictionary<(int Row, int Column), PreparedCellFlow>();
            var cellFlows = PrepareContainedTableCells(table, style, rows, columnLayout.Widths, gap, spanFlows);
            style = FitRowsToPage(table, style, rows.Heights);
            double radius = ResolveTableCornerRadius(style.CornerRadius.ToPoints(), columnLayout.Width,
                logicalTopBoundary ? rows.Heights[0] : double.PositiveInfinity,
                logicalBottomBoundary ? rows.Heights[rows.Heights.Length - 1] : double.PositiveInfinity,
                columnLayout.Widths[0], columnLayout.Widths[columnLayout.Widths.Length - 1]);
            return new PreparedTableGeometry(table, style, rows, columnLayout.Widths, columnLayout.Width, radius, cellFlows, spanFlows);
        }

        /// <summary>The style of a table that its position alone places, where the spacing of the text flow does not count.</summary>
        private static PdfTableStyle WithoutFlowSpacing(PdfTableStyle style) {
            if (style.SpacingBefore.ToPoints() <= 0D && style.SpacingAfter.ToPoints() <= 0D) return style;
            style = style.Clone();
            style.SpacingBefore = style.SpacingAfter = OfficeLength.Zero;
            return style;
        }

        /// <summary>The height a table's row can have on a page of its own. Floating tables may use the margins too.</summary>
        private double GetTablePageHeight(TableBlock table, PdfTableStyle style, bool fixedHeight = true) {
            if (isRunningContent || style.Position is { } position && (fixedHeight || !SplitsAtWordTextBottom(position)))
                return currentOpts.PageHeight.ToPoints();
            if (!tableFrameScopes.TryGetValue(table, out ContainerRenderScope? scope)) return GetMaximumBlockContinuationHeight();
            // The frame around a table already takes its own space from the page while the table is painted.
            return scope.Style.FragmentBottomInset.ToPoints() + Math.Max(
                GetFullPageContentHeight() + scope.Style.GetFragmentTopPadding(scope.IsContinuation),
                GetMeasuredContinuationFrameHeight() + scope.Style.GetFragmentTopPadding(isContinuation: true));
        }

        /// <summary>The highest row that Word runs past the text area. A higher setting is cut to the page.</summary>
        private const double WordMaximumRowHeight = 1584D;

        /// <summary>
        /// Cuts set row heights to the page. Word still draws an exact height past the bottom of the text area, and before
        /// Word 2013 layout also a minimum height of a floating table.
        /// </summary>
        private PdfTableStyle FitSetRowHeightsToPage(TableBlock table, PdfTableStyle style, double? pageHeight = null, double? firstRowMinimum = null) {
            if (!style.FitRowsToPage) return style;
            int rows = table.Rows.Count;
            double fixedPage = pageHeight ?? GetTablePageHeight(table, style), minimumPage = pageHeight ?? GetTablePageHeight(table, style, fixedHeight: false);
            double Limit(int row, bool isFixed) => !isFixed && row == 0 && firstRowMinimum.HasValue ? firstRowMinimum.Value
                : Math.Max(0D, (isFixed ? fixedPage : minimumPage) - (pageHeight.HasValue ? 0D : style.FramePadding?.Around(row, rows) ?? 0D));
            bool TooTall(int row, bool isFixed) => (isFixed ? GetTableRowFixedHeight(style, row) : GetTableRowMinHeight(style, row)) > Limit(row, isFixed);
            if (!Enumerable.Range(0, rows).Any(row => TooTall(row, true) || TooTall(row, false))) return style;
            bool minimumsOverflow = style.Position is { UsesWordOutsideEdges: true } position && !SplitsAtWordTextBottom(position);
            var minimums = new List<OfficeLength?>(rows);
            var heights = new List<OfficeLength?>(rows);
            var overflow = new List<double?>(rows);
            for (int row = 0; row < rows; row++) {
                double minimum = GetTableRowMinHeight(style, row);
                double? height = GetTableRowFixedHeight(style, row);
                double? full = style.RowOverflowHeights != null && row < style.RowOverflowHeights.Count ? style.RowOverflowHeights[row] : null;
                if (TooTall(row, true) && height <= WordMaximumRowHeight || height == null && minimumsOverflow && TooTall(row, false))
                    full ??= height ?? minimum;
                minimums.Add(OfficeLength.Points(Math.Min(minimum, Limit(row, false))));
                heights.Add(height.HasValue ? OfficeLength.Points(Math.Min(height.Value, Limit(row, true))) : null);
                overflow.Add(full);
            }
            style = style.Clone();
            style.MinRowHeight = OfficeLength.Zero;
            style.RowMinHeights = minimums;
            if (style.FixedRowHeights != null) style.FixedRowHeights = heights;
            if (overflow.Any(height => height.HasValue)) style.RowOverflowHeights = overflow;
            return style;
        }

        private PdfTableStyle FitRowsToPage(TableBlock table, PdfTableStyle style, double[] heights, double? pageHeight = null) {
            if (!style.FitRowsToPage) return style;
            // Since Word 2013 layout, a row of a floating table splits even when it may not.
            if (style.Position is { } position && SplitsAtWordTextBottom(position) &&
                Enumerable.Range(0, heights.Length).Any(row => !GetTableRowAllowBreakAcrossPages(style, row))) {
                style = style.Clone();
                style.AllowRowBreakAcrossPages = true;
                style.RowAllowBreakAcrossPages = null;
            }
            double page = (pageHeight ?? GetTablePageHeight(table, style)) + .001D;
            double Limit(int row) => page - (style.FramePadding?.Around(row, heights.Length) ?? 0D);
            bool StartsPage(int row) => heights[row] > Limit(row) &&
                (row < GetTableRepeatHeaderRowCount(style) || !GetTableRowAllowBreakAcrossPages(style, row));
            int repeated = GetTableRepeatHeaderRowCount(style);
            bool cutsHeaders = repeated > 0 && Enumerable.Range(0, repeated).Sum(row =>
                heights[row] + GetTableRowGapAfter(row, heights.Length, GetTableCellSpacing(style))) > Limit(repeated - 1);
            if (!cutsHeaders && !Enumerable.Range(0, heights.Length).Any(StartsPage)) return style;
            PdfTableStyle fitted = style.Clone();
            if (cutsHeaders) fitted.RepeatHeaderRowCount = 0;
            fitted.RowAllowBreakAcrossPages = heights.Select((_, row) =>
                (bool?)(StartsPage(row) || GetTableRowAllowBreakAcrossPages(style, row))).ToList();
            // Repeated header rows start the page together with such a row right below them. Word leaves them alone on the page before.
            bool headerStartsPage = KeepsRepeatedHeaderWithFirstBodyFragment(fitted, heights.Length) && StartsPage(style.HeaderRowCount);
            fitted.RowPageBreakBefore = heights.Select((_, row) => headerStartsPage && row <= style.HeaderRowCount ? row == 0
                : StartsPage(row) || GetTableRowPageBreakBefore(style, row)).ToList();
            return fitted;
        }
    }
}
