namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>A width-bound contained story; only the accepted cursor advances its source position.</summary>
        private sealed class PreparedCellFlow {
            public PreparedCellFlow(TableCellLayout cell, List<FootnoteUnit> units, double width) {
                Cell = cell; Units = units; Width = width;
            }
            public TableCellLayout Cell { get; }
            public List<FootnoteUnit> Units { get; }
            public double Width { get; }
            /// <summary>
            /// The height, without the cell's padding, of content the ordinary cell painter draws whole in the row's first part, such as
            /// turned text.
            /// </summary>
            public double? WholeContentHeight { get; init; }
        }

        private readonly record struct CellFlowCursor(int Unit, TableFlowCursor? Table);

        private static bool HasContainedCellBlocks(TableBlock table) => table.Cells.Any(row => row.Any(cell => cell.Blocks.Count > 0));

        /// <summary>Whether a cell of a row with ordered content is laid out as blocks itself, rather than painted whole.</summary>
        private static bool IsOrderedCell(TableCellLayout cell) =>
            cell.RowSpan <= 1 && (cell.Blocks.Count > 0 || cell.TextRotation == 0 && cell.Viewport == null &&
                !(TakesNoTextLine(cell) && cell.Paragraphs.Any(paragraph => paragraph.AnchoredCanvas != null || paragraph.Frame != null)));

        // Pictures and form fields without text beside them need no line of their own, nor does the hidden mark of an empty cell.
        // The drawings and borders of its paragraphs still show, which takes the ordinary cell painter.
        private static bool TakesNoTextLine(TableCellLayout cell) => cell.SuppressEmptyLine || cell.Blocks.Count == 0 && cell.Text.Length == 0 &&
            (cell.Images.Count > 0 || cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0);

        private static PdfTableStyle ResolveContainedTableWidth(PdfTableStyle style, double frameWidth) {
            if (style.AutomaticColumnFit is { AvailableWidth: null } fit) {
                // The table's frame and the grid inside it both fit the columns, so both start from the same width.
                style = style.Clone();
                style.AutomaticColumnFit = fit.WithAvailableWidth(frameWidth);
            }
            if (!style.PreferredWidthFraction.HasValue && !style.MaxWidthFraction.HasValue) return style;
            if ((double.IsNaN(style.FrameWidthAdjustment) || double.IsInfinity(style.FrameWidthAdjustment))) throw new ArgumentException("A table's frame adjustment must be finite.");
            if (double.IsNaN(style.ResolvedWidthAdjustment) || double.IsInfinity(style.ResolvedWidthAdjustment))
                throw new ArgumentException("A table's resolved width adjustment must be finite.");
            double referenceWidth = frameWidth + style.FrameWidthAdjustment;
            if (!(referenceWidth > 0D) || (double.IsNaN(referenceWidth) || double.IsInfinity(referenceWidth))) throw new ArgumentException("A table's relative width requires a positive finite containing frame.");
            var resolved = style.Clone();
            // The source adapter already captured physical fixed-column minima,
            // including distributed span minima. Retain the same grid floor after
            // converting a source perimeter width into the enclosed cell grid.
            double minimumWidth = (!style.AutoFitColumns || style.PreserveAuthoredPreferencesAtWidthLimit) &&
                style.ColumnMinWidths?.ConvertAll(static length => length?.ToPoints()) is { } minimums
                ? minimums.Sum(width => width ?? 0D) + Math.Max(0, minimums.Count - 1) * style.CellSpacing.ToPoints()
                : 0D;
            double Resolve(double fraction) {
                if (!(fraction > 0D) || (double.IsNaN(fraction) || double.IsInfinity(fraction))) throw new ArgumentException("A table's relative width must be positive and finite.");
                double width = referenceWidth * fraction + style.ResolvedWidthAdjustment;
                return Math.Max(minimumWidth, width);
            }
            if (style.PreferredWidthFraction.HasValue) resolved.PreferredWidth = global::OfficeIMO.OfficeLength.Points(Resolve(style.PreferredWidthFraction.Value));
            if (style.MaxWidthFraction.HasValue) resolved.MaxWidth = global::OfficeIMO.OfficeLength.Points(Resolve(style.MaxWidthFraction.Value));
            resolved.PreferredWidthFraction = null; resolved.MaxWidthFraction = null;
            return resolved;
        }

        private Dictionary<int, PreparedCellFlow[]> PrepareContainedTableCells(TableBlock table, PdfTableStyle style,
            PreparedFlowTableRows rows, double[] widths, double gap, Dictionary<(int Row, int Column), PreparedCellFlow> spanFlows) {
            var result = new Dictionary<int, PreparedCellFlow[]>();
            if (!HasContainedCellBlocks(table)) return result;
            if (style.Caption != null || style.ShrinkTextToFit)
                throw new NotSupportedException("Ordered table cell content requires table flow without captions or table text shrinking.");
            if (PdfFootnoteTraversal.References(table).Any())
                throw new NotSupportedException("Page-associated references inside ordered table cell content require a supported reference-admission profile.");
            for (int row = 0; row < table.Rows.Count; row++) {
                var cells = GetTableCellLayouts(table, row, widths.Length);
                foreach (TableCellLayout cell in cells)
                    if (cell.RowSpan > 1 && cell.Blocks.Count > 0)
                        spanFlows.Add((row, cell.Column), PrepareContainedCellFlow(cell, style, rows, row, widths, gap));
                // Rows whose merged cells alone hold ordered blocks, and rows without any, keep the ordinary row layout.
                if (!cells.Any(cell => cell.Blocks.Count > 0 && cell.RowSpan <= 1)) continue;
                var flows = new List<PreparedCellFlow>();
                double height = 0D;
                foreach (TableCellLayout cell in cells) {
                    if (cell.RowSpan > 1) continue;
                    PreparedCellFlow flow = PrepareContainedCellFlow(cell, style, rows, row, widths, gap);
                    flows.Add(flow);
                    height = Math.Max(height, (flow.WholeContentHeight ?? MeasureFootnoteUnits(flow.Units)) +
                        GetTableCellPaddingTop(style, row, cell.Column) + GetTableCellPaddingBottom(style, row, cell.Column));
                }
                result.Add(row, flows.ToArray());
                rows.IntrinsicHeights[row] = ResolveTableRowHeight(style, row, height);
            }
            // The rows were measured with a text summary of the ordered cells, so merged cells reserve their room anew.
            Array.Copy(rows.IntrinsicHeights, rows.Heights, rows.Heights.Length);
            ApplyTableRowSpanHeights(table, style, widths.Length, widths, rows.Lines, rows.Heights, rows.Leadings, gap, gap,
                (row, cell) => spanFlows.TryGetValue((row, cell.Column), out PreparedCellFlow? flow) ? MeasureFootnoteUnits(flow.Units) : null);
            return result;
        }

        private PreparedCellFlow PrepareContainedCellFlow(TableCellLayout cell, PdfTableStyle style, PreparedFlowTableRows rows,
            int row, double[] widths, double gap) {
            double width = GetTableCellWidth(widths, cell.Column, cell.ColumnSpan, gap) -
                GetTableCellPaddingLeft(style, row, cell.Column) - GetTableCellPaddingRight(style, row, cell.Column);
            double padding = GetTableCellPaddingTop(style, row, cell.Column) + GetTableCellPaddingBottom(style, row, cell.Column);
            var units = new List<FootnoteUnit>();
            if (cell.Blocks.Count == 0 && !IsOrderedCell(cell))
                return new PreparedCellFlow(cell, units, Math.Max(0D, width)) {
                    WholeContentHeight = MeasureTableCellContentHeight(cell, rows.Lines[row][cell.Column], 0,
                        rows.Lines[row][cell.Column].LineCount, rows.Leadings[row], Math.Max(1D, width))
                };
            if (cell.TextRotation != 0 || cell.Viewport != null || cell.ShrinkTextToFit)
                throw new NotSupportedException("Ordered table cell content requires horizontal flowing cells without viewports or shrinking.");
            if (!(width > 0D)) throw new ArgumentException("Cell padding leaves no width for contained flow.");
            double wrapWidth = ResolveImportedTableCellWrapWidth(cell, width, GetTableRowFont(currentOpts, rows.Bold[row]), rows.Sizes[row], currentOpts,
                rows.RunFontSizeScales[row], style.MinimumShrinkFontSize?.ToPoints() ?? 6D, style.AutoFitWidthUsesContentMinimum);
            units = MeasureOrderedCellBlocks(GetContainedCellBlocks(cell, style, rows, row), width,
                GetTableCellPaddingLeft(style, row, cell.Column), GetTableCellPaddingRight(style, row, cell.Column), GetTableCellAnchorArea(cell, width), wrapWidth > width ? wrapWidth : null);
            double objects = MeasureTableCellObjectStackHeight(cell, width);
            if (objects > 0D)
                units.Add(new FootnoteUnit {
                    ObjectCell = cell, ObjectAlignment = GetTableCellAlignment(style, row, cell.Column, cell.ColumnSpan, cell.Text), Advance = objects,
                    Before = units.Count == 0 ? 0D : TableCellCheckBoxGap, Width = width
                });
            CompleteFootnoteUnitMeasurements(units);
            foreach (FootnoteUnit unit in units) unit.MaximumKeepHeight = Math.Max(0D, GetFullPageContentHeight() - padding);
            return new PreparedCellFlow(cell, units, width);
        }

        private static IPdfBlock[] GetContainedCellBlocks(TableCellLayout cell, PdfTableStyle tableStyle,
            PreparedFlowTableRows rows, int row) {
            if (TakesNoTextLine(cell)) return Array.Empty<IPdfBlock>();
            IReadOnlyList<IPdfBlock> captured = cell.Blocks.Count > 0 ? cell.Blocks : cell.Paragraphs.Count > 0
                ? cell.Paragraphs.Select(paragraph => (IPdfBlock)paragraph.ToBlock()).ToArray()
                : new IPdfBlock[] { new RichParagraphBlock(cell.Runs,
                    MapTableCellAlignment(GetTableCellAlignment(tableStyle, row, cell.Column, cell.ColumnSpan, cell.Text)), null).InheritRightToLeft(tableStyle.IsRightToLeft) };
            return captured.Select(ApplyCellDefaults).ToArray();

            IPdfBlock ApplyCellDefaults(IPdfBlock block) {
                if (block is ContainerBlock { FrameTable: null } container)
                    return new ContainerBlock(container.Blocks.Select(ApplyCellDefaults), container.Style, container.UseDefaultPanelStyle);
                if (block is not RichParagraphBlock paragraph) return block;
                var style = paragraph.Style?.Clone() ?? new PdfParagraphStyle();
                style.FontSize ??= global::OfficeIMO.OfficeLength.Points(rows.Sizes[row]);
                style.LineHeight ??= rows.Leadings[row] / rows.Sizes[row];
                // SpacingBefore is a non-nullable captured value; its default
                // already is zero. Only a missing after-spacing inherits zero
                // from the ordinary cell contract rather than page defaults.
                style.SpacingAfter ??= global::OfficeIMO.OfficeLength.Points(0D);
                var inheritedColor = row < tableStyle.HeaderRowCount ? tableStyle.HeaderTextColor
                    : row >= rows.Heights.Length - tableStyle.FooterRowCount ? tableStyle.FooterTextColor
                    : tableStyle.TextColor;
                return new RichParagraphBlock(paragraph.Runs.Select(run => run.WithInheritedFontStyle(rows.Bold[row], false)),
                    paragraph, style, inheritedColor);
            }
        }
    }
}
