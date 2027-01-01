using System.Linq;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        // The mark of a paragraph that has any border property, "nil" borders included, keeps its line. "none" without a size
        // and distance is the same as no border.
        private static bool HasNativeHiddenCellMark(WordTableCell cell) =>
            cell.Node().WChild("tcPr").WChild("hideMark") is { Exists: true } mark && mark.IsOn() &&
            (EnumerateNativeTableCellElements(cell).OfType<WordParagraph>().LastOrDefault() is not { } paragraph || !HasNativeParagraphBorderProperty(GetNativeEffectiveParagraphBorders(paragraph)));

        private static bool HasNativeParagraphBorderProperty(NativeParagraphBorders borders) {
            return IsSet(borders.Top) || IsSet(borders.Right) || IsSet(borders.Bottom) || IsSet(borders.Left) || IsSet(borders.Between);

            static bool IsSet(NativeParagraphBorderSide side) =>
                side.Style != null && side.Style != "none" || side.Size > 0U || side.Space > 0U;
        }

        /// <summary>Reads the cell margins that a row sets in place of its table's. The margins of a single cell still win.</summary>
        private static PdfCore.PdfCellPadding? ReadNativeTableRowMarginExceptions(WordTableRow row) {
            OfficeXmlNode margins = row.Node().WChild("tblPrEx").WChild("tblCellMar");
            OfficeXmlNode top = margins.WChild("top");
            OfficeXmlNode bottom = margins.WChild("bottom");
            double? topPoints = top.WAttr("type") == "dxa" ? ConvertNativeTwipsToPoints(top.WAttr("w")) : null;
            double? bottomPoints = bottom.WAttr("type") == "dxa" ? ConvertNativeTwipsToPoints(bottom.WAttr("w")) : null;
            (_, _, double? left, double? right) = ReadNativeTableCellMarginDefault(margins);
            if (!topPoints.HasValue && !bottomPoints.HasValue && !left.HasValue && !right.HasValue) return null;
            return new PdfCore.PdfCellPadding {
                Top = topPoints.HasValue ? OfficeLength.Points(topPoints.Value) : null,
                Bottom = bottomPoints.HasValue ? OfficeLength.Points(bottomPoints.Value) : null,
                Left = left.HasValue ? OfficeLength.Points(left.Value) : null,
                Right = right.HasValue ? OfficeLength.Points(right.Value) : null
            };
        }

        /// <summary>Resolves authored row heights into physical Word cell boxes, including effective vertical cell margins.</summary>
        private static void ApplyNativeUnspacedTableRowMargins(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style,
            NativeTableStyleDefaults defaults, bool cellsSetBorders) {
            // Without a common grid of borders, no cell knows which of its sides are its own.
            if (cellsSetBorders && !style.CollapseHorizontalCellBorders || !style.CellPaddingFromBorderInterior || style.BorderFrame?.StaysOnPage == true)
                style.BreakBorders = null;
            // Spaced cells use their independent border-frame geometry instead.
            if (style.CellSpacing.ToPoints() > 0D || style.BorderFrame?.Border != null) {
                style.BreakBorders = null;
                return;
            }
            IReadOnlyList<WordTableRow> sourceRows = GetNativeVisibleTableRows(table);
            var minimums = style.RowMinHeights?.Select(static length => length?.ToPoints()).ToList() ?? new List<double?>();
            var fixedHeights = style.FixedRowHeights?.Select(static length => length?.ToPoints()).ToList() ?? new List<double?>();
            while (minimums.Count < sourceRows.Count) minimums.Add(null);
            while (fixedHeights.Count < sourceRows.Count) fixedHeights.Add(null);
            bool hasMinimum = false, hasFixed = false;
            var rules = new NativeTableRowRules(table, layout, style, defaults);
            var topMargins = new double[sourceRows.Count];
            for (int row = 0; row < sourceRows.Count; row++) {
                double top = GetNativeTableRowMargin(layout, style, row, top: true);
                double bottom = GetNativeTableRowMargin(layout, style, row, top: false);
                double textTop = rules.TextTop(row, top);
                topMargins[row] = top;
                ApplyNativeRowTextInsets(layout, style, rules, row, textTop, bottom);
                OfficeXmlNode height = sourceRows[row].Node().WChild("trPr").WChild("trHeight");
                uint? heightValue = height.WUInt32("val");
                string? heightRule = height.WAttr("hRule");
                if (heightValue is not > 0 || heightRule == "auto") continue;
                // Word's rows run from the top of one rule to the top of the next; the PDF rows meet inside the rules.
                double points = heightValue.Value / 20D + bottom + rules.Above(row + 1) - rules.Above(row);
                if (heightRule == "exact") {
                    fixedHeights[row] = Math.Max(.001D, points);
                    hasFixed = true;
                } else {
                    minimums[row] = points + textTop;
                    hasMinimum = true;
                }
            }
            AlignNativeRowRules(layout, style, rules);
            PrepareNativeTableBreakBorders(layout, style, rules, topMargins);
            if (hasFixed) style.FixedRowHeights = (fixedHeights) is { } lengths2322 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths2322, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
            if (hasMinimum) style.RowMinHeights = (minimums) is { } lengths2386 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths2386, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
        }

        /// <summary>Gives every cell of a row the row's text position, whichever cells or neighbours carry the rules.</summary>
        private static void ApplyNativeRowTextInsets(TableLayout layout, PdfCore.PdfTableStyle style, NativeTableRowRules rules,
            int row, double textTop, double bottom) {
            int column = GetNativeTableRowStartColumn(layout, row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                int span = GetNativeCellColumnSpan(cell);
                if (!IsNativeVerticalMergeContinuation(cell)) {
                    PdfCore.PdfCellPadding? padding = null;
                    style.CellPaddings?.TryGetValue((row, column), out padding);
                    int end = GetNativeCellEndRow(layout, cell, row) + 1;
                    // Layout already insets each cell by the part of its own rules that lies inside the cell.
                    double topPadding = Math.Max(0D, textTop - rules.Above(row) - rules.CellInset(row, column, span));
                    double bottomPadding = Math.Max(0D, bottom + rules.Above(end) - rules.CellInset(end, column, span));
                    if (Math.Abs((padding?.Top?.ToPoints() ?? style.EffectiveCellPaddingTop) - topPadding) > .0001D ||
                        Math.Abs((padding?.Bottom?.ToPoints() ?? style.EffectiveCellPaddingBottom) - bottomPadding) > .0001D)
                        // Replace the effective PDF value without modifying source cells or caller-owned padding objects.
                        style.SetCellPadding(row, column, new PdfCore.PdfCellPadding {
                            Left = padding?.Left, Right = padding?.Right,
                            Top = OfficeLength.Points(topPadding), Bottom = OfficeLength.Points(bottomPadding)
                        });
                }
                column += span;
            }
        }

        /// <summary>Word draws the rules of one row boundary down from the same line, so a thin one lies at the top of a thick one.</summary>
        private static void AlignNativeRowRules(TableLayout layout, PdfCore.PdfTableStyle style, NativeTableRowRules rules) {
            if (!rules.HasUnevenRule()) return;
            MaterializeNativeTableBorderGrid(style, layout);
            foreach (var cell in EnumerateNativeTableCellPositions(layout)) {
                if (!style.CellBorders!.TryGetValue((cell.Row, cell.Column), out PdfCore.PdfCellBorder? border)) continue;
                int end = GetNativeCellEndRow(layout, cell.Cell, cell.Row) + 1;
                double top = rules.Rise(cell.Row, GetNativeFrameSide(border, top: true)), bottom = rules.Rise(end, GetNativeFrameSide(border, top: false));
                if (top <= .001D && bottom <= .001D) continue;
                PdfCore.PdfCellBorder aligned = border.Clone();
                if (top > .001D) aligned.TopBorder = Raise(GetNativeFrameSide(border, top: true)!, top);
                if (bottom > .001D) aligned.BottomBorder = Raise(GetNativeFrameSide(border, top: false)!, bottom);
                style.SetCellBorder(cell.Row, cell.Column, aligned);
            }

            static PdfCore.PdfCellBorderSide Raise(PdfCore.PdfCellBorderSide side, double rise) {
                PdfCore.PdfCellBorderSide raised = side.Clone();
                raised.PaintRise = rise;
                return raised;
            }
        }

        private static int GetNativeCellEndRow(TableLayout layout, WordTableCell cell, int row) =>
            Math.Min(row + GetNativeCellRowSpan(cell), layout.Rows.Count) - 1;

        /// <summary>Word leaves room for whole twips of a rule: 17 for a size of 7 eighths of a point.</summary>
        private static double InWholeTwips(double points) => Math.Floor(points * 20D + .001D) / 20D;

        /// <summary>The horizontal rules between table rows. Rule 0 is the top of the table and the last one its bottom.</summary>
        private sealed class NativeTableRowRules {
            // Store each visible stretch once. A wide merged cell costs the same as a narrow one.
            private sealed class Rule {
                private readonly List<(int Start, int End, PdfCore.PdfCellBorderSide Side)> _runs = new();
                internal double Thickest { get; private set; }
                internal double Thinnest { get; private set; } = double.PositiveInfinity;
                internal double OuterHalf { get; private set; }

                internal void Add(int column, int end, PdfCore.PdfCellBorderSide? side, ISet<int>? hidden = null) {
                    if (side == null || column >= end) return;
                    int start = column;
                    if (hidden != null) {
                        foreach (int gap in hidden.OrderBy(i => i)) {
                            if (gap < 0 || gap >= end - column) continue;
                            if (start < column + gap) Append(start, column + gap);
                            start = column + gap + 1;
                        }
                    }
                    if (start < end) Append(start, end);

                    void Append(int from, int to) {
                        _runs.Add((from, to, side));
                        if (side.PaintThickness <= 0D) return;
                        Thickest = Math.Max(Thickest, side.PaintThickness);
                        Thinnest = Math.Min(Thinnest, side.PaintThickness);
                        OuterHalf = Math.Max(OuterHalf, side.Width.ToPoints() / 2D);
                    }
                }

                internal void Sort() => _runs.Sort((a, b) => a.Start.CompareTo(b.Start));

                internal double Inset(int column, int end, bool outer) {
                    int low = 0, high = _runs.Count;
                    while (low < high) {
                        int middle = (low + high) / 2;
                        if (_runs[middle].End <= column) low = middle + 1;
                        else high = middle;
                    }
                    double inset = 0D;
                    for (int i = low; i < _runs.Count && _runs[i].Start < end; i++) {
                        var side = _runs[i].Side;
                        inset = Math.Max(inset, outer ? side.PaintThickness - side.Width.ToPoints() / 2D : side.PaintThickness / 2D);
                    }
                    return inset;
                }
            }

            private readonly Rule[] _tops, _bottoms;
            private readonly int _rows, _columns;

            internal NativeTableRowRules(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) {
                _rows = layout.Rows.Count;
                _columns = Math.Max(1, layout.ColumnWidths.Length);
                _tops = Enumerable.Range(0, _rows + 1).Select(_ => new Rule()).ToArray();
                _bottoms = Enumerable.Range(0, _rows + 1).Select(_ => new Rule()).ToArray();
                var ordinary = new PdfCore.PdfCellBorderSide { Color = style.BorderColor, Width = style.BorderWidth };
                foreach (var cell in EnumerateNativeTableCellPositions(layout)) {
                    PdfCore.PdfCellBorder? border = null;
                    style.CellBorders?.TryGetValue((cell.Row, cell.Column), out border);
                    int end = GetNativeCellEndRow(layout, cell.Cell, cell.Row) + 1;
                    int last = Math.Min(cell.Column + cell.ColumnSpan, _columns);
                    _tops[cell.Row].Add(cell.Column, last, border == null ? ordinary : GetNativeFrameSide(border, top: true), border?.HiddenTopColumnSegments);
                    _bottoms[end].Add(cell.Column, last, border == null ? ordinary : GetNativeFrameSide(border, top: false), border?.HiddenBottomColumnSegments);
                }
                AddRulesInsideMergedCells(table, layout, defaults);
                foreach (Rule rule in _tops) rule.Sort();
                foreach (Rule rule in _bottoms) rule.Sort();
            }

            /// <summary>The cells of a merged cell set rules between its rows. Word hides them and still leaves room for them.</summary>
            private void AddRulesInsideMergedCells(WordTable table, TableLayout layout, NativeTableStyleDefaults defaults) {
                PdfCore.PdfCellBorderSide? shared = null;
                bool hasShared = false;
                for (int row = 0; row < _rows; row++) {
                    int column = GetNativeTableRowStartColumn(layout, row);
                    foreach (WordTableCell cell in layout.Rows[row]) {
                        if (IsNativeHorizontalMergeContinuation(cell)) continue;
                        int span = GetNativeCellColumnSpan(cell);
                        if (cell.HasVerticalMerge) {
                            if (IsNativeVerticalMergeContinuation(cell)) Add(_tops, row, NativeBorderEdge.Top);
                            if (row + 1 < _rows && GetNativeCellAt(layout, row + 1, column) is { } next && IsNativeVerticalMergeContinuation(next))
                                Add(_bottoms, row + 1, NativeBorderEdge.Bottom);
                        }
                        column += span;

                        void Add(Rule[] sides, int rule, NativeBorderEdge edge) {
                            PdfCore.PdfCellBorderSide? side = HasNativeDirectCellBorder(cell.Borders, edge)
                                ? CreateNativeCellBorderSide(cell.PropertiesNode().WChild("tcBorders").WChild(edge == NativeBorderEdge.Top ? "top" : "bottom"))
                                : Inherited(cell);
                            sides[rule].Add(column, Math.Min(column + span, _columns), side);
                        }
                    }
                }

                // A row's own exceptions come before the borders of the table.
                PdfCore.PdfCellBorderSide? Inherited(WordTableCell cell) {
                    OfficeXmlNode exception = cell.Node().Ancestor(WordXml.W, "tr").WChild("tblPrEx").WChild("tblBorders").WChild("insideH");
                    if (exception.Exists) return CreateNativeCellBorderSide(exception);
                    if (hasShared) return shared;
                    hasShared = true;
                    OfficeXmlNode inside = table.PropertiesNode().WChild("tblBorders").WChild("insideH");
                    return shared = CreateNativeCellBorderSide(inside.Exists ? inside : defaults.Borders.WChild("insideH"));
                }
            }

            /// <summary>The thickest rule that the row below this position declares itself.</summary>
            internal double DeclaredTop(int rule) =>
                InWholeTwips(_tops[rule].Thickest);

            /// <summary>
            /// Where the text of a row starts below the top of its rule. A row's own top rule adds to its top margin. A rule
            /// that only the row above declares lies within that margin.
            /// </summary>
            internal double TextTop(int row, double margin) => Math.Max(DeclaredTop(row) + margin, InWholeTwips(Thickness(row)));

            internal double Thickness(int rule) => Math.Max(_tops[rule].Thickest, _bottoms[rule].Thickest);

            /// <summary>The part of the rule above the line where the PDF rows meet: half of it, or the outer stroke's half at the table's edge.</summary>
            internal double Above(int rule) => rule == 0 ? _tops[rule].OuterHalf
                : rule < _rows ? Thickness(rule) / 2D
                : Thickness(rule) - _bottoms[rule].OuterHalf;

            /// <summary>Whether cells of one row boundary have rules of different thickness.</summary>
            internal bool HasUnevenRule() => Enumerable.Range(0, _rows + 1).Any(rule => {
                double whole = Thickness(rule);
                return Math.Min(_tops[rule].Thinnest, _bottoms[rule].Thinnest) < whole - .001D;
            });

            /// <summary>How far above its usual place a side of this rule starts at the top of the whole rule.</summary>
            internal double Rise(int rule, PdfCore.PdfCellBorderSide? side) {
                double thickness = side?.PaintThickness ?? 0D;
                return thickness <= 0D ? 0D : Above(rule) - (rule == 0 ? side!.Width.ToPoints() / 2D
                    : rule < _rows ? thickness / 2D : thickness - side!.Width.ToPoints() / 2D);
            }

            /// <summary>The inset that layout itself gives a cell for the rules along one of its edges.</summary>
            internal double CellInset(int rule, int column, int span) {
                int end = Math.Min(column + span, _columns);
                bool outer = rule == 0 || rule == _rows;
                return Math.Max(_tops[rule].Inset(column, end, outer), _bottoms[rule].Inset(column, end, outer));
            }
        }

        /// <summary>Word neighbors use the row's largest effective vertical margins for their text alignment frame.</summary>
        private static void ApplyNativeRowVerticalMargins(TableLayout layout, PdfCore.PdfTableStyle style, int row, double top, double bottom) {
            int column = layout.GetRowStartColumn(row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                int span = GetNativeCellColumnSpan(cell);
                if (!IsNativeVerticalMergeContinuation(cell)) {
                    PdfCore.PdfCellPadding? padding = null;
                    style.CellPaddings?.TryGetValue((row, column), out padding);
                    double ownTop = padding?.Top?.ToPoints() ?? style.EffectiveCellPaddingTop;
                    double ownBottom = padding?.Bottom?.ToPoints() ?? style.EffectiveCellPaddingBottom;
                    if (ownTop < top && style.BorderFrame?.Border != null &&
                        style.CellBorders?.TryGetValue((row, column), out PdfCore.PdfCellBorder? border) == true &&
                        border.PaintInsideFrame) {
                        // Text aligns on the shared row margin, but each separate
                        // cell retains its authored top margin inside that frame.
                        PdfCore.PdfCellBorder prepared = border.Clone();
                        prepared.PaintTopInset = top - ownTop;
                        style.SetCellBorder(row, column, prepared);
                    }
                    if (ownTop < top || ownBottom < bottom) {
                        // Replace the effective PDF value without modifying source cells or caller-owned padding objects.
                        style.SetCellPadding(row, column, new PdfCore.PdfCellPadding {
                            Left = padding?.Left, Right = padding?.Right, Bottom = global::OfficeIMO.OfficeLength.Points(bottom), Top = global::OfficeIMO.OfficeLength.Points(top)
                        });
                    }
                }
                column += span;
            }
        }
    }
}
