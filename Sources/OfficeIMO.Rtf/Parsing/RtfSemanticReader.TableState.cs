using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private void BeginTableRow() {
            if (_currentRow != null) {
                _currentCellDefinitionIndex = 0;
                _pendingCellProperties = new PendingTableCellProperties();
                return;
            }

            if (_currentTable == null) {
                _currentTable = new RtfTable();
                AddDocumentBlock(_currentTable);
            }

            _currentRow = _currentTable.AddRow();
            _currentCellIndex = 0;
            _currentCellDefinitionIndex = 0;
            _currentParagraphIsInTable = false;
            _pendingCellProperties = new PendingTableCellProperties();
            _currentRowBorderSide = null;
            _currentRowPadding = new RowBoxMeasurements();
            _currentRowSpacing = new RowBoxMeasurements();
        }

        private void AddTableCellBoundary(int? boundaryTwips) {
            if (_currentRow == null) {
                BeginTableRow();
            }

            RtfTableCell cell;
            if (_currentRow!.Cells.Count > _currentCellDefinitionIndex) {
                cell = _currentRow.Cells[_currentCellDefinitionIndex];
                cell.RightBoundaryTwips = boundaryTwips;
            } else {
                cell = _currentRow.AddCell(RtfNativeUnits.FromTwips(boundaryTwips));
            }

            _pendingCellProperties.ApplyTo(cell);
            _pendingCellProperties = new PendingTableCellProperties();
            _currentCellDefinitionIndex++;
        }

        private void FlushTableCell(CharacterState state) {
            ApplyParagraphState(_currentParagraph, state);
            AddParagraphToCurrentCell(_currentParagraph);
            _currentParagraph = new RtfParagraph();
            _currentParagraphIsInTable = false;
            _currentCellIndex++;
        }

        private void EndTableRow(CharacterState state) {
            if (_currentParagraph.Inlines.Count > 0) {
                FlushTableCell(state);
            }

            _currentRow = null;
            _currentCellIndex = 0;
            _currentCellDefinitionIndex = 0;
            _currentParagraphIsInTable = false;
        }

        private void BeginNestedTable(int level, CharacterState state, int position) {
            if (level < 2) return;
            if (_nestedTableContexts.Count > 0 && _nestedTableContexts[_nestedTableContexts.Count - 1].Level >= level) return;
            // The outer table occupies one level, even when every nesting control is in the same RTF group.
            _limits.CheckTableDepth(_nestedTableContexts.Count + 2, position);
            if (_currentParagraph.Inlines.Count > 0) {
                ApplyParagraphState(_currentParagraph, state);
                if (_nestedTableContexts.Count > 0) {
                    _nestedTableContexts[_nestedTableContexts.Count - 1].CurrentCellBlocks.Add(_currentParagraph);
                } else {
                    AddParagraphToCurrentCell(_currentParagraph);
                }
                _currentParagraph = new RtfParagraph();
            }

            if (_currentRow == null) BeginTableRow();
            _nestedTableContexts.Add(new NestedTableContext(level));
            _currentParagraphIsInTable = true;
        }

        private void FlushNestedTableCell(CharacterState state) {
            if (_nestedTableContexts.Count == 0) return;
            NestedTableContext context = _nestedTableContexts[_nestedTableContexts.Count - 1];
            if (_currentParagraph.Inlines.Count > 0 || context.CurrentCellBlocks.Count == 0) {
                ApplyParagraphState(_currentParagraph, state);
                context.CurrentCellBlocks.Add(_currentParagraph);
            }
            _currentParagraph = new RtfParagraph();
            context.StartNextCell();
        }

        private void ReadNestedTableProperties(RtfGroup group, CharacterState state) {
            if (_nestedTableContexts.Count == 0) return;
            NestedTableContext context = _nestedTableContexts[_nestedTableContexts.Count - 1];
            _nestedTableContexts.RemoveAt(_nestedTableContexts.Count - 1);
            context.RemoveTrailingEmptyCell();
            bool startsNewNestedTable = _nestedTableBoundaryLevels.Remove(context.Level);

            RtfTable? outerTable = _currentTable;
            RtfTableRow? outerRow = _currentRow;
            int outerCellIndex = _currentCellIndex;
            int outerDefinitionIndex = _currentCellDefinitionIndex;
            PendingTableCellProperties outerPending = _pendingCellProperties;
            RtfTableRowBorderSide? outerBorder = _currentRowBorderSide;
            RowBoxMeasurements outerPadding = _currentRowPadding;
            RowBoxMeasurements outerSpacing = _currentRowSpacing;
            bool outerInTable = _currentParagraphIsInTable;
            RtfParagraph outerParagraph = _currentParagraph;

            RtfTableCell? outerCell = null;
            List<IRtfBlock>? parentBlocks = null;
            RtfTable? existingNested;
            if (_nestedTableContexts.Count > 0) {
                parentBlocks = _nestedTableContexts[_nestedTableContexts.Count - 1].CurrentCellBlocks;
                existingNested = startsNewNestedTable ? null : FindTrailingNestedTable(parentBlocks);
            } else {
                if (_currentRow == null) BeginTableRow();
                while (_currentRow!.Cells.Count <= _currentCellIndex) _currentRow.AddCell();
                outerCell = _currentRow.Cells[_currentCellIndex];
                existingNested = startsNewNestedTable ? null : FindTrailingNestedTable(outerCell.Blocks);
            }

            var nested = existingNested ?? new RtfTable();
            _currentTable = nested;
            RtfTableRow nestedRow = nested.AddRow();
            _currentRow = nestedRow;
            _currentCellIndex = 0;
            _currentCellDefinitionIndex = 0;
            _pendingCellProperties = new PendingTableCellProperties();
            _currentRowBorderSide = null;
            _currentRowPadding = new RowBoxMeasurements();
            _currentRowSpacing = new RowBoxMeasurements();
            _currentParagraph = new RtfParagraph();
            _currentParagraphIsInTable = true;

            // Only row and cell properties apply here; structural controls (row and cell ends, nesting level)
            // would end or replace the nested row while it is being built.
            foreach (RtfControlWord control in group.Children.OfType<RtfControlWord>()) {
                if (!IsNestedTableStructureControl(control.Name)) TryApplyTableControl(control, state);
            }

            while (nestedRow.Cells.Count < context.Cells.Count) nestedRow.AddCell();
            for (int cellIndex = 0; cellIndex < context.Cells.Count; cellIndex++) {
                foreach (IRtfBlock block in context.Cells[cellIndex]) {
                    AddNestedCellBlock(nestedRow.Cells[cellIndex], block);
                }
            }

            _currentTable = outerTable;
            _currentRow = outerRow;
            _currentCellIndex = outerCellIndex;
            _currentCellDefinitionIndex = outerDefinitionIndex;
            _pendingCellProperties = outerPending;
            _currentRowBorderSide = outerBorder;
            _currentRowPadding = outerPadding;
            _currentRowSpacing = outerSpacing;
            _currentParagraphIsInTable = outerInTable;
            _currentParagraph = outerParagraph;
            if (existingNested == null) {
                CountSemanticBlock();
                if (parentBlocks != null) {
                    parentBlocks.Add(nested);
                } else {
                    outerCell!.AddParsedTable(nested);
                }
            }
        }

        private static bool IsNestedTableStructureControl(string name) =>
            name is "trowd" or "nestrow" or "row" or "cell" or "nestcell" or "itap" or "intbl";

        private void ReadNestedTableBoundary(RtfGroup group) {
            RtfControlWord? control = group.Children
                .OfType<RtfControlWord>()
                .FirstOrDefault(item => item.Name == "officeimonestedtableboundary");
            if (control?.Parameter is int level && level >= 2) {
                _nestedTableBoundaryLevels.Add(Math.Min(15, level));
            }
        }

        private static void AddNestedCellBlock(RtfTableCell cell, IRtfBlock block) {
            if (block is RtfParagraph paragraph) {
                cell.AddParsedParagraph(paragraph);
            } else if (block is RtfTable table) {
                cell.AddParsedTable(table);
            }
        }

        private static RtfTable? FindTrailingNestedTable(IReadOnlyList<IRtfBlock> blocks) {
            for (int index = blocks.Count - 1; index >= 0; index--) {
                if (blocks[index] is RtfTable table) {
                    for (int trailingIndex = index + 1; trailingIndex < blocks.Count; trailingIndex++) {
                        if (!(blocks[trailingIndex] is RtfParagraph paragraph) || paragraph.Inlines.Count > 0) {
                            return null;
                        }
                    }

                    return table;
                }

                if (!(blocks[index] is RtfParagraph trailingParagraph) || trailingParagraph.Inlines.Count > 0) {
                    break;
                }
            }

            return null;
        }

        private sealed class NestedTableContext {
            public NestedTableContext(int level) {
                Level = level;
                Cells.Add(new List<IRtfBlock>());
            }

            public int Level { get; }

            public List<List<IRtfBlock>> Cells { get; } = new List<List<IRtfBlock>>();

            public List<IRtfBlock> CurrentCellBlocks => Cells[Cells.Count - 1];

            public void StartNextCell() => Cells.Add(new List<IRtfBlock>());

            public void RemoveTrailingEmptyCell() {
                if (Cells.Count > 1 && CurrentCellBlocks.Count == 0) Cells.RemoveAt(Cells.Count - 1);
            }
        }

        private void AddParagraphToCurrentCell(RtfParagraph paragraph) {
            if (_currentRow == null) {
                BeginTableRow();
            }

            while (_currentRow!.Cells.Count <= _currentCellIndex) {
                _currentRow.AddCell();
            }

            CountSemanticBlock();
            _currentRow.Cells[_currentCellIndex].AddParsedParagraph(paragraph);
        }

        private void BeginPendingCellBorder(RtfTableCellBorderSide side) {
            _currentRowBorderSide = null;
            _pendingCellProperties.CurrentBorderSide = side;
            _pendingCellProperties.GetBorder(side).Style = RtfTableCellBorderStyle.Single;
        }

        private void BeginTableRowBorder(CharacterState state, RtfTableRowBorderSide side) {
            if (_currentRow == null) {
                BeginTableRow();
            }

            state.CurrentParagraphBorderSide = null;
            state.CurrentPageBorderSide = null;
            _pendingCellProperties.CurrentBorderSide = null;
            _currentRowBorderSide = side;
            _currentRow!.GetBorder(side).Style = RtfTableCellBorderStyle.Single;
        }

        private void ApplyPendingCellBorderStyle(RtfTableCellBorderStyle style, bool explicitReset) {
            RtfTableCellBorder? border = _pendingCellProperties.GetCurrentBorder();
            if (border != null) {
                border.Style = style;
                // Keep \brdrnone distinct from an untouched or unspecified border after normalization.
                if (explicitReset) border.WidthTwips ??= 0;
            }
        }

        private void ApplyPendingCellBorderWidth(int? widthHalfPoints) {
            RtfTableCellBorder? border = _pendingCellProperties.GetCurrentBorder();
            if (border != null) {
                border.WidthTwips = widthHalfPoints;
            }
        }

        private void ApplyPendingCellBorderColor(int? colorIndex) {
            RtfTableCellBorder? border = _pendingCellProperties.GetCurrentBorder();
            if (border != null) {
                border.ColorIndex = colorIndex;
            }
        }

        private void BeginParagraphBorder(CharacterState state, RtfParagraphBorderSide side) {
            state.CurrentParagraphBorderSide = side;
            state.CurrentPageBorderSide = null;
            _currentRowBorderSide = null;
            _pendingCellProperties.CurrentBorderSide = null;
            state.GetParagraphBorder(side).Style = RtfParagraphBorderStyle.Single;
        }

        private void ApplyCurrentBorderStyle(CharacterState state, RtfParagraphBorderStyle style, bool explicitTableReset = false) {
            if (state.CurrentPageBorderSide.HasValue && TryApplyCurrentPageBorderStyle(state, ToPageBorderStyle(style))) {
                return;
            }

            RtfParagraphBorder? paragraphBorder = state.GetCurrentParagraphBorder();
            if (paragraphBorder != null) {
                paragraphBorder.Style = style;
                return;
            }

            if (state.CurrentCharacterBorderActive) {
                state.CharacterBorder.Style = style;
                return;
            }

            RtfTableRowBorder? rowBorder = GetCurrentRowBorder();
            if (rowBorder != null) {
                rowBorder.Style = ToCellBorderStyle(style);
                if (explicitTableReset) rowBorder.WidthTwips ??= 0;
                return;
            }

            ApplyPendingCellBorderStyle(ToCellBorderStyle(style), explicitTableReset);
        }

        private void ApplyCurrentBorderWidth(CharacterState state, int? width) {
            if (state.CurrentPageBorderSide.HasValue && TryApplyCurrentPageBorderWidth(state, width)) {
                return;
            }

            RtfParagraphBorder? paragraphBorder = state.GetCurrentParagraphBorder();
            if (paragraphBorder != null) {
                paragraphBorder.WidthTwips = width;
                return;
            }

            if (state.CurrentCharacterBorderActive) {
                state.CharacterBorder.WidthTwips = width;
                return;
            }

            RtfTableRowBorder? rowBorder = GetCurrentRowBorder();
            if (rowBorder != null) {
                rowBorder.WidthTwips = width;
                return;
            }

            ApplyPendingCellBorderWidth(width);
        }

        private void ApplyCurrentBorderColor(CharacterState state, int? colorIndex) {
            if (state.CurrentPageBorderSide.HasValue && TryApplyCurrentPageBorderColor(state, colorIndex)) {
                return;
            }

            RtfParagraphBorder? paragraphBorder = state.GetCurrentParagraphBorder();
            if (paragraphBorder != null) {
                paragraphBorder.ColorIndex = colorIndex;
                return;
            }

            if (state.CurrentCharacterBorderActive) {
                state.CharacterBorder.ColorIndex = colorIndex;
                return;
            }

            RtfTableRowBorder? rowBorder = GetCurrentRowBorder();
            if (rowBorder != null) {
                rowBorder.ColorIndex = colorIndex;
                return;
            }

            ApplyPendingCellBorderColor(colorIndex);
        }

        private RtfTableRowBorder? GetCurrentRowBorder() {
            return _currentRow != null && _currentRowBorderSide.HasValue
                ? _currentRow.GetBorder(_currentRowBorderSide.Value)
                : null;
        }

        private void ApplyTableRowShadingPattern(RtfShadingPattern pattern) {
            if (_currentRow != null) {
                _currentRow.ShadingPattern = pattern;
            }
        }

        private void SetTableRowPadding(RtfBoxSide side, int? value) {
            if (_currentRow == null) return;
            SetTableRowPaddingProperty(side, _currentRowPadding.SetValue(side, value));
        }

        private void SetTableRowPaddingUnit(RtfBoxSide side, int? unit) {
            if (_currentRow == null) return;
            SetTableRowPaddingProperty(side, _currentRowPadding.SetUnit(side, unit));
        }

        private void SetTableRowPaddingProperty(RtfBoxSide side, int? value) {
            if (_currentRow == null) return;
            switch (side) {
                case RtfBoxSide.Top:
                    _currentRow.PaddingTopTwips = value;
                    return;
                case RtfBoxSide.Left:
                    _currentRow.PaddingLeftTwips = value;
                    return;
                case RtfBoxSide.Bottom:
                    _currentRow.PaddingBottomTwips = value;
                    return;
                default:
                    _currentRow.PaddingRightTwips = value;
                    return;
            }
        }

        private void SetTableRowSpacing(RtfBoxSide side, int? value) {
            if (_currentRow == null) return;
            SetTableRowSpacingProperty(side, _currentRowSpacing.SetValue(side, value));
        }

        private void SetTableRowSpacingUnit(RtfBoxSide side, int? unit) {
            if (_currentRow == null) return;
            SetTableRowSpacingProperty(side, _currentRowSpacing.SetUnit(side, unit));
        }

        private void SetTableRowSpacingProperty(RtfBoxSide side, int? value) {
            if (_currentRow == null) return;
            switch (side) {
                case RtfBoxSide.Top:
                    _currentRow.SpacingTopTwips = value;
                    return;
                case RtfBoxSide.Left:
                    _currentRow.SpacingLeftTwips = value;
                    return;
                case RtfBoxSide.Bottom:
                    _currentRow.SpacingBottomTwips = value;
                    return;
                default:
                    _currentRow.SpacingRightTwips = value;
                    return;
            }
        }

        private void SetTableRowHorizontalAnchor(RtfTableHorizontalAnchor anchor) {
            if (_currentRow != null) {
                _currentRow.HorizontalAnchor = anchor;
            }
        }

        private void SetTableRowVerticalAnchor(RtfTableVerticalAnchor anchor) {
            if (_currentRow != null) {
                _currentRow.VerticalAnchor = anchor;
            }
        }

        private void SetTableRowHorizontalPosition(RtfTableHorizontalPosition position, int? value) {
            if (_currentRow == null) return;
            _currentRow.HorizontalPosition = position;
            _currentRow.HorizontalPositionTwips = value;
        }

        private void SetTableRowVerticalPosition(RtfTableVerticalPosition position, int? value) {
            if (_currentRow == null) return;
            _currentRow.VerticalPosition = position;
            _currentRow.VerticalPositionTwips = value;
        }

        private static RtfTableCellBorderStyle ToCellBorderStyle(RtfParagraphBorderStyle style) {
            switch (style) {
                case RtfParagraphBorderStyle.Double:
                    return RtfTableCellBorderStyle.Double;
                case RtfParagraphBorderStyle.Dotted:
                    return RtfTableCellBorderStyle.Dotted;
                case RtfParagraphBorderStyle.Dashed:
                    return RtfTableCellBorderStyle.Dashed;
                case RtfParagraphBorderStyle.Single:
                    return RtfTableCellBorderStyle.Single;
                default:
                    return RtfTableCellBorderStyle.None;
            }
        }

        private static RtfTableWidthUnit? ToRtfTableWidthUnit(int? value) {
            switch (value) {
                case 1:
                    return RtfTableWidthUnit.Auto;
                case 2:
                    return RtfTableWidthUnit.Percent;
                case 3:
                    return RtfTableWidthUnit.Twips;
                default:
                    return null;
            }
        }

        private static RtfPageBorderStyle ToPageBorderStyle(RtfParagraphBorderStyle style) {
            switch (style) {
                case RtfParagraphBorderStyle.Double:
                    return RtfPageBorderStyle.Double;
                case RtfParagraphBorderStyle.Dotted:
                    return RtfPageBorderStyle.Dotted;
                case RtfParagraphBorderStyle.Dashed:
                    return RtfPageBorderStyle.Dashed;
                case RtfParagraphBorderStyle.None:
                    return RtfPageBorderStyle.None;
                default:
                    return RtfPageBorderStyle.Single;
            }
        }

        private enum RtfBoxSide {
            Top,
            Left,
            Bottom,
            Right
        }

        private sealed class RowBoxMeasurements {
            private int? _topValue;
            private int? _leftValue;
            private int? _bottomValue;
            private int? _rightValue;
            private int? _topUnit;
            private int? _leftUnit;
            private int? _bottomUnit;
            private int? _rightUnit;

            public int? SetValue(RtfBoxSide side, int? value) {
                switch (side) {
                    case RtfBoxSide.Top:
                        _topValue = value;
                        return IsTwipsUnit(_topUnit) ? value : null;
                    case RtfBoxSide.Left:
                        _leftValue = value;
                        return IsTwipsUnit(_leftUnit) ? value : null;
                    case RtfBoxSide.Bottom:
                        _bottomValue = value;
                        return IsTwipsUnit(_bottomUnit) ? value : null;
                    default:
                        _rightValue = value;
                        return IsTwipsUnit(_rightUnit) ? value : null;
                }
            }

            public int? SetUnit(RtfBoxSide side, int? unit) {
                switch (side) {
                    case RtfBoxSide.Top:
                        _topUnit = unit;
                        return IsTwipsUnit(unit) ? _topValue : null;
                    case RtfBoxSide.Left:
                        _leftUnit = unit;
                        return IsTwipsUnit(unit) ? _leftValue : null;
                    case RtfBoxSide.Bottom:
                        _bottomUnit = unit;
                        return IsTwipsUnit(unit) ? _bottomValue : null;
                    default:
                        _rightUnit = unit;
                        return IsTwipsUnit(unit) ? _rightValue : null;
                }
            }

            private static bool IsTwipsUnit(int? unit) => !unit.HasValue || unit.Value == 3;
        }

        private sealed class PendingTableCellProperties {
            public RtfTableCellMerge HorizontalMerge { get; set; }

            public RtfTableCellMerge VerticalMerge { get; set; }

            public int? BackgroundColorIndex { get; set; }

            public int? ShadingForegroundColorIndex { get; set; }

            public int? ShadingPatternPercent { get; set; }

            public RtfShadingPattern ShadingPattern { get; set; } = RtfShadingPattern.None;

            public RtfTableCellVerticalAlignment? VerticalAlignment { get; set; }

            public RtfTableCellTextFlow? TextFlow { get; set; }

            public int? PreferredWidth { get; set; }

            public RtfTableWidthUnit? PreferredWidthUnit { get; set; }

            public bool HideCellMark { get; set; }

            public bool NoWrap { get; set; }

            public bool FitText { get; set; }

            public int? PaddingTopTwips { get; set; }

            public int? PaddingLeftTwips { get; set; }

            public int? PaddingBottomTwips { get; set; }

            public int? PaddingRightTwips { get; set; }

            public int? PaddingTopUnit { get; set; }

            public int? PaddingLeftUnit { get; set; }

            public int? PaddingBottomUnit { get; set; }

            public int? PaddingRightUnit { get; set; }

            public RtfTableCellBorderSide? CurrentBorderSide { get; set; }

            public RtfTableCellBorder TopBorder { get; } = new RtfTableCellBorder();

            public RtfTableCellBorder LeftBorder { get; } = new RtfTableCellBorder();

            public RtfTableCellBorder BottomBorder { get; } = new RtfTableCellBorder();

            public RtfTableCellBorder RightBorder { get; } = new RtfTableCellBorder();

            public RtfTableCellBorder TopLeftToBottomRightBorder { get; } = new RtfTableCellBorder();

            public RtfTableCellBorder TopRightToBottomLeftBorder { get; } = new RtfTableCellBorder();

            public RtfTableCellBorder GetBorder(RtfTableCellBorderSide side) {
                switch (side) {
                    case RtfTableCellBorderSide.Top:
                        return TopBorder;
                    case RtfTableCellBorderSide.Left:
                        return LeftBorder;
                    case RtfTableCellBorderSide.Bottom:
                        return BottomBorder;
                    case RtfTableCellBorderSide.Right:
                        return RightBorder;
                    case RtfTableCellBorderSide.TopLeftToBottomRight:
                        return TopLeftToBottomRightBorder;
                    default:
                        return TopRightToBottomLeftBorder;
                }
            }

            public RtfTableCellBorder? GetCurrentBorder() {
                return CurrentBorderSide.HasValue ? GetBorder(CurrentBorderSide.Value) : null;
            }

            public void ApplyTo(RtfTableCell cell) {
                cell.HorizontalMerge = HorizontalMerge;
                cell.VerticalMerge = VerticalMerge;
                cell.BackgroundColorIndex = BackgroundColorIndex;
                cell.ShadingForegroundColorIndex = ShadingForegroundColorIndex;
                cell.ShadingPatternPercent = ShadingPatternPercent;
                cell.ShadingPattern = ShadingPattern;
                cell.VerticalAlignment = VerticalAlignment;
                cell.TextFlow = TextFlow;
                cell.PreferredWidthValue = PreferredWidth;
                cell.PreferredWidthUnit = PreferredWidthUnit;
                cell.HideCellMark = HideCellMark;
                cell.NoWrap = NoWrap;
                cell.FitText = FitText;
                cell.PaddingTopTwips = IsTwipsPaddingUnit(PaddingTopUnit) ? PaddingTopTwips : null;
                cell.PaddingLeftTwips = IsTwipsPaddingUnit(PaddingLeftUnit) ? PaddingLeftTwips : null;
                cell.PaddingBottomTwips = IsTwipsPaddingUnit(PaddingBottomUnit) ? PaddingBottomTwips : null;
                cell.PaddingRightTwips = IsTwipsPaddingUnit(PaddingRightUnit) ? PaddingRightTwips : null;
                CopyBorder(TopBorder, cell.TopBorder);
                CopyBorder(LeftBorder, cell.LeftBorder);
                CopyBorder(BottomBorder, cell.BottomBorder);
                CopyBorder(RightBorder, cell.RightBorder);
                CopyBorder(TopLeftToBottomRightBorder, cell.TopLeftToBottomRightBorder);
                CopyBorder(TopRightToBottomLeftBorder, cell.TopRightToBottomLeftBorder);
            }

            private static bool IsTwipsPaddingUnit(int? unit) => !unit.HasValue || unit.Value == 3;

            private static void CopyBorder(RtfTableCellBorder source, RtfTableCellBorder destination) {
                destination.Style = source.Style;
                destination.Width = source.Width;
                destination.ColorIndex = source.ColorIndex;
            }
        }
    }
}
