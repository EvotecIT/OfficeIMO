namespace OfficeIMO.Excel {
    /// <summary>
    /// The worksheet's view: frozen panes, gridlines, zero values, headings, direction, zoom and view mode.
    /// Values are read from and written to the worksheet's first sheet view.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelSheetView {
        private readonly ExcelSheet _sheet;

        internal ExcelSheetView(ExcelSheet sheet) {
            _sheet = sheet;
        }

        /// <summary>Freezes the top rows and left columns; zero for both removes frozen panes.</summary>
        /// <param name="topRows">Number of rows at the top to freeze.</param>
        /// <param name="leftColumns">Number of columns on the left to freeze.</param>
        public ExcelSheetView Freeze(int topRows = 0, int leftColumns = 0) {
            ArgumentOutOfRangeException.ThrowIfNegative(topRows);
            ArgumentOutOfRangeException.ThrowIfNegative(leftColumns);
            _sheet.FreezeCore(topRows, leftColumns);
            return this;
        }

        /// <summary>
        /// Splits the window into panes that scroll independently. A width splits it into left and right panes, a
        /// height into top and bottom panes, and both into four. Zero for both removes split or frozen panes.
        /// Excel measures the positions from the window's left and top edges, including the row and column headings,
        /// and stores them in twips (1/20 point).
        /// </summary>
        /// <param name="leftPaneWidth">Width of the left pane, including the row headings; zero for no vertical split bar.</param>
        /// <param name="topPaneHeight">Height of the top pane, including the column headings; zero for no horizontal split bar.</param>
        /// <param name="topLeftCell">A1 address of the first visible cell in the right or bottom pane; null leaves it to Excel.</param>
        /// <param name="activePane">Pane that holds the selection; null selects the bottom-right pane the split creates.</param>
        public ExcelSheetView Split(OfficeLength leftPaneWidth = default, OfficeLength topPaneHeight = default,
            string? topLeftCell = null, ExcelPane? activePane = null) {
            if (leftPaneWidth < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(leftPaneWidth));
            if (topPaneHeight < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(topPaneHeight));
            if (activePane.HasValue && !Enum.IsDefined(typeof(ExcelPane), activePane.Value)) throw new ArgumentOutOfRangeException(nameof(activePane));
            string? cell = null;
            if (topLeftCell != null) {
                var (row, column) = ExcelA1.ParseCellRef(topLeftCell);
                if (row == 0) throw new ArgumentException("The top-left cell must be an A1 cell address.", nameof(topLeftCell));
                cell = ExcelA1.CellReference(row, column);
            }
            _sheet.SplitCore(leftPaneWidth.ToTwips(), topPaneHeight.ToTwips(), cell, activePane);
            return this;
        }

        /// <summary>Number of frozen rows; zero when no panes are frozen.</summary>
        public int FrozenRows => Inspect().FrozenRowCount;

        /// <summary>Number of frozen columns; zero when no panes are frozen.</summary>
        public int FrozenColumns => Inspect().FrozenColumnCount;

        /// <summary>Whether cell gridlines are shown.</summary>
        public bool ShowGridlines {
            get => Inspect().ShowGridlines;
            set => _sheet.SetGridlinesVisibleCore(value);
        }

        /// <summary>Whether zero values are shown; false shows such cells blank.</summary>
        public bool ShowZeros {
            get => _sheet.ZeroValuesVisibleCore;
            set => _sheet.SetZeroValuesVisibleCore(value);
        }

        /// <summary>Whether row numbers and column letters are shown.</summary>
        public bool ShowRowColumnHeadings {
            get => _sheet.RowColumnHeadingsVisibleCore;
            set => _sheet.SetRowColumnHeadingsVisibleCore(value);
        }

        /// <summary>Whether the sheet is displayed from right to left.</summary>
        public bool RightToLeft {
            get => _sheet.RightToLeftCore;
            set => _sheet.SetRightToLeftCore(value);
        }

        /// <summary>Zoom percentage (10-400); null when the sheet stores none.</summary>
        public uint? ZoomScale {
            get => _sheet.GetZoomScaleCore();
            set {
                if (!value.HasValue) throw new ArgumentNullException(nameof(value), "Set a zoom percentage from 10 to 400.");
                _sheet.SetZoomScaleCore(value.Value, save: false);
            }
        }

        /// <summary>Zoom percentage (10-400) used by the normal view; null when the sheet stores none.</summary>
        public uint? ZoomScaleNormal {
            get => Inspect().ZoomScaleNormal;
            set {
                if (!value.HasValue) throw new ArgumentNullException(nameof(value), "Set a zoom percentage from 10 to 400.");
                _sheet.ApplyViewOptions(new ExcelWorksheetViewOptions { ZoomScaleNormal = value });
            }
        }

        /// <summary>View mode: normal, page break preview or page layout.</summary>
        public ExcelWorksheetViewKind Kind {
            get => Inspect().View switch {
                "pageBreakPreview" => ExcelWorksheetViewKind.PageBreakPreview,
                "pageLayout" => ExcelWorksheetViewKind.PageLayout,
                _ => ExcelWorksheetViewKind.Normal
            };
            set => _sheet.ApplyViewOptions(new ExcelWorksheetViewOptions { View = value });
        }

        /// <summary>Reads pane, split, selection and zoom details of the sheet view.</summary>
        public ExcelWorksheetViewInfo Inspect() => _sheet.ReadViewInfo();
    }
}
