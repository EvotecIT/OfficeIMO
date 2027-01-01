namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private const double AutomaticFitUnitsPerPoint = 20D;
    /// <summary>Text width that Word gives a cell without content, in twips.</summary>
    private const double AutomaticFitEmptyCellWidth = 6D;

    /// <summary>One column of an automatic table while its width is being resolved, in twips.</summary>
    private sealed class AutomaticFitColumn {
        /// <summary>The longest word, picture or nested table, with the cell margins.</summary>
        internal double Minimum { get; set; }
        /// <summary>The authored width, or the content without wrapping.</summary>
        internal double Preferred { get; set; }
        internal double Padding { get; set; }
        internal double? Fraction { get; set; }
        /// <summary>The percentage before it was limited to what the columns before it leave.</summary>
        internal double RequestedFraction { get; set; }
        /// <summary>Whether a cell gives the column an absolute width. Other columns then take up the remaining space.</summary>
        internal bool HasAuthoredWidth { get; set; }
        /// <summary>The largest width that the caller's table style allows.</summary>
        internal double Maximum { get; set; } = double.PositiveInfinity;
        /// <summary>The smallest width that the caller's table style allows. Words are broken before the column goes below it.</summary>
        internal double Floor { get; set; }
        /// <summary>Whether the caller's table style sets the column's width.</summary>
        internal bool HasSetWidth { get; set; }
        internal double Width { get; set; }
    }

    private readonly record struct AutomaticFitCell(int Column, int Span, double Minimum, double Content, double? Authored, double? Fraction) {
        internal double Preferred => Authored.HasValue ? Math.Max(Authored.Value, Minimum) : Content;
    }

    /// <summary>Fits the columns of an imported automatic table to its authored widths and its content.</summary>
    private static TableColumnLayout ResolveAutomaticColumnFit(TableBlock table, PdfCreateOptions options, PdfTableStyle style,
        PdfAutomaticColumnFit fit, int columnCount, double frameWidth, double fontSize, int headerRowCount, int footerStartRowIndex) {
        AutomaticFitColumn[] columns = MeasureAutomaticFitColumns(table, options, style, fit, columnCount, fontSize, headerRowCount, footerStartRowIndex);
        double available = Math.Max(1D, ((fit.AvailableWidth ?? frameWidth) + fit.AvailableWidthAdjustment) * AutomaticFitUnitsPerPoint);
        // The room from the table's start to the end of the text.
        double room = Math.Max(1D, available - fit.AutomaticIndent * AutomaticFitUnitsPerPoint), width;
        if (fit.TableWidth.HasValue) {
            width = fit.TableWidth.Value * AutomaticFitUnitsPerPoint;
        } else if (fit.TableWidthFraction.HasValue) {
            width = available * fit.TableWidthFraction.Value;
        } else {
            width = Math.Min(room, ResolveAutomaticFitContentWidth(columns));
        }

        // An authored width that already passes the text lets go of its end: the table then grows as far as its words need
        // and the source application lays anything out.
        if (width > room + .5D) {
            room = Math.Max(room, fit.WidestWidth * AutomaticFitUnitsPerPoint ?? double.PositiveInfinity);
            width = Math.Min(width, room);
        }
        if (fit.MaximumWidth.HasValue) {
            // The limit caps the table's growth to its content but does not make an authored width one.
            room = Math.Min(room, fit.MaximumWidth.Value * AutomaticFitUnitsPerPoint);
            width = Math.Min(width, fit.MaximumWidth.Value * AutomaticFitUnitsPerPoint);
        }

        double minimum = columns.Sum(column => column.Minimum);
        // Content can push a table that fits the text past its authored width, but not past the text.
        if (minimum > width) width = Math.Min(minimum, Math.Max(width, room));
        if (minimum > width + .001D) CompressAutomaticFitMinimums(columns, width, minimum);
        else DistributeAutomaticFitWidth(columns, width);
        LimitAutomaticFitWidths(columns);

        var widths = new double[columnCount];
        for (int column = 0; column < columnCount; column++)
            // The padding check needs some text width even where a column holds no cell of its own. It drops the padding where the caller's limit leaves none.
            widths[column] = Math.Min(columns[column].Maximum, Math.Max(columns[column].Padding + .1D, columns[column].Width)) / AutomaticFitUnitsPerPoint;
        // The cell margins give way too where the caller's limit for the whole table leaves no room for them.
        double excess = fit.MaximumWidth is { } limit ? widths.Sum() / limit : 1D;
        if (excess > 1D) for (int column = 0; column < columnCount; column++) widths[column] /= excess;
        ValidateTableCellTextWidths(table, style, columnCount, widths, 0D);
        return new TableColumnLayout { Widths = widths, Width = widths.Sum() };
    }

    /// <summary>The smallest and the unwrapped width of a table inside a cell, borders and indent included.</summary>
    private static (double Minimum, double Preferred) MeasureContainedTableWidths(TableBlock table, PdfCreateOptions options, double fontSize) {
        PdfTableStyle style = PreparePairedTableBorders(table, table.Style ?? new PdfTableStyle());
        int columnCount = GetTableColumnCount(table);
        int headers = Math.Min(style.HeaderRowCount, table.Rows.Count);
        int footerStart = table.Rows.Count - Math.Min(style.FooterRowCount, table.Rows.Count - headers);
        double size = GetTableBodyFontSize(style, fontSize);
        double outside = Math.Max(0D, style.IndentStart.ToPoints());
        if (style.BorderFrame is { } frame) outside += 2D * (frame.Spacing + frame.HorizontalInset);
        if (style.AutomaticColumnFit is not { } fit) {
            if (style.CellSpacing.ToPoints() <= 0D) outside += GetOuterBorderHalfWidths(style, columnCount);
            (double smallest, double wanted) = MeasureOtherContainedTableWidths(table, options, style, columnCount, size, headers, footerStart);
            return (smallest + outside, wanted + outside);
        }
        AutomaticFitColumn[] columns = MeasureAutomaticFitColumns(table, options, style, fit, columnCount, size, headers, footerStart);
        double minimum = columns.Sum(column => column.Minimum) / AutomaticFitUnitsPerPoint;
        double preferred = Math.Min(MaximumImportedLineWidth, ResolveAutomaticFitContentWidth(columns) / AutomaticFitUnitsPerPoint);
        if (fit.TableWidth.HasValue) minimum = preferred = Math.Max(minimum, fit.TableWidth.Value);
        if (fit.MaximumWidth.HasValue) {
            minimum = Math.Min(minimum, fit.MaximumWidth.Value);
            preferred = Math.Min(preferred, fit.MaximumWidth.Value);
        }
        outside += Math.Max(0D, -fit.AvailableWidthAdjustment);
        return (minimum + outside, Math.Max(minimum, preferred) + outside);
    }

    /// <summary>The cell grid of a contained table that automatic column fitting leaves alone, such as one with cell spacing.</summary>
    private static (double Minimum, double Preferred) MeasureOtherContainedTableWidths(TableBlock table, PdfCreateOptions options,
        PdfTableStyle style, int columnCount, double fontSize, int headerRowCount, int footerStartRowIndex) {
        double gaps = Math.Max(0, columnCount - 1) * GetTableCellSpacing(style), width;
        if (style.ColumnWidths != null && style.ColumnWidths.Count == columnCount && style.ColumnWidths.All(value => value.HasValue)) {
            width = Math.Min(style.ColumnWidths.Sum(value => value!.Value.ToPoints()) + gaps, style.MaxWidth?.ToPoints() ?? double.MaxValue);
        } else if (style.AutoFitColumns) {
            AutoFitTableMeasurements content = MeasureAutoFitTableColumns(table, options, style, fontSize, headerRowCount, footerStartRowIndex);
            double minimum = content.MinimumWidths.Sum() + gaps;
            if (style.PreferredWidth.HasValue) return (width = Math.Max(minimum, style.PreferredWidth.Value.ToPoints()), width);
            return (minimum, content.PreferredWidths.Zip(content.MinimumWidths, Math.Max).Sum() + gaps);
        } else {
            width = style.MaxWidth?.ToPoints() ?? style.PreferredWidth?.ToPoints() ?? 0D;
        }
        return (width, width);
    }

    private static double GetOuterBorderHalfWidths(PdfTableStyle style, int columnCount) {
        double width = 0D;
        if (style.CellBorders?.TryGetValue((0, 0), out PdfCellBorder? first) == true && first != null)
            width += IntrinsicBorderHalfWidth(first.Left, first.LeftBorderSnapshot, first);
        if (style.CellBorders?.TryGetValue((0, columnCount - 1), out PdfCellBorder? last) == true && last != null)
            width += IntrinsicBorderHalfWidth(last.Right, last.RightBorderSnapshot, last);
        return width;
    }

    private static AutomaticFitColumn[] MeasureAutomaticFitColumns(TableBlock table, PdfCreateOptions options, PdfTableStyle style,
        PdfAutomaticColumnFit fit, int columnCount, double fontSize, int headerRowCount, int footerStartRowIndex) {
        var columns = new AutomaticFitColumn[columnCount];
        for (int column = 0; column < columnCount; column++) columns[column] = new AutomaticFitColumn();
        var content = MeasureAutomaticFitCells(table, options, style, fit, columns, fontSize, headerRowCount, footerStartRowIndex);
        var merged = new System.Collections.Generic.List<AutomaticFitCell>();
        foreach (PdfAutomaticColumnFit.CellWidth source in fit.Cells) {
            if (source.Column < 0 || source.Column >= columnCount) continue;
            int span = Math.Min(Math.Max(1, source.ColumnSpan), columnCount - source.Column);
            (double minimum, double preferred) = source.IsSkipped ? (AutomaticFitEmptyCellWidth, AutomaticFitEmptyCellWidth) : content.TryGetValue((source.Row, source.Column), out var measured) ? measured : default;
            double? authored = source.Points * AutomaticFitUnitsPerPoint;
            if (source.KeepsPoints && authored.HasValue) minimum = Math.Max(minimum, authored.Value);
            var cell = new AutomaticFitCell(source.Column, span, minimum, preferred, authored, source.Fraction);
            if (span > 1) merged.Add(cell);
            else AddAutomaticFitCell(columns[source.Column], cell);
        }

        for (int column = 0; column < columnCount; column++) {
            double smallest = GetAutomaticFitBound(fit.MinimumColumnWidths, column) ?? 0D;
            columns[column].Maximum = GetAutomaticFitBound(fit.MaximumColumnWidths, column) ?? double.PositiveInfinity;
            if (smallest > columns[column].Maximum) throw new ArgumentException("Table minimum column widths cannot be greater than maximum column widths.");
            columns[column].Floor = smallest;
            columns[column].Minimum = Math.Min(columns[column].Maximum, Math.Max(columns[column].Minimum, smallest));
            columns[column].Preferred = Math.Min(columns[column].Maximum, Math.Max(columns[column].Preferred, smallest));
            if (GetAutomaticFitBound(fit.ColumnWidths, column) is not { } set) continue;
            if (set < smallest || set > columns[column].Maximum)
                throw new ArgumentException("Table fixed column widths must lie between the configured minimum and maximum widths.");
            columns[column].Floor = columns[column].Minimum = columns[column].Preferred = columns[column].Maximum = set;
            columns[column].HasSetWidth = columns[column].HasAuthoredWidth = true;
            columns[column].Fraction = null;
        }
        System.Collections.Generic.IReadOnlyList<double>? weights = fit.ColumnWidthWeights is { Count: > 0 } given ? given : null;
        // Merged cells and percentages fill the columns in reading order.
        AutomaticFitColumn[] ordered = columns;
        if (fit.IsRightToLeft) {
            ordered = Enumerable.Reverse(columns).ToArray();
            merged = merged.Select(cell => cell with { Column = columnCount - cell.Column - cell.Span }).ToList();
        }
        // The caller's weights replace the widths that cells ask for, also those of merged cells.
        if (weights != null) ShareAutomaticFitPreferences(columns, weights, merged: false);
        else AssignMergedAuthoredWidths(ordered, merged);
        foreach (AutomaticFitCell cell in merged) {
            GrowMergedMinimum(ordered, cell);
            GrowMergedPreference(ordered, cell);
        }
        if (weights != null) ShareAutomaticFitPreferences(columns, weights, merged: true);
        double remaining = 1D;
        foreach (AutomaticFitColumn column in ordered) {
            if (!column.Fraction.HasValue) continue;
            // Percentages past the whole table have nothing left to share, but still count for the table's width.
            column.RequestedFraction = column.Fraction.Value;
            column.Fraction = Math.Min(column.Fraction.Value, remaining);
            remaining = Math.Max(0D, remaining - column.Fraction.Value);
        }
        return columns;
    }

    /// <summary>Divides what the columns ask for by the weights that the caller's table style gives them, apart from those it sets a width for.</summary>
    private static void ShareAutomaticFitPreferences(AutomaticFitColumn[] columns, System.Collections.Generic.IReadOnlyList<double> weights, bool merged) {
        double Weight(int column) => column < weights.Count ? weights[column] : 1D;
        int[] open = Enumerable.Range(0, columns.Length).Where(column => !columns[column].HasSetWidth).ToArray();
        if (open.Length == 0) return;
        // Wide enough for every column to hold its longest word at its share, and then what merged cells added to it.
        double unit = merged ? open.Max(column => columns[column].Preferred / Weight(column))
            : Math.Max(open.Sum(column => columns[column].Preferred) / open.Sum(Weight), open.Max(column => columns[column].Minimum / Weight(column)));
        foreach (int column in open) {
            columns[column].HasAuthoredWidth = false;
            columns[column].Fraction = null;
            columns[column].Preferred = Math.Min(columns[column].Maximum, unit * Weight(column));
        }
    }

    private static double? GetAutomaticFitBound(System.Collections.Generic.IReadOnlyList<OfficeLength?>? widths, int column) =>
        widths != null && column < widths.Count ? widths[column]?.ToPoints() * AutomaticFitUnitsPerPoint : null;

    /// <summary>Takes what columns have beyond their largest width and shares it among the others.</summary>
    private static void LimitAutomaticFitWidths(System.Collections.Generic.IReadOnlyList<AutomaticFitColumn> columns) {
        for (int pass = 0; pass < columns.Count; pass++) {
            double excess = 0D;
            foreach (AutomaticFitColumn column in columns) {
                if (column.Width <= column.Maximum) continue;
                excess += column.Width - column.Maximum;
                column.Width = column.Maximum;
            }
            if (excess <= 0D) return;
            var open = columns.Where(column => column.Width < column.Maximum).ToArray();
            double total = open.Sum(column => column.Width);
            foreach (AutomaticFitColumn column in open) column.Width += total > 0D ? excess * column.Width / total : excess / open.Length;
        }
    }

    private static void AddAutomaticFitCell(AutomaticFitColumn column, AutomaticFitCell cell) {
        column.Minimum = Math.Max(column.Minimum, cell.Minimum);
        if (cell.Authored.HasValue && !column.HasAuthoredWidth) {
            // The first absolute width replaces what earlier automatic cells asked for.
            column.HasAuthoredWidth = true;
            column.Preferred = 0D;
        }
        column.Preferred = Math.Max(column.Minimum, Math.Max(column.Preferred, cell.Preferred));
        if (cell.Fraction.HasValue) column.Fraction = Math.Max(column.Fraction ?? 0D, cell.Fraction.Value);
    }

    private static System.Collections.Generic.Dictionary<(int Row, int Column), (double Minimum, double Preferred)> MeasureAutomaticFitCells(
        TableBlock table, PdfCreateOptions options, PdfTableStyle style, PdfAutomaticColumnFit fit, AutomaticFitColumn[] columns, double fontSize,
        int headerRowCount, int footerStartRowIndex) {
        var result = new System.Collections.Generic.Dictionary<(int Row, int Column), (double Minimum, double Preferred)>();
        for (int row = 0; row < table.Rows.Count; row++) {
            double size = GetTableRowFontSize(style, row, headerRowCount, footerStartRowIndex, fontSize);
            PdfStandardFont font = GetTableRowFont(options, GetTableRowBold(style, row, headerRowCount, footerStartRowIndex));
            var cells = GetTableCellLayouts(table, row, columns.Length);
            for (int index = 0; index < cells.Count; index++) {
                TableCellLayout cell = cells[index];
                if (cell.IsGridFiller) continue;
                double minimum, preferred;
                if (cell.TextRotation != 0) {
                    minimum = preferred = MeasureOrientedTableTextWidth(cell, font, size, GetTableLeading(style, size), options);
                } else {
                    TableCellTextLayout lines = CreateImportedTableNoWrapLayout(cell, font, size, options);
                    minimum = MeasureImportedTableTextWidth(cell, font, size, options, noWrapLayout: lines,
                        exactIndents: true, earlierLayoutIndents: fit.UsesEarlierLayoutIndents);
                    preferred = Math.Min(MaximumImportedLineWidth, MeasureImportedTableTextWidth(cell, font, size, options, wholeLine: true, noWrapLayout: lines,
                        exactIndents: true, earlierLayoutIndents: fit.UsesEarlierLayoutIndents));
                }
                double objects = MeasureTableCellObjectWidth(cell);
                minimum = Math.Max(minimum, objects);
                preferred = Math.Max(preferred, objects);
                foreach (IPdfBlock block in cell.Blocks) {
                    var frame = block as ContainerBlock;
                    TableBlock? contained = block as TableBlock ?? frame?.FrameTable;
                    if (contained == null) continue;
                    (double containedMinimum, double containedPreferred) = MeasureContainedTableWidths(contained, options, size);
                    double around = frame == null ? 0D : Math.Max(0D, frame.FrameTableIndent) + frame.Style.HorizontalPadding;
                    minimum = Math.Max(minimum, containedMinimum + around);
                    preferred = Math.Max(preferred, containedPreferred + around);
                }
                double padding = (GetTableCellPaddingLeft(style, row, cell.Column) + GetTableCellPaddingRight(style, row, cell.Column)) * AutomaticFitUnitsPerPoint;
                minimum = ToAutomaticFitUnits(minimum) + padding;
                preferred = Math.Max(minimum, ToAutomaticFitUnits(preferred) + padding);
                result[(row, cell.Column)] = (minimum, preferred);
                if (cell.ColumnSpan == 1) columns[cell.Column].Padding = Math.Max(columns[cell.Column].Padding, padding);
            }
        }
        return result;
    }

    /// <summary>Rounds content up to whole twips, so a word still fits after its margins are taken off again.</summary>
    private static double ToAutomaticFitUnits(double points) =>
        Math.Max(AutomaticFitEmptyCellWidth, Math.Ceiling(points * AutomaticFitUnitsPerPoint - .01D));

    /// <summary>
    /// The last column of a merged cell takes what the authored widths before it leave of the cell's own width.
    /// Cells settle in the order of the column edge they end at, so later ones build on earlier results.
    /// </summary>
    private static void AssignMergedAuthoredWidths(AutomaticFitColumn[] columns, System.Collections.Generic.List<AutomaticFitCell> merged) {
        foreach (AutomaticFitCell cell in merged.OrderBy(cell => cell.Column + cell.Span).ThenBy(cell => cell.Span)) {
            int last = cell.Column + cell.Span - 1;
            if (cell.Fraction.HasValue) {
                AssignMergedFraction(columns, cell);
                continue;
            }
            if (!cell.Authored.HasValue) continue;
            double before = 0D;
            bool known = true;
            for (int column = cell.Column; column < last; column++) {
                known &= columns[column].HasAuthoredWidth && !columns[column].Fraction.HasValue;
                before += columns[column].Preferred;
            }
            if (!known || columns[last].Fraction.HasValue) continue;
            columns[last].Preferred = Math.Min(columns[last].Maximum, Math.Max(columns[last].Preferred, cell.Authored.Value - before));
            columns[last].HasAuthoredWidth = true;
        }
    }

    private static void AssignMergedFraction(AutomaticFitColumn[] columns, AutomaticFitCell cell) {
        int end = cell.Column + cell.Span;
        double assigned = 0D, preferred = 0D;
        int open = 0;
        for (int column = cell.Column; column < end; column++) {
            assigned += columns[column].Fraction ?? 0D;
            if (columns[column].Fraction.HasValue || columns[column].HasSetWidth) continue;
            open++;
            preferred += columns[column].Preferred;
        }
        double rest = cell.Fraction!.Value - assigned;
        if (rest <= 0D) return;
        if (open == 0) {
            columns[end - 1].Fraction += rest;
            return;
        }
        for (int column = cell.Column; column < end; column++)
            if (!columns[column].Fraction.HasValue && !columns[column].HasSetWidth)
                columns[column].Fraction = rest * (preferred > 0D ? columns[column].Preferred / preferred : 1D / open);
    }

    private static void GrowMergedMinimum(AutomaticFitColumn[] columns, AutomaticFitCell cell) {
        var spanned = new ArraySegment<AutomaticFitColumn>(columns, cell.Column, cell.Span);
        double required = cell.Minimum;
        if (required <= spanned.Sum(column => column.Minimum)) return;
        double fractions = spanned.Sum(column => column.Fraction ?? 0D);
        var automatic = spanned.Where(column => !column.Fraction.HasValue).ToArray();
        if (fractions > 0D) {
            // Percentage columns keep their share of the merged cell; the others hold the rest.
            bool shared = automatic.Length > 0 && fractions < 1D;
            foreach (AutomaticFitColumn column in spanned)
                if (column.Fraction.HasValue)
                    column.Minimum = Math.Max(column.Minimum, required * column.Fraction.Value / (shared ? 1D : fractions));
            if (shared) GrowAutomaticFitMinimums(automatic, required - spanned.Where(column => column.Fraction.HasValue).Sum(column => column.Minimum));
        } else {
            GrowAutomaticFitMinimums(automatic, required);
        }
        foreach (AutomaticFitColumn column in spanned) column.Width = column.Minimum;
        LimitAutomaticFitWidths(spanned);
        foreach (AutomaticFitColumn column in spanned) {
            column.Minimum = column.Width;
            column.Preferred = Math.Max(column.Preferred, column.Minimum);
        }
    }

    private static void GrowAutomaticFitMinimums(AutomaticFitColumn[] columns, double required) {
        double growth = required - columns.Sum(column => column.Minimum);
        if (growth <= 0D) return;
        double weight = columns.Sum(column => column.Minimum + column.Preferred);
        if (weight <= 0D) {
            foreach (AutomaticFitColumn column in columns) column.Minimum = required / columns.Length;
            return;
        }
        if (required > columns.Sum(column => column.Preferred)) {
            foreach (AutomaticFitColumn column in columns)
                column.Minimum = Math.Max(column.Minimum, required * (column.Minimum + column.Preferred) / weight);
            return;
        }
        // Each column that can still grow takes its share of what is missing in turn, and equal parts make up the remainder.
        var growing = columns.Where(column => column.Preferred > column.Minimum).ToArray();
        weight = growing.Sum(column => column.Minimum + column.Preferred);
        foreach (AutomaticFitColumn column in growing) {
            double share = Math.Min(growth * (column.Minimum + column.Preferred) / weight, column.Preferred - column.Minimum);
            column.Minimum += share;
            growth -= share;
        }
        while (growth > .01D) {
            var open = columns.Where(column => column.Preferred - column.Minimum > .001D).ToArray();
            if (open.Length == 0) break;
            double part = growth / open.Length;
            foreach (AutomaticFitColumn column in open) {
                double share = Math.Min(part, column.Preferred - column.Minimum);
                column.Minimum += share;
                growth -= share;
            }
        }
    }

    private static void GrowMergedPreference(AutomaticFitColumn[] columns, AutomaticFitCell cell) {
        var spanned = new ArraySegment<AutomaticFitColumn>(columns, cell.Column, cell.Span);
        double current = spanned.Sum(column => column.Preferred);
        if (cell.Preferred <= current) return;
        double fractions = spanned.All(column => column.Fraction.HasValue) ? spanned.Sum(column => column.Fraction!.Value) : 0D;
        foreach (AutomaticFitColumn column in spanned)
            column.Width = fractions > 0D ? Math.Max(column.Preferred, cell.Preferred * column.Fraction!.Value / fractions)
                : current > 0D ? column.Preferred * cell.Preferred / current
                : cell.Preferred / cell.Span;
        LimitAutomaticFitWidths(spanned);
        foreach (AutomaticFitColumn column in spanned) column.Preferred = column.Width;
    }

    /// <summary>The width at which every column gets what it asks for and percentages still hold.</summary>
    private static double ResolveAutomaticFitContentWidth(AutomaticFitColumn[] columns) {
        double automatic = 0D, fractions = 0D, width = 0D;
        foreach (AutomaticFitColumn column in columns) {
            if (!column.Fraction.HasValue) {
                automatic += column.Preferred;
                continue;
            }
            fractions += column.Fraction.Value;
            if (column.RequestedFraction > 0D) width = Math.Max(width, column.Preferred / column.RequestedFraction);
        }
        if (automatic <= 0D) return width;
        return fractions < .9999D ? Math.Max(width, automatic / (1D - fractions)) : double.MaxValue;
    }

    /// <summary>
    /// Shrinks words together where they don't all fit. The cell margins stay, and so do the widths that the
    /// caller's table style asks for, unless the table is too narrow for those alone.
    /// </summary>
    private static void CompressAutomaticFitMinimums(AutomaticFitColumn[] columns, double width, double minimum) {
        static double Padding(AutomaticFitColumn column) => Math.Min(column.Padding, column.Minimum);
        bool keepsFloors = columns.Sum(column => Math.Max(column.Floor, Padding(column))) <= width;
        double Reserved(AutomaticFitColumn column) => keepsFloors ? Math.Max(column.Floor, Padding(column)) : Padding(column);
        double reserved = columns.Sum(Reserved);
        double scale = Math.Max(0D, (width - reserved) / (minimum - reserved));
        foreach (AutomaticFitColumn column in columns)
            column.Width = Reserved(column) + (column.Minimum - Reserved(column)) * scale;
    }

    private static void DistributeAutomaticFitWidth(AutomaticFitColumn[] columns, double width) {
        var fractional = columns.Where(column => column.Fraction.HasValue).ToArray();
        var authored = columns.Where(column => !column.Fraction.HasValue && column.HasAuthoredWidth).ToArray();
        var automatic = columns.Where(column => !column.Fraction.HasValue && !column.HasAuthoredWidth).ToArray();
        double otherMinimum = authored.Sum(column => column.Minimum) + automatic.Sum(column => column.Minimum);
        double fractions = fractional.Sum(column => column.Fraction!.Value);
        double fractionalWidth = 0D;
        if (fractional.Length > 0) {
            fractionalWidth = otherMinimum <= 0D ? width
                : Math.Min(Math.Max(fractions * width, fractional.Sum(column => column.Minimum)), width - otherMinimum);
            foreach (AutomaticFitColumn column in fractional)
                column.Width = fractions > 0D ? fractionalWidth * column.Fraction!.Value / fractions : fractionalWidth / fractional.Length;
        }

        double remaining = width - fractionalWidth;
        if (authored.Length > 0) {
            double authoredWidth = automatic.Length == 0 ? remaining
                : Math.Min(authored.Sum(column => column.Preferred), remaining - automatic.Sum(column => column.Minimum));
            FitAutomaticColumnGroup(authored, authoredWidth);
            remaining -= authoredWidth;
        }
        if (automatic.Length > 0) FitAutomaticColumnGroup(automatic, remaining);

        // A percentage narrower than its longest word grows, and the other columns give up equal parts.
        foreach (AutomaticFitColumn column in fractional) column.Width = Math.Max(column.Width, column.Minimum);
        for (double excess = columns.Sum(column => column.Width) - width; excess > .01D; excess = columns.Sum(column => column.Width) - width) {
            var open = columns.Where(column => column.Width - column.Minimum > .001D).ToArray();
            if (open.Length == 0) break;
            foreach (AutomaticFitColumn column in open) column.Width = Math.Max(column.Minimum, column.Width - excess / open.Length);
        }
    }

    /// <summary>Widens columns in proportion to their preferences, or shrinks them through what exceeds their minimums.</summary>
    private static void FitAutomaticColumnGroup(AutomaticFitColumn[] columns, double width) {
        double preferred = columns.Sum(column => column.Preferred), minimum = columns.Sum(column => column.Minimum);
        foreach (AutomaticFitColumn column in columns)
            column.Width = width >= preferred
                ? preferred > 0D ? column.Preferred * width / preferred : width / columns.Length
                : column.Minimum + (preferred > minimum ? (column.Preferred - column.Minimum) * (width - minimum) / (preferred - minimum) : 0D);
    }
}
