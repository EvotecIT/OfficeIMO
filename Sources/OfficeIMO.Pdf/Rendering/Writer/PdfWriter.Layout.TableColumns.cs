namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static double? GetOptionalColumnWidth(System.Collections.Generic.List<double?>? values, int index, string errorMessage) {
        if (values == null || index >= values.Count || !values[index].HasValue) {
            return null;
        }

        double value = values[index]!.Value;
        if (value <= 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentException(errorMessage);
        }

        return value;
    }

    private static double ResolveTableFrameWidth(PdfTableStyle style, double containerWidth) {
        if (double.IsNaN(style.IndentStart.ToPoints()) || double.IsInfinity(style.IndentStart.ToPoints())) {
            throw new ArgumentException("Table left indent must be a finite value.");
        }

        double frameWidth = containerWidth - style.IndentStart.ToPoints();
        // A table with widths of its own can stand entirely in the margin.
        if (style.AllowWidthBeyondFrame) frameWidth = Math.Max(frameWidth, 0.01D);
        if (frameWidth <= 0.001 || double.IsNaN(frameWidth) || double.IsInfinity(frameWidth)) {
            throw new ArgumentException("Table left indent must leave a positive table width.");
        }

        return frameWidth;
    }

    private static double ResolveTableAvailableWidth(PdfTableStyle style, double containerWidth) {
        double frameWidth = ResolveTableFrameWidth(style, containerWidth);
        if (style.MaxWidth.HasValue) {
            double maxWidth = style.MaxWidth.Value.ToPoints();
            if (maxWidth <= 0 || double.IsNaN(maxWidth) || double.IsInfinity(maxWidth)) {
                throw new ArgumentException("Table max width must be a positive finite value.");
            }

            return style.AllowWidthBeyondFrame && !style.AutoFitColumns ? maxWidth : Math.Min(frameWidth, maxWidth);
        }

        return frameWidth;
    }

    private static double ResolveTableLayoutWidth(
        PdfTableStyle style,
        double containerWidth,
        double[]? autoFitPreferredWidths,
        double[]? autoFitMinimumWidths,
        int columnCount,
        double columnGap) {
        double availableWidth = ResolveTableAvailableWidth(style, containerWidth);
        if (TryResolveImportedPercentageFrameWidth(style, autoFitPreferredWidths, autoFitMinimumWidths,
            columnCount, columnGap, availableWidth, out double importedWidth))
            return style.AllowWidthBeyondFrame
                ? style.MaxWidth.HasValue ? Math.Min(style.MaxWidth.Value.ToPoints(), importedWidth) : importedWidth
                : Math.Min(availableWidth, importedWidth);
        if (!style.PreferredWidth.HasValue && !style.AutoFitUnspecifiedWidthToContent) {
            return availableWidth;
        }

        // Imported automatic tables grow from their measured content. Generic
        // PDF tables retain their page-width default.
        double preferredWidth = style.PreferredWidth.HasValue
            ? style.AllowWidthBeyondFrame ? style.PreferredWidth.Value.ToPoints() : Math.Min(availableWidth, style.PreferredWidth.Value.ToPoints())
            : 0D;
        double measuredContentWidth = 0D;
        // A content-sized imported table without an authored frame uses its
        // unwrapped content preferences. Cached grid columns do not constrain it.
        bool useContentPreferences = !style.AutoFitWidthUsesContentMinimum ||
            (style.AutoFitUnspecifiedWidthToContent && !style.PreferredWidth.HasValue);
        if (useContentPreferences && autoFitPreferredWidths != null && autoFitPreferredWidths.Length > 0) {
            // Reserve each column's larger minimum before allocation. A wide
            // unbreakable word must not borrow from its neighbor's preferred line.
            for (int column = 0; column < autoFitPreferredWidths.Length; column++) {
                double minimum = autoFitMinimumWidths != null && column < autoFitMinimumWidths.Length
                    ? autoFitMinimumWidths[column] : 0D;
                measuredContentWidth += Math.Max(autoFitPreferredWidths[column], minimum);
            }
        }

        if (autoFitMinimumWidths != null && autoFitMinimumWidths.Length > 0) {
            measuredContentWidth = Math.Max(measuredContentWidth, autoFitMinimumWidths.Sum());
        }

        measuredContentWidth += Math.Max(0, columnCount - 1) * columnGap;
        double desiredWidth = Math.Max(preferredWidth, measuredContentWidth);
        if (style.AllowWidthBeyondFrame) {
            if (style.MaxWidth.HasValue) return Math.Min(style.MaxWidth.Value.ToPoints(), desiredWidth);
            // Content alone never widens an imported table past its container;
            // only an authored width does.
            return Math.Min(desiredWidth, Math.Max(preferredWidth, availableWidth));
        }
        return Math.Min(availableWidth, desiredWidth);
    }

    private static double FitFixedTableColumnsToAvailableWidth(double[] columnWidths, bool[] fixedColumns, double?[] minWidths, double fixedWidthTotal, double availableWidth, bool preserveMinimums = false) {
        if (fixedWidthTotal <= availableWidth + 0.001D) {
            return fixedWidthTotal;
        }

        double requiredMinimumWidth = 0D;
        for (int column = 0; column < columnWidths.Length; column++) {
            if (fixedColumns[column] && minWidths[column].HasValue) {
                requiredMinimumWidth += minWidths[column]!.Value;
            }
        }

        if (requiredMinimumWidth > availableWidth + 0.001D) {
            throw new ArgumentException("Table fixed column widths cannot fit inside the available table width after applying minimum widths.");
        }

        if (preserveMinimums && fixedColumns.All(value => value) && fixedWidthTotal > requiredMinimumWidth) {
            // Imported separate-border cells retain their physical text/padding
            // minimum while the remaining preferred width is compressed.
            double scale = (availableWidth - requiredMinimumWidth) / (fixedWidthTotal - requiredMinimumWidth);
            for (int column = 0; column < columnWidths.Length; column++) {
                double minimum = minWidths[column] ?? 0D;
                columnWidths[column] = minimum + (columnWidths[column] - minimum) * scale;
            }
            return availableWidth;
        }

        double[] originalWidths = new double[columnWidths.Length];
        bool[] lockedColumns = new bool[columnWidths.Length];
        double remainingOriginalWidth = 0D;
        double remainingAvailableWidth = availableWidth;
        for (int column = 0; column < columnWidths.Length; column++) {
            if (!fixedColumns[column]) {
                continue;
            }

            originalWidths[column] = columnWidths[column];
            remainingOriginalWidth += columnWidths[column];
        }

        while (remainingOriginalWidth > 0.001D) {
            double scale = remainingAvailableWidth / remainingOriginalWidth;
            bool lockedMinimum = false;

            for (int column = 0; column < columnWidths.Length; column++) {
                if (!fixedColumns[column] || lockedColumns[column]) {
                    continue;
                }

                double candidateWidth = originalWidths[column] * scale;
                if (minWidths[column].HasValue && candidateWidth < minWidths[column]!.Value - 0.001D) {
                    columnWidths[column] = minWidths[column]!.Value;
                    lockedColumns[column] = true;
                    remainingAvailableWidth -= columnWidths[column];
                    remainingOriginalWidth -= originalWidths[column];
                    lockedMinimum = true;
                }
            }

            if (!lockedMinimum) {
                for (int column = 0; column < columnWidths.Length; column++) {
                    if (fixedColumns[column] && !lockedColumns[column]) {
                        columnWidths[column] = originalWidths[column] * scale;
                    }
                }

                break;
            }
        }

        return fixedColumns.Select((fixedColumn, column) => fixedColumn ? columnWidths[column] : 0D).Sum();
    }

    private static double ExpandFixedTableColumnsToAvailableWidth(double[] columnWidths, bool[] fixedColumns, double?[] maxWidths, double fixedWidthTotal, double availableWidth) {
        if (fixedWidthTotal <= 0D || fixedWidthTotal >= availableWidth - 0.001D) {
            return fixedWidthTotal;
        }

        double[] originalWidths = new double[columnWidths.Length];
        bool[] lockedColumns = new bool[columnWidths.Length];
        double remainingOriginalWidth = 0D;
        double remainingAvailableWidth = availableWidth;
        for (int column = 0; column < columnWidths.Length; column++) {
            if (!fixedColumns[column]) {
                continue;
            }

            originalWidths[column] = columnWidths[column];
            remainingOriginalWidth += columnWidths[column];
        }

        while (remainingOriginalWidth > 0.001D) {
            double scale = remainingAvailableWidth / remainingOriginalWidth;
            bool lockedMaximum = false;

            for (int column = 0; column < columnWidths.Length; column++) {
                if (!fixedColumns[column] || lockedColumns[column]) {
                    continue;
                }

                double candidateWidth = originalWidths[column] * scale;
                if (maxWidths[column].HasValue && candidateWidth > maxWidths[column]!.Value + 0.001D) {
                    columnWidths[column] = maxWidths[column]!.Value;
                    lockedColumns[column] = true;
                    remainingAvailableWidth -= columnWidths[column];
                    remainingOriginalWidth -= originalWidths[column];
                    lockedMaximum = true;
                }
            }

            if (!lockedMaximum) {
                for (int column = 0; column < columnWidths.Length; column++) {
                    if (fixedColumns[column] && !lockedColumns[column]) {
                        columnWidths[column] = originalWidths[column] * scale;
                    }
                }

                break;
            }
        }

        return fixedColumns.Select((fixedColumn, column) => fixedColumn ? columnWidths[column] : 0D).Sum();
    }

    private static TableColumnLayout ResolveTableColumnLayout(TableBlock table, PdfCreateOptions options, PdfTableStyle style, int columns, double frameWidth, double fontSize, int headerRowCount, int footerStartRowIndex) {
        if (style.AutomaticColumnFit is { } automaticFit)
            return ResolveAutomaticColumnFit(table, options, style, automaticFit, columns, frameWidth, fontSize, headerRowCount, footerStartRowIndex);
        AutoFitTableMeasurements? autoFit = style.AutoFitColumns
            ? MeasureAutoFitTableColumns(table, options, style, fontSize, headerRowCount, footerStartRowIndex)
            : null;
        AutoFitColumnProfile[]? autoFitProfiles = autoFit?.Profiles;
        double[]? autoFitWeights = autoFit?.PreferredWidths;
        double[]? autoFitMinimumWidths = autoFit?.MinimumWidths;
        double columnGap = GetTableCellSpacing(style);
        if (autoFitMinimumWidths != null && StoredColumnsFit(style, autoFitMinimumWidths, columns, frameWidth)) {
            double[] storedWidths = style.StoredColumnWidths!.ToArray();
            ValidateTableCellTextWidths(table, style, columns, storedWidths, columnGap);
            return new TableColumnLayout { Widths = storedWidths, Width = storedWidths.Sum() + (columns - 1) * columnGap };
        }
        double tableWidth = ResolveTableLayoutWidth(style, frameWidth, autoFitWeights, autoFitMinimumWidths, columns, columnGap);
        double tableInnerWidth = tableWidth - (columns - 1) * columnGap;
        if (tableInnerWidth <= 0.001 || double.IsNaN(tableInnerWidth) || double.IsInfinity(tableInnerWidth)) {
            throw new ArgumentException("Table cell spacing must leave a positive table width.");
        }

        // An explicit source grid can require wrapping even when its word
        // minima fit the cap. Preserve that captured preference budget without
        // changing ordinary AutoFit or generic imported minimum compression.
        if (autoFit?.SourcePreferredWidths is { } sourcePreferences &&
            autoFit.PhysicalMinimumWidths is { } physicalMinimums &&
            (style.AutoFitColumnPreferredWidthPoints!.Sum(width => width ?? 0D) > tableInnerWidth + .001D ||
                physicalMinimums.Sum() > tableInnerWidth + .001D)) {
            // Indivisible source/object/no-wrap minima retain the same width
            // floor as fixed imported grids; the source cap cannot erase them.
            tableInnerWidth = Math.Max(tableInnerWidth, physicalMinimums.Sum());
            tableWidth = tableInnerWidth + (columns - 1) * columnGap;
            autoFitWeights = sourcePreferences;
            autoFitMinimumWidths = physicalMinimums;
        }

        // Imported tables grow proportionally once their preferred content fits.
        // Residual flexibility is useful when shrinking below those preferences,
        // but using it during growth redistributes space merely because of no-wrap.
        bool fitsImportedPreferences = style.AutoFitWidthUsesContentMinimum &&
            autoFitWeights != null && autoFitWeights.Sum() <= tableInnerWidth + .001D;

        double[] columnWidths = new double[columns];
        double[] columnWeights = new double[columns];
        bool[] fixedColumns = new bool[columns];
        double?[] minWidths = new double?[columns];
        double?[] maxWidths = new double?[columns];
        double fixedWidthTotal = 0D;
        double totalWeight = 0D;

        for (int column = 0; column < columns; column++) {
            double? minWidth = GetOptionalColumnWidth(style.ColumnMinWidths?.ConvertAll(static length => length?.ToPoints()), column, "Table minimum column widths must be positive finite values.");
            if (autoFitMinimumWidths != null && column < autoFitMinimumWidths.Length &&
                (!minWidth.HasValue || style.AutoFitWidthUsesContentMinimum)) {
                minWidth = Math.Max(minWidth ?? 0D, autoFitMinimumWidths[column]);
            }

            double? maxWidth = GetOptionalColumnWidth(style.ColumnMaxWidths?.ConvertAll(static length => length?.ToPoints()), column, "Table maximum column widths must be positive finite values.");
            if (minWidth.HasValue && maxWidth.HasValue && minWidth.Value > maxWidth.Value + 0.001) {
                throw new ArgumentException("Table minimum column widths cannot be greater than maximum column widths.");
            }

            minWidths[column] = minWidth;
            maxWidths[column] = maxWidth;

            if (style.ColumnWidths != null &&
                column < style.ColumnWidths.Count &&
                style.ColumnWidths[column].HasValue) {
                double fixedWidth = style.ColumnWidths[column]!.Value.ToPoints();
                if (fixedWidth <= 0 || double.IsNaN(fixedWidth) || double.IsInfinity(fixedWidth)) {
                    throw new ArgumentException("Table fixed column widths must be positive finite values.");
                }

                if (minWidth.HasValue && fixedWidth < minWidth.Value - 0.001) {
                    throw new ArgumentException("Table fixed column widths cannot be smaller than configured minimum widths.");
                }

                if (maxWidth.HasValue && fixedWidth > maxWidth.Value + 0.001) {
                    throw new ArgumentException("Table fixed column widths cannot be greater than configured maximum widths.");
                }

                columnWidths[column] = fixedWidth;
                fixedColumns[column] = true;
                fixedWidthTotal += fixedWidth;
                continue;
            }

            bool hasExplicitWeight = style.ColumnWidthWeights != null && column < style.ColumnWidthWeights.Count;
            double weight = 1D;
            if (hasExplicitWeight) {
                weight = style.ColumnWidthWeights![column];
                if (weight <= 0 || double.IsNaN(weight) || double.IsInfinity(weight)) {
                    throw new ArgumentException("Table column width weights must be positive finite values.");
                }
            } else if (autoFitWeights != null && column < autoFitWeights.Length) {
                weight = autoFitWeights[column];
            }

            if (!hasExplicitWeight && autoFitWeights != null && minWidth.HasValue && !fitsImportedPreferences) {
                AutoFitColumnProfile profile = autoFitProfiles != null && column < autoFitProfiles.Length
                    ? autoFitProfiles[column]
                    : default;
                weight = ResolveAutoFitFlexibleWeight(weight, minWidth.Value, profile);
            }

            columnWeights[column] = weight;
            totalWeight += weight;
        }

        fixedWidthTotal = FitFixedTableColumnsToAvailableWidth(columnWidths, fixedColumns, minWidths, fixedWidthTotal, tableInnerWidth,
            preserveMinimums: style.CompressFixedColumnsAboveMinimums);
        if (style.PreserveWidth && totalWeight <= 0D) {
            fixedWidthTotal = ExpandFixedTableColumnsToAvailableWidth(columnWidths, fixedColumns, maxWidths, fixedWidthTotal, tableInnerWidth);
        }

        double remainingWidth = Math.Max(0D, tableInnerWidth - fixedWidthTotal);
        if (totalWeight <= 0D) {
            remainingWidth = 0D;
        }

        if (!TryDistributeImportedPercentageColumns(style, columnWidths, fixedColumns, minWidths, maxWidths,
                autoFitWeights, autoFit?.PaddingWidths, tableInnerWidth) &&
            !TryDistributeImportedPreferredColumns(style, columnWidths, fixedColumns, minWidths, maxWidths,
            autoFitWeights, autoFit?.PaddingWidths, remainingWidth))
            DistributeFlexibleColumns(columnWidths, columnWeights, fixedColumns, minWidths, maxWidths, remainingWidth);
        if (!style.PreserveWidth) {
            tableWidth = Math.Min(tableWidth, columnWidths.Sum() + (columns - 1) * columnGap);
        }
        ValidateTableCellTextWidths(table, style, columns, columnWidths, columnGap);

        return new TableColumnLayout {
            Widths = columnWidths,
            Width = tableWidth
        };
    }

    /// <summary>
    /// Whether the source's stored column grid still has the table's width and holds the longest word and object of
    /// every column.
    /// </summary>
    private static bool StoredColumnsFit(PdfTableStyle style, double[] minimumWidths, int columns, double frameWidth) {
        const double measurementTolerance = 1D;
        if (style.StoredColumnWidths is not { } stored || stored.Count != columns) return false;
        if (style.StoredColumnWidthsAreFinal) return true;
        double storedWidth = stored.Sum();
        double authoredWidth = style.PreferredWidth?.ToPoints() ?? 0D;
        if (storedWidth < authoredWidth - measurementTolerance ||
            storedWidth > Math.Max(authoredWidth, frameWidth) + measurementTolerance) return false;
        if (style.MaxWidth.HasValue && storedWidth > style.MaxWidth.Value.ToPoints() + measurementTolerance) return false;
        for (int column = 0; column < columns; column++)
            if (stored[column] < minimumWidths[column] - measurementTolerance) return false;
        return true;
    }

    private static double ResolveTableX(OfficeAlignment alignment, PdfTableStyle style, double containerLeft, double containerWidth, double tableWidth) {
        double frameLeft = containerLeft + (style.IsRightToLeft ? 0D : style.IndentStart.ToPoints()) + style.HorizontalOffset.ToPoints();
        double frameWidth = ResolveTableFrameWidth(style, containerWidth);
        double alignmentSpace = frameWidth - tableWidth;
        if (!style.AllowWidthBeyondFrame && style.StoredColumnWidths == null) alignmentSpace = Math.Max(0D, alignmentSpace);
        if (alignment == OfficeAlignment.Center) {
            return frameLeft + alignmentSpace / 2D;
        }

        if (alignment == OfficeAlignment.Right) {
            return frameLeft + alignmentSpace;
        }

        return frameLeft;
    }

    private static bool IsValidPdfAlign(OfficeAlignment alignment) =>
        alignment == OfficeAlignment.Left || alignment == OfficeAlignment.Center || alignment == OfficeAlignment.Right;

    private static bool IsValidPdfColumnAlign(OfficeAlignment alignment) =>
        alignment == OfficeAlignment.Left || alignment == OfficeAlignment.Center || alignment == OfficeAlignment.Right;

    private static bool IsValidPdfCellVerticalAlign(OfficeTextVerticalAlignment align) =>
        align == OfficeTextVerticalAlignment.Top || align == OfficeTextVerticalAlignment.Center || align == OfficeTextVerticalAlignment.Bottom;

    private static void DistributeFlexibleColumns(
        double[] widths,
        double[] weights,
        bool[] fixedColumns,
        double?[] minWidths,
        double?[] maxWidths,
        double availableWidth) {
        var active = new bool[widths.Length];
        int activeCount = 0;
        double requiredMinimum = 0;

        for (int i = 0; i < widths.Length; i++) {
            if (fixedColumns[i]) {
                continue;
            }

            active[i] = true;
            activeCount++;
            if (minWidths[i].HasValue) {
                requiredMinimum += minWidths[i]!.Value;
            }
        }

        if (requiredMinimum > availableWidth + 0.001) {
            double scale = availableWidth > 0D ? availableWidth / requiredMinimum : 0D;
            for (int i = 0; i < widths.Length; i++) {
                if (!active[i]) {
                    continue;
                }

                widths[i] = (minWidths[i] ?? 0D) * scale;
            }

            return;
        }

        double remaining = availableWidth;
        int passes = 0;
        while (activeCount > 0) {
            // Each pass scans all columns. Bound adversarial alternating constraints
            // even when no direction can safely be fixed together.
            if (++passes > 128)
                throw new InvalidOperationException("Table column width allocation exceeded the constraint-pass budget.");
            double weightSum = 0;
            for (int i = 0; i < weights.Length; i++) {
                if (active[i]) {
                    weightSum += weights[i];
                }
            }

            // Bounds may push the common weighted allocation in opposite
            // directions. Only fix bounds that remain binding in the direction
            // needed to fill the frame; the opposite bounds may cease to bind.
            double boundedTotal = 0D;
            for (int i = 0; i < widths.Length; i++) {
                if (!active[i]) continue;
                double proposed = weightSum > 0D ? remaining * (weights[i] / weightSum) : remaining / activeCount;
                double bounded = minWidths[i].HasValue ? Math.Max(proposed, minWidths[i]!.Value) : proposed;
                boundedTotal += maxWidths[i].HasValue ? Math.Min(bounded, maxWidths[i]!.Value) : bounded;
            }
            bool needsGrowth = boundedTotal < remaining - 0.0000001D;
            bool needsReduction = boundedTotal > remaining + 0.0000001D;
            bool constrained = false;
            int constraintDirection = 0;
            double proposedWidthTotal = remaining;
            int proposedActiveCount = activeCount;
            for (int i = 0; i < widths.Length; i++) {
                if (!active[i]) {
                    continue;
                }

                double proposed = weightSum > 0 ? proposedWidthTotal * (weights[i] / weightSum) : proposedWidthTotal / proposedActiveCount;
                if (constraintDirection != -1 && !needsGrowth && minWidths[i].HasValue && proposed < minWidths[i]!.Value) {
                    widths[i] = minWidths[i]!.Value;
                    remaining -= widths[i];
                    active[i] = false;
                    activeCount--;
                    constrained = true;
                    constraintDirection = 1;
                } else if (constraintDirection != 1 && !needsReduction && maxWidths[i].HasValue && proposed > maxWidths[i]!.Value) {
                    widths[i] = maxWidths[i]!.Value;
                    remaining -= widths[i];
                    active[i] = false;
                    activeCount--;
                    constrained = true;
                    constraintDirection = -1;
                }
            }

            if (constrained) {
                continue;
            }

            for (int i = 0; i < widths.Length; i++) {
                if (!active[i]) {
                    continue;
                }

                widths[i] = weightSum > 0 ? remaining * (weights[i] / weightSum) : remaining / activeCount;
                active[i] = false;
            }
            break;
        }
    }


}
