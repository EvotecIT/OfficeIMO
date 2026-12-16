namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private readonly struct TableRowTextSizing {
        internal TableRowTextSizing(double fontSize, double runFontSizeScale) {
            FontSize = fontSize;
            RunFontSizeScale = runFontSizeScale;
        }

        internal double FontSize { get; }

        internal double RunFontSizeScale { get; }
    }

    private sealed class TableCellTextWidthMeasurement {
        internal TableCellTextWidthMeasurement(
            TableTextLineWidthMeasurement[][] lines,
            double maxExplicitFontSize) {
            Lines = lines;
            MaxExplicitFontSize = maxExplicitFontSize;
        }

        internal TableTextLineWidthMeasurement[][] Lines { get; }

        internal double MaxExplicitFontSize { get; }
    }

    private readonly struct TableTextLineWidthMeasurement {
        internal TableTextLineWidthMeasurement(TableRunWidthMeasurement[] runs, Func<double, double, double, double>? layoutWidth = null) {
            Runs = runs;
            LayoutWidth = layoutWidth;
        }

        internal TableRunWidthMeasurement[] Runs { get; }

        internal Func<double, double, double, double>? LayoutWidth { get; }
    }

    private readonly struct TableRunWidthMeasurement {
        internal TableRunWidthMeasurement(double horizontalOffset, double fixedWidth, double unitTextWidth, double? explicitFontSize, bool inline, PdfTextShowCommand? command = null, OfficeTextBaseline baseline = OfficeTextBaseline.Normal, double horizontalScale = 1D) {
            HorizontalOffset = horizontalOffset;
            FixedWidth = fixedWidth;
            UnitTextWidth = unitTextWidth;
            ExplicitFontSize = explicitFontSize;
            Inline = inline;
            Command = command;
            Baseline = baseline;
            HorizontalScale = horizontalScale;
        }

        internal double HorizontalOffset { get; }

        internal double FixedWidth { get; }

        internal double UnitTextWidth { get; }

        internal double? ExplicitFontSize { get; }

        internal bool Inline { get; }

        internal PdfTextShowCommand? Command { get; }

        // Superscript is set in whole half points, so its painted size is not proportional to the
        // run's size; it is resolved at each size measured.
        internal OfficeTextBaseline Baseline { get; }

        internal double HorizontalScale { get; }
    }

    private static TableRowTextSizing ResolveTableRowTextSizing(TableBlock table, PdfTableStyle style, int rowIndex, int columnCount, double[] columnWidths, double columnGap, double rowFontSize, bool rowUsesBold, PdfCreateOptions? options) {
        if (!style.ShrinkTextToFit || rowFontSize <= 0D) {
            return new TableRowTextSizing(rowFontSize, 1D);
        }

        double minimumFontSize = style.MinimumShrinkFontSize?.ToPoints() ?? 6D;
        PdfCreateOptions effectiveOptions = options ?? new PdfCreateOptions();
        PdfStandardFont rowFont = GetTableRowFont(effectiveOptions, rowUsesBold);
        var cells = GetTableCellLayouts(table, rowIndex, columnCount);
        return ResolveTableCellsTextSizing(cells, rowFontSize, minimumFontSize, rowFont, effectiveOptions, cell => {
            double cellWidth = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
            return Math.Max(1D, GetTableCellContentWidth(cell, cellWidth) - GetTableCellPaddingLeft(style, rowIndex, cell.Column) - GetTableCellPaddingRight(style, rowIndex, cell.Column));
        });
    }

    private static TableRowTextSizing ResolveTableCellsTextSizing(System.Collections.Generic.IReadOnlyList<TableCellLayout> cells, double rowFontSize,
        double minimumFontSize, PdfStandardFont rowFont, PdfCreateOptions effectiveOptions, Func<TableCellLayout, double> contentWidth,
        double initialRunFontSizeScale = 1D) {
        TableCellTextWidthMeasurement?[]? explicitMeasurements = null;
        double resolvedFontSize = rowFontSize;
        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
            TableCellLayout cell = cells[cellIndex];
            if (string.IsNullOrEmpty(cell.Text)) {
                continue;
            }

            if (minimumFontSize > rowFontSize) {
                continue;
            }

            double innerWidth = contentWidth(cell);
            explicitMeasurements ??= new TableCellTextWidthMeasurement?[cells.Count];
            TableCellTextWidthMeasurement measurement = PrepareTableCellTextWidthMeasurement(cell, rowFont, effectiveOptions);
            explicitMeasurements[cellIndex] = measurement;
            double textWidth = MeasurePreparedTableCellTextWidth(measurement, rowFontSize, initialRunFontSizeScale, minimumFontSize);
            if (textWidth <= innerWidth + 0.001D || textWidth <= 0.001D) {
                continue;
            }

            // Leave a small layout margin so equivalent floating-point width sums do not wrap at the exact boundary.
            double candidate = Math.Max(minimumFontSize, rowFontSize * Math.Max(0D, innerWidth - 0.001D) / textWidth);
            if (explicitMeasurements?[cellIndex] is { } explicitMeasurement &&
                HasNonlinearTableTextWidth(explicitMeasurement)) {
                // Inline objects and authored spacing stay in page points; intrinsic tracking can vary
                // with font size. Evaluate the complete width at each proposed size.
                double low = Math.Min(1D, minimumFontSize / rowFontSize);
                double high = 1D;
                for (int iteration = 0; iteration < 20; iteration++) {
                    double proposedScale = (low + high) / 2D;
                    double proposedWidth = MeasurePreparedTableCellTextWidth(explicitMeasurement,
                        rowFontSize * proposedScale, initialRunFontSizeScale * proposedScale, minimumFontSize);
                    if (proposedWidth <= innerWidth - 0.001D) low = proposedScale;
                    else high = proposedScale;
                }
                candidate = Math.Max(minimumFontSize, rowFontSize * low);
            }
            resolvedFontSize = Math.Min(resolvedFontSize, candidate);
        }

        double scale = initialRunFontSizeScale * GetTableRunFontSizeScale(rowFontSize, resolvedFontSize);
        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
            TableCellLayout cell = cells[cellIndex];
            if (GetMaxExplicitTableRunFontSize(cell) * initialRunFontSizeScale <= resolvedFontSize + 0.001D) {
                continue;
            }

            TableCellTextWidthMeasurement measurement = explicitMeasurements?[cellIndex]
                ?? PrepareTableCellTextWidthMeasurement(cell, rowFont, effectiveOptions);
            double innerWidth = contentWidth(cell);
            double textWidth = MeasurePreparedTableCellTextWidth(measurement, resolvedFontSize, scale, minimumFontSize);
            if (textWidth <= innerWidth + 0.001D || textWidth <= 0.001D) {
                continue;
            }

            const double minimumScale = 0.001D;
            double minimumWidth = MeasurePreparedTableCellTextWidth(measurement, resolvedFontSize, minimumScale, minimumFontSize);
            if (minimumWidth > innerWidth + 0.001D) {
                scale = Math.Min(scale, minimumScale);
                continue;
            }

            double low = minimumScale;
            double high = scale;
            for (int iteration = 0; iteration < 20; iteration++) {
                double candidate = (low + high) / 2D;
                double candidateWidth = MeasurePreparedTableCellTextWidth(measurement, resolvedFontSize, candidate, minimumFontSize);
                if (candidateWidth <= innerWidth + 0.001D) {
                    low = candidate;
                } else {
                    high = candidate;
                }
            }

            scale = Math.Min(scale, low);
        }

        return new TableRowTextSizing(resolvedFontSize, scale);
    }

    private static TableCellTextWidthMeasurement PrepareTableCellTextWidthMeasurement(TableCellLayout cell, PdfStandardFont baseFont, PdfCreateOptions options) {
        int paragraphCount = cell.Paragraphs.Count;
        var lines = new TableTextLineWidthMeasurement[Math.Max(1, paragraphCount)][];
        double maxExplicitFontSize = 0D;
        if (paragraphCount > 0) {
            for (int paragraphIndex = 0; paragraphIndex < paragraphCount; paragraphIndex++) {
                System.Collections.Generic.IReadOnlyList<PdfTextRun> runs = cell.Paragraphs[paragraphIndex].Runs;
                lines[paragraphIndex] = PrepareTableTextLineWidths(runs, baseFont, options);
                maxExplicitFontSize = Math.Max(maxExplicitFontSize, GetMaxExplicitRunFontSize(runs));
            }
        } else {
            lines[0] = PrepareTableTextLineWidths(cell.Runs, baseFont, options);
            maxExplicitFontSize = GetMaxExplicitRunFontSize(cell.Runs);
        }

        return new TableCellTextWidthMeasurement(lines, maxExplicitFontSize);
    }

    private static TableTextLineWidthMeasurement[] PrepareTableTextLineWidths(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, PdfStandardFont baseFont, PdfCreateOptions options) {
        System.Collections.Generic.IReadOnlyList<PdfTextRun> normalizedRuns = NormalizeFallbackRuns(runs, baseFont, options);
        System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>> sourceLines = BuildPageTextLineRuns(normalizedRuns);
        var preparedLines = new TableTextLineWidthMeasurement[sourceLines.Count];
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            System.Collections.Generic.IReadOnlyList<PdfTextRun> sourceRuns = sourceLines[lineIndex];
            if (sourceRuns.Any(run => run.Text?.IndexOf('\t') >= 0)) {
                // Tabs are layout controls. Reuse wrapping's tab stops rather than
                // passing them to a font encoder or scaling their point offsets.
                preparedLines[lineIndex] = new TableTextLineWidthMeasurement(Array.Empty<TableRunWidthMeasurement>(),
                    (fontSize, scale, minimumSize) => {
                        var layout = WrapRichRunsIntrinsic(ScaleTableRunsForShrink(sourceRuns, scale, minimumSize),
                            double.MaxValue, fontSize, baseFont, fontSize * 1.2D, null, DefaultParagraphTabStopWidth, options);
                        return layout.Lines.Count == 0 ? 0D : layout.Lines.Max(line => MeasureRichLineWidth(line, options));
                    });
                continue;
            }
            var preparedRuns = new TableRunWidthMeasurement[sourceRuns.Count];
            for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                PdfTextRun run = sourceRuns[runIndex];
                if (run.InlineElement != null) {
                    preparedRuns[runIndex] = new TableRunWidthMeasurement(
                        run.HorizontalOffset,
                        run.InlineElement.Width.ToPoints(),
                        0D,
                        null,
                        inline: true);
                    continue;
                }

                PdfNamedFontFace? namedFont = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolvedNamedFont)
                    ? resolvedNamedFont
                    : null;
                PdfTextShowCommand command = EncodeTextShowCommand(run.Text ?? string.Empty,
                    ResolvePageTextRunFont(run, baseFont), namedFont, options, run.FeatureSettings, run.TextDirection);
                double horizontalScale = run.HorizontalTextScaling / 100D;
                double unitTextWidth = command.AdvanceWidth1000.GetValueOrDefault() / 1000D * horizontalScale;
                double fixedTracking = command.GlyphCount * (run.CharacterSpacing.ToPoints());
                if (double.IsNaN(unitTextWidth + fixedTracking) || double.IsInfinity(unitTextWidth + fixedTracking))
                    throw new InvalidOperationException("The requested glyph width and character spacing produce an invalid text advance.");
                preparedRuns[runIndex] = new TableRunWidthMeasurement(
                    run.HorizontalOffset,
                    fixedTracking,
                    unitTextWidth,
                    (run.FontSize?.ToPoints()),
                    inline: false, command, run.Baseline, horizontalScale);
            }

            preparedLines[lineIndex] = new TableTextLineWidthMeasurement(preparedRuns);
        }

        return preparedLines;
    }

    private static bool HasNonlinearTableTextWidth(TableCellTextWidthMeasurement measurement) {
        foreach (TableTextLineWidthMeasurement[] paragraph in measurement.Lines)
            foreach (TableTextLineWidthMeasurement line in paragraph) {
                if (line.LayoutWidth != null) return true;
                foreach (TableRunWidthMeasurement run in line.Runs)
                    if (run.Inline || run.FixedWidth != 0D || run.Command?.Tracking != null ||
                        run.Baseline == OfficeTextBaseline.Superscript) return true;
            }
        return false;
    }

    private static double MeasurePreparedTableCellTextWidth(TableCellTextWidthMeasurement measurement, double fontSize, double runFontSizeScale, double minimumShrinkFontSize) {
        double width = 0D;
        for (int paragraphIndex = 0; paragraphIndex < measurement.Lines.Length; paragraphIndex++) {
            TableTextLineWidthMeasurement[] lines = measurement.Lines[paragraphIndex];
            for (int lineIndex = 0; lineIndex < lines.Length; lineIndex++) {
                width = Math.Max(width, MeasurePreparedTableTextLineWidth(lines[lineIndex], fontSize, runFontSizeScale, minimumShrinkFontSize));
            }
        }

        return width;
    }

    private static double MeasurePreparedTableTextLineWidth(TableTextLineWidthMeasurement line, double fontSize, double runFontSizeScale, double minimumShrinkFontSize) {
        if (line.LayoutWidth != null) return line.LayoutWidth(fontSize, runFontSizeScale, minimumShrinkFontSize);
        double width = 0D;
        // ScaleTableRunsForShrink paints runs as authored when the scale is within 0.1% of 1, so they
        // are measured that way too. Otherwise a search could settle just under a superscript's
        // half-point step, on a size that fits but that painting then ignores.
        bool asAuthored = runFontSizeScale >= 0.999D;
        for (int runIndex = 0; runIndex < line.Runs.Length; runIndex++) {
            TableRunWidthMeasurement run = line.Runs[runIndex];
            if (run.Inline) {
                width += run.HorizontalOffset + run.FixedWidth;
                continue;
            }

            if (asAuthored) {
                width += run.HorizontalOffset;
            }
            double effectiveFontSize = fontSize;
            if (run.ExplicitFontSize is double explicitFontSize) {
                // A shrunk explicit size reaches layout as an OfficeLength, in whole EMUs. Rounding can
                // carry a size just under a superscript's half-point step onto the step, so measure the
                // size as stored.
                effectiveFontSize = asAuthored
                    ? explicitFontSize
                    : OfficeLength.Points(ScaleTableFontSizeForShrink(explicitFontSize, runFontSizeScale, minimumShrinkFontSize).GetValueOrDefault()).ToPoints();
            }
            double paintedFontSize = EffectiveRichFontSize(effectiveFontSize, run.Baseline);
            double trackingWidth = run.Command is { } command
                ? GetIntrinsicGlyphTrackingAdvance(command, paintedFontSize)
                    * (command.TrackingBoundaries?.Count(boundary => boundary) ?? 0) * run.HorizontalScale
                : 0D;
            width += run.UnitTextWidth * paintedFontSize + trackingWidth + run.FixedWidth;
        }

        return width;
    }

    private static double GetTableRunFontSizeScale(double originalFontSize, double resolvedFontSize) {
        if (originalFontSize <= 0D ||
            resolvedFontSize >= originalFontSize - 0.001D) {
            return 1D;
        }

        return resolvedFontSize / originalFontSize;
    }

    private static double GetMaxExplicitTableRunFontSize(TableCellLayout cell) {
        double max = GetMaxExplicitRunFontSize(cell.Runs);
        for (int paragraphIndex = 0; paragraphIndex < cell.Paragraphs.Count; paragraphIndex++) {
            max = Math.Max(max, GetMaxExplicitRunFontSize(cell.Paragraphs[paragraphIndex].Runs));
        }

        return max;
    }

    private static double GetMaxExplicitRunFontSize(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs) {
        double max = 0D;
        for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
            PdfTextRun run = runs[runIndex];
            if (run.FontSize is OfficeLength fontSize) {
                max = Math.Max(max, fontSize.ToPoints());
            }
        }

        return max;
    }
}
