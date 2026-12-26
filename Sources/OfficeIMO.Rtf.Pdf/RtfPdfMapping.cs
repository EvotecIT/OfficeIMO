using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static class RtfPdfMapping {
    private static readonly global::OfficeIMO.OfficeColor DefaultBorderColor = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 0);

    internal static global::OfficeIMO.OfficeAlignment ToPdfAlign(OfficeAlignment alignment) {
        switch (alignment) {
            case OfficeAlignment.Center:
                return global::OfficeIMO.OfficeAlignment.Center;
            case OfficeAlignment.Right:
                return global::OfficeIMO.OfficeAlignment.Right;
            case OfficeAlignment.Justify:
                return global::OfficeIMO.OfficeAlignment.Justify;
            default:
                return global::OfficeIMO.OfficeAlignment.Left;
        }
    }

    internal static global::OfficeIMO.OfficeTextBaseline ToPdfBaseline(RtfVerticalPosition position) {
        switch (position) {
            case RtfVerticalPosition.Superscript:
                return global::OfficeIMO.OfficeTextBaseline.Superscript;
            case RtfVerticalPosition.Subscript:
                return global::OfficeIMO.OfficeTextBaseline.Subscript;
            default:
                return global::OfficeIMO.OfficeTextBaseline.Normal;
        }
    }

    internal static global::OfficeIMO.OfficeColor? ToPdfColor(RtfDocument document, int? oneBasedColorIndex) {
        RtfColor? color = oneBasedColorIndex.HasValue ? document.GetColor(oneBasedColorIndex.Value) : null;
        return color == null ? null : global::OfficeIMO.OfficeColor.FromRgb(color.Red, color.Green, color.Blue);
    }

    internal static PdfCore.PdfPageNumberStyle ToPdfPageNumberStyle(RtfPageNumberFormat format) {
        switch (format) {
            case RtfPageNumberFormat.UpperRoman:
                return PdfCore.PdfPageNumberStyle.UpperRoman;
            case RtfPageNumberFormat.LowerRoman:
                return PdfCore.PdfPageNumberStyle.LowerRoman;
            case RtfPageNumberFormat.UpperLetter:
                return PdfCore.PdfPageNumberStyle.UpperLetter;
            case RtfPageNumberFormat.LowerLetter:
                return PdfCore.PdfPageNumberStyle.LowerLetter;
            default:
                return PdfCore.PdfPageNumberStyle.Arabic;
        }
    }

    internal static PdfCore.PdfParagraphStyle ToPdfParagraphStyle(RtfDocument document, RtfParagraph paragraph,
        IReadOnlyList<PdfCore.PdfTextRun> runs, PdfCore.PdfCreateOptions options) {
        bool markerAfterTab = paragraph.ListText?.ToPlainText().StartsWith("\t", StringComparison.Ordinal) == true;
        paragraph = document.GetParagraphFormatting(paragraph);

        int? leftIndent = paragraph.LeftIndentTwips;
        int? rightIndent = paragraph.RightIndentTwips;
        int? firstLineIndent = paragraph.FirstLineIndentTwips;
        int? spaceBefore = paragraph.SpaceBeforeTwips;
        int? spaceAfter = paragraph.SpaceAfterTwips;
        bool? spaceBeforeAuto = paragraph.SpacingBeforeAuto;
        bool? spaceAfterAuto = paragraph.SpacingAfterAuto;
        int? lineSpacing = paragraph.LineSpacingTwips;
        bool? lineSpacingMultiple = paragraph.LineSpacingMultiple;
        bool keepTogether = paragraph.KeepLinesTogether;
        bool keepWithNext = paragraph.KeepWithNext;
        bool widowControl = paragraph.WidowControl ?? false;
        int? defaultTabWidth = document.Settings.DefaultTabWidthTwips;
        IReadOnlyList<RtfTabStop> tabStops = paragraph.TabStops;
        PdfCore.PdfParagraphStyle pdfStyle = new PdfCore.PdfParagraphStyle();
        double leftIndentPoints = ToNonNegativePoints(leftIndent);
        pdfStyle.IndentStart = global::OfficeIMO.OfficeLength.Points(leftIndentPoints);
        pdfStyle.IndentEnd = global::OfficeIMO.OfficeLength.Points(ToNonNegativePoints(rightIndent));
        double firstLinePoints = ToSafeFirstLineIndent(firstLineIndent, leftIndentPoints);
        double? markerTabWidth = null;
        if (markerAfterTab) {
            // Cocoa starts its list text with a tab to the marker's stop, inside the hanging indent.
            double lineStart = leftIndentPoints + firstLinePoints;
            foreach (RtfTabStop tabStop in tabStops.OrderBy(static stop => stop.PositionTwips)) {
                double position = TwipsToPoints(tabStop.PositionTwips);
                if (position <= lineStart) continue;
                if (position < leftIndentPoints) firstLinePoints = position - leftIndentPoints;
                break;
            }
            markerTabWidth = -firstLinePoints;
        }
        pdfStyle.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(firstLinePoints);
        // Indents wider than a narrow column or cell shrink instead of leaving no room for text.
        pdfStyle.FitIndentsToFrame = true;

        if (spaceBefore.HasValue && spaceBefore.Value >= 0) {
            pdfStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(TwipsToPoints(spaceBefore.Value));
        } else if (spaceBeforeAuto == true) {
            pdfStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
        }

        if (spaceAfter.HasValue && spaceAfter.Value >= 0) {
            pdfStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(TwipsToPoints(spaceAfter.Value));
        } else if (spaceAfterAuto == true) {
            pdfStyle.SpacingAfter = null;
        } else {
            // RTF's normal paragraph has no after gap. Do not inherit the PDF
            // builder's convenience gap when the source omits this control.
            pdfStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
        }

        pdfStyle.LayoutLineSpacing = ToPdfLineSpacing(lineSpacing, lineSpacingMultiple);
        bool exact = lineSpacing.HasValue && lineSpacing.Value < 0 && lineSpacingMultiple != true;
        if (!exact && PdfCore.PdfWriter.TryResolveImportedLineBoxFloor(runs,
                options.DefaultFont, options,
                out double layoutFontSize, out double naturalMultiplier)) {
            pdfStyle.FontSize = global::OfficeIMO.OfficeLength.Points(layoutFontSize);
            double multiple = lineSpacing.HasValue && lineSpacing.Value != 0 && lineSpacingMultiple == true
                ? Math.Max(0.1D, Math.Abs((double)lineSpacing.Value) / 240D) : 1D;
            pdfStyle.LayoutLineSpacing = lineSpacing.HasValue && lineSpacing.Value > 0 && lineSpacingMultiple != true
                ? PdfCore.PdfLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Points(lineSpacing.Value / 20D), naturalMultiplier)
                    .WithFontLineBoxBaseline(naturalMultiplier)
                : PdfCore.PdfLineSpacing.Multiple(naturalMultiplier * multiple)
                    .WithFontLineBoxBaseline(naturalMultiplier);
        }

        if (defaultTabWidth.HasValue && defaultTabWidth.Value > 0) {
            pdfStyle.DefaultTabStopWidth = global::OfficeIMO.OfficeLength.Points(TwipsToPoints(defaultTabWidth.Value));
        }

        // The text after the marker still starts at the left indent, which is the next default stop from the marker.
        if (markerTabWidth > 0D) pdfStyle.DefaultTabStopWidth = global::OfficeIMO.OfficeLength.Points(markerTabWidth.Value);

        // Default stops repeat from the margin, not from the indented text.
        if (leftIndentPoints > 0D && !markerAfterTab) pdfStyle.AddTabStop(new PdfCore.PdfTabStop(OfficeLength.Points(-leftIndentPoints)) { IsDefaultStopOrigin = true });

        // The indent of a hanging paragraph is itself a stop, which is where the text after a list marker starts.
        if (firstLinePoints < 0D && !markerAfterTab) pdfStyle.AddTabStop(OfficeLength.Zero);

        foreach (RtfTabStop tabStop in tabStops) {
            // RTF measures tab stops from the margin and the PDF paragraph from its text frame, after the left indent.
            double position = TwipsToPoints(tabStop.PositionTwips) - leftIndentPoints;
            if (position <= 0D) continue;
            pdfStyle.AddTabStop(global::OfficeIMO.OfficeLength.Points(position), ToPdfTabAlignment(tabStop.Alignment), ToPdfTabLeader(tabStop.Leader));
        }

        pdfStyle.KeepTogether = keepTogether;
        pdfStyle.KeepWithNext = keepWithNext;
        pdfStyle.WidowControl = widowControl;
        return pdfStyle;
    }

    internal static bool HasPageBreakBefore(RtfDocument document, RtfParagraph paragraph) {
        return document.GetParagraphFormatting(paragraph).PageBreakBefore;
    }

    internal static PdfCore.PdfPageBorder? ToPdfPageBorder(RtfDocument document, RtfPageBorders borders) {
        RtfPageBorder? source = GetFirstRenderablePageBorder(borders);
        if (source == null) {
            return null;
        }

        PdfCore.PdfPageBorder border = new PdfCore.PdfPageBorder {
            DashStyle = ToPdfDashStyle(source.Style),
            Width = global::OfficeIMO.OfficeLength.Points(source.WidthTwips.HasValue && source.WidthTwips.Value > 0 ? TwipsToPoints(source.WidthTwips.Value) : 1D),
            Inset = global::OfficeIMO.OfficeLength.Points(source.SpacePoints.HasValue && source.SpacePoints.Value >= 0 ? source.SpacePoints.Value : 36D)
        };

        global::OfficeIMO.OfficeColor? color = ToPdfColor(document, source.ColorIndex);
        if (color.HasValue) {
            border.Color = color.Value;
        }

        return border;
    }

    /// <summary>The colour of shading: its background, mixed with the pattern colour by the pattern's coverage.</summary>
    internal static OfficeColor? ToPdfShading(RtfDocument document, int? backgroundIndex, int? foregroundIndex, int? hundredths) {
        OfficeColor? background = ToPdfColor(document, backgroundIndex);
        if (hundredths is not > 0) return background;
        double share = Math.Min(hundredths.Value, 10000) / 10000D;
        OfficeColor pattern = ToPdfColor(document, foregroundIndex) ?? OfficeColor.Black;
        OfficeColor paper = background ?? OfficeColor.White;
        return OfficeColor.FromRgb(Mix(pattern.R, paper.R), Mix(pattern.G, paper.G), Mix(pattern.B, paper.B));

        byte Mix(byte top, byte bottom) => (byte)Math.Round(top * share + bottom * (1D - share));
    }

    internal static OfficeAlignment ToPdfTableAlignment(RtfTable table) => table.Rows[0].Alignment switch {
        OfficeHorizontalAlignment.Center => OfficeAlignment.Center,
        OfficeHorizontalAlignment.Right => OfficeAlignment.Right,
        _ => OfficeAlignment.Left
    };

    /// <summary>Gives the table the width and position its cell edges state.</summary>
    private static void ApplyColumnEdges(RtfTable table, IReadOnlyList<int> edges, PdfCore.PdfTableStyle style) {
        int[] widths = edges.Skip(1).Select((edge, column) => edge - edges[column]).ToArray();
        RtfTableRow first = table.Rows[0];
        if (first.PreferredWidthUnit == RtfTableWidthUnit.Percent && first.PreferredWidthValue is > 0) {
            // A share of the line follows the page, so the edges only give the proportions.
            style.ColumnWidthWeights = widths.Select(static width => (double)width).ToArray();
            if (first.PreferredWidthValue < 5000) style.MaxWidthFraction = first.PreferredWidthValue.Value / 5000D;
        } else {
            style.ColumnWidths = widths.Select(static width => (OfficeLength?)OfficeLength.Points(TwipsToPoints(width))).ToArray();
            style.MaxWidth = OfficeLength.Points(TwipsToPoints(edges[edges.Count - 1] - edges[0]));
            style.PreserveWidth = true;
            style.AllowWidthBeyondFrame = true;
        }
        if (ToPdfTableAlignment(table) == OfficeAlignment.Left) style.IndentStart = OfficeLength.Points(TwipsToPoints(edges[0]));
    }

    /// <summary>A table style that adds nothing of its own: RTF states its fills, borders and emphasis.</summary>
    internal static PdfCore.PdfTableStyle CreatePlainTableStyle() => new PdfCore.PdfTableStyle {
        BorderColor = null,
        BorderWidth = global::OfficeIMO.OfficeLength.Points(0D),
        CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D),
        CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D),
        CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D),
        CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D),
        HeaderFill = null,
        FooterFill = null,
        HeaderBold = false,
        FooterBold = false,
        BandedRowFill = null
    };

    internal static PdfCore.PdfTableStyle ToPdfTableStyle(RtfDocument document, RtfTable table, RtfTableGrid grid, RtfPdfExportOptions options) {
        PdfCore.PdfTableStyle? callerStyle = options.PdfOptions?.HasExplicitDefaultTableStyle == true
            ? options.PdfOptions.DefaultTableStyle
            : null;
        PdfCore.PdfTableStyle style = callerStyle?.Clone() ?? CreatePlainTableStyle();
        style.DropPaddingInNarrowColumns = true;
        style.CentersCompleteLineBoxes = true;
        if (grid.Edges != null && callerStyle?.ColumnWidths == null && callerStyle?.ColumnWidthWeights == null) ApplyColumnEdges(table, grid.Edges, style);
        int headerRowCount = GetRenderableHeaderRowCount(table, grid);
        style.HeaderRowCount = headerRowCount;
        style.RepeatHeaderRowCount = headerRowCount;

        var fills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
        var paddings = new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding>();
        var verticalAlignments = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeTextVerticalAlignment>();
        var borders = new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();

        int pdfRowIndex = 0;
        for (int sourceRowIndex = 0; sourceRowIndex < table.Rows.Count; sourceRowIndex++) {
            RtfTableRow row = table.Rows[sourceRowIndex];
            bool rowHasRenderableCells = false;
            foreach (RtfTableGridCell placement in grid.Rows[sourceRowIndex]) {
                if (placement.IsCovered) {
                    continue;
                }
                RtfTableCell cell = placement.Source;

                rowHasRenderableCells = true;
                var key = (pdfRowIndex, placement.Column);
                global::OfficeIMO.OfficeColor? fill = cell.BackgroundColorIndex.HasValue || cell.ShadingPatternPercent.HasValue
                    ? ToPdfShading(document, cell.BackgroundColorIndex ?? row.BackgroundColorIndex, cell.ShadingForegroundColorIndex, cell.ShadingPatternPercent)
                    : ToPdfShading(document, row.BackgroundColorIndex, row.ShadingForegroundColorIndex, row.ShadingPatternPercent);
                if (fill.HasValue) {
                    fills[key] = fill.Value;
                }

                PdfCore.PdfCellPadding? padding = ToPdfCellPadding(row, cell, useRowGapFallback: callerStyle == null);
                if (padding != null) {
                    paddings[key] = padding;
                }

                global::OfficeIMO.OfficeTextVerticalAlignment? verticalAlignment = ToPdfCellVerticalAlign(cell.VerticalAlignment);
                if (verticalAlignment.HasValue) {
                    verticalAlignments[key] = verticalAlignment.Value;
                }

                PdfCore.PdfCellBorder? border = ToPdfCellBorder(document, row, cell);
                if (border != null) {
                    borders[key] = border;
                }
            }

            if (rowHasRenderableCells) {
                pdfRowIndex++;
            }
        }

        if (fills.Count > 0) style.CellFills = fills;
        if (paddings.Count > 0) style.CellPaddings = paddings;
        if (verticalAlignments.Count > 0) style.CellVerticalAlignments = verticalAlignments;
        if (borders.Count > 0) style.CellBorders = borders;
        return style;
    }

    private static RtfPageBorder? GetFirstRenderablePageBorder(RtfPageBorders borders) {
        if (IsRenderablePageBorder(borders.Top)) return borders.Top;
        if (IsRenderablePageBorder(borders.Bottom)) return borders.Bottom;
        if (IsRenderablePageBorder(borders.Left)) return borders.Left;
        if (IsRenderablePageBorder(borders.Right)) return borders.Right;
        return null;
    }

    private static bool IsRenderablePageBorder(RtfPageBorder border) => border.Style != RtfPageBorderStyle.None;

    private static int GetRenderableHeaderRowCount(RtfTable table, RtfTableGrid grid) {
        int headerRowCount = 0;
        for (int index = 0; index < table.Rows.Count; index++) {
            if (!table.Rows[index].RepeatHeader) {
                break;
            }

            if (grid.Rows[index].Any(cell => !cell.IsCovered)) {
                headerRowCount++;
            }
        }

        return headerRowCount;
    }

    private static PdfCore.PdfCellPadding? ToPdfCellPadding(RtfTableRow row, RtfTableCell cell, bool useRowGapFallback) {
        int? gap = useRowGapFallback && row.CellGapTwips.HasValue && row.CellGapTwips.Value >= 0
            ? row.CellGapTwips
            : null;
        double? top = ToOptionalNonNegativePoints(cell.PaddingTopTwips ?? row.PaddingTopTwips);
        double? left = ToOptionalNonNegativePoints(cell.PaddingLeftTwips ?? row.PaddingLeftTwips ?? gap);
        double? bottom = ToOptionalNonNegativePoints(cell.PaddingBottomTwips ?? row.PaddingBottomTwips);
        double? right = ToOptionalNonNegativePoints(cell.PaddingRightTwips ?? row.PaddingRightTwips ?? gap);
        if (!top.HasValue && !left.HasValue && !bottom.HasValue && !right.HasValue) {
            return null;
        }

        return new PdfCore.PdfCellPadding {
            Top = (top) is { } points12168 ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(points12168) : null,
            Left = (left) is { } points12192 ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(points12192) : null,
            Bottom = (bottom) is { } points12219 ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(points12219) : null,
            Right = (right) is { } points12247 ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(points12247) : null
        };
    }

    private static global::OfficeIMO.OfficeTextVerticalAlignment? ToPdfCellVerticalAlign(OfficeTextVerticalAlignment? alignment) {
        switch (alignment) {
            case OfficeTextVerticalAlignment.Top:
                return global::OfficeIMO.OfficeTextVerticalAlignment.Top;
            case OfficeTextVerticalAlignment.Center:
                return global::OfficeIMO.OfficeTextVerticalAlignment.Center;
            case OfficeTextVerticalAlignment.Bottom:
                return global::OfficeIMO.OfficeTextVerticalAlignment.Bottom;
            default:
                return null;
        }
    }

    private static PdfCore.PdfCellBorder? ToPdfCellBorder(RtfDocument document, RtfTableRow row, RtfTableCell cell) {
        PdfCore.PdfCellBorderSide? top = ToPdfCellBorderSide(document, cell.TopBorder, row.TopBorder);
        PdfCore.PdfCellBorderSide? right = ToPdfCellBorderSide(document, cell.RightBorder, row.RightBorder);
        PdfCore.PdfCellBorderSide? bottom = ToPdfCellBorderSide(document, cell.BottomBorder, row.BottomBorder);
        PdfCore.PdfCellBorderSide? left = ToPdfCellBorderSide(document, cell.LeftBorder, row.LeftBorder);
        PdfCore.PdfCellBorderSide? diagonalDown = ToPdfDiagonalCellBorderSide(document, cell.TopLeftToBottomRightBorder);
        PdfCore.PdfCellBorderSide? diagonalUp = ToPdfDiagonalCellBorderSide(document, cell.TopRightToBottomLeftBorder);
        if (top == null && right == null && bottom == null && left == null && diagonalDown == null && diagonalUp == null) {
            return null;
        }

        return new PdfCore.PdfCellBorder {
            Top = top != null,
            Right = right != null,
            Bottom = bottom != null,
            Left = left != null,
            DiagonalDown = diagonalDown != null,
            DiagonalUp = diagonalUp != null,
            TopBorder = top,
            RightBorder = right,
            BottomBorder = bottom,
            LeftBorder = left,
            DiagonalDownBorder = diagonalDown,
            DiagonalUpBorder = diagonalUp,
            Color = DefaultBorderColor
        };
    }

    private static PdfCore.PdfCellBorderSide? ToPdfCellBorderSide(RtfDocument document, RtfTableCellBorder cellBorder, RtfTableRowBorder? rowBorder) {
        RtfBorderStyle style = cellBorder.HasAnyValue ? cellBorder.Style : rowBorder?.Style ?? RtfBorderStyle.None;
        if (style == RtfBorderStyle.None) {
            return null;
        }

        int? width = cellBorder.HasAnyValue ? cellBorder.WidthTwips : rowBorder?.WidthTwips;
        int? colorIndex = cellBorder.HasAnyValue ? cellBorder.ColorIndex : rowBorder?.ColorIndex;
        return CreatePdfCellBorderSide(document, style, width, colorIndex);
    }

    private static PdfCore.PdfCellBorderSide? ToPdfDiagonalCellBorderSide(RtfDocument document, RtfTableCellBorder cellBorder) {
        if (!cellBorder.HasAnyValue || cellBorder.Style == RtfBorderStyle.None) {
            return null;
        }

        return CreatePdfCellBorderSide(document, cellBorder.Style, cellBorder.WidthTwips, cellBorder.ColorIndex);
    }

    internal static PdfCore.PdfCellBorderSide CreatePdfCellBorderSide(RtfDocument document, RtfBorderStyle style, int? width, int? colorIndex) {
        return new PdfCore.PdfCellBorderSide {
            Color = ToPdfColor(document, colorIndex) ?? DefaultBorderColor,
            Width = global::OfficeIMO.OfficeLength.Points(width.HasValue && width.Value > 0 ? TwipsToPoints(width.Value) : 0.5D),
            DashStyle = ToPdfDashStyle(style),
            LineStyle = style == RtfBorderStyle.Double ? PdfCore.PdfCellBorderLineStyle.TwoLine : PdfCore.PdfCellBorderLineStyle.Standard
        };
    }

    private static OfficeIMO.Drawing.OfficeStrokeDashStyle ToPdfDashStyle(RtfPageBorderStyle style) {
        switch (style) {
            case RtfPageBorderStyle.Dashed:
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash;
            case RtfPageBorderStyle.Dotted:
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot;
            default:
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;
        }
    }

    internal static OfficeIMO.Drawing.OfficeStrokeDashStyle ToPdfDashStyle(RtfBorderStyle style) {
        switch (style) {
            case RtfBorderStyle.Dashed:
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash;
            case RtfBorderStyle.Dotted:
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot;
            default:
                return OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;
        }
    }

    private static PdfCore.PdfTabAlignment ToPdfTabAlignment(RtfTabAlignment alignment) {
        switch (alignment) {
            case RtfTabAlignment.Bar:
                return PdfCore.PdfTabAlignment.Bar;
            case RtfTabAlignment.Center:
                return PdfCore.PdfTabAlignment.Center;
            case RtfTabAlignment.Right:
                return PdfCore.PdfTabAlignment.Right;
            case RtfTabAlignment.Decimal:
                return PdfCore.PdfTabAlignment.DecimalSeparator;
            default:
                return PdfCore.PdfTabAlignment.Left;
        }
    }

    private static PdfCore.PdfTabLeaderStyle ToPdfTabLeader(RtfTabLeader leader) {
        switch (leader) {
            case RtfTabLeader.Dots:
            case RtfTabLeader.MiddleDots:
                return PdfCore.PdfTabLeaderStyle.Dots;
            case RtfTabLeader.Hyphen:
                return PdfCore.PdfTabLeaderStyle.Hyphens;
            case RtfTabLeader.Underline:
            case RtfTabLeader.ThickLine:
                return PdfCore.PdfTabLeaderStyle.Underscores;
            default:
                return PdfCore.PdfTabLeaderStyle.None;
        }
    }

    private static double ToNonNegativePoints(int? twips) =>
        twips.HasValue && twips.Value > 0 ? TwipsToPoints(twips.Value) : 0D;

    private static double? ToOptionalNonNegativePoints(int? twips) =>
        twips.HasValue && twips.Value >= 0 ? TwipsToPoints(twips.Value) : (double?)null;

    private static double ToSafeFirstLineIndent(int? twips, double leftIndentPoints) {
        if (!twips.HasValue) {
            return 0D;
        }

        double firstLineIndent = TwipsToPoints(twips.Value);
        return leftIndentPoints + firstLineIndent < 0D ? -leftIndentPoints : firstLineIndent;
    }

    // RTF uses 240ths of a line in multiple mode. Otherwise the magnitude is
    // twips and its sign distinguishes a fixed advance from a minimum height.
    private static PdfCore.PdfLineSpacing? ToPdfLineSpacing(int? lineSpacingTwips, bool? multiple) {
        if (!lineSpacingTwips.HasValue || lineSpacingTwips.Value == 0) {
            return null;
        }

        double value = Math.Abs((double)lineSpacingTwips.Value);
        if (multiple == true) {
            return PdfCore.PdfLineSpacing.Multiple(Math.Max(0.1D, value / 240D));
        }

        double points = value / 20D;
        return lineSpacingTwips.Value < 0
            // Native exact-height RTF lines position the baseline within the
            // authored box independently of the selected run's font metrics.
            ? PdfCore.PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(points)).WithFixedLineBoxBaseline(points * 4D / 5D)
            : PdfCore.PdfLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Points(points));
    }

    internal static double TwipsToPoints(int twips) => twips / 20D;
}
