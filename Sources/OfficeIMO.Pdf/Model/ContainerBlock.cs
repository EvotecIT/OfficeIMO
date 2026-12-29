namespace OfficeIMO.Pdf;

internal sealed class ContainerBlock : IPdfBlock {
    public ContainerBlock(IEnumerable<IPdfBlock> blocks, PdfPanelStyle? style, bool useDefaultPanelStyle = false) {
        Guard.NotNull(blocks, nameof(blocks));
        Blocks = blocks.ToList().AsReadOnly();
        Style = style?.Clone() ?? new PdfPanelStyle();
        UseDefaultPanelStyle = useDefaultPanelStyle && style == null;
    }

    public IReadOnlyList<IPdfBlock> Blocks { get; }
    public PdfPanelStyle Style { get; }
    public bool UseDefaultPanelStyle { get; }
    /// <summary>Whether Start and End in the page default style count from the right. A style of its own is already resolved.</summary>
    public bool IsRightToLeft { get; set; }

    /// <summary>The style of this container, or the page default that applies when it is laid out.</summary>
    internal PdfPanelStyle ResolveStyle(PdfCreateOptions options) {
        if (!UseDefaultPanelStyle || options.DefaultPanelStyleSnapshot is not { } style) return Style;
        OfficeAlignment alignment = IsRightToLeft ? PdfDocument.MirrorLogical(style.LogicalAlignment) : style.LogicalAlignment;
        if (alignment == style.LogicalAlignment) return style;
        PdfPanelStyle directed = style.Clone();
        directed.Alignment = alignment;
        return directed;
    }

    internal TableBlock? FrameTable { get; }
    /// <summary>The table with its frame that this container was made from.</summary>
    internal TableBlock? FramedTable { get; }
    internal double FrameTableIndent { get; }
    internal double FrameTableHorizontalOffset { get; }
    internal PdfCellBorder? FrameTableBorder { get; }
    internal double FrameTableBorderInset { get; }
    internal double FrameTableContinuationTopPadding { get; }
    internal double FrameTableContinuationBottomPadding { get; }
    internal IReadOnlyList<double>? FrameTableTopOutsets { get; }

    /// <summary>Uses ordinary container pagination while sizing the perimeter from the enclosed grid.</summary>
    internal ContainerBlock(TableBlock table) {
        FramedTable = table;
        PdfTableStyle source = table.Style!;
        PdfTableBorderFrame frame = source.BorderFrame!;
        FrameTableIndent = source.IndentStart.ToPoints();
        FrameTableHorizontalOffset = source.HorizontalOffset.ToPoints();
        FrameTableBorder = frame.Border?.Clone();
        FrameTableBorderInset = frame.HorizontalInset;
        FrameTableContinuationBottomPadding = frame.Spacing / 2D +
            (frame.Border?.Bottom == true ? frame.Border.BottomBorderSnapshot?.PaintThickness ?? 0D : 0D);
        bool repeatsHeader = (source.RepeatHeaderRowCount ?? source.HeaderRowCount) > 0 &&
            table.Rows.Count > source.HeaderRowCount;
        double topBorderThickness = frame.Border?.Top == true ? frame.Border.TopBorderSnapshot?.PaintThickness ?? 0D : 0D;
        // A continued body row starts at half the gap; repeated headers
        // preserve the first fragment's complete leading spacing.
        FrameTableContinuationTopPadding = (repeatsHeader ? frame.Spacing : frame.Spacing / 2D) + topBorderThickness;
        Style = new PdfPanelStyle {
            Background = frame.Background,
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(frame.Spacing + frame.HorizontalInset), global::OfficeIMO.OfficeLength.Points(frame.Spacing), global::OfficeIMO.OfficeLength.Points(frame.Spacing + frame.HorizontalInset), global::OfficeIMO.OfficeLength.Points(frame.Spacing)),
            PaddingTopOverride = frame.Spacing + topBorderThickness,
            ContinuationPaddingTopOverride = FrameTableContinuationTopPadding,
            PaddingBottomOverride = frame.Spacing + (frame.Border?.Bottom == true ? frame.Border.BottomBorderSnapshot?.PaintThickness ?? 0D : 0D),
            // Only the end of the table needs the whole gap; a fragment that continues closes with half of it.
            FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(FrameTableContinuationBottomPadding),
            ContinuationPaddingBottomOverride = FrameTableContinuationBottomPadding,
            SpacingBefore = source.SpacingBefore, SpacingAfter = source.SpacingAfter,
            KeepTogether = source.KeepTogether, KeepWithNext = source.KeepWithNext
        };
        if (frame.ReserveCellBorderOutsets) {
            var outsets = PdfWriter.MeasureTableCellBorderFlowOutsets(table);
            PdfTableBreakBorders? breaks = source.BreakBorders;
            FrameTableTopOutsets = breaks == null ? outsets.Tops
                : outsets.Tops.Select((top, row) => row == 0 ? top : breaks.TopOutsets[row]).ToArray();
            double first = outsets.Tops.Length == 0 ? 0D : outsets.Tops[0];
            double last = outsets.Bottoms.Length == 0 ? 0D : outsets.Bottoms[outsets.Bottoms.Length - 1];
            double bottomReservation = outsets.Bottoms.Length == 0 ? 0D : frame.StaysOnPage ? last
                : breaks != null ? Math.Max(last, breaks.BottomRoom) : outsets.Bottoms.Max();
            Style.PaddingTopOverride = first;
            Style.ContinuationPaddingTopOverride = first;
            Style.PaddingBottomOverride = last;
            Style.ContinuationPaddingBottomOverride = null;
            Style.FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(bottomReservation);
            FrameTableContinuationBottomPadding = bottomReservation;
        }
        PdfTableStyle innerStyle = source.Clone();
        innerStyle.BorderFrame = null;
        innerStyle.IndentStart = global::OfficeIMO.OfficeLength.Points(0D);
        innerStyle.HorizontalOffset = global::OfficeIMO.OfficeLength.Points(0D);
        innerStyle.SpacingBefore = innerStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        innerStyle.KeepTogether = innerStyle.KeepWithNext = false;
        innerStyle.FramePadding = new PdfTableFramePadding(
            FrameTableTopOutsets is { Count: > 0 } ? FrameTableTopOutsets : new[] { Style.TopPadding, FrameTableContinuationTopPadding },
            FrameTableContinuationBottomPadding, Style.BottomPadding);
        FrameTable = new TableBlock(table.Cells.Select(row => row.ToArray()), table.Alignment, innerStyle);
        Blocks = new[] { FrameTable };
    }
}
