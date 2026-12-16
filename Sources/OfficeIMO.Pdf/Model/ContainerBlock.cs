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

    internal TableBlock? FrameTable { get; }
    internal double FrameTableIndent { get; }
    internal double FrameTableHorizontalOffset { get; }
    internal PdfCellBorder? FrameTableBorder { get; }
    internal double FrameTableBorderInset { get; }
    internal double FrameTableContinuationBottomPadding { get; }
    internal IReadOnlyList<double>? FrameTableTopOutsets { get; }

    /// <summary>Uses ordinary container pagination while sizing the perimeter from the enclosed grid.</summary>
    internal ContainerBlock(TableBlock table) {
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
        Style = new PdfPanelStyle {
            Background = frame.Background,
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(frame.Spacing + frame.HorizontalInset), global::OfficeIMO.OfficeLength.Points(frame.Spacing), global::OfficeIMO.OfficeLength.Points(frame.Spacing + frame.HorizontalInset), global::OfficeIMO.OfficeLength.Points(frame.Spacing)),
            PaddingTopOverride = frame.Spacing + topBorderThickness,
            // A continued body row starts at half the gap; repeated headers
            // preserve the first fragment's complete leading spacing.
            ContinuationPaddingTopOverride = (repeatsHeader ? frame.Spacing : frame.Spacing / 2D) + topBorderThickness,
            PaddingBottomOverride = frame.Spacing + (frame.Border?.Bottom == true ? frame.Border.BottomBorderSnapshot?.PaintThickness ?? 0D : 0D),
            FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(frame.Spacing + (frame.Border?.Bottom == true ? frame.Border.BottomBorderSnapshot?.PaintThickness ?? 0D : 0D)),
            SpacingBefore = source.SpacingBefore, SpacingAfter = source.SpacingAfter,
            KeepTogether = source.KeepTogether, KeepWithNext = source.KeepWithNext
        };
        if (frame.ReserveCellBorderOutsets) {
            var outsets = PdfWriter.MeasureTableCellBorderFlowOutsets(table);
            FrameTableTopOutsets = outsets.Tops;
            double first = outsets.Tops.Length == 0 ? 0D : outsets.Tops[0];
            double last = outsets.Bottoms.Length == 0 ? 0D : outsets.Bottoms[outsets.Bottoms.Length - 1];
            double bottomReservation = outsets.Bottoms.Length == 0 ? 0D : outsets.Bottoms.Max();
            Style.PaddingTopOverride = first;
            Style.ContinuationPaddingTopOverride = first;
            Style.PaddingBottomOverride = last;
            Style.FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(bottomReservation);
            FrameTableContinuationBottomPadding = bottomReservation;
        }
        PdfTableStyle innerStyle = source.Clone();
        innerStyle.BorderFrame = null;
        innerStyle.IndentStart = global::OfficeIMO.OfficeLength.Points(0D);
        innerStyle.HorizontalOffset = global::OfficeIMO.OfficeLength.Points(0D);
        innerStyle.SpacingBefore = innerStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        innerStyle.KeepTogether = innerStyle.KeepWithNext = false;
        FrameTable = new TableBlock(table.Cells.Select(row => row.ToArray()), table.Alignment, innerStyle);
        Blocks = new[] { FrameTable };
    }
}
