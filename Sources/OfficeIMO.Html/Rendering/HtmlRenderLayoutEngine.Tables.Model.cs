using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private sealed class TableCaptionLayout {
        internal TableCaptionLayout(string side, double height, IReadOnlyList<HtmlRenderVisual> visuals) {
            Side = side;
            Height = height;
            Visuals = visuals;
        }

        internal string Side { get; }
        internal double Height { get; }
        internal IReadOnlyList<HtmlRenderVisual> Visuals { get; }
    }

    private sealed class TableRowLayout {
        internal TableRowLayout(
            IElement element,
            HtmlRenderBoxStyle style,
            IElement? groupElement,
            HtmlRenderBoxStyle? groupStyle,
            IReadOnlyList<TableCellLayout> cells,
            double height,
            bool isHeader,
            bool isFooter, bool anonymous, IElement? continuationElement, string? structureKey) {
            Element = element;
            Style = style;
            GroupElement = groupElement;
            GroupStyle = groupStyle;
            Cells = cells;
            Height = height;
            IsHeader = isHeader;
            IsFooter = isFooter;
            Anonymous = anonymous;
            ContinuationElement = continuationElement;
            StructureKey = structureKey;
        }

        internal IElement Element { get; }
        internal HtmlRenderBoxStyle Style { get; set; }
        internal IElement? GroupElement { get; }
        internal HtmlRenderBoxStyle? GroupStyle { get; set; }
        internal IReadOnlyList<TableCellLayout> Cells { get; }
        internal double Height { get; set; }
        internal double Baseline { get; set; }
        internal bool IsHeader { get; }
        internal bool IsFooter { get; }
        internal bool Anonymous { get; }
        internal IElement? ContinuationElement { get; }
        internal string? StructureKey { get; }

        private HtmlRenderPackedVisuals? _packedContent;

        /// <summary>Keeps the content of ordinary cells in packed form until the row is painted.</summary>
        internal void PackContent(HtmlRenderPackedVisuals.Writer writer, TableCellFlows flows) {
            var visuals = new List<HtmlRenderVisual>();
            foreach (TableCellLayout cell in Cells) if (CanPack(cell)) visuals.AddRange(cell.Inline.Visuals);
            if (visuals.Count == 0 || writer.TryPack(visuals) is not { } packed) return;
            _packedContent = packed;
            foreach (TableCellLayout cell in Cells) if (CanPack(cell)) cell.PackContent(flows);
        }

        // Later steps replace the content of the other cells or read more of their flow.
        private static bool CanPack(TableCellLayout cell) => cell.PercentageContent == null
            && cell.Style.OverflowX == "visible" && cell.Style.OverflowY == "visible" && TableCellFlows.CanShare(cell.Inline);

        /// <summary>Gives the cells their visuals back until <see cref="ReleaseVisuals"/>.</summary>
        internal void ReadyVisuals() {
            if (_packedContent == null) return;
            HtmlRenderVisual[] visuals = _packedContent.ToArray();
            int start = 0;
            foreach (TableCellLayout cell in Cells) start += cell.ReadyVisuals(visuals, start);
        }

        internal void ReleaseVisuals() {
            if (_packedContent != null) foreach (TableCellLayout cell in Cells) cell.ReleaseVisuals();
        }

        /// <summary>Drops the content once the row is painted, so a long table does not hold its cells twice.</summary>
        internal void ReleaseContent() {
            _packedContent = null;
            foreach (TableCellLayout cell in Cells) cell.ReleaseContent();
        }
    }

    /// <summary>The heights and line ends of packed cells, which most cells of a table have in common.</summary>
    private sealed class TableCellFlows {
        private const int MaximumCount = 4096;
        private readonly Dictionary<(double Height, double Extent, int Lines, double First, double Last), HtmlInlineLayout> _flows = new();

        internal static bool CanShare(HtmlInlineLayout inline) => !inline.VerticalContentWidth.HasValue
            && inline.RunningStringAssignments.Count == 0 && inline.LineBreakGroups.Count == 0 && inline.AvoidBreakRanges.Count == 0
            && ReferenceEquals(inline.LineBreakOffsets, inline.BreakOffsets);

        internal HtmlInlineLayout Get(HtmlInlineLayout inline) {
            IReadOnlyList<double> offsets = inline.BreakOffsets;
            var key = (inline.Height, inline.PagedPaintExtent, offsets.Count,
                offsets.Count > 0 ? offsets[0] : 0D, offsets.Count > 0 ? offsets[offsets.Count - 1] : 0D);
            bool known = _flows.TryGetValue(key, out HtmlInlineLayout? shared);
            if (known && shared!.BreakOffsets.SequenceEqual(offsets)) return shared;
            var flow = new HtmlInlineLayout(Array.Empty<HtmlRenderVisual>(), inline.Height, offsets,
                lineBreakOffsets: offsets, pagedPaintExtent: inline.PagedPaintExtent);
            if (!known && _flows.Count < MaximumCount) _flows.Add(key, flow);
            return flow;
        }
    }

    private sealed class TableCellLayout {
        internal TableCellLayout(IElement element, HtmlRenderBoxStyle style, HtmlInlineLayout inline, int column, int span, int rowSpan, double width, double minimumHeight, bool anonymous, string? structureKey, TableCellPercentageContent? percentageContent) {
            Element = element;
            Style = style;
            Inline = inline;
            Column = column;
            Span = span;
            RowSpan = rowSpan;
            Width = width;
            MinimumHeight = minimumHeight;
            Anonymous = anonymous;
            StructureKey = structureKey;
            PercentageContent = percentageContent;
        }

        internal IElement Element { get; }
        internal HtmlRenderBoxStyle Style { get; set; }
        internal HtmlInlineLayout Inline { get; set; }
        /// <summary>The visuals of the content. Those of a packed row are there only between its ReadyVisuals and ReleaseVisuals.</summary>
        internal IReadOnlyList<HtmlRenderVisual> Visuals => _visuals ?? Inline.Visuals;
        /// <summary>The first baseline of the content.</summary>
        internal double? ContentBaseline => _packedCount == 0 ? FindTableContentBaseline(Inline.Visuals)
            : double.IsNaN(_packedBaseline) ? null : _packedBaseline;
        internal TableCellPercentageContent? PercentageContent { get; }
        internal int Column { get; }
        internal int Span { get; }
        internal int RowSpan { get; }
        internal double Width { get; }
        internal double MinimumHeight { get; }
        internal bool Anonymous { get; }
        internal string? StructureKey { get; }
        internal double ContentOffsetY { get; set; }

        private IReadOnlyList<HtmlRenderVisual>? _visuals;
        private int _packedCount;
        private double _packedBaseline;

        internal void PackContent(TableCellFlows flows) {
            _packedBaseline = ContentBaseline ?? double.NaN;
            _packedCount = Inline.Visuals.Count;
            Inline = flows.Get(Inline);
        }

        internal int ReadyVisuals(HtmlRenderVisual[] row, int start) {
            if (_packedCount > 0) _visuals = new ArraySegment<HtmlRenderVisual>(row, start, _packedCount);
            return _packedCount;
        }

        internal void ReleaseVisuals() => _visuals = null;

        internal void ReleaseContent() {
            Inline = Released;
            _visuals = null;
            _packedCount = 0;
        }

        private static readonly HtmlInlineLayout Released = new(Array.Empty<HtmlRenderVisual>(), 0D);
    }
}
