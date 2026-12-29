namespace OfficeIMO.Pdf;

public sealed partial class PdfTableCell {
    /// <summary>Ordered captured cell content. Flat text remains the fast path when this list is empty.</summary>
    internal IReadOnlyList<IPdfBlock> Blocks => _rare?.Blocks ?? Array.Empty<IPdfBlock>();

    internal int BlockDepth => _rare?.BlockDepth ?? 0;

    private static int MeasureBlockDepth(IReadOnlyList<IPdfBlock> blocks) {
        int depth = 0;
        foreach (IPdfBlock block in blocks) {
            if (block is TableBlock table) depth = Math.Max(depth, table.CellBlockDepth + 1);
            else if (block is ContainerBlock container) depth = Math.Max(depth, MeasureBlockDepth(container.Blocks));
        }
        return depth;
    }

    private static IReadOnlyList<IPdfBlock> SnapshotBlocks(IEnumerable<IPdfBlock>? blocks) {
        if (blocks == null) return Array.Empty<IPdfBlock>();
        var snapshot = new List<IPdfBlock>();
        foreach (IPdfBlock block in blocks) {
            if (snapshot.Count >= 100_000) throw new ArgumentException("Cell content exceeded the 100,000-block limit.", nameof(blocks));
            switch (block) {
                case RichParagraphBlock paragraph:
                    snapshot.Add(new RichParagraphBlock(paragraph.Runs, paragraph, paragraph.Style));
                    break;
                case TableBlock table:
                    if (table.CellBlockDepth >= 128) throw new ArgumentException("Nested table content exceeded the 128-level limit.", nameof(blocks));
                    snapshot.Add(table.Clone());
                    break;
                case ContainerBlock container when container.FrameTable == null:
                    snapshot.Add(new ContainerBlock(SnapshotBlocks(container.Blocks), container.Style));
                    break;
                case ImageBlock image:
                    snapshot.Add(image);
                    break;
                default:
                    throw new ArgumentException("Ordered table cell content supports captured paragraphs, panels, images and inline tables.", nameof(blocks));
            }
        }
        return snapshot.AsReadOnly();
    }
}
