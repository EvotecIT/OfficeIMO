namespace OfficeIMO.Pdf.Ocr;

/// <summary>Finds the native text near a recognized word, so a dense page does not compare every word with every other.</summary>
internal sealed class PdfOcrNativeTextIndex {
    private const int MaximumRows = 1024;
    // Turned text can cross many rows. It is compared with every word instead of being listed in each row.
    private const int MaximumRowsPerRegion = 32;
    private readonly List<PdfSelectionQuad>[] _rows;
    private readonly List<PdfSelectionQuad> _tall = new List<PdfSelectionQuad>();
    private readonly double _top;
    private readonly double _rowHeight;

    internal PdfOcrNativeTextIndex(IReadOnlyList<PdfSelectionQuad> regions) {
        double bottom = 0D, heights = 0D;
        _top = double.MaxValue;
        foreach (PdfSelectionQuad region in regions) {
            _top = Math.Min(_top, region.Top);
            bottom = Math.Max(bottom, region.Bottom);
            heights += region.Height;
        }
        _rowHeight = regions.Count == 0 ? 1D : Math.Max(Math.Max(1D, heights / regions.Count), (bottom - _top) / MaximumRows);
        _rows = new List<PdfSelectionQuad>[regions.Count == 0 ? 0 : Math.Min(MaximumRows, (int)((bottom - _top) / _rowHeight) + 1)];
        foreach (PdfSelectionQuad region in regions) {
            (int first, int last) = GetRows(region);
            if (last - first >= MaximumRowsPerRegion) {
                _tall.Add(region);
                continue;
            }
            for (int row = first; row <= last; row++) (_rows[row] ??= new List<PdfSelectionQuad>()).Add(region);
        }
    }

    /// <summary>Returns the native text whose bounds meet the word, and counts every region that it looks at.</summary>
    internal List<PdfSelectionQuad> FindNear(PdfSelectionQuad word, Action<long> consumeWork) {
        var near = new List<PdfSelectionQuad>();
        if (_rows.Length == 0) return near;
        Collect(_tall, -1, -1);
        (int first, int last) = GetRows(word);
        for (int row = first; row <= last; row++) {
            if (_rows[row] is List<PdfSelectionQuad> members) Collect(members, row, first);
        }
        return near;

        void Collect(List<PdfSelectionQuad> members, int row, int firstRow) {
            consumeWork(members.Count);
            foreach (PdfSelectionQuad region in members) {
                if (region.Right <= word.Left || region.Left >= word.Right || region.Bottom <= word.Top || region.Top >= word.Bottom) continue;
                // A region in several rows is taken in the first one that the word shares with it.
                if (row < 0 || row == Math.Max(firstRow, GetRows(region).First)) near.Add(region);
            }
        }
    }

    private (int First, int Last) GetRows(PdfSelectionQuad region) => (GetRow(region.Top), GetRow(region.Bottom));

    private int GetRow(double y) => (int)Math.Max(0D, Math.Min(_rows.Length - 1, Math.Floor((y - _top) / _rowHeight)));
}
