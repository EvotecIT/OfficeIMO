namespace OfficeIMO.Pdf;

/// <summary>
/// Vertical metrics of a composite font: how far each glyph moves the text position down the column, and where its
/// vertical origin lies (ISO 32000-1, 9.7.4.3, the DW2 and W2 entries). Values are in thousandths of text space.
/// </summary>
internal sealed class PdfVerticalMetrics {
    private const int MaximumRanges = 4096;
    // Lists can be shared, so the entries read are counted rather than the glyphs kept.
    private const int MaximumListedGlyphs = 262_144;
    private readonly double _defaultOriginY;
    private readonly double _defaultAdvance;
    private readonly Dictionary<int, (double Advance, double OriginX, double OriginY)> _glyphs = new();
    private readonly List<(int First, int Last, double Advance, double OriginX, double OriginY)> _ranges = new();

    private int[] _starts = Array.Empty<int>();
    private int[] _owners = Array.Empty<int>();

    // Keep the first matching range at every boundary, including overlaps in damaged fonts.
    private void IndexRanges() {
        var events = new SortedDictionary<int, List<int>>();
        for (int i = 0; i < _ranges.Count; i++) {
            var range = _ranges[i];
            if (range.First > range.Last) continue;
            Add(range.First, i);
            Add(range.Last + 1, ~i);
        }
        var active = new SortedSet<int>();
        _starts = new int[events.Count];
        _owners = new int[events.Count];
        int boundary = 0;
        foreach (var entry in events) {
            foreach (int change in entry.Value) {
                if (change >= 0) active.Add(change);
                else active.Remove(~change);
            }
            _starts[boundary] = entry.Key;
            _owners[boundary++] = active.Count == 0 ? -1 : active.Min;
        }

        void Add(int position, int change) {
            if (!events.TryGetValue(position, out List<int>? list)) events.Add(position, list = new List<int>());
            list.Add(change);
        }
    }

    private PdfVerticalMetrics(double defaultOriginY, double defaultAdvance) {
        _defaultOriginY = defaultOriginY;
        _defaultAdvance = defaultAdvance;
    }

    internal static PdfVerticalMetrics Read(PdfDictionary type0Font, Dictionary<int, PdfIndirectObject> objects) {
        PdfDictionary? descendant = PdfObjectLookup.ResolveChain(objects, Entry(type0Font, "DescendantFonts")) is PdfArray { Items.Count: > 0 } fonts
            ? PdfObjectLookup.ResolveChain(objects, fonts.Items[0]) as PdfDictionary
            : null;
        double[] defaults = descendant == null ? Array.Empty<double>() : ReadNumbers(Entry(descendant, "DW2"));
        PdfVerticalMetrics metrics = defaults.Length == 2 ? new(defaults[0], defaults[1]) : new(880D, -1000D);
        if (descendant != null && PdfObjectLookup.ResolveChain(objects, Entry(descendant, "W2")) is PdfArray widths) metrics.ReadWidths(widths, objects);
        if (metrics._ranges.Count > 0) metrics.IndexRanges();
        return metrics;

        double[] ReadNumbers(PdfObject? value) => PdfObjectLookup.ResolveChain(objects, value) is PdfArray array
            ? array.Items.Select(item => PdfObjectLookup.ResolveChain(objects, item)).OfType<PdfNumber>().Select(static number => number.Value).ToArray()
            : Array.Empty<double>();
    }

    private static PdfObject? Entry(PdfDictionary dictionary, string key) => dictionary.Items.TryGetValue(key, out PdfObject? value) ? value : null;

    // "c [w1y vx vy ...]" lists consecutive glyphs, "first last w1y vx vy" gives a range one set of values.
    private void ReadWidths(PdfArray widths, Dictionary<int, PdfIndirectObject> objects) {
        PdfObject? At(PdfArray array, int index) => index < array.Items.Count ? PdfObjectLookup.ResolveChain(objects, array.Items[index]) : null;
        int listedGlyphs = 0;
        for (int index = 0; index + 1 < widths.Items.Count;) {
            if (At(widths, index) is not PdfNumber { Value: >= 0D and <= 65535D } first) return;
            if (At(widths, index + 1) is PdfArray listed) {
                listedGlyphs += 1 + listed.Items.Count / 3;
                if (listedGlyphs > MaximumListedGlyphs) return;
                for (int item = 0; item + 2 < listed.Items.Count; item += 3) {
                    if (At(listed, item) is PdfNumber advance && At(listed, item + 1) is PdfNumber x && At(listed, item + 2) is PdfNumber y) {
                        _glyphs[(int)first.Value + item / 3] = (advance.Value, x.Value, y.Value);
                    }
                }
                index += 2;
                continue;
            }
            if (_ranges.Count >= MaximumRanges || At(widths, index + 1) is not PdfNumber { Value: >= 0D and <= 65535D } last ||
                At(widths, index + 2) is not PdfNumber rangeAdvance || At(widths, index + 3) is not PdfNumber rangeX ||
                At(widths, index + 4) is not PdfNumber rangeY) return;
            _ranges.Add(((int)first.Value, (int)last.Value, rangeAdvance.Value, rangeX.Value, rangeY.Value));
            index += 5;
        }
    }

    /// <summary>Reads the metrics of a glyph; without its own origin a glyph is centered on the column.</summary>
    internal (double Advance, double OriginX, double OriginY) Get(int? cid, double horizontalWidth) {
        if (cid is int glyph) {
            if (_glyphs.TryGetValue(glyph, out (double Advance, double OriginX, double OriginY) own)) return own;
            int position = Array.BinarySearch(_starts, glyph);
            if (position < 0) position = ~position - 1;
            if (position >= 0 && _owners[position] >= 0) {
                var range = _ranges[_owners[position]];
                return (range.Advance, range.OriginX, range.OriginY);
            }
        }
        return (_defaultAdvance, horizontalWidth / 2D, _defaultOriginY);
    }
}
