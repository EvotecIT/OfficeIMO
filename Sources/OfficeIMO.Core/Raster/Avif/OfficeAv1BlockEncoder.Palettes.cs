namespace OfficeIMO.Drawing;

/// <summary>Colors of the palette that a 4x4 luma cell was coded with, eight bits each from the lowest.</summary>
internal struct OfficeAv1PaletteCell {
    internal ulong Luma, Chroma;
    internal byte LumaSize, ChromaSize;
}

internal sealed partial class OfficeAv1BlockEncoder {
    // Blocks with more colors than this are left to the other predictions.
    private const int MaximumBlockColors = 48;
    private int MostColors => _lossless ? 8 : MaximumBlockColors;
    private readonly int[] _colorCounts = new int[256];
    private readonly int[] _colors = new int[MaximumBlockColors], _weights = new int[MaximumBlockColors];
    private readonly byte[] _assignment = new byte[MaximumBlockColors];
    private readonly byte[] _cache = new byte[16];

    /// <summary>Up to eight colors and the index of each sample. Chroma has two values per color.</summary>
    private sealed class Palette {
        internal int Size, Width;
        internal byte[] First = Array.Empty<byte>(), Second = Array.Empty<byte>(), Map = Array.Empty<byte>();
        /// <summary>Size of everything the palette adds, from its presence flag to its last index.</summary>
        internal float Bits;
        internal byte[] Colors(int plane) => plane == 2 ? Second : First;
    }

    private bool AllowsPalette(OfficeAv1BlockRegion region) => _header.AllowScreenContentTools && region.Width * region.Height >= 64;

    private static int PaletteSizeContext(OfficeAv1BlockRegion region) =>
        OfficeAv1CoefficientReader.Log2(region.Width / 4) + OfficeAv1CoefficientReader.Log2(region.Height / 4) - 2;

    private int[] LumaPaletteCdf(OfficeAv1BlockRegion region) {
        int above = region.MiRow > _tile.MiRowStart && _context.PaletteCell(region.MiRow - 1, region.MiCol).LumaSize > 0 ? 1 : 0;
        int left = region.MiCol > _tile.MiColStart && _context.PaletteCell(region.MiRow, region.MiCol - 1).LumaSize > 0 ? 1 : 0;
        return _reader.Palettes.HasLumaCdfs[PaletteSizeContext(region) * 3 + above + left];
    }

    private float LumaPaletteBits(OfficeAv1BlockRegion region, int mode, Palette? palette) =>
        mode != 0 || !AllowsPalette(region) ? 0F : palette?.Bits ?? OfficeAv1SymbolCost.Of(LumaPaletteCdf(region), 0);

    private float ChromaPaletteBits(Leaf leaf, int mode, Palette? palette) =>
        mode != 0 || !AllowsPalette(leaf.Region) ? 0F : palette?.Bits ?? OfficeAv1SymbolCost.Of(_reader.Palettes.HasChromaCdfs[leaf.LumaPalette == null ? 0 : 1], 0);

    /// <summary>The colors of a block as a palette, or null when it has one color or too many.</summary>
    private Palette? FindLumaPalette(OfficeAv1BlockRegion region) {
        int left = region.MiCol * 4, top = region.MiRow * 4, width = Math.Min(region.Width, _miCols * 4 - left), height = Math.Min(region.Height, _miRows * 4 - top);
        byte[] source = _source[0];
        int stride = _frame.Stride, count = 0;
        int[] counts = _colorCounts;
        Array.Clear(counts, 0, 256);
        for (int y = 0; y < height; y++) {
            int row = (top + y) * stride + left;
            for (int x = 0; x < width; x++) if (counts[source[row + x]]++ == 0 && ++count > MostColors) return null;
        }
        if (count < 2) return null;
        for (int value = 0, at = 0; value < 256; value++) {
            if (counts[value] == 0) continue;
            _colors[at] = value;
            _weights[at++] = counts[value];
        }
        Palette? best = null;
        float bestScore = float.PositiveInfinity;
        foreach (int wanted in _lossless ? ExactSizes : Sizes) {
            Palette? palette = CreateLumaPalette(region, width, height, count, wanted, out float score);
            if (palette != null && score < bestScore) {
                best = palette;
                bestScore = score;
            }
            else if (best != null) break; // more colors only cost more from here
            if (wanted >= count) break;
        }
        return best;
    }

    private Palette? CreateLumaPalette(OfficeAv1BlockRegion region, int width, int height, int count, int wanted, out float score) {
        score = 0F;
        int size = Reduce(count, wanted, pairs: false, out long error);
        if (size < 2) return null;
        byte[] source = _source[0];
        int stride = _frame.Stride, left = region.MiCol * 4, top = region.MiRow * 4;
        int[] counts = _colorCounts;
        var palette = new Palette { Size = size, Width = region.Width, First = new byte[size], Map = new byte[region.Width * region.Height] };
        for (int i = 0; i < size; i++) palette.First[i] = (byte)_centers[i];
        for (int i = 0; i < count; i++) counts[_colors[i]] = _assignment[i];
        for (int y = 0; y < height; y++) {
            int row = (top + y) * stride + left;
            for (int x = 0; x < width; x++) palette.Map[y * region.Width + x] = (byte)counts[source[row + x]];
        }
        Extend(palette.Map, region.Width, region.Height, width, height);
        palette.Bits = OfficeAv1SymbolCost.Of(LumaPaletteCdf(region), 1) + OfficeAv1SymbolCost.Of(_reader.Palettes.LumaSizeCdfs[PaletteSizeContext(region)], size - 2) +
            CodeColors(region, 0, palette.First, null) + MapBits(palette, width, height, _reader.Palettes.LumaIndexCdfs);
        score = error + _lambda * palette.Bits;
        return palette;
    }

    private Palette? FindChromaPalette(Leaf leaf) {
        OfficeAv1BlockRegion region = leaf.Region;
        int left = region.MiCol * 4 >> _subsampling, top = region.MiRow * 4 >> _subsampling;
        int blockWidth = region.Width >> _subsampling, blockHeight = region.Height >> _subsampling;
        int width = Math.Min(blockWidth, (_miCols * 4 >> _subsampling) - left), height = Math.Min(blockHeight, (_miRows * 4 >> _subsampling) - top);
        byte[] blue = _source[1], red = _source[2];
        int stride = _frame.Stride >> _subsampling, count = 0, last = 0;
        for (int y = 0; y < height; y++) {
            int row = (top + y) * stride + left;
            for (int x = 0; x < width; x++) {
                int color = blue[row + x] << 8 | red[row + x];
                if (count == 0 || _colors[last] != color) {
                    for (last = 0; last < count && _colors[last] != color; last++) { }
                    if (last == count) {
                        if (count == MostColors) return null;
                        _colors[count] = color;
                        _weights[count++] = 0;
                    }
                }
                _weights[last]++;
            }
        }
        if (count < 2) return null;
        Array.Sort(_colors, _weights, 0, count);
        Palette? best = null;
        float bestScore = float.PositiveInfinity;
        foreach (int wanted in _lossless ? ExactSizes : Sizes) {
            Palette? palette = CreateChromaPalette(leaf, blockWidth, blockHeight, width, height, count, wanted, out float score);
            if (palette != null && score < bestScore) {
                best = palette;
                bestScore = score;
            }
            else if (best != null) break; // more colors only cost more from here
            if (wanted >= count) break;
        }
        return best;
    }

    private Palette? CreateChromaPalette(Leaf leaf, int blockWidth, int blockHeight, int width, int height, int count, int wanted, out float score) {
        score = 0F;
        int size = Reduce(count, wanted, pairs: true, out long error);
        if (size < 2) return null;
        OfficeAv1BlockRegion region = leaf.Region;
        byte[] blue = _source[1], red = _source[2];
        int stride = _frame.Stride >> _subsampling, left = region.MiCol * 4 >> _subsampling, top = region.MiRow * 4 >> _subsampling, last = 0;
        var palette = new Palette { Size = size, Width = blockWidth, First = new byte[size], Second = new byte[size], Map = new byte[blockWidth * blockHeight] };
        for (int i = 0; i < size; i++) {
            palette.First[i] = (byte)(_centers[i] >> 8);
            palette.Second[i] = (byte)_centers[i];
        }
        for (int y = 0; y < height; y++) {
            int row = (top + y) * stride + left;
            for (int x = 0; x < width; x++) {
                int color = blue[row + x] << 8 | red[row + x];
                if (_colors[last] != color) last = Array.BinarySearch(_colors, 0, count, color);
                palette.Map[y * blockWidth + x] = _assignment[last];
            }
        }
        Extend(palette.Map, blockWidth, blockHeight, width, height);
        palette.Bits = OfficeAv1SymbolCost.Of(_reader.Palettes.HasChromaCdfs[leaf.LumaPalette == null ? 0 : 1], 1) +
            OfficeAv1SymbolCost.Of(_reader.Palettes.ChromaSizeCdfs[PaletteSizeContext(region)], size - 2) +
            CodeColors(region, 1, palette.First, null) + CodeRed(palette.Second, null) + MapBits(palette, width, height, _reader.Palettes.ChromaIndexCdfs);
        score = error + _lambda * palette.Bits;
        return palette;
    }

    // Fewer colors cost less, so a few sizes compete by their error and size without a residual.
    private static readonly int[] Sizes = { 2, 3, 4, 6, 8 }, ExactSizes = { 8 };
    private readonly int[] _centers = new int[8];

    /// <summary>
    /// Brings the sorted colors down to the wanted number of centers and assigns each color to one. Without a
    /// surplus every color stays exact. Returns the number of centers, which are in ascending order.
    /// </summary>
    private int Reduce(int count, int wanted, bool pairs, out long error) {
        int[] centers = _centers;
        error = 0;
        if (count <= wanted) {
            for (int i = 0; i < count; i++) {
                centers[i] = _colors[i];
                _assignment[i] = (byte)i;
            }
            return count;
        }
        if (_lossless) return 0;
        // The most frequent color first, then always the color with the largest weighted distance to the chosen ones.
        int size = 0;
        while (size < wanted) {
            int best = -1;
            long bestScore = 0;
            for (int i = 0; i < count; i++) {
                long distance = 1;
                if (size > 0) {
                    distance = long.MaxValue;
                    for (int c = 0; c < size; c++) distance = Math.Min(distance, Distance(_colors[i], centers[c], pairs));
                }
                long score = distance * _weights[i];
                if (score > bestScore) { bestScore = score; best = i; }
            }
            if (best < 0) break;
            centers[size++] = _colors[best];
        }
        for (int pass = 0; pass < 4; pass++) {
            Assign(count, size, pairs);
            for (int c = 0; c < size; c++) {
                long first = 0, second = 0, weight = 0;
                for (int i = 0; i < count; i++) {
                    if (_assignment[i] != c) continue;
                    weight += _weights[i];
                    first += (long)_weights[i] * (_colors[i] >> 8);
                    second += (long)_weights[i] * (_colors[i] & 255);
                }
                if (weight > 0) centers[c] = (int)((first + weight / 2) / weight) << 8 | (int)((second + weight / 2) / weight);
            }
        }
        Array.Sort(centers, 0, size);
        int unique = 1;
        for (int c = 1; c < size; c++) if (centers[c] != centers[unique - 1]) centers[unique++] = centers[c];
        Assign(count, unique, pairs);
        for (int i = 0; i < count; i++) error += (long)_weights[i] * Distance(_colors[i], centers[_assignment[i]], pairs);
        return unique;
    }

    private void Assign(int count, int size, bool pairs) {
        for (int i = 0; i < count; i++) {
            int best = 0;
            for (int c = 1; c < size; c++) if (Distance(_colors[i], _centers[c], pairs) < Distance(_colors[i], _centers[best], pairs)) best = c;
            _assignment[i] = (byte)best;
        }
    }

    private static int Distance(int a, int b, bool pairs) {
        int second = (a & 255) - (b & 255);
        if (!pairs) return second * second;
        int first = (a >> 8) - (b >> 8);
        return first * first + second * second;
    }

    /// <summary>Repeats the last column and row over the part of a block that lies outside the picture.</summary>
    private static void Extend(byte[] map, int width, int height, int visibleWidth, int visibleHeight) {
        for (int y = 0; y < visibleHeight; y++)
            for (int x = visibleWidth; x < width; x++) map[y * width + x] = map[y * width + visibleWidth - 1];
        for (int y = visibleHeight; y < height; y++) Array.Copy(map, (visibleHeight - 1) * width, map, y * width, width);
    }

    /// <summary>
    /// Codes the ascending colors of luma or blue chroma (AV1 5.11.46): a flag for each color of the neighbors, then the others
    /// by their distance. Without symbols it only returns the size.
    /// </summary>
    private float CodeColors(OfficeAv1BlockRegion region, int plane, byte[] colors, OfficeAv1SymbolWriter? symbols) {
        int cached = 0;
        void Cache(OfficeAv1PaletteCell cell) {
            ulong values = plane == 0 ? cell.Luma : cell.Chroma;
            for (int i = 0; i < (plane == 0 ? cell.LumaSize : cell.ChromaSize); i++, values >>= 8) _cache[cached++] = (byte)values;
        }
        if ((region.MiRow & 15) != 0) Cache(_context.PaletteCell(region.MiRow - 1, region.MiCol));
        if (region.MiCol > _tile.MiColStart) Cache(_context.PaletteCell(region.MiRow, region.MiCol - 1));
        Array.Sort(_cache, 0, cached);
        int unique = 0;
        for (int i = 0; i < cached; i++) if (unique == 0 || _cache[i] != _cache[unique - 1]) _cache[unique++] = _cache[i];

        float bits = 0F;
        int found = 0, rest = 0, next = 0;
        Span<byte> others = stackalloc byte[8];
        int step = plane == 0 ? 1 : 0;
        for (int i = 0; i < unique && found + rest <= colors.Length && found < colors.Length; i++) {
            while (next < colors.Length && colors[next] < _cache[i]) others[rest++] = colors[next++];
            bool used = next < colors.Length && colors[next] == _cache[i];
            if (used) { next++; found++; }
            symbols?.Bool(used);
            bits++;
        }
        while (next < colors.Length) others[rest++] = colors[next++];
        if (rest == 0) return bits;
        symbols?.Literal(others[0], 8);
        bits += 8;
        if (rest == 1) return bits;
        int width = 5;
        for (int i = 1; i < rest; i++) while (others[i] - others[i - 1] - step >= 1 << width) width++;
        symbols?.Literal(width - 5, 2);
        bits += 2;
        for (int i = 1; i < rest; i++) {
            symbols?.Literal(others[i] - others[i - 1] - step, width);
            bits += width;
            int range = 256 - others[i] - step;
            width = Math.Min(width, range <= 1 ? 0 : OfficeAv1CoefficientReader.Log2(range - 1) + 1);
        }
        return bits;
    }

    /// <summary>Codes the red values in palette order, as they are or as differences, whichever is shorter.</summary>
    private static float CodeRed(byte[] colors, OfficeAv1SymbolWriter? symbols) {
        int width = 4, changes = 0;
        for (int i = 1; i < colors.Length; i++) {
            int difference = Math.Abs((int)(sbyte)(colors[i] - colors[i - 1]));
            while (difference >= 1 << width) width++;
            if (difference != 0) changes++;
        }
        int direct = 1 + 8 * colors.Length, relative = 1 + 2 + 8 + (colors.Length - 1) * width + changes;
        if (width > 7 || direct <= relative) {
            symbols?.Bool(false);
            if (symbols != null) foreach (byte color in colors) symbols.Literal(color, 8);
            return direct;
        }
        if (symbols == null) return relative;
        symbols.Bool(true);
        symbols.Literal(width - 4, 2);
        symbols.Literal(colors[0], 8);
        for (int i = 1; i < colors.Length; i++) {
            int difference = (sbyte)(colors[i] - colors[i - 1]);
            symbols.Literal(Math.Abs(difference), width);
            if (difference != 0) symbols.Bool(difference < 0);
        }
        return relative;
    }

    private static float MapBits(Palette palette, int width, int height, int[][] cdfs) {
        int size = palette.Size, stride = palette.Width, offset = (size - 2) * 5;
        byte[] map = palette.Map;
        float bits = OfficeAv1CoefficientReader.Log2(size) + 1;
        for (int y = 0; y < height; y++) {
            int row = y * stride;
            for (int x = y == 0 ? 1 : 0; x < width; x++) {
                int symbol = IndexSymbol(map, row + x, stride, x > 0, y > 0, out int context);
                bits += OfficeAv1SymbolCost.Of(cdfs[offset + context], symbol);
            }
        }
        return bits;
    }

    /// <summary>Queues the indexes diagonal by diagonal, which is the order of the tile reader.</summary>
    private static void WriteMap(Palette palette, int width, int height, OfficeAv1SymbolWriter symbols) {
        symbols.NonSymmetric(palette.Map[0], palette.Size);
        for (int diagonal = 1; diagonal < width + height - 1; diagonal++)
            for (int x = Math.Min(diagonal, width - 1); x >= Math.Max(0, diagonal - height + 1); x--) {
                int y = diagonal - x;
                symbols.Symbol(IndexSymbol(palette.Map, y * palette.Width + x, palette.Width, x > 0, y > 0, out _), palette.Size);
            }
    }

    /// <summary>
    /// The rank of an index among those of its neighbors (AV1 5.11.50). Left and above count twice as much as above left, equal
    /// ranks go by index, and all others follow in ascending order.
    /// </summary>
    private static int IndexSymbol(byte[] map, int at, int stride, bool hasLeft, bool hasAbove, out int context) {
        int color = map[at];
        if (!hasLeft || !hasAbove) {
            context = 0;
            return Rank(color, map[hasLeft ? at - 1 : at - stride]);
        }
        int left = map[at - 1], above = map[at - stride], corner = map[at - stride - 1];
        if (left == above) {
            context = left == corner ? 4 : 3;
            return left == corner ? Rank(color, left) : Rank(color, left, corner);
        }
        if (left == corner || above == corner) {
            context = 2;
            return left == corner ? Rank(color, left, above) : Rank(color, above, left);
        }
        context = 1;
        int first = Math.Min(left, above), second = Math.Max(left, above);
        if (color == first) return 0;
        if (color == second) return 1;
        return color == corner ? 2 : color + (first > color ? 1 : 0) + (second > color ? 1 : 0) + (corner > color ? 1 : 0);
    }

    private static int Rank(int color, int first) => color == first ? 0 : color + (first > color ? 1 : 0);

    private static int Rank(int color, int first, int second) =>
        color == first ? 0 : color == second ? 1 : color + (first > color ? 1 : 0) + (second > color ? 1 : 0);

    /// <summary>Writes the palette's own samples for one transform block as its prediction.</summary>
    private void PredictPalette(Palette palette, OfficeAv1BlockRegion region, OfficeAv1TransformBlock block) {
        int sub = block.Plane == 0 ? 0 : _subsampling;
        int left = block.X - (region.MiCol * 4 >> sub), top = block.Y - (region.MiRow * 4 >> sub);
        byte[] colors = palette.Colors(block.Plane);
        for (int y = 0; y < block.Height; y++) {
            int from = (top + y) * palette.Width + left, to = y * block.Width;
            for (int x = 0; x < block.Width; x++) _prediction[to + x] = colors[palette.Map[from + x]];
        }
    }

    private void StorePalettes(Leaf leaf) {
        if (!_header.AllowScreenContentTools) return;
        var cell = new OfficeAv1PaletteCell { Luma = Pack(leaf.LumaPalette), LumaSize = (byte)(leaf.LumaPalette?.Size ?? 0),
            Chroma = Pack(leaf.ChromaPalette), ChromaSize = (byte)(leaf.ChromaPalette?.Size ?? 0) };
        _context.SetPalettes(leaf.Region, cell);
    }

    private static ulong Pack(Palette? palette) {
        ulong result = 0;
        if (palette != null) for (int i = palette.Size - 1; i >= 0; i--) result = result << 8 | palette.First[i];
        return result;
    }

    /// <summary>Palette flags, sizes and colors, which stand between the modes and the index maps.</summary>
    private void WritePalettes(Leaf leaf, OfficeAv1SymbolWriter symbols) {
        OfficeAv1BlockRegion region = leaf.Region;
        if (!AllowsPalette(region)) return;
        if (leaf.LumaMode == 0) {
            symbols.Bool(leaf.LumaPalette != null);
            if (leaf.LumaPalette is { } luma) {
                symbols.Symbol(luma.Size - 2, 7);
                CodeColors(region, 0, luma.First, symbols);
            }
        }
        if (leaf.HasChroma && leaf.ChromaMode == 0) {
            symbols.Bool(leaf.ChromaPalette != null);
            if (leaf.ChromaPalette is { } chroma) {
                symbols.Symbol(chroma.Size - 2, 7);
                CodeColors(region, 1, chroma.First, symbols);
                CodeRed(chroma.Second, symbols);
            }
        }
        int width = Math.Min(region.Width, (_miCols - region.MiCol) * 4), height = Math.Min(region.Height, (_miRows - region.MiRow) * 4);
        if (leaf.LumaPalette != null) WriteMap(leaf.LumaPalette, width, height, symbols);
        if (leaf.ChromaPalette != null) WriteMap(leaf.ChromaPalette, width >> _subsampling, height >> _subsampling, symbols);
    }

    /// <summary>
    /// Whether enough of the picture is drawn rather than photographed: blocks with strong contrast but few brightness values.
    /// </summary>
    internal static bool IsScreenContent(byte[] luma, int width, int height, int stride, CancellationToken cancellation) {
        const int size = 16;
        var seen = new bool[256];
        int drawn = 0, blocks = 0;
        for (int top = 0; top + size <= height; top += size) {
            cancellation.ThrowIfCancellationRequested();
            for (int left = 0; left + size <= width; left += size) {
                blocks++;
                int values = 0, lowest = 255, highest = 0;
                Array.Clear(seen, 0, 256);
                for (int y = 0; y < size && values <= 12; y++)
                    for (int x = 0; x < size; x++) {
                        int value = luma[(top + y) * stride + left + x];
                        if (seen[value]) continue;
                        seen[value] = true;
                        values++;
                        lowest = Math.Min(lowest, value);
                        highest = Math.Max(highest, value);
                    }
                if (values <= 12 && highest - lowest >= 48) drawn++;
            }
        }
        return drawn > 0 && drawn * 200L >= blocks;
    }
}
