namespace OfficeIMO.Drawing;

/// <summary>Chooses partitions, prediction modes and transforms for the superblocks of one tile.</summary>
/// <remarks>
/// Every choice is made by reconstructing it and comparing squared error plus size. Size estimates use the
/// probabilities the tile reader holds at the start of the superblock.
/// </remarks>
internal sealed partial class OfficeAv1BlockEncoder {
    private readonly OfficeAv1FrameReconstructor _frame;
    private readonly OfficeAv1StillFrame _header;
    private readonly OfficeAv1TileReader _reader;
    private readonly OfficeAv1Tile _tile;
    private readonly byte[][] _source;
    private readonly OfficeAv1CoefficientEncoder _coefficientEncoder;
    private readonly OfficeAv1EncoderSettings _settings;
    private readonly CancellationToken _cancellation;
    private readonly bool _monochrome;
    // Chroma halvings per axis: one for 4:2:0, none for 4:4:4.
    private readonly int _subsampling;
    private readonly bool _lossless;
    private readonly int _miRows, _miCols, _dc, _ac;
    private readonly float _lambda, _modeLambda;
    private readonly OfficeAv1EncoderContext _context;
    private readonly Snapshot?[] _snapshots = new Snapshot?[8];

    internal OfficeAv1BlockEncoder(OfficeAv1FrameReconstructor frame, OfficeAv1StillFrame header, OfficeAv1Tile tile, OfficeAv1TileReader reader,
        byte[][] source, OfficeAv1EncoderContext context, OfficeAv1EncoderSettings settings, CancellationToken cancellation) {
        _frame = frame;
        _header = header;
        _tile = tile;
        _reader = reader;
        _source = source;
        _settings = settings;
        _cancellation = cancellation;
        _monochrome = source.Length == 1;
        _subsampling = header.SubsamplingX;
        _lossless = header.CodedLossless;
        _miRows = header.MiRows;
        _miCols = header.MiCols;
        _context = context;
        _coefficientEncoder = new OfficeAv1CoefficientEncoder(reader.Coefficients);
        _dc = OfficeAv1QuantizationTables.Dc[header.BaseQIndex];
        _ac = OfficeAv1QuantizationTables.Ac[header.BaseQIndex];
        // Exact blocks have no error, so their cost is their size in bits.
        _lambda = _lossless ? 1F : settings.LambdaScale * _ac * _ac / 64F;
        _modeLambda = (float)Math.Sqrt(_lambda) * settings.ModeLambdaScale;
    }

    internal void EncodeSuperblock(int miRow, int miCol, OfficeAv1SymbolWriter symbols) {
        _frame.BeginTrials(miRow, miCol);
        if (_lossless) ScoreModes(miRow, miCol);
        Node node = Search(miRow, miCol, 64, float.PositiveInfinity)!;
        if (_lossless) _frame.BeginTrials(miRow, miCol);
        Write(node, symbols);
        _frame.EndTrials();
    }

    /// <summary>Returns the cheapest coding of a square, or null when nothing is cheaper than the limit.</summary>
    private Node? Search(int row, int col, int pixels, float limit) {
        _cancellation.ThrowIfCancellationRequested();
        var region = new OfficeAv1BlockRegion(row, col, pixels, pixels);
        if (pixels == 4) {
            Leaf leaf = EncodeLeaf(region);
            return leaf.Cost < limit ? new Node(region, OfficeAv1Partition.None, leaf.Cost) { Leaves = { leaf } } : null;
        }
        int half = pixels / 8;
        bool hasRows = row + half < _miRows, hasCols = col + half < _miCols;
        Node? best = null;
        Snapshot snapshot = _snapshots[OfficeAv1CoefficientReader.Log2(pixels)] ??= new Snapshot(_lossless ? 0 : pixels, pixels, _subsampling, _context.HasPalettes);
        bool stored = false;
        void Keep(Node node) {
            best = node;
            stored = false;
            if (node.Cost < limit) limit = node.Cost;
        }
        void Store() {
            if (best == null || stored) return;
            Copy(snapshot, region, save: true);
            stored = true;
        }

        if (hasRows && hasCols) {
            float bits = PartitionBits(row, col, pixels, OfficeAv1Partition.None);
            Leaf leaf = EncodeLeaf(region);
            float cost = leaf.Cost + _lambda * bits;
            if (cost < limit) Keep(new Node(region, OfficeAv1Partition.None, cost) { Leaves = { leaf } });
            // A split writes at least a mode and a skip flag for each quarter.
            if (cost < _lambda * _settings.SplitFloorBits) return best;
        }

        Store();
        Forget(region);
        float partial = _lambda * PartitionBits(row, col, pixels, OfficeAv1Partition.Split);
        var split = new Node(region, OfficeAv1Partition.Split, 0F);
        bool complete = true;
        for (int i = 0; i < 4 && complete; i++) {
            int childRow = row + (i >> 1) * half, childCol = col + (i & 1) * half;
            if (childRow >= _miRows || childCol >= _miCols) continue;
            Node? child = Search(childRow, childCol, pixels / 2, limit - partial);
            if (child == null) { complete = false; break; }
            split.Children.Add(child);
            partial += child.Cost;
        }
        bool splitWins = false;
        if (complete && partial < limit) {
            split.Cost = partial;
            Keep(split);
            splitWins = true;
        }

        if (hasCols && pixels <= _settings.MaximumRectangle) splitWins |= TryHalves(region, OfficeAv1Partition.Horizontal, hasRows, ref best, Keep, Store, () => limit);
        if (hasRows && pixels <= _settings.MaximumRectangle) splitWins |= TryHalves(region, OfficeAv1Partition.Vertical, hasCols, ref best, Keep, Store, () => limit);
        if (stored) Copy(snapshot, region, save: false);
        return best;
    }

    private bool TryHalves(OfficeAv1BlockRegion region, OfficeAv1Partition kind, bool both, ref Node? best, Action<Node> keep, Action store, Func<float> limit) {
        store();
        Forget(region);
        bool horizontal = kind == OfficeAv1Partition.Horizontal;
        int width = horizontal ? region.Width : region.Width / 2, height = horizontal ? region.Height / 2 : region.Height;
        var node = new Node(region, kind, _lambda * PartitionBits(region.MiRow, region.MiCol, region.Width, kind));
        for (int i = 0; i < (both ? 2 : 1); i++) {
            var part = new OfficeAv1BlockRegion(region.MiRow + (horizontal ? i * height / 4 : 0), region.MiCol + (horizontal ? 0 : i * width / 4), width, height);
            Leaf leaf = EncodeLeaf(part);
            node.Leaves.Add(leaf);
            node.Cost += leaf.Cost;
            if (node.Cost >= limit()) return false;
        }
        keep(node);
        return true;
    }

    private float PartitionBits(int row, int col, int pixels, OfficeAv1Partition kind) {
        int half = pixels / 8;
        bool hasRows = row + half < _miRows, hasCols = col + half < _miCols;
        if (!hasRows && !hasCols) return 0F;
        int[] cdf = _reader.Partitions.Cdf(pixels, _context.PartitionContext(_tile, row, col, pixels / 4));
        if (hasRows && hasCols) return OfficeAv1SymbolCost.Of(cdf, (int)kind);
        return OfficeAv1SymbolCost.Of(new[] { OfficeAv1PartitionContext.EdgeProbability(cdf, pixels, hasCols), 32768 }, kind == OfficeAv1Partition.Split ? 1 : 0);
    }

    private void Forget(OfficeAv1BlockRegion region) {
        for (int plane = 0; plane < _source.Length; plane++) {
            int sub = plane == 0 ? 0 : _subsampling;
            _frame.ForgetTrials(plane, region.MiCol * 4 >> sub, region.MiRow * 4 >> sub, region.Width >> sub, region.Height >> sub);
        }
    }

    private void Copy(Snapshot snapshot, OfficeAv1BlockRegion region, bool save) {
        _context.Copy(snapshot.Cells, snapshot.Palettes, region, save);
        int stride = _frame.Stride;
        for (int plane = 0, offset = 0; plane < _source.Length && !_lossless; plane++) {
            int sub = plane == 0 ? 0 : _subsampling, x = region.MiCol * 4 >> sub, y = region.MiRow * 4 >> sub, size = region.Width >> sub;
            ushort[] pixels = _frame.Planes[plane];
            for (int row = 0; row < size; row++, offset += size) {
                int at = (y + row) * (stride >> sub) + x;
                if (save) Array.Copy(pixels, at, snapshot.Pixels, offset, size);
                else Array.Copy(snapshot.Pixels, offset, pixels, at, size);
            }
        }
        if (!save) {
            for (int r = region.MiRow; r < Math.Min(_miRows, region.MiRow + region.Height / 4); r++)
                for (int c = region.MiCol; c < Math.Min(_miCols, region.MiCol + region.Width / 4); c++) {
                    OfficeAv1EncoderCell cell = _context.Cell(r, c);
                    _frame.SetTrialModes(new OfficeAv1BlockRegion(r, c, 4, 4), cell.LumaMode, cell.ChromaMode);
                }
            // Following blocks look at availability, which only depends on the coding order.
            for (int plane = 0; plane < _source.Length; plane++) {
                int sub = plane == 0 ? 0 : _subsampling, size = region.Width >> sub;
                for (int yy = 0; yy < size; yy += 4)
                    for (int xx = 0; xx < size; xx += 4) _frame.MarkTrial(new OfficeAv1TransformBlock(plane, (region.MiCol * 4 >> sub) + xx, (region.MiRow * 4 >> sub) + yy, 0));
            }
        }
    }

    private sealed class Snapshot {
        internal Snapshot(int samples, int pixels, int subsampling, bool palettes) {
            Pixels = new ushort[samples * samples + 2 * (samples * samples >> (2 * subsampling))];
            Palettes = palettes ? new OfficeAv1PaletteCell[pixels * pixels / 16] : Array.Empty<OfficeAv1PaletteCell>();
            Cells = new OfficeAv1EncoderCell[pixels * pixels / 16];
        }
        internal ushort[] Pixels { get; }
        internal OfficeAv1EncoderCell[] Cells { get; }
        internal OfficeAv1PaletteCell[] Palettes { get; }
    }

    private sealed class Node {
        internal Node(OfficeAv1BlockRegion region, OfficeAv1Partition kind, float cost) { Region = region; Kind = kind; Cost = cost; }
        internal OfficeAv1BlockRegion Region { get; }
        internal OfficeAv1Partition Kind { get; }
        internal float Cost { get; set; }
        internal List<Node> Children { get; } = new();
        internal List<Leaf> Leaves { get; } = new();
    }
}

/// <summary>Search limits and trade-offs of one encoding run.</summary>
internal sealed class OfficeAv1EncoderSettings {
    internal static OfficeAv1EncoderSettings For(OfficeImageEncodingEffort effort) => effort switch {
        OfficeImageEncodingEffort.Fast => new OfficeAv1EncoderSettings { MaximumRectangle = 0, LumaCandidates = 1, TypeCandidates = 1, MaximumTransformDepth = 0, RefineAngles = false },
        OfficeImageEncodingEffort.Balanced => new OfficeAv1EncoderSettings { MaximumRectangle = 0, LumaCandidates = 2 },
        OfficeImageEncodingEffort.Smallest => new OfficeAv1EncoderSettings(),
        _ => throw new ArgumentOutOfRangeException(nameof(effort))
    };

    internal float LambdaScale { get; set; } = 0.08F;
    internal float ModeLambdaScale { get; set; } = 1F;
    internal float SplitFloorBits { get; set; } = 8F;
    internal int MaximumRectangle { get; set; } = 64;
    internal int LumaCandidates { get; set; } = 3;
    internal int ChromaCandidates { get; set; } = 2;
    internal int TypeCandidates { get; set; } = 2;
    internal int MaximumTransformDepth { get; set; } = 2;
    internal bool RefineAngles { get; set; } = true;
}
