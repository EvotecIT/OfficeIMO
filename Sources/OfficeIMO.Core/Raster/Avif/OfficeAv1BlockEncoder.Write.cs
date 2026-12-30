namespace OfficeIMO.Drawing;

internal sealed partial class OfficeAv1BlockEncoder {
    /// <summary>Queues the chosen superblock in the order in which the tile reader asks for it.</summary>
    /// <remarks>
    /// Palette colors are coded relative to the neighbors, whose cells hold the chosen result by now: a block reads only its
    /// own superblock's earlier blocks and the cells around the superblock.
    /// </remarks>
    private void Write(Node node, OfficeAv1SymbolWriter symbols) {
        int pixels = node.Region.Width;
        if (pixels > 4) {
            int half = pixels / 8;
            bool hasRows = node.Region.MiRow + half < _miRows, hasCols = node.Region.MiCol + half < _miCols;
            if (hasRows && hasCols) symbols.Symbol((int)node.Kind, pixels == 8 ? 4 : 10);
            else if (hasRows || hasCols) symbols.Bool(node.Kind == OfficeAv1Partition.Split);
        }
        foreach (Node child in node.Children) Write(child, symbols);
        foreach (Leaf leaf in node.Leaves) Write(leaf, symbols);
    }

    private void Write(Leaf leaf, OfficeAv1SymbolWriter symbols) {
        OfficeAv1BlockRegion region = leaf.Region;
        symbols.Bool(leaf.Skip);
        symbols.Symbol(leaf.LumaMode, 13);
        if (HasAngle(region, leaf.LumaMode)) symbols.Symbol(leaf.LumaAngle + 3, 7);
        if (leaf.HasChroma) {
            symbols.Symbol(leaf.ChromaMode, AllowsLumaPrediction(region) ? 14 : 13);
            if (leaf.ChromaMode == (int)OfficeAv1IntraMode.ChromaFromLuma) {
                symbols.Symbol(Sign(leaf.AlphaU) * 3 + Sign(leaf.AlphaV) - 1, 8);
                if (leaf.AlphaU != 0) symbols.Symbol(Math.Abs(leaf.AlphaU) - 1, 16);
                if (leaf.AlphaV != 0) symbols.Symbol(Math.Abs(leaf.AlphaV) - 1, 16);
            }
            if (HasAngle(region, leaf.ChromaMode)) symbols.Symbol(leaf.ChromaAngle + 3, 7);
        }
        WritePalettes(leaf, symbols);
        int maximum = OfficeAv1TransformSize.Maximum(region.Width, region.Height);
        if (maximum != 0 && !_lossless) symbols.Symbol(leaf.TransformDepth, OfficeAv1TransformSize.Depth(maximum) == 1 ? 2 : 3);
        if (_lossless) {
            WriteExact(leaf, symbols);
            return;
        }
        if (leaf.Skip) return;
        foreach (CodedTransform transform in leaf.Transforms) {
            int set = transform.Block.Plane == 0 ? TypeSet(transform.Block.Size) : 0;
            int[] types = OfficeAv1CoefficientReader.IntraInverse[set];
            _coefficientEncoder.Write(symbols, transform.Block, transform.Type, set == 0 ? 0 : Array.IndexOf(types, transform.Type), types.Length,
                transform.Levels ?? Array.Empty<int>(), transform.End);
        }
    }
}
