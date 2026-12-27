namespace OfficeIMO.Drawing;

internal sealed partial class OfficeAvifContainerReader {
    private const string AlphaType = "urn:mpeg:mpegB:cicp:systems:auxiliary:alpha";

    /// <summary>Reads the grid descriptor and its tiles, which must share one size and one coding format.</summary>
    private OfficeAvifImageItem[] ResolveGrid(uint id, int offset, int length, int width, int height, bool alpha,
        List<Box>? transforms, out int columns) {
        Require(length is 8 or 12 && _bytes[offset] == 0 && _bytes[offset + 1] == (length == 12 ? 1 : 0));
        int rows = _bytes[offset + 2] + 1;
        columns = _bytes[offset + 3] + 1;
        var size = new Cursor(this, offset + 4, offset + length);
        Require(size.Integer((length - 4) / 2) == (ulong)width && size.Integer((length - 4) / 2) == (ulong)height);
        Require(_derivations.TryGetValue(id, out List<uint>? ids) && ids.Count == rows * columns);
        var tiles = new OfficeAvifImageItem[ids!.Count];
        var resolved = new Dictionary<uint, OfficeAvifImageItem>();
        for (int i = 0; i < tiles.Length; i++) {
            if (!resolved.TryGetValue(ids[i], out OfficeAvifImageItem? tile))
                resolved.Add(ids[i], tile = ResolveItem(ids[i], alpha ? ItemRole.AlphaTile : ItemRole.ColorTile, transforms));
            tiles[i] = tile;
        }
        RequireGrid(tiles, columns, width, height);
        return tiles;
    }

    private void RequireGrid(OfficeAvifImageItem[] tiles, int columns, int width, int height) {
        OfficeAvifImageItem first = tiles[0];
        int rows = tiles.Length / columns;
        foreach (OfficeAvifImageItem tile in tiles)
            Require(tile.Width == first.Width && tile.Height == first.Height && tile.Configuration[2] == first.Configuration[2]);
        Require((long)(columns - 1) * first.Width < width && width <= (long)columns * first.Width &&
            (long)(rows - 1) * first.Height < height && height <= (long)rows * first.Height);
        // Tiles meet between chroma samples, never inside one.
        Require(columns == 1 || first.Monochrome || (first.Configuration[2] & 8) == 0 || first.Width % 2 == 0);
        Require(rows == 1 || first.Monochrome || (first.Configuration[2] & 4) == 0 || first.Height % 2 == 0);
        Require((long)first.Width * first.Height * tiles.Length <= _options.MaximumInspectionWorkPixels);
    }

    /// <summary>The auxiliary item that holds the transparency of another. Depth and gain maps are no part of the picture.</summary>
    private uint? FindAlpha(uint id) {
        if (!_auxiliaryItems.TryGetValue(id, out List<uint>? auxiliaries)) return null;
        uint? alpha = null;
        foreach (uint auxiliary in auxiliaries) {
            Require(auxiliary != id && _associations.TryGetValue(auxiliary, out _));
            bool known = false;
            foreach (var association in _associations[auxiliary]) {
                Box property = _properties[association.Index - 1];
                if (property.Type != "auxC") continue;
                Require(!known);
                known = true;
                int p = FullBox(property, 0, out _);
                if (new Cursor(this, p, property.End).TerminatedString() != AlphaType) continue;
                Require(alpha == null);
                alpha = auxiliary;
            }
            Require(known);
        }
        return alpha;
    }

    /// <summary>Transparency can also belong to each tile of a grid instead of to the whole picture.</summary>
    private OfficeAvifImageItem? ResolveTileAlpha(OfficeAvifImageItem color) {
        if (color.Tiles == null) return null;
        OfficeAvifImageItem[]? tiles = null;
        var resolved = new Dictionary<uint, OfficeAvifImageItem?>();
        for (int i = 0; i < color.Tiles.Length; i++) {
            uint id = color.Tiles[i].Id;
            if (!resolved.TryGetValue(id, out OfficeAvifImageItem? alpha))
                resolved.Add(id, alpha = FindAlpha(id) is uint alphaId ? ResolveItem(alphaId, ItemRole.AlphaTile) : null);
            Require(i == 0 || (alpha != null) == (tiles != null));
            if (alpha == null) continue;
            Require(alpha.Width == color.Tiles[i].Width && alpha.Height == color.Tiles[i].Height);
            (tiles ??= new OfficeAvifImageItem[color.Tiles.Length])[i] = alpha;
        }
        if (tiles == null) return null;
        RequireGrid(tiles, color.TileColumns, color.Width, color.Height);
        return new OfficeAvifImageItem(tiles[0].Id, color.Width, color.Height, 0, 0, tiles[0].Configuration, true, null,
            tiles: tiles, tileColumns: color.TileColumns);
    }

    private OfficeAvifPresentation ReadPresentation(List<Box>? transforms, int width, int height) {
        var result = new OfficeAvifPresentation(width, height);
        if (transforms == null) return result;
        foreach (Box transform in transforms) {
            if (transform.Type == "clap") {
                Require(transform.Length == 32);
                decimal cropWidth = Rational(transform.Start, signed: false), cropHeight = Rational(transform.Start + 8, signed: false);
                // The offsets run from the centre of the picture to the centre of the crop.
                decimal left = (result.Width - cropWidth) / 2 + Rational(transform.Start + 16, signed: true);
                decimal top = (result.Height - cropHeight) / 2 + Rational(transform.Start + 24, signed: true);
                Require(cropWidth > 0 && cropHeight > 0 && left >= 0 && top >= 0 && left + cropWidth <= result.Width && top + cropHeight <= result.Height);
                Require(cropWidth % 1 == 0 && cropHeight % 1 == 0);
                // An odd remainder puts the crop between two pixels. It moves to the next one, which is inside the picture as well.
                result.Crop((int)decimal.Ceiling(left), (int)decimal.Ceiling(top), (int)cropWidth, (int)cropHeight);
            } else {
                Require(transform.Length == 1);
                int value = _bytes[transform.Start];
                Require(value <= (transform.Type == "irot" ? 3 : 1));
                if (transform.Type == "irot") result.Rotate(value);
                else result.Mirror(leftAndRight: value == 1);
            }
        }
        return result;
    }

    private decimal Rational(int p, bool signed) {
        uint numerator = U32(p), denominator = U32(p + 4);
        Require(denominator != 0);
        return (signed ? (decimal)unchecked((int)numerator) : numerator) / denominator;
    }
}
