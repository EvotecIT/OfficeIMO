namespace OfficeIMO.Drawing;

/// <summary>Validated item locations and properties borrowed from one bounded AVIF payload.</summary>
/// <remarks>A grid item has <see cref="Tiles"/>; its configuration is the one all tiles share.</remarks>
internal sealed class OfficeAvifImageItem {
    internal OfficeAvifImageItem(uint id, int width, int height, int offset, int length,
        byte[] configuration, bool isAlpha, OfficeAvifColorDescription? colorDescription,
        OfficeAvifPresentation? presentation = null, OfficeAvifImageItem[]? tiles = null, int tileColumns = 1, (int Start, int Length)? iccProfile = null) {
        Id = id;
        Width = width;
        Height = height;
        Offset = offset;
        Length = length;
        Configuration = configuration;
        IsAlpha = isAlpha;
        ColorDescription = colorDescription;
        Presentation = presentation ?? new OfficeAvifPresentation(width, height);
        Tiles = tiles;
        TileColumns = tileColumns;
        IccProfile = iccProfile;
    }

    internal uint Id { get; }
    internal int Width { get; }
    internal int Height { get; }
    internal int Offset { get; }
    internal int Length { get; }
    internal byte[] Configuration { get; }
    internal bool Monochrome => Configuration.Length >= 3 && (Configuration[2] & 16) != 0;
    /// <summary>Declared sample depth, retained independently of the auxiliary-alpha role.</summary>
    internal int BitDepth => Configuration.Length < 3 || (Configuration[2] & 64) == 0 ? 8 : (Configuration[2] & 32) == 0 ? 10 : 12;
    /// <summary>Auxiliary-alpha role is established by item references and auxC, independently of plane count.</summary>
    internal bool IsAlpha { get; }
    internal OfficeAvifColorDescription? ColorDescription { get; }
    /// <summary>Where the file holds the ICC profile, which describes the colors in place of the CICP primaries and transfer function. Equal profiles have the same place.</summary>
    internal (int Start, int Length)? IccProfile { get; }
    /// <summary>How the stored pixels are cropped, turned and mirrored for display.</summary>
    internal OfficeAvifPresentation Presentation { get; }
    /// <summary>Equally sized pictures that make up a grid, row by row, or null for one coded picture.</summary>
    internal OfficeAvifImageItem[]? Tiles { get; }
    internal int TileColumns { get; }
    /// <summary>Pixels to decode. The tiles of a grid cover the whole picture and can reach far beyond it.</summary>
    internal long StoredPixels => Tiles == null ? (long)Width * Height : (long)Tiles[0].Width * Tiles[0].Height * Tiles.Length;
}

/// <summary>CICP values from nclx; absence leaves interpretation to the AV1 sequence header.</summary>
internal sealed class OfficeAvifColorDescription {
    internal OfficeAvifColorDescription(int primaries, int transfer, int matrix, bool fullRange) {
        Primaries = primaries;
        Transfer = transfer;
        Matrix = matrix;
        FullRange = fullRange;
    }
    internal int Primaries { get; }
    internal int Transfer { get; }
    internal int Matrix { get; }
    internal bool FullRange { get; }
}

/// <summary>Color and optional auxiliary-alpha items; this is container validation, not decoded pixels.</summary>
internal sealed class OfficeAvifContainer {
    internal OfficeAvifContainer(OfficeAvifImageItem color, OfficeAvifImageItem? alpha) {
        Color = color;
        Alpha = alpha;
    }

    internal OfficeAvifImageItem Color { get; }
    internal OfficeAvifImageItem? Alpha { get; }
    /// <summary>Pixels of the larger of the two pictures, which can be split into different tiles.</summary>
    internal long StoredPixels => Math.Max(Color.StoredPixels, Alpha?.StoredPixels ?? 0);
}
