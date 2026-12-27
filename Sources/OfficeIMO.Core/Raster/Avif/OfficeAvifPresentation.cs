namespace OfficeIMO.Drawing;

/// <summary>Crop, rotation and mirroring of an item, combined into one mapping from stored to shown pixels.</summary>
/// <remarks>The transforms apply in the order in which the item lists them. Color conversion writes each pixel straight to its
/// final place, so a turned or cropped picture needs no second pass and no second pixel buffer.</remarks>
internal sealed class OfficeAvifPresentation {
    // Shown x = _xx * x + _xy * y + _x0 and shown y = _yx * x + _yy * y + _y0, with factors of zero, one or minus one.
    private int _xx = 1, _xy, _x0, _yx, _yy = 1, _y0;

    internal OfficeAvifPresentation(int width, int height) { Width = width; Height = height; }

    /// <summary>Size of the shown picture.</summary>
    internal int Width { get; private set; }
    internal int Height { get; private set; }
    internal bool IsIdentity { get; private set; } = true;

    /// <summary>Stored pixels that are shown: <see cref="Left"/> to <see cref="Right"/> and <see cref="Top"/> to <see cref="Bottom"/>, ends excluded.</summary>
    internal int Left => _xx != 0 ? First(_xx, _x0, Width) : First(_yx, _y0, Height);
    internal int Top => _yy != 0 ? First(_yy, _y0, Height) : First(_xy, _x0, Width);
    internal int Right => Left + (_xx != 0 ? Width : Height);
    internal int Bottom => Top + (_yy != 0 ? Height : Width);

    /// <summary>Shown pixels between two neighbours of a stored row.</summary>
    internal int Step => _xx + _yx * Width;

    /// <summary>Position in the shown picture of a stored pixel.</summary>
    internal int Index(int x, int y) => (_yx * x + _yy * y + _y0) * Width + _xx * x + _xy * y + _x0;

    internal bool Matches(OfficeAvifPresentation other) => Width == other.Width && Height == other.Height &&
        _xx == other._xx && _xy == other._xy && _x0 == other._x0 && _yx == other._yx && _yy == other._yy && _y0 == other._y0;

    internal void Crop(int left, int top, int width, int height) {
        if (left == 0 && top == 0 && width == Width && height == Height) return;
        _x0 -= left; _y0 -= top;
        Width = width; Height = height;
        IsIdentity = false;
    }

    /// <summary>Turns the picture by quarter turns anticlockwise, as irot counts them.</summary>
    internal void Rotate(int quarterTurns) {
        for (int i = 0; i < quarterTurns; i++) {
            (int xx, int xy, int x0) = (_xx, _xy, _x0);
            (_xx, _xy, _x0) = (_yx, _yy, _y0);
            (_yx, _yy, _y0) = (-xx, -xy, Width - 1 - x0);
            (Width, Height) = (Height, Width);
            IsIdentity = false;
        }
    }

    /// <summary>Exchanges top and bottom, or left and right, as imir selects.</summary>
    internal void Mirror(bool leftAndRight) {
        if (leftAndRight) (_xx, _xy, _x0) = (-_xx, -_xy, Width - 1 - _x0);
        else (_yx, _yy, _y0) = (-_yx, -_yy, Height - 1 - _y0);
        IsIdentity = false;
    }

    private static int First(int factor, int offset, int size) => factor > 0 ? -offset : offset - size + 1;
}
