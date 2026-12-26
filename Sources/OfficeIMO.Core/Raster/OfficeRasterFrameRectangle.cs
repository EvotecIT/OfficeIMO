namespace OfficeIMO.Drawing;

/// <summary>A rectangle of canvas pixels that one animation frame repaints.</summary>
internal readonly struct OfficeRasterFrameRectangle {
    internal OfficeRasterFrameRectangle(int x, int y, int width, int height) {
        X = x;
        Y = y;
        Width = width;
        Height = height;
    }

    internal int X { get; }
    internal int Y { get; }
    internal int Width { get; }
    internal int Height { get; }
    internal int Right => X + Width;
    internal int Bottom => Y + Height;
    internal bool IsEmpty => Width <= 0 || Height <= 0;

    internal bool Contains(int x, int y) => x >= X && x < Right && y >= Y && y < Bottom;

    internal OfficeRasterFrameRectangle Union(OfficeRasterFrameRectangle other) {
        if (IsEmpty) return other;
        if (other.IsEmpty) return this;
        int x = Math.Min(X, other.X), y = Math.Min(Y, other.Y);
        return new OfficeRasterFrameRectangle(x, y, Math.Max(Right, other.Right) - x, Math.Max(Bottom, other.Bottom) - y);
    }
}

/// <summary>Collects the smallest rectangle around the pixels it is told about.</summary>
internal struct OfficeRasterFrameBounds {
    private int _left;
    private int _top;
    private int _right;
    private int _bottom;
    private bool _any;

    internal void Include(int x, int y) {
        if (!_any) {
            _any = true;
            _left = x;
            _right = x + 1;
            _top = y;
        } else {
            if (x < _left) _left = x;
            if (x >= _right) _right = x + 1;
        }
        _bottom = y + 1;
    }

    /// <summary>The rectangle around every included pixel. Pixels must have been included from top to bottom.</summary>
    internal readonly OfficeRasterFrameRectangle ToRectangle() =>
        _any ? new OfficeRasterFrameRectangle(_left, _top, _right - _left, _bottom - _top) : default;
}
