namespace OfficeIMO.Drawing;

// Action buttons: a box with an icon in a square of three quarters of the shorter side. The proportions of the icons are the ones
// the preset shape definitions of ECMA-376 Part 1 give.
internal static partial class OfficeShapePresets {
    /// <summary>Draws the icon of a button in shares of its square.</summary>
    private readonly struct IconPen {
        private readonly OfficePresetPen _pen;
        private readonly double _left, _top, _size;

        internal IconPen(OfficePresetPen pen) { _pen = pen; _size = pen.Side * 0.75D; _left = (pen.W - _size) / 2D; _top = (pen.H - _size) / 2D; }

        internal IconPen Part(OfficePresetPartFill fill, bool stroked = false) { _pen.Part(fill, stroked); return this; }
        internal IconPen Move(double x, double y) { _pen.Move(_left + x * _size, _top + y * _size); return this; }
        internal IconPen Line(double x, double y) { _pen.Line(_left + x * _size, _top + y * _size); return this; }
        internal IconPen Arc(double radiusX, double radiusY, double start, double sweep) { _pen.Arc(radiusX * _size, radiusY * _size, start, sweep); return this; }
        internal IconPen Oval(double x, double y, double radius) { _pen.Oval(_left + x * _size, _top + y * _size, radius * _size, radius * _size); return this; }
        internal IconPen Close() { _pen.Close(); return this; }
        internal IconPen Polygon(params (double X, double Y)[] points) {
            IconPen self = this;
            _pen.Polygon(points.Select(point => (self._left + point.X * self._size, self._top + point.Y * self._size)).ToArray());
            return this;
        }
        internal IconPen Lines(params (double X, double Y)[] points) {
            for (int i = 0; i < points.Length; i++) if (i == 0) Move(points[i].X, points[i].Y); else Line(points[i].X, points[i].Y);
            return this;
        }
    }

    private static bool DrawActionButton(string name, OfficePresetPen p) {
        const string prefix = "actionbutton";
        if (!name.StartsWith(prefix, StringComparison.Ordinal)) return false;
        string icon = name.Substring(prefix.Length);
        if (icon is not ("home" or "help" or "information" or "forwardnext" or "backprevious" or "end" or "beginning" or "return" or "document" or "sound" or "movie")) return false;

        // The icon is left out of the box and drawn on its own, so that a transparent fill shows once.
        var i = new IconPen(p);
        p.Part(stroked: false).Box(0D, 0D, p.W, p.H);
        DrawIcon(icon, i);
        switch (icon) {
            case "home":
                i.Part(OfficePresetPartFill.Dark).Polygon((0.6875D, 0.0625D), (0.8125D, 0.0625D), (0.8125D, 0.3125D), (0.6875D, 0.1875D))
                    .Polygon((0.125D, 0.5D), (0.875D, 0.5D), (0.875D, 1D), (0.5625D, 1D), (0.5625D, 0.75D), (0.4375D, 0.75D), (0.4375D, 1D), (0.125D, 1D));
                i.Part(OfficePresetPartFill.Darker).Polygon((0.5D, 0D), (1D, 0.5D), (0D, 0.5D)).Polygon((0.4375D, 0.75D), (0.5625D, 0.75D), (0.5625D, 1D), (0.4375D, 1D));
                break;
            case "document":
                i.Part(OfficePresetPartFill.Dark).Polygon((0.125D, 0D), (0.625D, 0D), (0.625D, 0.25D), (0.875D, 0.25D), (0.875D, 1D), (0.125D, 1D));
                i.Part(OfficePresetPartFill.Darker).Polygon((0.625D, 0D), (0.875D, 0.25D), (0.625D, 0.25D));
                break;
            case "information":
                DrawLetterI(i.Part(OfficePresetPartFill.Darker).Oval(0.5D, 0.5D, 0.5D));
                DrawLetterI(i.Part(OfficePresetPartFill.Lighter));
                break;
            default:
                DrawIcon(icon, i.Part(OfficePresetPartFill.Darker));
                break;
        }

        DrawIcon(icon, i.Part(OfficePresetPartFill.None, stroked: true));
        if (icon == "home") i.Lines((0.6875D, 0.1875D), (0.8125D, 0.3125D)).Lines((0.875D, 0.5D), (0.125D, 0.5D)).Lines((0.4375D, 1D), (0.4375D, 0.75D), (0.5625D, 0.75D), (0.5625D, 1D));
        else if (icon == "document") i.Lines((0.875D, 0.25D), (0.625D, 0.25D), (0.625D, 0D));
        else if (icon == "sound") i.Lines((0.75D, 0.3125D), (1D, 0.125D)).Lines((0.75D, 0.5D), (1D, 0.5D)).Lines((0.75D, 0.6875D), (1D, 0.875D));
        else if (icon == "information") DrawLetterI(i);
        p.Part(OfficePresetPartFill.None).Box(0D, 0D, p.W, p.H);
        return true;
    }

    private static void DrawLetterI(IconPen i) => i.Oval(0.5D, 0.125D, 0.09375D).Polygon((0.3125D, 0.3125D), (0.59375D, 0.3125D), (0.59375D, 0.8125D),
        (0.6875D, 0.8125D), (0.6875D, 0.875D), (0.3125D, 0.875D), (0.3125D, 0.8125D), (0.40625D, 0.8125D), (0.40625D, 0.375D), (0.3125D, 0.375D));

    /// <summary>The outline of an icon.</summary>
    private static void DrawIcon(string icon, IconPen i) {
        switch (icon) {
            case "home":
                i.Polygon((0.5D, 0D), (0.6875D, 0.1875D), (0.6875D, 0.0625D), (0.8125D, 0.0625D), (0.8125D, 0.3125D), (1D, 0.5D), (0.875D, 0.5D), (0.875D, 1D),
                    (0.125D, 1D), (0.125D, 0.5D), (0D, 0.5D));
                break;
            case "help": {
                const double unit = 1D / 14D;
                i.Move(3D * unit, 4D * unit).Arc(4D * unit, 4D * unit, 180D, 180D).Arc(2D * unit, 3D * unit, 0D, 90D).Arc(unit, 1.5D * unit, 270D, -90D)
                    .Line(8D * unit, 10.5D * unit).Line(6D * unit, 10.5D * unit).Line(6D * unit, 8.5D * unit).Arc(2D * unit, 3D * unit, 180D, 90D)
                    .Arc(unit, 1.5D * unit, 90D, -90D).Arc(2D * unit, 2D * unit, 0D, -180D).Close().Oval(0.5D, 12.5D * unit, 1.5D * unit);
                break;
            }
            case "information": i.Oval(0.5D, 0.5D, 0.5D); break;
            case "forwardnext": i.Polygon((1D, 0.5D), (0D, 1D), (0D, 0D)); break;
            case "backprevious": i.Polygon((0D, 0.5D), (1D, 0D), (1D, 1D)); break;
            case "end": i.Polygon((0.75D, 0.5D), (0D, 1D), (0D, 0D)).Polygon((0.875D, 0D), (1D, 0D), (1D, 1D), (0.875D, 1D)); break;
            case "beginning": i.Polygon((0.25D, 0.5D), (1D, 0D), (1D, 1D)).Polygon((0D, 0D), (0.125D, 0D), (0.125D, 1D), (0D, 1D)); break;
            case "return":
                i.Move(1D, 0.25D).Line(0.875D, 0.25D).Line(0.875D, 0.625D).Arc(0.375D, 0.375D, 0D, 90D).Line(0.375D, 1D).Arc(0.375D, 0.375D, 90D, 90D).Line(0D, 0.25D)
                    .Line(0.25D, 0.25D).Line(0.25D, 0.625D).Arc(0.125D, 0.125D, 180D, -90D).Line(0.5D, 0.75D).Arc(0.125D, 0.125D, 90D, -90D).Line(0.625D, 0.25D)
                    .Line(0.5D, 0.25D).Line(0.75D, 0D).Close();
                break;
            case "document": i.Polygon((0.125D, 0D), (0.625D, 0D), (0.875D, 0.25D), (0.875D, 1D), (0.125D, 1D)); break;
            case "sound": i.Polygon((0D, 0.3125D), (0.3125D, 0.3125D), (0.625D, 0D), (0.625D, 1D), (0.3125D, 0.6875D), (0D, 0.6875D)); break;
            case "movie":
                i.Polygon(new[] {
                    (0, 5280), (1455, 5280), (1905, 5730), (16155, 5730), (17010, 6630), (17010, 7492), (19725, 7492), (20595, 6630), (21600, 6630), (21600, 14580),
                    (20595, 14580), (19335, 13342), (17010, 13342), (17010, 15592), (2325, 15592), (2325, 9067), (1905, 9067), (1455, 9555), (0, 9555)
                }.Select(point => (point.Item1 / 21600D, point.Item2 / 21600D)).ToArray());
                break;
        }
    }
}
