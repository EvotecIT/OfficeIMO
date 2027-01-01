using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const int MaximumSharedBorderShapes = 256;
    private readonly Dictionary<BorderShapesKey, IReadOnlyList<(OfficeShape Shape, string Part)>> _borderShapes = new();

    /// <summary>
    /// Draws the sides of a square-cornered border that has to be cut where its sides meet: sides of different colors,
    /// widths or styles, and sides of a three-dimensional border. Each corner is divided on the line from the outer to the
    /// inner corner.
    /// </summary>
    private bool TryAddJoinedBorderPaint(ICollection<HtmlRenderVisual> visuals, HtmlRenderBorderEdges borders,
        double x, double y, double width, double height, HtmlResolvedBorderRadii radii, string sourceDescription) {
        if (!SharesBoxShape(radii) || !HasJoinedSides(borders)) return false;
        var key = new BorderShapesKey(width, height, borders.Top, borders.Right, borders.Bottom, borders.Left);
        if (!_borderShapes.TryGetValue(key, out IReadOnlyList<(OfficeShape Shape, string Part)>? shapes)) {
            shapes = CreateJoinedBorderShapes(borders, width, height);
            if (_borderShapes.Count >= MaximumSharedBorderShapes) _borderShapes.Clear();
            _borderShapes.Add(key, shapes);
        }
        foreach ((OfficeShape shape, string part) in shapes)
            visuals.Add(HtmlRenderShape.CreateShared(shape, x, y, visuals.Count, sourceDescription + part));
        return true;
    }

    private static bool HasJoinedSides(HtmlRenderBorderEdges borders) =>
        (borders.Top.ParticipatesInLayout || borders.Bottom.ParticipatesInLayout)
        && (borders.Left.ParticipatesInLayout || borders.Right.ParticipatesInLayout);

    private static IReadOnlyList<(OfficeShape Shape, string Part)> CreateJoinedBorderShapes(HtmlRenderBorderEdges borders, double width, double height) {
        HtmlRenderBorderSide[] sides = { borders.Top, borders.Right, borders.Bottom, borders.Left };
        var shapes = new List<(OfficeShape Shape, string Part)>();
        // Sides of one color share a shape. Separate shapes would leave a hairline where two of them touch.
        var fills = new List<(OfficeColor Color, int Side, List<OfficePathCommand> Path)>();
        for (int index = 0; index < sides.Length; index++) {
            HtmlRenderBorderSide side = sides[index];
            if (!side.IsPainted) continue;
            if (side.Style is "dashed" or "dotted") {
                shapes.Add((CreateDashedSide(index), SourcePart(index)));
                continue;
            }
            bool leading = index is 0 or 3;
            switch (side.Style) {
                case "double":
                    double line = HtmlRenderBorderStrokes.DoubleLineWidth(side.Width) / side.Width;
                    AddBand(index, 0D, line, side.Color);
                    AddBand(index, 1D - line, 1D, side.Color);
                    break;
                case "inset" or "outset":
                    AddBand(index, 0D, 1D, HtmlRenderBorderStrokes.Tone(side.Color, dark: leading == (side.Style == "inset")));
                    break;
                case "groove" or "ridge":
                    double first = HtmlRenderBorderStrokes.LeadingToneWidth(side.Width) / side.Width;
                    double middle = leading ? first : 1D - first;
                    AddBand(index, 0D, middle, HtmlRenderBorderStrokes.Tone(side.Color, dark: leading == (side.Style == "groove")));
                    AddBand(index, middle, 1D, HtmlRenderBorderStrokes.Tone(side.Color, dark: leading == (side.Style == "ridge")));
                    break;
                default:
                    AddBand(index, 0D, 1D, side.Color);
                    break;
            }
        }
        foreach ((OfficeColor color, int side, List<OfficePathCommand> path) in fills) {
            OfficeShape shape = OfficeShape.Path(width, height, path);
            shape.FillColor = color;
            shape.StrokeColor = null;
            shape.StrokeWidth = 0D;
            shapes.Add((shape, side < 0 ? ":border" : SourcePart(side)));
        }
        return shapes;

        void AddBand(int index, double start, double end, OfficeColor color) {
            int next = (index + 1) % 4;
            OfficePoint first = Corner(index, start), second = Corner(next, start), third = Corner(next, end), fourth = Corner(index, end);
            int fill = fills.FindIndex(candidate => candidate.Color == color);
            if (fill < 0) {
                fill = fills.Count;
                // The path keeps the whole border box as its frame, so that parts of one border move and break together.
                fills.Add((color, index, new List<OfficePathCommand> { OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.MoveTo(width, height) }));
            } else if (fills[fill].Side != index) fills[fill] = (color, -1, fills[fill].Path);
            fills[fill].Path.AddRange(Polygon(first, second, third, fourth));
        }

        // Corners in the order of the sides that start there: top left, top right, bottom right, bottom left.
        OfficePoint Corner(int index, double part) => index switch {
            0 => new OfficePoint(borders.Left.LayoutWidth * part, borders.Top.LayoutWidth * part),
            1 => new OfficePoint(width - borders.Right.LayoutWidth * part, borders.Top.LayoutWidth * part),
            2 => new OfficePoint(width - borders.Right.LayoutWidth * part, height - borders.Bottom.LayoutWidth * part),
            _ => new OfficePoint(borders.Left.LayoutWidth * part, height - borders.Bottom.LayoutWidth * part)
        };

        OfficeShape CreateDashedSide(int index) {
            HtmlRenderBorderSide side = sides[index];
            bool horizontal = index is 0 or 2;
            double half = side.Width / 2D;
            double position = index switch { 0 or 3 => half, 1 => width - half, _ => height - half };
            OfficeShape shape = OfficeShape.Path(width, height, new[] {
                OfficePathCommand.MoveTo(0D, 0D),
                OfficePathCommand.MoveTo(width, height),
                horizontal ? OfficePathCommand.MoveTo(0D, position) : OfficePathCommand.MoveTo(position, 0D),
                horizontal ? OfficePathCommand.LineTo(width, position) : OfficePathCommand.LineTo(position, height)
            });
            shape.FillColor = null;
            shape.StrokeColor = side.Color;
            shape.StrokeWidth = side.Width;
            HtmlRenderBorderStrokes.ApplyDashes(shape, MapStrokeDashStyle(side.Style), horizontal ? width : height);
            HtmlRenderBorderSide before = sides[(index + 3) % 4], after = sides[(index + 1) % 4];
            // Sides that let the background through may not cover a corner twice.
            if (side.Color.A < byte.MaxValue || before.ParticipatesInLayout && !before.Equals(side) || after.ParticipatesInLayout && !after.Equals(side))
                shape.ClipPath = OfficeClipPath.Path(width, height, Polygon(
                    Corner(index, 0D), Corner((index + 1) % 4, 0D), Corner((index + 1) % 4, 1D), Corner(index, 1D)));
            return shape;
        }

        static OfficePathCommand[] Polygon(OfficePoint first, OfficePoint second, OfficePoint third, OfficePoint fourth) => new[] {
            OfficePathCommand.MoveTo(first.X, first.Y),
            OfficePathCommand.LineTo(second.X, second.Y),
            OfficePathCommand.LineTo(third.X, third.Y),
            OfficePathCommand.LineTo(fourth.X, fourth.Y),
            OfficePathCommand.Close()
        };

        static string SourcePart(int index) => index switch { 0 => ":border-top", 1 => ":border-right", 2 => ":border-bottom", _ => ":border-left" };
    }

    private readonly record struct BorderShapesKey(double Width, double Height, HtmlRenderBorderSide Top, HtmlRenderBorderSide Right,
        HtmlRenderBorderSide Bottom, HtmlRenderBorderSide Left);
}
