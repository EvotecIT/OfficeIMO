using OfficeIMO.Drawing;
using System.Text.RegularExpressions;

namespace OfficeIMO.OpenDocument;

/// <summary>Reads the bounded literal, single-paint-set enhanced-path profile without evaluating ODF equations.</summary>
internal static class OdfEnhancedGeometry {
    private const int MaximumTextLength = 1024 * 1024;
    private static readonly Regex TokenPattern = new Regex(@"\G[\s,]*(?:(?<number>[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)|(?<command>[A-Za-z]))", RegexOptions.CultureInvariant);

    internal static OfficeShape Project(XElement shape, double width, double height) {
        XElement geometry = shape.Element(OdfNamespaces.Draw + "enhanced-geometry")
            ?? throw new NotSupportedException("Custom-shape projection requires explicit enhanced geometry.");
        if (geometry.Attribute(OdfNamespaces.Draw + "path-stretchpoint-x") != null || geometry.Attribute(OdfNamespaces.Draw + "path-stretchpoint-y") != null)
            throw new NotSupportedException("Enhanced path stretch points are preserved but are not projected.");
        if (ReadBoolean(geometry, "extrusion")) throw new NotSupportedException("Extruded custom shapes are preserved but are not projected.");
        OdfViewBox box = OdfViewBox.Parse((string?)geometry.Attribute(OdfNamespaces.Svg + "viewBox"));
        string data = (string?)geometry.Attribute(OdfNamespaces.Draw + "enhanced-path")
            ?? throw new NotSupportedException("Custom-shape projection requires an explicit enhanced path; named presets are not substituted.");
        IReadOnlyList<Token> tokens = ReadTokens(data);
        if (tokens.Count == 0 || tokens[tokens.Count - 1].Command != 'N' || tokens.Count(token => token.Command == 'N') != 1)
            throw new NotSupportedException("Enhanced projection requires one paint set terminated by N; multiple independent paint sets are preserved but are not projected.");
        if (tokens.Any(token => token.Command != '\0' && token.Command is not ('M' or 'L' or 'C' or 'Q' or 'Z' or 'N' or 'T' or 'U' or 'X' or 'Y')))
            throw new NotSupportedException("Enhanced projection supports literal M, L, C, Q, T, U, X, Y and Z commands.");
        var dataBuilder = new System.Text.StringBuilder();
        var expanded = ExpandArcs(tokens);
        if (tokens.Any(token => token.Command is 'X' or 'Y')) expanded = ExpandQuadrants(expanded);
        foreach (var token in expanded) {
            if (dataBuilder.Length != 0) dataBuilder.Append(' ');
            dataBuilder.Append(token.ToString());
            if (dataBuilder.Length > MaximumTextLength)
                throw new InvalidDataException("Expanded enhanced path exceeds 1 MiB.");
        }
        var path = OdgShape.ParsePath(dataBuilder.ToString());
        bool mirrorX = ReadBoolean(geometry, "mirror-horizontal"), mirrorY = ReadBoolean(geometry, "mirror-vertical");
        foreach (OfficePathCommand command in path) {
            if (command.Kind != OfficePathCommandKind.Close) RequireInside(command.Point);
            if (command.Kind is OfficePathCommandKind.CubicBezierTo or OfficePathCommandKind.QuadraticBezierTo) RequireInside(command.ControlPoint1);
            if (command.Kind == OfficePathCommandKind.CubicBezierTo) RequireInside(command.ControlPoint2);
        }
        return OfficeShape.Path(Math.Max(width, .001), Math.Max(height, .001),
            OdfViewBoxProjection.Project(path, box, width, height, mirrorX, mirrorY));
        void RequireInside(OfficePoint point) {
            if (point.X < box.X || point.Y < box.Y || point.X > (double)box.X + box.Width || point.Y > (double)box.Y + box.Height)
                throw new NotSupportedException("Enhanced geometry with points or curve controls outside its view box is preserved but is outside the shared export profile.");
        }
    }

    // ODF 19.145. Expand angle ellipses into absolute path commands so mixed
    // subpaths use the same command validation and point budget as literal paths.
    private static IEnumerable<Token> ExpandArcs(IReadOnlyList<Token> tokens) {
        for (int i = 0; i < tokens.Count - 1;) {
            Token token = tokens[i++];
            if (token.Command is not ('T' or 'U')) {
                yield return token;
                continue;
            }
            do {
                if (i + 6 >= tokens.Count) throw new FormatException("An angle ellipse needs six coordinates.");
                for (int j = 0; j < 6; j++)
                    if (tokens[i + j].Command != '\0') throw new FormatException("Incomplete angle ellipse.");
                foreach (var item in Arc(tokens, i, token.Command == 'U')) yield return item;
                i += 6;
            } while (tokens[i].Command == '\0');
        }
    }

    // After angle expansion every operand is a coordinate pair. Track the pen
    // and subpath origin here, leaving command arity and order to the path parser.
    private static IEnumerable<Token> ExpandQuadrants(IEnumerable<Token> source) {
        char command = '\0';
        OfficePoint current = default, origin = default;
        bool needsEndpoint = false, horizontal = false;
        using var tokens = source.GetEnumerator();
        while (tokens.MoveNext()) {
            Token token = tokens.Current;
            if (token.Command != '\0') {
                if (needsEndpoint) throw new FormatException("A quadrant needs an endpoint.");
                if (token.Command is 'X' or 'Y') {
                    // Repeating the same command letter is equivalent to another coordinate pair.
                    if (command != token.Command) horizontal = token.Command == 'X';
                    command = token.Command;
                    needsEndpoint = true;
                    continue;
                }
                command = token.Command;
                if (command == 'Z') current = origin;
                yield return token;
                continue;
            }
            if (!tokens.MoveNext() || tokens.Current.Command != '\0')
                throw new FormatException("Incomplete enhanced path coordinate pair.");
            var end = new OfficePoint(token.Number, tokens.Current.Number);
            if (command is 'X' or 'Y') {
                if (current.X == end.X || current.Y == end.Y)
                    throw new NotSupportedException("A quarter ellipse needs two nonzero radii.");
                // A quarter turn uses a cubic tangent length of 4/3 tan(pi/8).
                const double k = 0.5522847498307936;
                double dx = (end.X - current.X) * k, dy = (end.Y - current.Y) * k;
                yield return new Token('C', 0);
                yield return new Token('\0', horizontal ? current.X + dx : current.X);
                yield return new Token('\0', horizontal ? current.Y : current.Y + dy);
                yield return new Token('\0', horizontal ? end.X : end.X - dx);
                yield return new Token('\0', horizontal ? end.Y - dy : end.Y);
                horizontal = !horizontal;
                needsEndpoint = false;
            } else if (command == 'M') {
                origin = end;
                command = 'L';
            }
            yield return token;
            yield return tokens.Current;
            current = end;
        }
        if (needsEndpoint) throw new FormatException("A quadrant needs an endpoint.");
    }

    private static IEnumerable<Token> Arc(IReadOnlyList<Token> tokens, int i, bool move) {
        double x = tokens[i].Number, y = tokens[i + 1].Number;
        double rx = tokens[i + 2].Number, ry = tokens[i + 3].Number;
        double start = tokens[i + 4].Number, end = tokens[i + 5].Number;
        double turn = Math.Abs(end - start);
        if (rx <= 0 || ry <= 0 || turn == 0 || turn > 360)
            throw new NotSupportedException("Angle ellipses require positive radii and a nonzero sweep of at most one turn.");
        double angle = Parameter(start);
        double finish = turn == 360 ? angle + 2 * Math.PI : Parameter(end);
        if (finish < angle) finish += 2 * Math.PI;
        if (finish - angle <= 1e-12) throw new NotSupportedException("The angle ellipse is too small to resolve.");
        var point = Endpoint(angle);
        yield return new Token(move ? 'M' : 'L', 0);
        yield return new Token('\0', point.X);
        yield return new Token('\0', point.Y);

        // Split at axes to keep cubic controls inside the ellipse's bounds.
        for (int axis = (int)Math.Floor(angle / (Math.PI / 2)) + 1; angle < finish; axis++) {
            double next = Math.Min(finish, axis * (Math.PI / 2));
            if (next <= angle) continue;
            var commands = OfficeGeometry.CreateEllipticalArcCubicBezierCommands(PointAt(angle), rx, ry, angle, next - angle);
            if (commands.Count == 0) {
                // A sweep below the curve tolerance still moves the pen.
                var endpoint = Endpoint(next);
                yield return new Token('L', 0);
                yield return new Token('\0', Snap(endpoint.X, x - rx, x + rx));
                yield return new Token('\0', Snap(endpoint.Y, y - ry, y + ry));
            }
            foreach (var command in commands) {
                yield return new Token('C', 0);
                foreach (var control in new[] { command.ControlPoint1, command.ControlPoint2, Endpoint(next) }) {
                    yield return new Token('\0', Snap(control.X, x - rx, x + rx));
                    yield return new Token('\0', Snap(control.Y, y - ry, y + ry));
                }
            }
            angle = next;
        }

        double Parameter(double degrees) {
            if (degrees % 90 == 0) return ((degrees % 360 + 360) % 360 / 90) * (Math.PI / 2);
            double radians = degrees % 360 * Math.PI / 180;
            double value = Math.Atan2(rx * Math.Sin(radians), ry * Math.Cos(radians));
            return value < 0 ? value + 2 * Math.PI : value;
        }
        OfficePoint PointAt(double value) => new OfficePoint(x + rx * Math.Cos(value), y + ry * Math.Sin(value));
        // A quadrant can occupy the entire view box. Preserve exact axis coordinates
        // without loosening the bounds check for authored points.
        OfficePoint Endpoint(double value) {
            int quarter = (int)Math.Round(value / (Math.PI / 2));
            if (value != quarter * (Math.PI / 2)) return PointAt(value);
            return (quarter % 4) switch {
                0 => new OfficePoint(x + rx, y),
                1 => new OfficePoint(x, y + ry),
                2 => new OfficePoint(x - rx, y),
                _ => new OfficePoint(x, y - ry)
            };
        }
        static double Snap(double value, double minimum, double maximum) {
            double tolerance = 1e-12 * Math.Max(1, Math.Max(Math.Abs(minimum), Math.Abs(maximum)));
            return Math.Abs(value - minimum) <= tolerance ? minimum : Math.Abs(value - maximum) <= tolerance ? maximum : value;
        }
    }

    private static IReadOnlyList<Token> ReadTokens(string data) {
        if (data.Length > MaximumTextLength) throw new InvalidDataException("Enhanced path data exceeds 1 MiB.");
        if (data.IndexOf('?') >= 0 || data.IndexOf('$') >= 0)
            throw new NotSupportedException("Enhanced path equations and modifier references are preserved but are not evaluated.");
        var tokens = new List<Token>();
        int position = 0;
        while (position < data.Length) {
            Match match = TokenPattern.Match(data, position);
            if (!match.Success) {
                if (data.Substring(position).All(character => char.IsWhiteSpace(character) || character == ',')) break;
                throw new FormatException("Invalid enhanced path notation.");
            }
            // An explicit cubic command has one command token and six coordinates.
            // The shared parser subsequently enforces the normalized command count.
            if (tokens.Count >= OdgShape.MaximumGeometryItems * 7 + 1) throw new InvalidDataException("Enhanced path data exceeds the geometry command limit.");
            if (match.Groups["command"].Success) tokens.Add(new Token(match.Groups["command"].Value[0], 0));
            else {
                double number = OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(match.Groups["number"].Value, NumberStyles.Float, CultureInfo.InvariantCulture);
                if (double.IsNaN(number) || double.IsInfinity(number)) throw new InvalidDataException("Enhanced path coordinates must be finite.");
                tokens.Add(new Token('\0', number));
            }
            position = match.Index + match.Length;
        }
        return tokens;
    }

    private static bool ReadBoolean(XElement geometry, string name) => (string?)geometry.Attribute(OdfNamespaces.Draw + name) switch {
        null or "false" or "0" => false,
        "true" or "1" => true,
        _ => throw new FormatException("Invalid enhanced geometry boolean: " + name + ".")
    };

    private readonly struct Token {
        internal Token(char command, double number) { Command = command; Number = number; }
        internal char Command { get; }
        internal double Number { get; }
        public override string ToString() => Command == '\0' ? OfficeIMO.Core.Internal.OfficeRoundTripText.Format(Number, CultureInfo.InvariantCulture) : Command.ToString();
    }
}
