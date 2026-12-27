using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>Resolves an x, y, dx or dy text length, including the font-relative units charts use.</summary>
    private static bool TryTextPositionLength(string token, double percentageReference, double fontSize,
        out double value, out bool percentage) {
        if (TryViewportLength(token, percentageReference, out value, out percentage)) return true;
        int unitStart = token.Length;
        while (unitStart > 0 && char.IsLetter(token[unitStart - 1])) unitStart--;
        // Without the x-height of the selected face, CSS uses half an em for ex.
        double multiplier = token.Substring(unitStart).ToLowerInvariant() switch {
            "em" => fontSize,
            "ex" => fontSize * 0.5D,
            _ => double.NaN
        };
        if (double.IsNaN(multiplier) || !OfficeCssNumber.TryParse(token.Substring(0, unitStart), out double number)) return false;
        value = number * multiplier;
        return !double.IsNaN(value) && !double.IsInfinity(value);
    }

    private sealed class SvgTextPositioning {
        private readonly SvgTextPositioning? _parent;
        private readonly IReadOnlyList<double>? _x;
        private readonly IReadOnlyList<double>? _y;
        private readonly IReadOnlyList<double>? _dx;
        private readonly IReadOnlyList<double>? _dy;
        private readonly IReadOnlyList<double>? _rotate;
        private int _index;

        internal bool RequiresPerCharacterRuns =>
            HasRemainingMultipleValues(_x) || HasRemainingMultipleValues(_y)
            || HasRemainingMultipleValues(_dx) || HasRemainingMultipleValues(_dy)
            || _rotate != null
            || _parent?.RequiresPerCharacterRuns == true;

        private SvgTextPositioning(
            SvgTextPositioning? parent,
            IReadOnlyList<double>? x,
            IReadOnlyList<double>? y,
            IReadOnlyList<double>? dx,
            IReadOnlyList<double>? dy,
            IReadOnlyList<double>? rotate) {
            _parent = parent;
            _x = x;
            _y = y;
            _dx = dx;
            _dy = dy;
            _rotate = rotate;
        }

        internal static SvgTextPositioning? Create(
            XElement element,
            SvgTextPositioning? parent,
            double viewX,
            double viewY,
            double viewportWidth,
            double viewportHeight,
            double fontSize,
            ref int unsupported) {
            IReadOnlyList<double>? x = ParseLengthList(element, "x", viewportWidth, viewX, fontSize, ref unsupported);
            IReadOnlyList<double>? y = ParseLengthList(element, "y", viewportHeight, viewY, fontSize, ref unsupported);
            IReadOnlyList<double>? dx = ParseLengthList(element, "dx", viewportWidth, 0D, fontSize, ref unsupported);
            IReadOnlyList<double>? dy = ParseLengthList(element, "dy", viewportHeight, 0D, fontSize, ref unsupported);
            IReadOnlyList<double>? rotate = ParseRotationList(element, ref unsupported);
            return x == null && y == null && dx == null && dy == null && rotate == null
                ? parent
                : new SvgTextPositioning(parent, x, y, dx, dy, rotate);
        }

        internal double Apply(ref SvgTextCursor cursor, double viewX, double viewY) {
            bool hasX = TryResolve(_x, static current => current._x, out double x) && !cursor.IgnoresX;
            bool hasY = TryResolve(_y, static current => current._y, out double y) && !cursor.IgnoresY;
            if (hasX || hasY) {
                if (cursor.HasText) cursor.Chunk++;
                cursor.Shift = 0D;
            }
            if (hasX) cursor.X = x - viewX;
            if (hasY) cursor.Baseline = cursor.LineY = y - viewY;
            if (TryResolve(_dx, static current => current._dx, out double dx)) {
                cursor.X += dx;
                cursor.Shift += dx;
            }
            if (TryResolve(_dy, static current => current._dy, out double dy)) cursor.Baseline += dy;
            return TryResolveRotation(out double rotation) ? rotation : 0D;
        }

        /// <summary>Whether a character after the first of these has its own x or y.</summary>
        internal bool PlacesInside(int offset, int count) =>
            count > 1 && (Math.Max(_x?.Count ?? 0, _y?.Count ?? 0) > _index + offset + 1 || _parent?.PlacesInside(offset, count) == true);

        internal void Advance(int count) {
            _index += Math.Max(0, count);
            _parent?.Advance(count);
        }

        private bool HasRemainingMultipleValues(IReadOnlyList<double>? values) =>
            values != null && values.Count - _index > 1;

        private bool TryResolve(
            IReadOnlyList<double>? local,
            Func<SvgTextPositioning, IReadOnlyList<double>?> selector,
            out double value) {
            if (local != null && _index < local.Count) {
                value = local[_index];
                return true;
            }
            if (_parent != null) return _parent.TryResolve(selector(_parent), selector, out value);
            value = 0D;
            return false;
        }

        private bool TryResolveRotation(out double value) {
            if (_rotate != null && _rotate.Count > 0) {
                value = _rotate[Math.Min(_index, _rotate.Count - 1)];
                return true;
            }
            if (_parent != null) return _parent.TryResolveRotation(out value);
            value = 0D;
            return false;
        }

        private static IReadOnlyList<double>? ParseLengthList(
            XElement element,
            string name,
            double percentageReference,
            double percentageOrigin,
            double fontSize,
            ref int unsupported) {
            string? text = element.Attribute(name)?.Value;
            if (string.IsNullOrWhiteSpace(text)) return null;
            string[] tokens = text!.Split(new[] { ' ', '\t', '\r', '\n', ',' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0 || tokens.Length > MaximumTextRuns) {
                unsupported++;
                return null;
            }
            var values = new List<double>(tokens.Length);
            foreach (string token in tokens) {
                if (!TryTextPositionLength(token, percentageReference, fontSize, out double value, out bool percentage)) {
                    unsupported++;
                    return null;
                }
                if (percentage) value += percentageOrigin;
                values.Add(value);
            }
            return values.AsReadOnly();
        }

        private static IReadOnlyList<double>? ParseRotationList(XElement element, ref int unsupported) {
            string? text = element.Attribute("rotate")?.Value;
            if (string.IsNullOrWhiteSpace(text)) return null;
            string[] tokens = text!.Split(new[] { ' ', '\t', '\r', '\n', ',' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0 || tokens.Length > MaximumTextRuns) {
                unsupported++;
                return null;
            }
            var values = new List<double>(tokens.Length);
            foreach (string token in tokens) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
                    || double.IsNaN(value) || double.IsInfinity(value)) {
                    unsupported++;
                    return null;
                }
                values.Add(value);
            }
            return values.AsReadOnly();
        }
    }
}
