using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>Reads the outline of a DrawingML shape: its freeform paths, or the adjustments of its preset.</summary>
    internal static class OfficeDrawingGeometryReader {
        private const int D = OfficeXmlNamespaces.DrawingML;
        private const double DrawingMlAngleUnitsPerDegree = 60000D;

        /// <summary>The adjustment values of a preset (<c>a:avLst</c>) by name.</summary>
        internal static IReadOnlyDictionary<string, long> ReadAdjustmentValues(OfficeXmlNode list) {
            var values = new Dictionary<string, long>(StringComparer.Ordinal);
            foreach (OfficeXmlNode guide in list.Children(D, "gd")) {
                if (guide.Attribute("name") is { Length: > 0 } name && TryParseGuideValue(guide.Attribute("fmla"), out long value)) values[name] = value;
            }
            return values;
        }

        private static bool TryParseGuideValue(string? formula, out long value) {
            value = 0;
            string text = formula?.Trim() ?? string.Empty;
            return text.StartsWith("val ", StringComparison.Ordinal)
                && long.TryParse(text.Substring(4).Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        /// <summary>Resolves the paths of a freeform shape, with their fill tones, and the area of its text.</summary>
        internal static bool TryCreateCustomGeometry(OfficeXmlNode customGeometry, double width, double height, double scaleX, double scaleY,
            out OfficePresetGeometry? geometry) {
            geometry = null;
            var parts = new List<OfficePresetPart>();
            var all = new List<OfficePathCommand>();
            // A path without a size of its own is in the lengths of the shape before groups stretch it.
            long ownWidth = Math.Max(1L, (long)Math.Round(width / (OfficeLength.Emus(1L).ToPoints() * scaleX))), ownHeight = Math.Max(1L, (long)Math.Round(height / (OfficeLength.Emus(1L).ToPoints() * scaleY)));
            foreach (OfficeXmlNode path in customGeometry.Child(D, "pathLst").Children(D, "path")) {
                OfficePresetPartFill fill;
                switch (path.Attribute("fill")) {
                    case null or "norm": fill = OfficePresetPartFill.Normal; break;
                    case "none": fill = OfficePresetPartFill.None; break;
                    case "lighten": fill = OfficePresetPartFill.Lighter; break;
                    case "lightenLess": fill = OfficePresetPartFill.Light; break;
                    case "darken": fill = OfficePresetPartFill.Darker; break;
                    case "darkenLess": fill = OfficePresetPartFill.Dark; break;
                    default: return false;
                }
                var commands = new List<OfficePathCommand>();
                if (!TryAppendCustomGeometryPath(customGeometry, path, width, height, ownWidth, ownHeight, commands)) return false;
                try {
                    OfficeShape shape = OfficeShape.Path(width, height, commands);
                    shape.FillRule = OfficeFillRule.NonZero;
                    parts.Add(new OfficePresetPart(shape, fill, path.BooleanAttribute("stroke") != false));
                } catch (ArgumentException) {
                    return false;
                }
                all.AddRange(commands);
            }
            if (parts.Count == 0) return false;
            geometry = new OfficePresetGeometry(parts.Count == 1 ? parts[0].Shape : OfficeShape.Path(width, height, all), parts,
                ResolveCustomTextArea(customGeometry, width, height, scaleX, scaleY));
            return true;
        }

        /// <summary>The text rectangle of a freeform shape. Its guides are lengths in the size the shape has before groups stretch it.</summary>
        private static (double X, double Y, double Width, double Height) ResolveCustomTextArea(OfficeXmlNode customGeometry, double width, double height, double scaleX, double scaleY) {
            OfficeXmlNode rectangle = customGeometry.Child(D, "rect");
            double unitX = OfficeLength.Emus(1L).ToPoints() * scaleX, unitY = OfficeLength.Emus(1L).ToPoints() * scaleY;
            if (!rectangle.IsNone && TryCreateCustomGeometryGuideContext(customGeometry, (long)Math.Round(width / unitX), (long)Math.Round(height / unitY), out Dictionary<string, double>? guides)
                && TryResolveCustomGeometryCoordinate(rectangle.Attribute("l"), guides!, out double left) && TryResolveCustomGeometryCoordinate(rectangle.Attribute("t"), guides!, out double top)
                && TryResolveCustomGeometryCoordinate(rectangle.Attribute("r"), guides!, out double right) && TryResolveCustomGeometryCoordinate(rectangle.Attribute("b"), guides!, out double bottom)
                && right > left && bottom > top) return (left * unitX, top * unitY, (right - left) * unitX, (bottom - top) * unitY);
            return (0D, 0D, width, height);
        }

        private static bool TryAppendCustomGeometryPath(OfficeXmlNode customGeometry, OfficeXmlNode path, double width, double height, long ownWidth, long ownHeight, List<OfficePathCommand> commands) {
            long coordinateWidth = path.Int64Attribute("w") is { } givenWidth and not 0L ? givenWidth : ownWidth;
            long coordinateHeight = path.Int64Attribute("h") is { } givenHeight and not 0L ? givenHeight : ownHeight;
            if (coordinateWidth <= 0L || coordinateHeight <= 0L) {
                return false;
            }

            if (!TryCreateCustomGeometryGuideContext(customGeometry, coordinateWidth, coordinateHeight, out Dictionary<string, double>? guides) || guides == null) {
                return false;
            }

            double scaleX = width / coordinateWidth;
            double scaleY = height / coordinateHeight;
            bool hasMove = false;
            bool hasDraw = false;
            OfficePoint currentPoint = default;
            OfficePoint currentSubpathStart = default;

            foreach (OfficeXmlNode child in path.Children()) {
                string command = child.NamespaceId == D ? child.LocalName : string.Empty;
                if (command == "moveTo") {
                    if (!TryGetCustomGeometryPoint(child.Child(D, "pt"), scaleX, scaleY, guides, out OfficePoint point)) {
                        return false;
                    }

                    commands.Add(OfficePathCommand.MoveTo(point));
                    currentPoint = point;
                    currentSubpathStart = point;
                    hasMove = true;
                } else if (command == "lnTo") {
                    if (!hasMove || !TryGetCustomGeometryPoint(child.Child(D, "pt"), scaleX, scaleY, guides, out OfficePoint point)) {
                        return false;
                    }

                    commands.Add(OfficePathCommand.LineTo(point));
                    currentPoint = point;
                    hasDraw = true;
                } else if (command == "quadBezTo") {
                    if (!hasMove || !TryGetCustomGeometryPoints(child, 2, scaleX, scaleY, guides, out List<OfficePoint>? points)) {
                        return false;
                    }

                    commands.Add(OfficePathCommand.QuadraticBezierTo(points![0], points[1]));
                    currentPoint = points[1];
                    hasDraw = true;
                } else if (command == "cubicBezTo") {
                    if (!hasMove || !TryGetCustomGeometryPoints(child, 3, scaleX, scaleY, guides, out List<OfficePoint>? points)) {
                        return false;
                    }

                    commands.Add(OfficePathCommand.CubicBezierTo(points![0], points[1], points[2]));
                    currentPoint = points[2];
                    hasDraw = true;
                } else if (command == "arcTo") {
                    if (!hasMove || !TryCreateCustomGeometryArcCommands(child, currentPoint, scaleX, scaleY, guides, out List<OfficePathCommand>? arcCommands)) {
                        return false;
                    }

                    List<OfficePathCommand> resolvedArcCommands = arcCommands!;
                    commands.AddRange(resolvedArcCommands);
                    currentPoint = resolvedArcCommands[resolvedArcCommands.Count - 1].Point;
                    hasDraw = true;
                } else if (command == "close") {
                    if (!hasMove || !hasDraw) {
                        return false;
                    }

                    commands.Add(OfficePathCommand.Close());
                    currentPoint = currentSubpathStart;
                } else {
                    return false;
                }
            }

            return hasMove && hasDraw;
        }

        private static bool TryCreateCustomGeometryArcCommands(OfficeXmlNode arcTo, OfficePoint currentPoint, double scaleX, double scaleY, Dictionary<string, double> guides, out List<OfficePathCommand>? commands) {
            commands = null;
            if (!TryResolveCustomGeometryCoordinate(arcTo.Attribute("wR"), guides, out double widthRadius) ||
                !TryResolveCustomGeometryCoordinate(arcTo.Attribute("hR"), guides, out double heightRadius) ||
                !TryResolveCustomGeometryCoordinate(arcTo.Attribute("stAng"), guides, out double startAngle) ||
                !TryResolveCustomGeometryCoordinate(arcTo.Attribute("swAng"), guides, out double swingAngle)) {
                return false;
            }

            double scaledRadiusX = widthRadius * scaleX;
            double scaledRadiusY = heightRadius * scaleY;
            if (scaledRadiusX <= 0D || scaledRadiusY <= 0D) {
                return false;
            }

            double startRadians = OfficeGeometry.DegreesToRadians(startAngle / DrawingMlAngleUnitsPerDegree);
            double sweepRadians = OfficeGeometry.DegreesToRadians(swingAngle / DrawingMlAngleUnitsPerDegree);
            try {
                commands = OfficeGeometry.CreateEllipticalArcCubicBezierCommands(currentPoint, scaledRadiusX, scaledRadiusY, startRadians, sweepRadians);
            } catch (ArgumentOutOfRangeException) {
                commands = null;
                return false;
            }

            return commands.Count > 0;
        }

        private static bool TryGetCustomGeometryPoints(OfficeXmlNode element, int expectedCount, double scaleX, double scaleY, Dictionary<string, double> guides, out List<OfficePoint>? points) {
            points = new List<OfficePoint>(expectedCount);
            foreach (OfficeXmlNode point in element.Children(D, "pt")) {
                if (!TryGetCustomGeometryPoint(point, scaleX, scaleY, guides, out OfficePoint officePoint)) {
                    points = null;
                    return false;
                }

                points.Add(officePoint);
            }

            if (points.Count != expectedCount) {
                points = null;
                return false;
            }

            return true;
        }

        private static bool TryGetCustomGeometryPoint(OfficeXmlNode point, double scaleX, double scaleY, Dictionary<string, double> guides, out OfficePoint officePoint) {
            officePoint = default;
            if (point.IsNone ||
                !TryResolveCustomGeometryCoordinate(point.Attribute("x"), guides, out double x) ||
                !TryResolveCustomGeometryCoordinate(point.Attribute("y"), guides, out double y)) {
                return false;
            }

            officePoint = new OfficePoint(x * scaleX, y * scaleY);
            return true;
        }

        private static bool TryCreateCustomGeometryGuideContext(OfficeXmlNode customGeometry, long coordinateWidth, long coordinateHeight, out Dictionary<string, double>? guides) {
            guides = new Dictionary<string, double>(StringComparer.Ordinal) {
                ["l"] = 0D,
                ["t"] = 0D,
                ["r"] = coordinateWidth,
                ["b"] = coordinateHeight,
                ["w"] = coordinateWidth,
                ["h"] = coordinateHeight,
                ["hc"] = coordinateWidth / 2D,
                ["vc"] = coordinateHeight / 2D,
                ["wd2"] = coordinateWidth / 2D,
                ["wd3"] = coordinateWidth / 3D,
                ["wd4"] = coordinateWidth / 4D,
                ["wd5"] = coordinateWidth / 5D,
                ["wd6"] = coordinateWidth / 6D,
                ["wd8"] = coordinateWidth / 8D,
                ["wd10"] = coordinateWidth / 10D,
                ["hd2"] = coordinateHeight / 2D,
                ["hd3"] = coordinateHeight / 3D,
                ["hd4"] = coordinateHeight / 4D,
                ["hd5"] = coordinateHeight / 5D,
                ["hd6"] = coordinateHeight / 6D,
                ["hd8"] = coordinateHeight / 8D,
                ["hd10"] = coordinateHeight / 10D
            };
            double shortSide = Math.Min(coordinateWidth, coordinateHeight);
            guides["ss"] = shortSide;
            guides["ls"] = Math.Max(coordinateWidth, coordinateHeight);
            guides["ssd2"] = shortSide / 2D;
            guides["ssd4"] = shortSide / 4D;
            guides["ssd6"] = shortSide / 6D;
            guides["ssd8"] = shortSide / 8D;
            guides["ssd16"] = shortSide / 16D;
            guides["ssd32"] = shortSide / 32D;

            if (!TryEvaluateCustomGeometryGuideList(customGeometry.Child(D, "avLst"), guides) ||
                !TryEvaluateCustomGeometryGuideList(customGeometry.Child(D, "gdLst"), guides)) {
                guides = null;
                return false;
            }

            return true;
        }

        private static bool TryEvaluateCustomGeometryGuideList(OfficeXmlNode guideList, Dictionary<string, double> guides) {
            if (guideList.IsNone) {
                return true;
            }

            foreach (OfficeXmlNode guide in guideList.Children(D, "gd")) {
                string? name = guide.Attribute("name");
                string? formula = guide.Attribute("fmla");
                if (string.IsNullOrWhiteSpace(name) ||
                    string.IsNullOrWhiteSpace(formula) ||
                    !TryEvaluateCustomGeometryGuideFormula(formula!, guides, out double value)) {
                    return false;
                }

                guides[name!] = value;
            }

            return true;
        }

        private static bool TryEvaluateCustomGeometryGuideFormula(string formula, Dictionary<string, double> guides, out double value) {
            value = 0D;
            string[] parts = formula.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) {
                return false;
            }

            switch (parts[0]) {
                case "val":
                    return parts.Length == 2 && TryResolveCustomGeometryCoordinate(parts[1], guides, out value);
                case "+-":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double addend1) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double addend2) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double subtractend)) {
                        value = addend1 + addend2 - subtractend;
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "+/":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double dividend1) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double dividend2) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double divisor) &&
                        Math.Abs(divisor) > double.Epsilon) {
                        value = (dividend1 + dividend2) / divisor;
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "*/":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double multiplicand) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double multiplier) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double denominator) &&
                        Math.Abs(denominator) > double.Epsilon) {
                        value = multiplicand * multiplier / denominator;
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "min":
                    if (parts.Length == 3 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double min1) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double min2)) {
                        value = Math.Min(min1, min2);
                        return true;
                    }

                    return false;
                case "max":
                    if (parts.Length == 3 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double max1) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double max2)) {
                        value = Math.Max(max1, max2);
                        return true;
                    }

                    return false;
                case "abs":
                    if (parts.Length == 2 && TryResolveCustomGeometryCoordinate(parts[1], guides, out double absolute)) {
                        value = Math.Abs(absolute);
                        return true;
                    }

                    return false;
                case "sqrt":
                    if (parts.Length == 2 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double squareRoot) &&
                        squareRoot >= 0D) {
                        value = Math.Sqrt(squareRoot);
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "sin":
                    if (parts.Length == 3 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double sineMagnitude) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double sineAngle)) {
                        value = sineMagnitude * Math.Sin(ConvertCustomGeometryAngleToRadians(sineAngle));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "cos":
                    if (parts.Length == 3 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double cosineMagnitude) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double cosineAngle)) {
                        value = cosineMagnitude * Math.Cos(ConvertCustomGeometryAngleToRadians(cosineAngle));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "tan":
                    if (parts.Length == 3 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double tangentMagnitude) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double tangentAngle)) {
                        value = tangentMagnitude * Math.Tan(ConvertCustomGeometryAngleToRadians(tangentAngle));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "mod":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double modulusX) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double modulusY) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double modulusZ)) {
                        value = Math.Sqrt((modulusX * modulusX) + (modulusY * modulusY) + (modulusZ * modulusZ));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "at2":
                    if (parts.Length == 3 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double arcTangentX) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double arcTangentY)) {
                        value = ConvertRadiansToCustomGeometryAngle(Math.Atan2(arcTangentY, arcTangentX));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "cat2":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double cosineAtanMagnitude) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double cosineAtanX) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double cosineAtanY)) {
                        value = cosineAtanMagnitude * Math.Cos(Math.Atan2(cosineAtanY, cosineAtanX));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "sat2":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double sineAtanMagnitude) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double sineAtanX) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double sineAtanY)) {
                        value = sineAtanMagnitude * Math.Sin(Math.Atan2(sineAtanY, sineAtanX));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "pin":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double low) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double current) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double high)) {
                        value = Math.Max(low, Math.Min(current, high));
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                case "?:":
                    if (parts.Length == 4 &&
                        TryResolveCustomGeometryCoordinate(parts[1], guides, out double condition) &&
                        TryResolveCustomGeometryCoordinate(parts[2], guides, out double trueValue) &&
                        TryResolveCustomGeometryCoordinate(parts[3], guides, out double falseValue)) {
                        value = condition > 0D ? trueValue : falseValue;
                        return IsFiniteCustomGeometryValue(value);
                    }

                    return false;
                default:
                    return false;
            }
        }

        private static bool TryResolveCustomGeometryCoordinate(string? value, Dictionary<string, double> guides, out double coordinate) {
            if (TryParseCustomGeometryCoordinate(value, out coordinate)) {
                return true;
            }

            return !string.IsNullOrWhiteSpace(value) && guides.TryGetValue(value!, out coordinate);
        }

        private static bool TryParseCustomGeometryCoordinate(string? value, out double coordinate) {
            coordinate = 0D;
            return !string.IsNullOrWhiteSpace(value) &&
                OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out coordinate) &&
                !double.IsNaN(coordinate) &&
                !double.IsInfinity(coordinate);
        }

        private static double ConvertCustomGeometryAngleToRadians(double angle) =>
            OfficeGeometry.DegreesToRadians(angle / DrawingMlAngleUnitsPerDegree);

        private static double ConvertRadiansToCustomGeometryAngle(double radians) =>
            radians * 180D / Math.PI * DrawingMlAngleUnitsPerDegree;

        private static bool IsFiniteCustomGeometryValue(double value) =>
            !double.IsNaN(value) && !double.IsInfinity(value);
    }
}
