using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using static OfficeIMO.PowerPoint.PowerPointDrawingValueValidator;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int CustomGeometryDrawing = OfficeXmlNamespaces.DrawingML;
        private const long CustomGeometryCoordinateSize = 100000L;
        internal const int MaximumCustomGeometryCommands = 20000;
        private const int MaximumEvenOddIntersectionSegments = 2048;

        /// <summary>
        /// Adds an editable PowerPoint custom-geometry shape from a shared drawing path or polygon.
        /// The shared descriptor supplies the geometry and basic fill/stroke styling; the supplied
        /// bounds control its size and placement on the slide.
        /// </summary>
        public PowerPointAutoShape AddCustomGeometry(OfficeShape geometry, OfficeLength left, OfficeLength top,
            OfficeLength width, OfficeLength height, string? name = null) {
            ArgumentNullException.ThrowIfNull(geometry);
            long nativeLeft = left.ToEmus();
            long nativeTop = top.ToEmus();
            long nativeWidth = width.ToEmus();
            long nativeHeight = height.ToEmus();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeWidth, nameof(width));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeHeight, nameof(height));
            ValidateCustomGeometryTransformCoordinate(nativeLeft, nameof(left));
            ValidateCustomGeometryTransformCoordinate(nativeTop, nameof(top));
            ValidateCustomGeometryExtent(nativeWidth, nameof(width));
            ValidateCustomGeometryExtent(nativeHeight, nameof(height));
            ValidateCustomGeometryOpacity(geometry.FillOpacity,
                nameof(geometry.FillOpacity));
            ValidateCustomGeometryOpacity(geometry.StrokeOpacity,
                nameof(geometry.StrokeOpacity));

            IReadOnlyList<OfficePathCommand> commands = GetCustomGeometryCommands(geometry);
            if (commands.Count > MaximumCustomGeometryCommands) {
                throw new ArgumentException(
                    $"Custom geometry supports at most {MaximumCustomGeometryCommands} path commands.",
                    nameof(geometry));
            }
            if (geometry.FillColor.HasValue
                && geometry.FillRule == OfficeFillRule.EvenOdd
                && !CanEncodeEvenOddFillAsNonZero(commands)) {
                throw new NotSupportedException(
                    "DrawingML custom geometry cannot faithfully encode the even-odd fill rule. Use a non-zero fill rule, remove the fill, or split the geometry into separate shapes.");
            }
            if (geometry.FillGradient != null
                || geometry.FillRadialGradient != null
                || geometry.StrokeGradient != null
                || geometry.StrokeRadialGradient != null) {
                throw new NotSupportedException(
                    "PowerPoint custom geometry does not yet project shared fill or stroke gradients. Remove the gradients or use a supported solid style.");
            }
            if (geometry.StrokeColor.HasValue) {
                PowerPointShape.ToDrawingLineWidth(geometry.StrokeWidth,
                    nameof(geometry));
            }
            OfficeXmlNode customGeometry = CreateCustomGeometry(PartRef.Root, geometry, commands);
            PowerPointAutoShape result = AddShape(OfficePresetShapeType.Rectangle, left, top, width, height, name);
            OfficeXmlNode properties = result.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr");
            OfficeXmlNode transform = properties.Child(CustomGeometryDrawing, "xfrm");
            if (transform.IsNone) throw new InvalidOperationException("The added shape has no transform.");
            properties.RemoveChildren(CustomGeometryDrawing, "prstGeom");
            properties.InsertBefore(customGeometry, transform.NextNode());
            ApplyCustomGeometryStyle(result, properties, geometry);
            return result;
        }

        // The contours a path draws: each move starts one, and so does drawing on after a close, from the closed
        // contour's start.
        internal static int ContourCount(IReadOnlyList<OfficePathCommand> commands) {
            int contours = 0;
            bool open = false;
            foreach (OfficePathCommand command in commands) {
                if (command.Kind == OfficePathCommandKind.MoveTo) {
                    contours++;
                    open = true;
                } else if (command.Kind == OfficePathCommandKind.Close) {
                    open = false;
                } else if (!open) {
                    contours++;
                    open = true;
                }
            }
            return contours;
        }

        internal static bool CanEncodeEvenOddFillAsNonZero(
            IReadOnlyList<OfficePathCommand> commands) {
            if (ContourCount(commands) != 1) {
                return false;
            }

            List<OfficePoint> points = FlattenContour(commands);
            if (points.Count > 1 && PointsEqual(points[0],
                    points[points.Count - 1])) {
                points.RemoveAt(points.Count - 1);
            }
            if (points.Count < 3 || points.Select(point => (point.X, point.Y))
                    .Distinct().Count() != points.Count) {
                return false;
            }
            if (points.Count > MaximumEvenOddIntersectionSegments) {
                return false;
            }

            double signedArea = 0D;
            for (int index = 0; index < points.Count; index++) {
                OfficePoint current = points[index];
                OfficePoint next = points[(index + 1) % points.Count];
                signedArea += current.X * next.Y - next.X * current.Y;
            }
            if (Math.Abs(signedArea) <= 1E-9D) return false;

            for (int first = 0; first < points.Count; first++) {
                int firstNext = (first + 1) % points.Count;
                for (int second = first + 1; second < points.Count; second++) {
                    int secondNext = (second + 1) % points.Count;
                    if (first == second || firstNext == second
                        || secondNext == first) continue;
                    if (SegmentsIntersect(points[first], points[firstNext],
                            points[second], points[secondNext])) return false;
                }
            }
            return true;
        }

        // A single contour as points, with each curve split into short lines, so the fill-rule check covers
        // curved outlines too. A curve that crosses another part of the contour also crosses it once flattened.
        internal static List<OfficePoint> FlattenContour(IReadOnlyList<OfficePathCommand> commands) {
            const int CurveSteps = 8;
            var points = new List<OfficePoint>();
            OfficePoint current = default;
            foreach (OfficePathCommand command in commands) {
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo:
                    case OfficePathCommandKind.LineTo:
                        current = command.Point;
                        points.Add(current);
                        break;
                    case OfficePathCommandKind.QuadraticBezierTo:
                    case OfficePathCommandKind.CubicBezierTo:
                        OfficePoint start = current;
                        for (int step = 1; step <= CurveSteps; step++) {
                            double t = step / (double)CurveSteps, u = 1D - t;
                            points.Add(command.Kind == OfficePathCommandKind.QuadraticBezierTo
                                ? new OfficePoint(u * u * start.X + 2D * u * t * command.ControlPoint1.X + t * t * command.Point.X,
                                    u * u * start.Y + 2D * u * t * command.ControlPoint1.Y + t * t * command.Point.Y)
                                : new OfficePoint(
                                    u * u * u * start.X + 3D * u * u * t * command.ControlPoint1.X + 3D * u * t * t * command.ControlPoint2.X + t * t * t * command.Point.X,
                                    u * u * u * start.Y + 3D * u * u * t * command.ControlPoint1.Y + 3D * u * t * t * command.ControlPoint2.Y + t * t * t * command.Point.Y));
                        }
                        current = command.Point;
                        break;
                }
            }
            return points;
        }

        private static bool SegmentsIntersect(OfficePoint firstStart,
            OfficePoint firstEnd, OfficePoint secondStart,
            OfficePoint secondEnd) {
            double firstSide = Cross(firstStart, firstEnd, secondStart);
            double secondSide = Cross(firstStart, firstEnd, secondEnd);
            double thirdSide = Cross(secondStart, secondEnd, firstStart);
            double fourthSide = Cross(secondStart, secondEnd, firstEnd);
            const double epsilon = 1E-9D;
            if (Math.Abs(firstSide) <= epsilon && IsOnSegment(firstStart,
                    firstEnd, secondStart, epsilon)) return true;
            if (Math.Abs(secondSide) <= epsilon && IsOnSegment(firstStart,
                    firstEnd, secondEnd, epsilon)) return true;
            if (Math.Abs(thirdSide) <= epsilon && IsOnSegment(secondStart,
                    secondEnd, firstStart, epsilon)) return true;
            if (Math.Abs(fourthSide) <= epsilon && IsOnSegment(secondStart,
                    secondEnd, firstEnd, epsilon)) return true;
            return (firstSide > 0D) != (secondSide > 0D)
                && (thirdSide > 0D) != (fourthSide > 0D);
        }

        private static bool IsOnSegment(OfficePoint start, OfficePoint end,
            OfficePoint point, double epsilon) => point.X
                >= Math.Min(start.X, end.X) - epsilon
                && point.X <= Math.Max(start.X, end.X) + epsilon
                && point.Y >= Math.Min(start.Y, end.Y) - epsilon
                && point.Y <= Math.Max(start.Y, end.Y) + epsilon;

        private static double Cross(OfficePoint start, OfficePoint end,
            OfficePoint point) => (end.X - start.X) * (point.Y - start.Y)
                - (end.Y - start.Y) * (point.X - start.X);

        private static bool PointsEqual(OfficePoint first,
            OfficePoint second) => first.X.Equals(second.X)
                && first.Y.Equals(second.Y);

        internal static IReadOnlyList<OfficePathCommand> GetCustomGeometryCommands(OfficeShape geometry) {
            if (geometry.Width <= 0 || geometry.Height <= 0 ||
                double.IsNaN(geometry.Width) || double.IsInfinity(geometry.Width) ||
                double.IsNaN(geometry.Height) || double.IsInfinity(geometry.Height)) {
                throw new ArgumentException(
                    "Custom geometry requires finite positive source dimensions.", nameof(geometry));
            }

            if (geometry.Kind == OfficeShapeKind.Path) {
                if (geometry.PathCommands.Count == 0) {
                    throw new ArgumentException("Custom path geometry has no commands.", nameof(geometry));
                }
                return geometry.PathCommands;
            }

            if (geometry.Kind == OfficeShapeKind.Polygon) {
                if (geometry.Points.Count < 3) {
                    throw new ArgumentException(
                        "Custom polygon geometry requires at least three points.", nameof(geometry));
                }
                var commands = new List<OfficePathCommand>(geometry.Points.Count + 2) {
                    OfficePathCommand.MoveTo(geometry.Points[0])
                };
                for (int index = 1; index < geometry.Points.Count; index++) {
                    commands.Add(OfficePathCommand.LineTo(geometry.Points[index]));
                }
                commands.Add(OfficePathCommand.Close());
                return commands;
            }

            throw new ArgumentException(
                "Custom geometry accepts shared path or polygon descriptors.", nameof(geometry));
        }

        internal static OfficeXmlNode CreateCustomGeometry(OfficeXmlNode owner, OfficeShape geometry,
            IReadOnlyList<OfficePathCommand> commands) {
            OfficeXmlNode custom = owner.CreateElement(CustomGeometryDrawing, "custGeom");
            AppendGeometryChild(custom, "avLst");
            AppendGeometryPath(AppendGeometryChild(custom, "pathLst"), geometry, commands);
            return custom;
        }

        /// <summary>Replaces the preset outline of a shape with paths in points from the corner of its frame.</summary>
        internal static void SetCustomGeometry(PowerPointShape target, double width, double height,
            IReadOnlyList<(IReadOnlyList<OfficePathCommand> Commands, bool Filled, bool Stroked)> paths) {
            SetCustomGeometry(target.ShapePropertiesElement(create: true), width, height, paths);
            target.OwnerPartRef.MarkEdited();
        }

        /// <summary>
        /// Replaces the outline in shape properties with paths in points from the corner of the frame. <paramref name="textArea"/> is
        /// where the text goes, as shares of the frame, or null for the whole frame.
        /// </summary>
        internal static void SetCustomGeometry(OfficeXmlNode properties, double width, double height,
            IReadOnlyList<(IReadOnlyList<OfficePathCommand> Commands, bool Filled, bool Stroked)> paths,
            (double Left, double Top, double Right, double Bottom)? textArea = null) {
            var frame = OfficeShape.Rectangle(width, height);
            OfficeXmlNode custom = properties.CreateElement(CustomGeometryDrawing, "custGeom");
            AppendGeometryChild(custom, "avLst");
            if (textArea is { } area) {
                // Guides keep the area in proportion when the shape is resized.
                OfficeXmlNode guides = AppendGeometryChild(custom, "gdLst");
                AddShare("textLeft", "w", area.Left);
                AddShare("textTop", "h", area.Top);
                AddShare("textRight", "w", area.Right);
                AddShare("textBottom", "h", area.Bottom);
                OfficeXmlNode rectangle = AppendGeometryChild(custom, "rect");
                rectangle.SetAttribute("l", "textLeft");
                rectangle.SetAttribute("t", "textTop");
                rectangle.SetAttribute("r", "textRight");
                rectangle.SetAttribute("b", "textBottom");

                void AddShare(string name, string size, double share) {
                    OfficeXmlNode guide = AppendGeometryChild(guides, "gd");
                    guide.SetAttribute("name", name);
                    guide.SetAttribute("fmla", "*/ " + size + " " + ((long)Math.Round(share * 1000000D)).ToString(CultureInfo.InvariantCulture) + " 1000000");
                }
            }
            OfficeXmlNode list = AppendGeometryChild(custom, "pathLst");
            foreach ((IReadOnlyList<OfficePathCommand> commands, bool filled, bool stroked) in paths) {
                OfficeXmlNode path = AppendGeometryPath(list, frame, commands);
                if (!filled) path.SetAttribute("fill", "none");
                if (!stroked) path.SetBooleanAttribute("stroke", false);
            }
            OfficeXmlNode transform = properties.Child(CustomGeometryDrawing, "xfrm");
            properties.RemoveChildren(CustomGeometryDrawing, "prstGeom");
            properties.InsertBefore(custom, transform.NextNode());
        }

        private static OfficeXmlNode AppendGeometryPath(OfficeXmlNode list, OfficeShape geometry, IReadOnlyList<OfficePathCommand> commands) {
            OfficeXmlNode path = AppendGeometryChild(list, "path");
            path.SetInt64Attribute("w", CustomGeometryCoordinateSize);
            path.SetInt64Attribute("h", CustomGeometryCoordinateSize);
            foreach (OfficePathCommand command in commands) {
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo:
                        AppendGeometryPoint(AppendGeometryChild(path, "moveTo"), command.Point, geometry);
                        break;
                    case OfficePathCommandKind.LineTo:
                        AppendGeometryPoint(AppendGeometryChild(path, "lnTo"), command.Point, geometry);
                        break;
                    case OfficePathCommandKind.QuadraticBezierTo:
                        OfficeXmlNode quadratic = AppendGeometryChild(path, "quadBezTo");
                        AppendGeometryPoint(quadratic, command.ControlPoint1, geometry);
                        AppendGeometryPoint(quadratic, command.Point, geometry);
                        break;
                    case OfficePathCommandKind.CubicBezierTo:
                        OfficeXmlNode cubic = AppendGeometryChild(path, "cubicBezTo");
                        AppendGeometryPoint(cubic, command.ControlPoint1, geometry);
                        AppendGeometryPoint(cubic, command.ControlPoint2, geometry);
                        AppendGeometryPoint(cubic, command.Point, geometry);
                        break;
                    case OfficePathCommandKind.Close:
                        AppendGeometryChild(path, "close");
                        break;
                    default:
                        throw new ArgumentException(
                            "The shared path contains an unsupported command.", nameof(geometry));
                }
            }

            return path;
        }

        private static OfficeXmlNode AppendGeometryChild(OfficeXmlNode parent, string localName) =>
            parent.Append(parent.CreateElement(CustomGeometryDrawing, localName));

        private static void AppendGeometryPoint(OfficeXmlNode command, OfficePoint point, OfficeShape geometry) {
            OfficeXmlNode element = AppendGeometryChild(command, "pt");
            element.SetAttribute("x", ScaleCustomGeometryCoordinate(point.X, geometry.Width));
            element.SetAttribute("y", ScaleCustomGeometryCoordinate(point.Y, geometry.Height));
        }

        private static string ScaleCustomGeometryCoordinate(double value, double sourceSize) {
            double normalized = value / sourceSize
                * CustomGeometryCoordinateSize;
            double rounded = Math.Round(normalized,
                MidpointRounding.AwayFromZero);
            if (double.IsNaN(rounded) || double.IsInfinity(rounded)
                || rounded < MinimumDrawingCoordinate
                || rounded > MaximumDrawingCoordinate) {
                throw new ArgumentException(
                    "The shared path contains a coordinate that cannot be represented by DrawingML.");
            }
            long scaled = checked((long)rounded);
            return scaled.ToString(CultureInfo.InvariantCulture);
        }

        private static void ApplyCustomGeometryStyle(PowerPointAutoShape result,
            OfficeXmlNode properties, OfficeShape geometry) {
            properties.RemoveChildren(CustomGeometryDrawing, "solidFill");
            properties.RemoveChildren(CustomGeometryDrawing, "noFill");
            if (geometry.FillColor is OfficeColor fill) {
                result.FillColor = fill;
                double fillOpacity = CombineOpacity(fill.A, geometry.FillOpacity);
                if (fillOpacity < 1D) result.SetFillOpacity(fillOpacity);
            } else {
                OfficeXmlNode custom = properties.Child(CustomGeometryDrawing, "custGeom");
                if (custom.IsNone) throw new InvalidOperationException("The added shape has no custom geometry.");
                properties.InsertBefore(properties.CreateElement(CustomGeometryDrawing, "noFill"), custom.NextNode());
            }

            result.StrokeColor = geometry.StrokeColor;
            if (geometry.StrokeColor is not OfficeColor stroke) return;
            result.StrokeWidth = OfficeLength.Emus(PowerPointShape.ToDrawingLineWidth(geometry.StrokeWidth, nameof(geometry.StrokeWidth)));
            result.StrokeDashStyle = geometry.StrokeDashStyle;
            double combinedOpacity = CombineOpacity(stroke.A, geometry.StrokeOpacity);
            if (combinedOpacity < 1D) result.SetOutlineOpacity(combinedOpacity);
            // Theme resolution can rebind the shape's element while applying its colors, so the outline is read now.
            OfficeXmlNode outline = result.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr")
                .Child(CustomGeometryDrawing, "ln");
            if (outline.IsNone) throw new InvalidOperationException("The added shape has no outline.");
            ApplyCustomGeometryLineCapAndJoin(outline, geometry);
            ApplyCustomGeometryLineMarkers(outline, geometry);
            result.OwnerPartRef.MarkEdited();
        }

        internal static void ApplyCustomGeometryLineCapAndJoin(OfficeXmlNode outline, OfficeShape geometry) {
            outline.SetAttribute("cap", geometry.StrokeLineCap switch {
                OfficeStrokeLineCap.Round => "rnd",
                OfficeStrokeLineCap.Square => "sq",
                OfficeStrokeLineCap.Butt => "flat",
                _ => null
            });
            outline.RemoveChildren(CustomGeometryDrawing, "round");
            outline.RemoveChildren(CustomGeometryDrawing, "bevel");
            outline.RemoveChildren(CustomGeometryDrawing, "miter");
            string? join = geometry.StrokeLineJoin switch {
                OfficeStrokeLineJoin.Round => "round",
                OfficeStrokeLineJoin.Bevel => "bevel",
                OfficeStrokeLineJoin.Miter => "miter",
                _ => null
            };
            if (join != null) AppendGeometryChild(outline, join);
        }

        private static void ApplyCustomGeometryLineMarkers(OfficeXmlNode outline, OfficeShape geometry) {
            outline.RemoveChildren(CustomGeometryDrawing, "headEnd");
            outline.RemoveChildren(CustomGeometryDrawing, "tailEnd");
            if (geometry.StrokeStartMarker != null) {
                WriteCustomGeometryLineEnd(AppendGeometryChild(outline, "headEnd"), geometry.StrokeStartMarker, geometry.StrokeWidth);
            }
            if (geometry.StrokeEndMarker != null) {
                WriteCustomGeometryLineEnd(AppendGeometryChild(outline, "tailEnd"), geometry.StrokeEndMarker, geometry.StrokeWidth);
            }
        }

        private static void WriteCustomGeometryLineEnd(OfficeXmlNode end, OfficeLineMarker marker, double strokeWidth) {
            double width = marker.Width / Math.Max(strokeWidth, 0.01D);
            double length = marker.Length / Math.Max(strokeWidth, 0.01D);
            end.SetAttribute("type", marker.Kind switch {
                OfficeLineMarkerKind.Triangle => "triangle",
                OfficeLineMarkerKind.Stealth => "stealth",
                OfficeLineMarkerKind.Diamond => "diamond",
                OfficeLineMarkerKind.Oval => "oval",
                OfficeLineMarkerKind.Arrow => "arrow",
                _ => "none"
            });
            end.SetAttribute("w", width < 3.75D ? "sm" : width > 5.25D ? "lg" : "med");
            end.SetAttribute("len", length < 5D ? "sm" : length > 7D ? "lg" : "med");
        }

        private static double CombineOpacity(byte colorAlpha,
            double? declaredOpacity) {
            double opacity = declaredOpacity ?? 1D;
            double clampedOpacity = opacity < 0D ? 0D
                : opacity > 1D ? 1D
                : opacity;
            return colorAlpha / (double)byte.MaxValue * clampedOpacity;
        }

        private static void ValidateCustomGeometryOpacity(double? opacity,
            string propertyName) {
            if (opacity.HasValue && (double.IsNaN(opacity.Value)
                    || double.IsInfinity(opacity.Value)
                    || opacity.Value < 0D || opacity.Value > 1D)) {
                throw new ArgumentException(
                    $"Custom geometry {propertyName} must be finite and between 0 and 1.",
                    "geometry");
            }
        }

        private static void ValidateCustomGeometryTransformCoordinate(long value,
            string parameterName) {
            PowerPointDrawingValueValidator.ValidateCoordinate(value,
                parameterName, "Custom geometry coordinates");
        }

        private static void ValidateCustomGeometryExtent(long value,
            string parameterName) {
            if (value > MaximumDrawingCoordinate) {
                throw new ArgumentOutOfRangeException(parameterName,
                    $"Custom geometry extents must not exceed {MaximumDrawingCoordinate} EMUs.");
            }
        }
    }
}
