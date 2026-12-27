using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    internal sealed class VisioShapeGeometryPath {
        internal VisioShapeGeometryPath(List<(double X, double Y)> points, bool noFill, bool noLine, bool isClosed,
            IReadOnlyList<VisioGeometrySegment>? segments = null, bool hasFlattenedCurves = false) {
            Points = points;
            Segments = segments;
            HasFlattenedCurves = hasFlattenedCurves;
            NoFill = noFill;
            NoLine = noLine;
            IsClosed = isClosed;
        }

        internal List<(double X, double Y)> Points { get; }

        /// <summary>Exact line and cubic segments, starting with the move point, when the outline contains curves; otherwise null.</summary>
        internal IReadOnlyList<VisioGeometrySegment>? Segments { get; }

        /// <summary>The outline as lines, with its curves divided finely enough for the given pixels per drawing unit.</summary>
        internal List<(double X, double Y)> Flatten(double density) {
            if (Segments is not { Count: > 1 } segments || !(density > 0D)) return Points;
            var points = new List<(double X, double Y)> { segments[0].End };
            for (int i = 1; i < segments.Count; i++) {
                (double X, double Y) start = points[points.Count - 1];
                VisioGeometrySegment segment = segments[i];
                if (!segment.IsCubic) { points.Add(segment.End); continue; }
                double length = OfficeGeometry.Distance(start, segment.Control1) + OfficeGeometry.Distance(segment.Control1, segment.Control2) +
                    OfficeGeometry.Distance(segment.Control2, segment.End);
                int steps = (int)Math.Max(4D, Math.Min(64D, Math.Ceiling(Math.Sqrt(length * density))));
                points.AddRange(OfficeGeometry.CreateCubicBezierPoints(start, segment.Control1, segment.Control2, segment.End, steps));
            }
            return points;
        }

        /// <summary>Whether spline or NURBS rows are represented only by flattened points.</summary>
        internal bool HasFlattenedCurves { get; }

        internal bool NoFill { get; }

        internal bool NoLine { get; }

        /// <summary>Whether the native outline joins its endpoints, independently of implicit fill closure.</summary>
        internal bool IsClosed { get; }

        /// <summary>Whether the contour participates in the shape's fill, including open outlines. The outlines of all
        /// Geometry sections share one even-odd fill, so where two overlap there is a hole, as in Visio's Donut.</summary>
        internal bool CanFill => !NoFill && Points.Count >= 3;
    }


    internal static partial class VisioShapeGeometry {
        private const int ArcSegmentCount = 16;

        /// <summary>Selects a referenced child blueprint's primitive without changing the root master's identity.</summary>
        internal static string? ResolvePrimitiveName(VisioShape shape, string? fallbackName) {
            VisioShape? childDefinition = GetReferencedMasterChild(shape);
            return childDefinition?.NameU ?? childDefinition?.Name ?? fallbackName;
        }

        private static VisioShape? GetReferencedMasterChild(VisioShape shape) =>
            shape.Master != null && shape.MasterShape != null && !ReferenceEquals(shape.MasterShape, shape.Master.Shape)
                ? shape.MasterShape
                : null;

        internal static string ResolveRenderKind(VisioShape shape) {
            string kind = NormalizeKind(ResolvePrimitiveName(shape, shape.MasterNameU ?? shape.NameU ?? shape.Name) ?? string.Empty);
            if (IsSemanticTerminatorShape(shape, kind)) {
                return "terminator";
            }

            if (IsSemanticDocumentShape(shape, kind)) {
                return "document";
            }

            if (IsSemanticDatabaseShape(shape, kind)) {
                return "database";
            }

            return kind;
        }

        internal static bool TryGetRenderClosedPaths(VisioShape shape, VisioInheritedGeometryBudget budget, out List<VisioShapeGeometryPath> paths) {
            VisioShape? masterShape = shape.MasterShape ?? shape.Master?.Shape;
            if (TryGetClosedPaths(shape, CompleteSections(shape.PreservedGeometrySections, masterShape, budget, shape) ?? (IEnumerable<XElement>)shape.PreservedGeometrySections, false, out paths)) {
                return true;
            }

            // A shape that deletes every outline it has, its master's included, draws none.
            if (shape.PreservedGeometrySections.Count > 0 && shape.PreservedGeometrySections.All(IsDeleted) &&
                (masterShape == null || new HashSet<string>(shape.PreservedGeometrySections.Select(own => IndexOf(own, "0")), StringComparer.Ordinal)
                    .IsSupersetOf(masterShape.PreservedGeometrySections.Select(inherited => IndexOf(inherited, "0"))))) {
                paths = new List<VisioShapeGeometryPath>();
                return true;
            }

            if (masterShape != null) budget.Charge(masterShape);
            if (masterShape == null ||
                !TryGetPreservedClosedPaths(masterShape, out List<VisioShapeGeometryPath> masterPaths)) {
                paths = new List<VisioShapeGeometryPath>();
                // A loaded master child with no Geometry is often a text-only shape.
                // Painting an authored fallback rectangle would cover its parent's outline.
                VisioShape? referencedChild = GetReferencedMasterChild(shape);
                if (referencedChild?.NativeStyleReferences != null && shape.PreservedGeometrySections.Count == 0 &&
                    referencedChild.PreservedGeometrySections.Count == 0) return true;
                // The same holds for any other shape of a file without a master and without Geometry.
                if (masterShape == null && shape.NativeStyleReferences != null && shape.PreservedGeometrySections.Count == 0) return true;
                // Groups without their own geometry are containers, not implicit rectangles.
                return shape.Children.Count > 0 || string.Equals(shape.Type, "Group", StringComparison.OrdinalIgnoreCase);
            }

            paths = ScalePaths(masterShape, shape, masterPaths);
            return true;
        }

        /// <summary>Projects preserved paths; structural callers can retain geometry whose outline is hidden.</summary>
        internal static bool TryGetPreservedClosedPaths(VisioShape shape, out List<VisioShapeGeometryPath> paths, bool includeHidden = false) =>
            TryGetClosedPaths(shape, shape.PreservedGeometrySections, includeHidden, out paths);

        private static bool TryGetClosedPaths(VisioShape shape, IEnumerable<XElement> sections, bool includeHidden, out List<VisioShapeGeometryPath> paths) {
            paths = new List<VisioShapeGeometryPath>();
            bool handledGeometry = false;
            foreach (XElement section in sections) {
                if (IsDeleted(section)) continue;
                if (!TryParseGeometrySection(shape, section, includeHidden, out List<VisioShapeGeometryPath> sectionPaths)) {
                    paths.Clear();
                    return false;
                }

                handledGeometry = true;
                paths.AddRange(sectionPaths);
            }

            return handledGeometry;
        }

        private static List<VisioShapeGeometryPath> ScalePaths(VisioShape source, VisioShape target, List<VisioShapeGeometryPath> sourcePaths) {
            List<VisioShapeGeometryPath> scaledPaths = new();
            if (source.WidthInches <= 0D || source.HeightInches <= 0D || target.WidthInches <= 0D || target.HeightInches <= 0D) {
                return scaledPaths;
            }

            double scaleX = target.WidthInches / source.WidthInches;
            double scaleY = target.HeightInches / source.HeightInches;
            foreach (VisioShapeGeometryPath sourcePath in sourcePaths) {
                List<(double X, double Y)> scaledPath = new();
                for (int i = 0; i < sourcePath.Points.Count; i++) {
                    scaledPath.Add((sourcePath.Points[i].X * scaleX, sourcePath.Points[i].Y * scaleY));
                }

                int minimumPoints = sourcePath.IsClosed ? 3 : 2;
                if (scaledPath.Count >= minimumPoints) {
                    List<VisioGeometrySegment>? scaledSegments = sourcePath.Segments?.Select(segment => segment.Map(point => (point.X * scaleX, point.Y * scaleY))).ToList();
                    scaledPaths.Add(new VisioShapeGeometryPath(scaledPath, sourcePath.NoFill, sourcePath.NoLine, sourcePath.IsClosed,
                        scaledSegments, sourcePath.HasFlattenedCurves));
                }
            }

            return scaledPaths;
        }

        /// <summary>
        /// Builds a named builtin outline. Terminator and delay outlines carry exact cubic segments for their round
        /// ends alongside the flattened points, so vector output draws true half-circles.
        /// </summary>
        internal static VisioShapeGeometryPath GetBuiltinClosedGeometry(VisioShape shape, string kind) {
            List<(double X, double Y)> points = GetBuiltinClosedPath(shape, kind);
            double width = shape.WidthInches, height = shape.HeightInches;
            bool terminator = kind is "terminator" or "startend";
            // The half-circle ends meet the top and bottom edges only when the shape is at least as wide as it is tall;
            // a taller outline keeps its flattened points so vector output traces the same outline.
            if ((!terminator && kind != "delay") || !(width > 0D) || !(height > 0D) || height > width) {
                return new VisioShapeGeometryPath(points, false, false, true);
            }

            double radius = Math.Min(width, height) / 2D;
            double leftCenterX = radius, rightCenterX = width - radius, centerY = height / 2D;
            var segments = new List<VisioGeometrySegment> { VisioGeometrySegment.Line((terminator ? leftCenterX : 0D, 0D)) };
            segments.Add(VisioGeometrySegment.Line((rightCenterX, 0D)));
            AppendHalfCircle(segments, rightCenterX, centerY, radius, -Math.PI / 2D);
            if (terminator) {
                segments.Add(VisioGeometrySegment.Line((leftCenterX, height)));
                AppendHalfCircle(segments, leftCenterX, centerY, radius, Math.PI / 2D);
            } else {
                segments.Add(VisioGeometrySegment.Line((0D, height)));
                segments.Add(VisioGeometrySegment.Line((0D, 0D)));
            }

            return new VisioShapeGeometryPath(points, false, false, true, segments);
        }

        private static void AppendHalfCircle(List<VisioGeometrySegment> segments, double centerX, double centerY, double radius, double startAngle) =>
            AppendArcCubics(segments,
                angle => (centerX + (radius * Math.Cos(angle)), centerY + (radius * Math.Sin(angle))),
                angle => (-radius * Math.Sin(angle), radius * Math.Cos(angle)),
                startAngle, Math.PI, null);

        internal static List<(double X, double Y)> GetBuiltinClosedPath(VisioShape shape, string kind) {
            double width = shape.WidthInches;
            double height = shape.HeightInches;
            double midX = width / 2D;
            double midY = height / 2D;
            switch (kind) {
                case "diamond":
                case "decision":
                    return new List<(double X, double Y)> { (midX, 0), (width, midY), (midX, height), (0, midY) };
                case "terminator":
                case "startend":
                    return CreateTerminatorPath(width, height);
                case "document":
                    return CreateDocumentPath(width, height);
                case "delay":
                    return CreateDelayPath(width, height);
                case "triangle":
                    return new List<(double X, double Y)> { (0, 0), (midX, height), (width, 0) };
                case "pentagon":
                case "offpagereference":
                    return new List<(double X, double Y)> {
                        (midX, height),
                        (width, height * 0.62D),
                        (width * 0.8D, 0),
                        (width * 0.2D, 0),
                        (0, height * 0.62D)
                    };
                case "parallelogram":
                case "data":
                    double offset = Math.Min(width / 4D, Math.Max(width / 10D, height / 3D));
                    return new List<(double X, double Y)> { (offset, 0), (width, 0), (width - offset, height), (0, height) };
                case "hexagon":
                case "preparation":
                    double inset = Math.Min(width / 4D, Math.Max(width / 8D, height / 4D));
                    return new List<(double X, double Y)> { (inset, 0), (width - inset, 0), (width, midY), (width - inset, height), (inset, height), (0, midY) };
                case "chevron":
                    double chevronInset = width * 0.28D;
                    double chevronPointBase = width - chevronInset;
                    return new List<(double X, double Y)> {
                        (0, 0),
                        (chevronPointBase, 0),
                        (width, midY),
                        (chevronPointBase, height),
                        (0, height),
                        (chevronInset, midY)
                    };
                case "trapezoid":
                case "manualoperation":
                    double trapInset = Math.Min(width / 5D, Math.Max(width / 10D, height / 4D));
                    return new List<(double X, double Y)> { (trapInset, height), (width - trapInset, height), (width, 0), (0, 0) };
                case "manualinput":
                    double manualInputTopRightY = height * 0.75D;
                    return new List<(double X, double Y)> { (0, 0), (width, 0), (width, manualInputTopRightY), (0, height) };
                default:
                    return new List<(double X, double Y)> { (0, 0), (width, 0), (width, height), (0, height) };
            }
        }

        private static List<(double X, double Y)> CreateTerminatorPath(double width, double height) {
            if (width <= 0D || height <= 0D) {
                return new List<(double X, double Y)> { (0, 0), (width, 0), (width, height), (0, height) };
            }

            double radius = Math.Min(width, height) / 2D;
            double leftCenterX = radius;
            double rightCenterX = width - radius;
            double centerY = height / 2D;
            List<(double X, double Y)> points = new() {
                (leftCenterX, 0D),
                (rightCenterX, 0D)
            };

            AppendArcPoints(points, rightCenterX, centerY, radius, -Math.PI / 2D, Math.PI / 2D);
            points.Add((leftCenterX, height));
            AppendArcPoints(points, leftCenterX, centerY, radius, Math.PI / 2D, Math.PI * 1.5D);
            return points;
        }

        private static List<(double X, double Y)> CreateDocumentPath(double width, double height) {
            if (width <= 0D || height <= 0D) {
                return new List<(double X, double Y)> { (0, 0), (width, 0), (width, height), (0, height) };
            }

            double waveDepth = Math.Min(height * 0.16D, width * 0.1D);
            double baseY = waveDepth;
            double crestY = Math.Min(height, baseY + (waveDepth * 0.55D));
            double troughY = Math.Max(0D, baseY - (waveDepth * 0.55D));
            return new List<(double X, double Y)> {
                (0D, height),
                (width, height),
                (width, baseY),
                (width * 0.86D, troughY),
                (width * 0.72D, baseY),
                (width * 0.58D, crestY),
                (width * 0.44D, baseY),
                (width * 0.30D, troughY),
                (width * 0.15D, baseY),
                (0D, baseY)
            };
        }

        private static List<(double X, double Y)> CreateDelayPath(double width, double height) {
            if (width <= 0D || height <= 0D) {
                return new List<(double X, double Y)> { (0, 0), (width, 0), (width, height), (0, height) };
            }

            double radius = Math.Min(width, height) / 2D;
            double rightCenterX = width - radius;
            double centerY = height / 2D;
            List<(double X, double Y)> points = new() {
                (0D, 0D),
                (rightCenterX, 0D)
            };

            AppendArcPoints(points, rightCenterX, centerY, radius, -Math.PI / 2D, Math.PI / 2D);
            points.Add((0D, height));
            return points;
        }

        private static void AppendArcPoints(List<(double X, double Y)> points, double centerX, double centerY, double radius, double startAngle, double endAngle) {
            points.AddRange(OfficeGeometry.CreateEllipticalArcPointsAsTuples(
                centerX,
                centerY,
                radius,
                radius,
                startAngle,
                endAngle - startAngle,
                ArcSegmentCount));
        }

        private static bool IsSemanticTerminatorShape(VisioShape shape, string kind) {
            if (kind == "terminator" || kind == "startend") {
                return true;
            }

            if (kind != "ellipse" && kind != "circle" && kind != "process" && kind != "rectangle") {
                return false;
            }

            string metadata = GetStencilMetadata(shape);
            return ContainsSemanticTerm(metadata, "terminator") ||
                   ContainsSemanticTerm(metadata, "startend") ||
                   ContainsSemanticTerm(metadata, "flowstartend") ||
                   ContainsSemanticTerm(metadata, "swimstartend");
        }

        private static bool IsSemanticDocumentShape(VisioShape shape, string kind) {
            if (kind == "document") {
                return true;
            }

            if (kind != "data" && kind != "process" && kind != "rectangle") {
                return false;
            }

            string identity = GetStencilIdentityMetadata(shape);
            return ContainsSemanticTerm(identity, "document") ||
                   ContainsSemanticTerm(identity, "businessdocument") ||
                   ContainsSemanticTerm(identity, "collabdocument");
        }

        private static bool IsSemanticDatabaseShape(VisioShape shape, string kind) {
            if (kind == "database" || kind == "datastore" || kind == "storage") {
                return true;
            }

            if (kind != "data" && kind != "process" && kind != "rectangle") {
                return false;
            }

            string metadata = GetStencilMetadata(shape);
            return ContainsSemanticTerm(metadata, "database") ||
                   ContainsSemanticTerm(metadata, "datastore") ||
                   ContainsSemanticTerm(metadata, "storage") ||
                   ContainsSemanticTerm(metadata, "warehouse") ||
                   ContainsSemanticTerm(metadata, "datalake") ||
                   ContainsSemanticTerm(metadata, "sql");
        }

        private static string GetStencilIdentityMetadata(VisioShape shape) {
            VisioMaster? master = GetReferencedMasterChild(shape) == null ? shape.Master : null;
            return NormalizeKind(
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilId) ?? string.Empty) + " " +
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilName) ?? string.Empty) + " " +
                (master?.StencilId ?? string.Empty) + " " +
                (master?.StencilName ?? string.Empty));
        }

        private static string GetStencilMetadata(VisioShape shape) {
            // The enclosing stencil describes the group, not each referenced child primitive.
            VisioMaster? master = GetReferencedMasterChild(shape) == null ? shape.Master : null;
            return NormalizeKind(
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilId) ?? string.Empty) + " " +
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilName) ?? string.Empty) + " " +
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilCategory) ?? string.Empty) + " " +
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilAliases) ?? string.Empty) + " " +
                (shape.GetUserCellValue(VisioSemanticUserCells.StencilTags) ?? string.Empty) + " " +
                (master?.StencilId ?? string.Empty) + " " +
                (master?.StencilName ?? string.Empty) + " " +
                (master?.StencilCategory ?? string.Empty) + " " +
                string.Join(" ", master?.StencilAliases ?? Array.Empty<string>()) + " " +
                string.Join(" ", master?.StencilTags ?? Array.Empty<string>()));
        }

        private static bool ContainsSemanticTerm(string metadata, string term) =>
            metadata.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;

        private static string NormalizeKind(string value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return string.Empty;
            }

            char[] buffer = new char[value.Length];
            int index = 0;
            foreach (char c in value) {
                if (char.IsLetterOrDigit(c)) {
                    buffer[index++] = char.ToLowerInvariant(c);
                }
            }

            return new string(buffer, 0, index);
        }
    }
}
