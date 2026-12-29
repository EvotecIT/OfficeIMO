using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Inspects authored slide bounds, measured text fit, peer collisions, image relationships, and
        ///     shared visual-snapshot diagnostics without changing the presentation.
        /// </summary>
        public PowerPointDeckPreflightReport InspectPreflight(PowerPointDeckPreflightOptions? options = null) {
            ThrowIfDisposed();
            PowerPointDeckPreflightOptions resolved = options?.Clone() ?? new PowerPointDeckPreflightOptions();
            var findings = new List<PowerPointDeckPreflightFinding>();
            long slideWidth = SlideSize.Width.ToEmus();
            long slideHeight = SlideSize.Height.ToEmus();
            int inspectedShapeCount = 0;
            if (resolved.DetectTextOverflow || resolved.DetectUnreadableFontReduction) {
                resolved.ResolvedTextMeasurement = resolved.TextMeasurementProvider?.Invoke(this);
            }

            for (int slideIndex = 0; slideIndex < Slides.Count; slideIndex++) {
                PowerPointSlide slide = Slides[slideIndex];
                InspectSlide(slide, slideIndex, slideWidth, slideHeight, resolved, findings,
                    ref inspectedShapeCount);
            }

            return new PowerPointDeckPreflightReport(Slides.Count, findings);
        }

        /// <summary>
        ///     Runs deck preflight and saves only when no finding meets the configured failure threshold.
        /// </summary>
        internal PowerPointDeckPreflightReport SaveWithPreflight(PowerPointDeckPreflightOptions? options = null) {
            PowerPointDeckPreflightOptions resolved = options?.Clone() ?? new PowerPointDeckPreflightOptions();
            PowerPointDeckPreflightReport report = InspectPreflight(resolved);
            if (report.HasFindingsAtOrAbove(resolved.FailureSeverity)) {
                _discardChangesOnDispose = true;
            }
            report.ThrowIfFindings(resolved.FailureSeverity);
            Save();
            return report;
        }

        internal PowerPointDeckPreflightReport Preflight(PowerPointDeckPreflightOptions? options = null) =>
            InspectPreflight(options);

        private static void InspectSlide(PowerPointSlide slide, int slideIndex, long slideWidth, long slideHeight,
            PowerPointDeckPreflightOptions options, IList<PowerPointDeckPreflightFinding> findings,
            ref int inspectedShapeCount) {
            InspectShapeTree(slide, slide.Shapes, slideIndex,
                new OfficeRect(OfficeIMO.OfficeLength.Emus(0L),OfficeIMO.OfficeLength.Emus(0L),OfficeIMO.OfficeLength.Emus(slideWidth),OfficeIMO.OfficeLength.Emus(slideHeight)), options, findings, null,
                0, ref inspectedShapeCount);

            if (options.IncludeVisualSnapshotDiagnostics) {
                InspectVisualSnapshot(slide, slideIndex, findings);
            }
        }

        private static void InspectShapeTree(PowerPointSlide slide, IReadOnlyList<PowerPointShape> shapes,
            int slideIndex, OfficeRect canvas, PowerPointDeckPreflightOptions options,
            IList<PowerPointDeckPreflightFinding> findings, int? containingShapeIndex, int groupDepth,
            ref int inspectedShapeCount) {
            if (groupDepth > options.MaxGroupDepth) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxGroupDepth", options.MaxGroupDepth, message: "The grouped-shape nesting depth exceeds the configured limit.");
            }
            for (int shapeIndex = 0; shapeIndex < shapes.Count; shapeIndex++) {
                PowerPointShape shape = shapes[shapeIndex];
                if (++inspectedShapeCount > options.MaxShapeCount) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxShapeCount", options.MaxShapeCount, message: "The shape count exceeds the configured inspection limit.");
                }
                int reportShapeIndex = containingShapeIndex ?? shapeIndex;
                if (shape.Hidden) {
                    continue;
                }

                if (options.DetectOffSlideShapes) {
                    InspectBounds(shape, reportShapeIndex, slideIndex, canvas, options, findings);
                }
                if ((options.DetectTextOverflow || options.DetectUnreadableFontReduction) &&
                    shape is PowerPointTextBox textBox) {
                    InspectText(textBox, reportShapeIndex, slideIndex, options, findings);
                }
                if (options.DetectMissingVisualAssets && shape is PowerPointImage picture) {
                    InspectPicture(picture, reportShapeIndex, slideIndex, findings);
                }
                if (shape is PowerPointGroupShape groupShape) {
                    int remainingShapeCount = options.MaxShapeCount - inspectedShapeCount;
                    IReadOnlyList<PowerPointShape> children = slide.GetGroupChildren(groupShape, remainingShapeCount);
                    InspectShapeTree(slide, children, slideIndex,
                        PowerPointSlide.GetGroupChildBounds(groupShape, children),
                        options, findings, reportShapeIndex, groupDepth + 1, ref inspectedShapeCount);
                }
            }

            if (options.DetectShapeCollisions) {
                InspectCollisions(shapes, slideIndex, options, findings, containingShapeIndex);
            }
        }

        private static bool InheritsGeometry(PowerPointShape shape) =>
            shape.XmlElement.Is(OfficeXmlNamespaces.PresentationML, "sp")
            && shape.HasPlaceholderShape
            && shape.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr")
                .Child(OfficeXmlNamespaces.DrawingML, "xfrm").IsNone;

        private static bool IsLineGeometry(PowerPointShape shape) {
            OfficeXmlNode element = shape.XmlElement;
            if (element.Is(OfficeXmlNamespaces.PresentationML, "cxnSp")) return true;
            OfficeXmlNode geometry = element.Child(OfficeXmlNamespaces.PresentationML, "spPr")
                .Child(OfficeXmlNamespaces.DrawingML, "prstGeom");
            if (geometry.IsNone && element.Is(OfficeXmlNamespaces.PresentationML, "grpSp")) {
                geometry = element.ContentDescendants(OfficeXmlNamespaces.DrawingML, "prstGeom").FirstOrDefault();
            }
            return geometry.Attribute("prst") is "line" or "straightConnector1";
        }

        private static void InspectBounds(PowerPointShape shape, int shapeIndex, int slideIndex,
            OfficeRect canvas, PowerPointDeckPreflightOptions options,
            IList<PowerPointDeckPreflightFinding> findings) {
            OfficeRect bounds = shape.Bounds;
            // A placeholder without its own transform takes its geometry from the layout or master; it has no
            // slide-level bounds to check.
            if (bounds.Width.ToEmus() <= 0L && bounds.Height.ToEmus() <= 0L && InheritsGeometry(shape)) return;
            // A horizontal or vertical line has no extent across its direction; only a line without length is invalid.
            bool line = IsLineGeometry(shape);
            if (line ? bounds.Width.ToEmus() <= 0L && bounds.Height.ToEmus() <= 0L : bounds.Width.ToEmus() <= 0L || bounds.Height.ToEmus() <= 0L) {
                findings.Add(CreateFinding(OfficeDiagnosticSeverity.Error, "layout-invalid-bounds",
                    "Shape has a non-positive width or height.", slideIndex, shapeIndex, shape, bounds));
                return;
            }

            if (bounds.Left.ToEmus() < canvas.Left.ToEmus() || bounds.Top.ToEmus() < canvas.Top.ToEmus() ||
                bounds.Right.ToEmus() > canvas.Right.ToEmus() || bounds.Bottom.ToEmus() > canvas.Bottom.ToEmus()) {
                long bleed = options.MaxDecorativeBleed.ToEmus();
                bool allowedDecorativeBleed = options.AllowDecorativeShapeBleed &&
                    shape is PowerPointAutoShape &&
                    bounds.Left.ToEmus() >= canvas.Left.ToEmus() - bleed && bounds.Top.ToEmus() >= canvas.Top.ToEmus() - bleed &&
                    bounds.Right.ToEmus() <= canvas.Right.ToEmus() + bleed && bounds.Bottom.ToEmus() <= canvas.Bottom.ToEmus() + bleed &&
                    bounds.Right.ToEmus() > canvas.Left.ToEmus() && bounds.Bottom.ToEmus() > canvas.Top.ToEmus() &&
                    bounds.Left.ToEmus() < canvas.Right.ToEmus() && bounds.Top.ToEmus() < canvas.Bottom.ToEmus();
                if (allowedDecorativeBleed) {
                    return;
                }
                findings.Add(CreateFinding(OfficeDiagnosticSeverity.Error, "layout-shape-off-slide",
                    "Shape extends beyond its slide or group canvas.", slideIndex, shapeIndex, shape, bounds));
            }
        }

        private static void InspectText(PowerPointTextBox textBox, int shapeIndex, int slideIndex,
            PowerPointDeckPreflightOptions options, IList<PowerPointDeckPreflightFinding> findings) {
            string text = textBox.Text;
            if (string.IsNullOrWhiteSpace(text)) {
                return;
            }

            if (textBox.Width.ToPoints() <= 0D || textBox.Height.ToPoints() <= 0D) return;
            double authoredFontSize = ResolveFontSize(textBox, options.DefaultFontSize.ToPoints());
            var diagnostics = new List<OfficeDiagnostic>();
            // Inspect the same paragraph flow, native fitting and mixed-run metrics used
            // by image/PDF export instead of a second plain-text wrapping approximation.
            // With PDF text measurement selected, the fonts are the ones PDF export measures with.
            PowerPointTextMeasurement? measurement = options.ResolvedTextMeasurement;
            Func<string?, double, string?, OfficeFontStyle, double> measure = measurement?.Measure
                ?? OfficeDrawingTextLayout.CreateMetrics(new OfficeDrawing(textBox.Width.ToPoints(), textBox.Height.ToPoints())).MeasureText;
            string? fontName = measurement == null ? ResolveFontName(textBox) : measurement.DefaultFontFamily;
            OfficeDrawing drawing = PowerPointSlideImageRenderer.CreateTextBoxDrawing(textBox,
                textBox.Width.ToPoints(), textBox.Height.ToPoints(), diagnostics, measure, fontName,
                applyEffectFonts: static (_, _) => false); // Only the layout is read here, so the effects of the letters are left out.
            bool clipped = diagnostics.Any(diagnostic => diagnostic.Code is "powerpoint-text-overflow" or "powerpoint-text-layout-limit");
            double resolvedFontSize = authoredFontSize;
            if (textBox.TextAutoFit == PowerPointTextAutoFit.Normal) {
                resolvedFontSize = PowerPointSlideTextInspector.Read(drawing).Select(span => span.FontSize)
                    .DefaultIfEmpty(authoredFontSize).Max();
            }

            if (options.DetectTextOverflow && clipped &&
                textBox.TextAutoFit != PowerPointTextAutoFit.Shape) {
                findings.Add(CreateFinding(OfficeDiagnosticSeverity.Error, "text-clipped",
                    "Measured text does not fit inside the authored text box.", slideIndex, shapeIndex, textBox,
                    textBox.Bounds, resolvedFontSize));
            }

            if (options.DetectUnreadableFontReduction && resolvedFontSize < options.MinimumReadableFontSize.ToPoints()) {
                findings.Add(CreateFinding(OfficeDiagnosticSeverity.Warning, "text-unreadable-font-reduction",
                    "Text fit resolves to " + resolvedFontSize.ToString("0.##", CultureInfo.InvariantCulture) +
                    " pt, below the configured " +
                    options.MinimumReadableFontSize.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) +
                    " pt threshold.", slideIndex, shapeIndex, textBox, textBox.Bounds, resolvedFontSize));
            }
        }

        private static double ResolveFontSize(PowerPointTextBox textBox, double fallback) {
            double maximum = 0D;
            foreach (PowerPointParagraph paragraph in textBox.Paragraphs) {
                IReadOnlyList<PowerPointTextRun> runs = paragraph.Runs;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    maximum = Math.Max(maximum, runs[runIndex].FontSize?.ToPoints() ?? 0D);
                }
            }

            return maximum > 0D ? maximum : textBox.FontSize?.ToPoints() ?? fallback;
        }

        private static string ResolveFontName(PowerPointTextBox textBox) {
            foreach (PowerPointParagraph paragraph in textBox.Paragraphs) {
                IReadOnlyList<PowerPointTextRun> runs = paragraph.Runs;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    if (!string.IsNullOrWhiteSpace(runs[runIndex].FontFamily)) {
                        return PowerPointEffectiveRunStyleResolver.ResolveThemeFontReference(
                            runs[runIndex].FontFamily, runs[runIndex].OwnerPartRef) ?? "Aptos";
                    }
                }
            }

            return PowerPointEffectiveRunStyleResolver.ResolveThemeFontReference(textBox.FontFamily,
                textBox.OwnerPartRef) ?? "Aptos";
        }

        private static void InspectPicture(PowerPointImage picture, int shapeIndex, int slideIndex,
            IList<PowerPointDeckPreflightFinding> findings) {
            try {
                if (string.IsNullOrWhiteSpace(picture.ContentType)) {
                    findings.Add(CreateFinding(OfficeDiagnosticSeverity.Error, "asset-missing-image-part",
                        "Picture does not resolve to an embedded image part.", slideIndex, shapeIndex, picture,
                        picture.Bounds));
                }
            } catch (Exception exception) when (exception is ArgumentOutOfRangeException ||
                                                exception is KeyNotFoundException ||
                                                exception is InvalidOperationException) {
                findings.Add(CreateFinding(OfficeDiagnosticSeverity.Error, "asset-broken-image-relationship",
                    "Picture relationship cannot be resolved: " + exception.Message, slideIndex, shapeIndex,
                    picture, picture.Bounds));
            }
        }

        private static void InspectCollisions(IReadOnlyList<PowerPointShape> shapes, int slideIndex,
            PowerPointDeckPreflightOptions options, IList<PowerPointDeckPreflightFinding> findings,
            int? containingShapeIndex) {
            double tolerance = options.CollisionTolerance.ToEmus();
            var bounds = new OfficeRect[shapes.Count];
            int[] order = Enumerable.Range(0, shapes.Count).Where(index => !ShouldSkipCollisionShape(shapes[index])).ToArray();
            foreach (int index in order) bounds[index] = shapes[index].Bounds;
            var collisions = new List<(int Left, int Right)>();
            long unlisted = 0;
            bool complete = VisitOverlaps(order, bounds, tolerance, (first, second) => {
                int leftIndex = Math.Min(first, second), rightIndex = Math.Max(first, second);
                if (!Collide(bounds[leftIndex], bounds[rightIndex], tolerance, options)) return;
                if (collisions.Count < MaximumListedCollisions) collisions.Add((leftIndex, rightIndex));
                else unlisted++;
            });
            foreach ((int leftIndex, int rightIndex) in collisions.OrderBy(pair => pair.Left).ThenBy(pair => pair.Right)) {
                PowerPointShape right = shapes[rightIndex];
                string rightLabel = string.IsNullOrWhiteSpace(right.Name)
                    ? "shape " + rightIndex.ToString(CultureInfo.InvariantCulture)
                    : "'" + right.Name + "'";
                findings.Add(CreateFinding(OfficeDiagnosticSeverity.Warning, "layout-shape-collision",
                    "Shape significantly overlaps " + rightLabel + ".", slideIndex,
                    containingShapeIndex ?? leftIndex, shapes[leftIndex],
                    bounds[leftIndex]));
            }
            if (unlisted > 0 || !complete) {
                string rest = unlisted == 0 ? "" : (complete ? "" : "At least ") + unlisted.ToString(CultureInfo.InvariantCulture) + " more overlaps between shapes are not listed.";
                findings.Add(new PowerPointDeckPreflightFinding(OfficeDiagnosticSeverity.Information, "layout-shape-collision",
                    complete ? rest : ("Too many shapes lie beside each other to compare them all. " + rest).TrimEnd(),
                    slideIndex));
            }
        }

        private const int MaximumListedCollisions = 1_000;
        private const long MaximumComparedPairs = 200_000_000;

        /// <summary>
        /// Visits the pairs whose bounds overlap, and tells whether all pairs were compared. In the order of one axis, a shape
        /// needs comparing only with those that start before it ends, so the axis on which fewer shapes lie beside each other is used.
        /// </summary>
        private static bool VisitOverlaps(int[] shapes, OfficeRect[] bounds, double tolerance, Action<int, int> visit) {
            long compared = 0;
            (double Start, double End, double Top, double Bottom, int Index)[] across = shapes.Select(index => (
                (double)bounds[index].Left.ToEmus(), (double)bounds[index].Right.ToEmus(), (double)bounds[index].Top.ToEmus(), (double)bounds[index].Bottom.ToEmus(), index))
                .OrderBy(shape => shape.Item1).ToArray();
            (double Start, double End, double Top, double Bottom, int Index)[] down = across.Select(shape => (shape.Top, shape.Bottom, shape.Start, shape.End, shape.Index))
                .OrderBy(shape => shape.Item1).ToArray();
            (double Start, double End, double Top, double Bottom, int Index)[] order = CountNeighbours(down) < CountNeighbours(across) ? down : across;
            for (int position = 0; position < order.Length; position++) {
                (_, double end, double top, double bottom, int index) = order[position];
                for (int next = position + 1; next < order.Length && end - order[next].Start > tolerance; next++) {
                    if (++compared > MaximumComparedPairs) return false;
                    if (order[next].Top < bottom && order[next].Bottom > top) visit(index, order[next].Index);
                }
            }
            return true;

            long CountNeighbours((double Start, double End, double Top, double Bottom, int Index)[] sorted) {
                double[] starts = Array.ConvertAll(sorted, shape => shape.Start);
                long count = 0;
                for (int position = 0; position < sorted.Length; position++) {
                    int found = Array.BinarySearch(starts, sorted[position].End - tolerance);
                    count += Math.Max(0, (found < 0 ? ~found : found) - position - 1);
                }
                return count;
            }
        }

        private static bool Collide(OfficeRect left, OfficeRect right, double tolerance, PowerPointDeckPreflightOptions options) {
            if (options.IgnoreContainedShapeCollisions && (Contains(left, right, tolerance) || Contains(right, left, tolerance))) return false;
            long intersectionWidth = Math.Min(left.Right.ToEmus(), right.Right.ToEmus()) - Math.Max(left.Left.ToEmus(), right.Left.ToEmus());
            long intersectionHeight = Math.Min(left.Bottom.ToEmus(), right.Bottom.ToEmus()) - Math.Max(left.Top.ToEmus(), right.Top.ToEmus());
            if (intersectionWidth <= tolerance || intersectionHeight <= tolerance) return false;
            double smallerArea = Math.Min(left.Width.ToEmus() * (double)left.Height.ToEmus(), right.Width.ToEmus() * (double)right.Height.ToEmus());
            return smallerArea > 0D && intersectionWidth * (double)intersectionHeight / smallerArea >= options.MinimumCollisionOverlapRatio;
        }

        private static bool ShouldSkipCollisionShape(PowerPointShape shape) =>
            shape.Hidden || shape.ShapeContentType == PowerPointShapeContentType.Connector ||
            shape.ShapeContentType == PowerPointShapeContentType.Group;

        private static bool Contains(OfficeRect outer, OfficeRect inner, double tolerance) =>
            inner.Left.ToEmus() >= outer.Left.ToEmus() - tolerance && inner.Top.ToEmus() >= outer.Top.ToEmus() - tolerance &&
            inner.Right.ToEmus() <= outer.Right.ToEmus() + tolerance && inner.Bottom.ToEmus() <= outer.Bottom.ToEmus() + tolerance;

        private static void InspectVisualSnapshot(PowerPointSlide slide, int slideIndex,
            IList<PowerPointDeckPreflightFinding> findings) {
            try {
                PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();
                bool spacingReported = false;
                for (int index = 0; index < snapshot.Diagnostics.Count; index++) {
                    OfficeDiagnostic diagnostic = snapshot.Diagnostics[index];
                    OfficeDiagnosticSeverity severity = diagnostic.Severity switch {
                        OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                        OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                        _ => OfficeDiagnosticSeverity.Information
                    };
                    // Tracking is kept in the file; only the preview approximates it. That says nothing about the
                    // deck, so it is reported once per slide as information rather than once per text frame.
                    if (diagnostic.Code == "powerpoint-character-spacing-approximated") {
                        if (spacingReported) continue;
                        spacingReported = true;
                        severity = OfficeDiagnosticSeverity.Information;
                    }
                    findings.Add(new PowerPointDeckPreflightFinding(severity,
                        "VisualSnapshot." + diagnostic.Code, diagnostic.Message, slideIndex,
                        shapeName: diagnostic.Location));
                }
            } catch (Exception exception) when (exception is ArgumentException ||
                                                exception is InvalidOperationException || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch } ||
                                                exception is NotSupportedException) {
                findings.Add(new PowerPointDeckPreflightFinding(OfficeDiagnosticSeverity.Error,
                    "visual-snapshot-failed", "Shared visual snapshot failed: " + exception.Message, slideIndex));
            }
        }

        private static PowerPointDeckPreflightFinding CreateFinding(OfficeDiagnosticSeverity severity,
            string code, string message, int slideIndex, int shapeIndex, PowerPointShape shape,
            OfficeRect bounds, double? resolvedFontSize = null) =>
            new PowerPointDeckPreflightFinding(severity, code, message, slideIndex, shapeIndex, shape.Id,
                shape.Name, bounds, resolvedFontSize);
    }
}
