using System.Xml.Linq;
using OfficeIMO.ContentSafety;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private sealed class SvgContentSafetyDocument {
        internal SvgContentSafetyDocument(
            XDocument document,
            XElement root,
            int maximumElements,
            double maximumViewportDimension,
            double maximumViewportPixels,
            double viewX,
            double viewY,
            double viewWidth,
            double viewHeight,
            double viewportWidth,
            double viewportHeight,
            int maximumVisualComparisons,
            long maximumVisualPixels) {
            Document = document;
            Root = root;
            MaxElements = maximumElements;
            MaxViewportDimension = maximumViewportDimension;
            MaxViewportPixels = maximumViewportPixels;
            ViewX = viewX;
            ViewY = viewY;
            // The reader draws a view box beyond the limits at the size of its viewport, so its text is measured there too.
            if (!IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels)) {
                ViewScale = Math.Min(viewportWidth / viewWidth, viewportHeight / viewHeight);
            }
            ViewWidth = viewWidth * ViewScale;
            ViewHeight = viewHeight * ViewScale;
            ViewportWidth = viewportWidth;
            ViewportHeight = viewportHeight;
            MaximumVisualComparisons = maximumVisualComparisons;
            MaximumVisualPixels = maximumVisualPixels;
        }

        internal XDocument Document { get; }
        internal XElement Root { get; }
        internal int MaxElements { get; }
        internal double MaxViewportDimension { get; }
        internal double MaxViewportPixels { get; }
        internal double ViewX { get; }
        internal double ViewY { get; }
        /// <summary>From units of the authored view box to those of <see cref="ViewWidth"/> and <see cref="ViewHeight"/>.</summary>
        internal double ViewScale { get; } = 1D;
        /// <summary>Whether a transform could not be applied, so the size of the text is not known.</summary>
        internal bool HasUncertainTransform { get; set; }
        internal double ViewWidth { get; }
        internal double ViewHeight { get; }
        internal double ViewportWidth { get; }
        internal double ViewportHeight { get; }
        internal int MaximumVisualComparisons { get; }
        internal long MaximumVisualPixels { get; }
    }

    private sealed class SvgContentSafetyCandidate {
        private bool _hasBounds;
        private double _left;
        private double _top;
        private double _right;
        private double _bottom;

        internal SvgContentSafetyCandidate(
            XText sourceText,
            XText computedText,
            XElement computedElement,
            int elementIndex,
            int textNodeIndex,
            string location,
            bool isNativeSvg) {
            SourceText = sourceText;
            ComputedText = computedText;
            ComputedElement = computedElement;
            ElementIndex = elementIndex;
            TextNodeIndex = textNodeIndex;
            Location = location;
            IsNativeSvg = isNativeSvg;
            Target = new SvgContentSafetyTarget(sourceText);
        }

        internal XText SourceText { get; }
        internal XText ComputedText { get; }
        internal XElement ComputedElement { get; }
        internal int ElementIndex { get; }
        internal int TextNodeIndex { get; }
        internal string Location { get; }
        internal bool IsNativeSvg { get; }
        internal SvgContentSafetyTarget Target { get; }
        internal SvgPaintContext Style { get; set; }
        internal bool HasStyle { get; set; }
        internal bool HasBounds => _hasBounds;
        internal IReadOnlyList<string> InstructionSignals { get; set; } = Array.Empty<string>();
        internal double Left => _left;
        internal double Top => _top;
        internal double Right => _right;
        internal double Bottom => _bottom;
        internal double MaximumEffectiveFontSize { get; private set; }
        internal bool UsesEstimatedFontMetrics { get; set; }

        internal void Include(SvgTextRun run) {
            if (run.FontProgram == null) UsesEstimatedFontMetrics = true;
            double y = run.Baseline - run.FontSize;
            double height = run.FontSize * 1.25D;
            double strokeExtent = 0D;
            if (HasStyle && Style.StrokeWidth > 0D &&
                (Style.Stroke.HasValue || Style.StrokeGradient != null || Style.StrokeRadialGradient != null ||
                 Style.StrokeDeferredGradient != null || Style.StrokePattern != null)) {
                strokeExtent = Style.StrokeWidth / 2D;
                if (Style.LineJoin == OfficeStrokeLineJoin.Miter) {
                    strokeExtent *= Math.Max(1D, Style.MiterLimit);
                }
            }
            OfficeTransform transform = Math.Abs(run.RotationDegrees) <= 0.0000001D
                ? run.Transform
                : OfficeTransform.RotateDegrees(
                    run.RotationDegrees,
                    run.RotationCenterX,
                    run.RotationCenterY).Then(run.Transform);
            (double Left, double Top, double Right, double Bottom) bounds =
                transform.TransformRectangleBounds(
                    run.X - strokeExtent,
                    y - strokeExtent,
                    run.Width + strokeExtent * 2D,
                    height + strokeExtent * 2D);
            if (strokeExtent > 0D) {
                bounds = (
                    bounds.Left - strokeExtent,
                    bounds.Top - strokeExtent,
                    bounds.Right + strokeExtent,
                    bounds.Bottom + strokeExtent);
            }
            double maximumScale = ResolveMaximumSvgAffineScale(transform);
            MaximumEffectiveFontSize = Math.Max(MaximumEffectiveFontSize, run.FontSize * maximumScale);
            if (!_hasBounds) {
                _left = bounds.Left;
                _top = bounds.Top;
                _right = bounds.Right;
                _bottom = bounds.Bottom;
                _hasBounds = true;
                return;
            }
            _left = Math.Min(_left, bounds.Left);
            _top = Math.Min(_top, bounds.Top);
            _right = Math.Max(_right, bounds.Right);
            _bottom = Math.Max(_bottom, bounds.Bottom);
        }

        private static double ResolveMaximumSvgAffineScale(OfficeTransform transform) {
            double squaredFrobenius =
                transform.M11 * transform.M11 + transform.M12 * transform.M12 +
                transform.M21 * transform.M21 + transform.M22 * transform.M22;
            double determinant = transform.M11 * transform.M22 - transform.M12 * transform.M21;
            double discriminant = Math.Max(0D,
                squaredFrobenius * squaredFrobenius - 4D * determinant * determinant);
            return Math.Sqrt((squaredFrobenius + Math.Sqrt(discriminant)) / 2D);
        }
    }

    private sealed class SvgContentSafetyTextObserver {
        private readonly IReadOnlyDictionary<XText, SvgContentSafetyCandidate> _byText;
        private readonly Dictionary<SvgTextRun, SvgContentSafetyCandidate> _byRun =
            new Dictionary<SvgTextRun, SvgContentSafetyCandidate>();
        private readonly OfficeFontFaceCollection _fonts;
        private readonly CancellationToken _cancellationToken;

        internal SvgContentSafetyTextObserver(IReadOnlyDictionary<XText, SvgContentSafetyCandidate> byText, OfficeFontFaceCollection fonts, CancellationToken cancellationToken) {
            _byText = byText;
            _fonts = fonts;
            _cancellationToken = cancellationToken;
        }

        internal void Associate(
            XText text,
            SvgPaintContext style,
            IList<SvgTextRun> runs,
            int firstRun) {
            if (!_byText.TryGetValue(text, out SvgContentSafetyCandidate? candidate)) return;
            candidate.Style = style;
            candidate.HasStyle = true;
            for (int index = firstRun; index < runs.Count; index++) _byRun[runs[index]] = candidate;
            if (style.AuthoredFontFamily == null || runs.Count == firstRun) return;
            // Text drawn in the default font of a browser has other widths where another default is set.
            SvgPaintContext authored = style;
            authored.FontFamily = style.AuthoredFontFamily;
            MeasureSvgText(runs[firstRun].Text, 16D, authored, _fonts, out IOfficeFontProgram? program, _cancellationToken);
            if (program == null) candidate.UsesEstimatedFontMetrics = true;
        }

        internal void AssociateSubtree(XElement element, in SvgPaintContext style) {
            foreach (XText text in element.DescendantNodes().OfType<XText>()) {
                if (!_byText.TryGetValue(text, out SvgContentSafetyCandidate? candidate)) continue;
                candidate.Style = style;
                candidate.HasStyle = true;
            }
        }

        internal void Transfer(SvgTextRun source, SvgTextRun replacement) {
            if (_byRun.TryGetValue(source, out SvgContentSafetyCandidate? candidate)) {
                _byRun[replacement] = candidate;
            }
        }

        internal void FinalizeRuns(IEnumerable<SvgTextRun> runs) {
            foreach (SvgTextRun run in runs) {
                if (_byRun.TryGetValue(run, out SvgContentSafetyCandidate? candidate)) candidate.Include(run);
            }
        }
    }

    private sealed class SvgContentSafetyTarget {
        private readonly XText _text;

        internal SvgContentSafetyTarget(XText text) {
            _text = text;
        }

        internal void Remove(IEnumerable<OfficeContentSafetyFinding> findings) {
            OfficeContentSafetyFinding[] selected = findings.ToArray();
            if (selected.Any(item => item.Kind != OfficeContentConcealmentKind.NonPrintingUnicode)) {
                _text.Remove();
                return;
            }

            string value = _text.Value;
            foreach (OfficeContentSafetyFinding finding in selected.OrderByDescending(item => item.SourceTextOffset ?? -1)) {
                if (!finding.SourceTextOffset.HasValue || !finding.SourceTextLength.HasValue) {
                    throw new InvalidOperationException("The selected SVG Unicode finding has no exact source range.");
                }
                int offset = finding.SourceTextOffset.Value;
                int length = finding.SourceTextLength.Value;
                if (offset < 0 || length <= 0 || offset > value.Length - length) {
                    throw new InvalidOperationException("The selected SVG Unicode finding no longer matches its source text.");
                }
                value = value.Remove(offset, length);
            }
            _text.Value = value;
        }
    }

    private readonly struct SvgContentSafetyConcealment {
        internal SvgContentSafetyConcealment(
            OfficeContentConcealmentKind kind,
            string evidence,
            OfficeContentSafetyRisk risk = OfficeContentSafetyRisk.ContextDependent) {
            Kind = kind;
            Evidence = evidence;
            Risk = risk;
        }

        internal OfficeContentConcealmentKind Kind { get; }
        internal string Evidence { get; }
        internal OfficeContentSafetyRisk Risk { get; }
    }

    private readonly struct SvgVisualComparison {
        internal SvgVisualComparison(int changedPixels, double maximumContrastRatio, bool hasTransparentBackdrop) {
            ChangedPixels = changedPixels;
            MaximumContrastRatio = maximumContrastRatio;
            HasTransparentBackdrop = hasTransparentBackdrop;
        }

        internal int ChangedPixels { get; }
        internal double MaximumContrastRatio { get; }
        internal bool HasTransparentBackdrop { get; }
    }

    private static bool IsNativeSvgElement(XElement element, XNamespace svgNamespace) =>
        element.Name.Namespace == svgNamespace;

    private static bool IsSupportedSvgElementNamespace(XElement element) =>
        element.Name.NamespaceName.Length == 0 ||
        element.Name.NamespaceName.Equals("http://www.w3.org/2000/svg", StringComparison.Ordinal);
}
