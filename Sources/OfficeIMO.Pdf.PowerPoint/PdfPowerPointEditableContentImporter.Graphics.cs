using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private const double ClipTolerance = 0.75D;
    private const int MaximumGroupDepth = 24;

    /// <summary>The visible window of a drawing in page points; a side at the edge of the page is open, because the slide ends there too.</summary>
    private readonly record struct VisibleWindow(double Left, double Top, double Right, double Bottom) {
        internal static VisibleWindow Open => new(double.NegativeInfinity, double.NegativeInfinity, double.PositiveInfinity, double.PositiveInfinity);
        internal bool IsEmpty => Right <= Left || Bottom <= Top;
        internal VisibleWindow Intersect(double left, double top, double right, double bottom) =>
            new(Math.Max(Left, left), Math.Max(Top, top), Math.Min(Right, right), Math.Min(Bottom, bottom));
        internal bool Contains(double left, double top, double right, double bottom, double tolerance) =>
            left >= Left - tolerance && top >= Top - tolerance && right <= Right + tolerance && bottom <= Bottom + tolerance;
        internal bool Misses(double left, double top, double right, double bottom) =>
            right < Left || left > Right || bottom < Top || top > Bottom;
    }

    /// <summary>A shape, picture or kept region of the page, in the order the page paints them.</summary>
    private sealed class EditableGraphic {
        internal double Order { get; set; }
        internal EditableBounds Bounds { get; set; }
        /// <summary>Whether text painted before it disappears behind it.</summary>
        internal bool Covers { get; set; }
        internal OfficeDrawingShape? Shape { get; set; }
        internal PlacedImage? Image { get; set; }
        internal KeptRegion? Kept { get; set; }
    }

    private sealed record PlacedImage(PdfCore.PdfLogicalImage Image, PdfCore.PdfImagePlacement Placement, PdfCore.PdfImagePlacementImportAssessment Assessment) {
        /// <summary>The drawn picture, for when the file of the image cannot be placed.</summary>
        internal KeptRegion? Fallback { get; set; }
    }

    /// <summary>Drawing elements that have no editable form and become one picture of what the page shows of them.</summary>
    private sealed record KeptRegion(OfficeDrawing Canvas, List<OfficeDrawingElement> Elements, OfficeTransform ToPage, VisibleWindow Window, bool HoldsImage) {
        /// <summary>The text that a slide can't hold as text and the picture therefore shows, with the drawing that has its fonts.</summary>
        internal Func<OfficeDrawingElement, bool>? KeepsText { get; init; }
        internal OfficeDrawing? Page { get; init; }
        internal OfficeBlendMode BlendMode { get; } = Elements[0] is OfficeDrawingEffectGroup effect ? effect.BlendMode : OfficeBlendMode.Normal;
    }

    /// <summary>Sorts what the page draws into native shapes, pictures and regions kept as pictures.</summary>
    private sealed class GraphicsCollector {
        private readonly PdfCore.PdfLogicalPage _page;
        private readonly EditablePagePlacement _placement;
        private readonly IReadOnlyList<EditableBounds> _tableBounds;
        private readonly CancellationToken _cancellationToken;
        private readonly double _pageWidth, _pageHeight;
        private readonly Dictionary<double, Queue<PlacedImage>> _images = new();
        private readonly HashSet<object> _writtenText = new();
        // The painting orders of text that the page shows and that has no text box.
        private readonly HashSet<double> _unwrittenText = new(), _unreadableText = new();
        private readonly IReadOnlyCollection<double> _unmappedText;
        private OfficeDrawing? _drawing;
        private readonly SlideLinks _links;
        private bool _strict;

        internal GraphicsCollector(PdfCore.PdfLogicalPage page, EditablePagePlacement placement, IReadOnlyList<EditableBounds> tableBounds, IReadOnlyList<PdfCore.PdfLogicalTextBlock> artifacts, SlideLinks links, CancellationToken cancellationToken) {
            _page = page;
            _placement = placement;
            _tableBounds = tableBounds;
            _links = links;
            _cancellationToken = cancellationToken;
            (_pageWidth, _pageHeight) = page.GetVisualPageSize();
            foreach (PdfCore.PdfTextSpan span in page.TextBlocks.Concat(artifacts).SelectMany(static block => block.Spans)) {
                if (span.CanProjectReadableText(page)) {
                    if (span.ContentOrderKey is { } key) _writtenText.Add(key);
                } else if (span.IsVisible && !string.IsNullOrWhiteSpace(span.Text)) _unwrittenText.Add(span.PaintOrder);
            }
            _unwrittenText.ExceptWith(page.TextBlocks.Concat(artifacts).SelectMany(static block => block.Spans).Where(span => span.CanProjectReadableText(page)).Select(static span => span.PaintOrder));
            _unmappedText = page.UnmappedTextPaintOrders;
            _unwrittenText.UnionWith(_unmappedText);
        }

        internal List<EditableGraphic> Graphics { get; private set; } = new();

        /// <summary>Whether to collect drawings without an editable form.</summary>
        internal bool KeepsRegions { get; set; } = true;

        /// <summary>Drawn elements that need no object of their own: hidden, off the page or part of a native table.</summary>
        internal int Settled { get; private set; }

        /// <summary>Pieces of text whose letters have no known characters, so that only a picture can show them.</summary>
        internal int UnreadableText => _unreadableText.Count;

        internal void AddImage(PlacedImage image) {
            if (!_images.TryGetValue(image.Placement.PaintOrder, out Queue<PlacedImage>? queue)) _images.Add(image.Placement.PaintOrder, queue = new Queue<PlacedImage>());
            queue.Enqueue(image);
        }

        internal void Collect(OfficeDrawing? drawing) {
            double order = double.NegativeInfinity;
            _drawing = drawing;
            if (drawing != null) {
                foreach (OfficeDrawingElement element in drawing.Elements) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    // A group made for clipping or blending has the order of what it holds. The annotations of a page have none and lie above its content.
                    order = Math.Max(order, FindFirstOrder(element) ?? double.MaxValue);
                    Visit(drawing, element, order, OfficeTransform.Identity, VisibleWindow.Open, 1D, 0);
                }
            }
            // Images that the drawing does not show on their own keep their place among the rest.
            foreach (PlacedImage image in _images.Values.SelectMany(static queue => queue).OrderBy(static image => image.Placement.PaintOrder)) {
                if (!image.Assessment.CanImport) {
                    Graphics.Add(new EditableGraphic { Order = image.Placement.PaintOrder, Image = image });
                    continue;
                }
                int index = Graphics.FindIndex(graphic => graphic.Order > image.Placement.PaintOrder);
                Graphics.Insert(index < 0 ? Graphics.Count : index, CreateImageGraphic(image, image.Placement.PaintOrder));
            }
        }

        private static double? FindFirstOrder(OfficeDrawingElement element) {
            if (element.SourcePaintOrder is { } own) return own;
            OfficeDrawing? inner = (element as OfficeDrawingGroup)?.InnerDrawing ?? (element as OfficeDrawingEffectGroup)?.InnerDrawing;
            return inner?.Elements.Select(FindFirstOrder).FirstOrDefault(static order => order != null);
        }

        // Returns false only while a group is tried as shapes and holds something that has no editable form.
        private bool Visit(OfficeDrawing canvas, OfficeDrawingElement element, double order, OfficeTransform toPage, VisibleWindow window, double opacity, int depth) {
            if (element.SourcePaintOrder is { } own) order = Math.Max(order, own);
            // Letters drawn as shapes come with the text itself.
            if (element is OfficeDrawingText unwritten && KeepsText(unwritten) && !window.IsEmpty && !_strict) {
                if (HoldsUnreadableText(unwritten) || _unmappedText.Contains(order)) _unreadableText.Add(order);
                return Keep(canvas, element, order, toPage, window, opacity, covers: false);
            }
            if (element is OfficeDrawingText or OfficeDrawingRichText or OfficeDrawingLink || element.SourceTextKey is { } text && _writtenText.Contains(text)) return true;
            if (window.IsEmpty) {
                Settled++;
                return true;
            }
            switch (element) {
                case OfficeDrawingShape shape:
                    return VisitShape(canvas, shape, order, toPage, window, opacity);
                case OfficeDrawingImage image:
                    return VisitImage(canvas, image, order, toPage, window, opacity);
                case OfficeDrawingGroup group when depth < MaximumGroupDepth && group.FrameTransform is not { HasTransform: true } && TryGetRectangle(group.ClipPath, out var clip) && IsUpright(toPage): {
                    var bounds = toPage.TransformRectangleBounds(group.X + clip.Left, group.Y + clip.Top, clip.Right - clip.Left, clip.Bottom - clip.Top);
                    OfficeTransform inner = OfficeTransform.Translate(group.X + group.ContentOffsetX, group.Y + group.ContentOffsetY).Then(toPage);
                    return VisitAll(group.InnerDrawing, order, inner, Narrow(window, bounds), opacity, depth);
                }
                case OfficeDrawingEffectGroup effect when depth < MaximumGroupDepth && effect.BlendMode == OfficeBlendMode.Normal && effect.SoftMask == null &&
                    effect.InnerDrawing.PostCompositionColorTransform == null &&
                    // Pieces that overlap would show through each other.
                    (effect.Opacity >= 1D || CountPainted(effect.InnerDrawing) <= 1): {
                    OfficeTransform inner = effect.Transform.Then(toPage);
                    double combined = opacity * effect.Opacity;
                    if (IsUpright(inner)) {
                        var bounds = inner.TransformRectangleBounds(0D, 0D, effect.InnerDrawing.Width, effect.InnerDrawing.Height);
                        return VisitAll(effect.InnerDrawing, order, inner, Narrow(window, bounds), combined, depth);
                    }
                    if (TryAsShapes(effect.InnerDrawing, order, inner, window, combined, depth)) return true;
                    return Keep(canvas, element, order, toPage, window, opacity, covers: true);
                }
                case OfficeDrawingEffectGroup effect:
                    if (CountPainted(effect.InnerDrawing) == 0) return true;
                    // A blended layer over text, such as a highlighter, tints the text rather than hiding it.
                    return Keep(canvas, element, order, toPage, window, opacity, effect.BlendMode == OfficeBlendMode.Normal && effect.Opacity > 0.5D);
                default:
                    return Keep(canvas, element, order, toPage, window, opacity, covers: true);
            }
        }

        private bool KeepsText(OfficeDrawingElement element) => element is OfficeDrawingText text &&
            (HoldsUnreadableText(text) || text.SourcePaintOrder is { } order && _unwrittenText.Contains(order));

        private static bool HoldsUnreadableText(OfficeDrawingText text) => text.Text.IndexOf('\uFDD0') >= 0;

        private bool VisitAll(OfficeDrawing canvas, double order, OfficeTransform toPage, VisibleWindow window, double opacity, int depth) {
            foreach (OfficeDrawingElement child in canvas.Elements) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (!Visit(canvas, child, order, toPage, window, opacity, depth + 1)) return false;
            }
            return true;
        }

        private bool TryAsShapes(OfficeDrawing canvas, double order, OfficeTransform toPage, VisibleWindow window, double opacity, int depth) {
            List<EditableGraphic> outer = Graphics;
            bool strict = _strict;
            int settled = Settled;
            Graphics = new List<EditableGraphic>();
            _strict = true;
            bool complete = VisitAll(canvas, order, toPage, window, opacity, depth);
            if (complete) outer.AddRange(Graphics);
            else Settled = settled;
            Graphics = outer;
            _strict = strict;
            return complete;
        }

        private VisibleWindow Narrow(VisibleWindow window, (double Left, double Top, double Right, double Bottom) bounds) => window.Intersect(
            bounds.Left <= ClipTolerance ? double.NegativeInfinity : bounds.Left,
            bounds.Top <= ClipTolerance ? double.NegativeInfinity : bounds.Top,
            bounds.Right >= _pageWidth - ClipTolerance ? double.PositiveInfinity : bounds.Right,
            bounds.Bottom >= _pageHeight - ClipTolerance ? double.PositiveInfinity : bounds.Bottom);

        private bool VisitShape(OfficeDrawing canvas, OfficeDrawingShape source, double order, OfficeTransform toPage, VisibleWindow window, double opacity) {
            OfficeShape shape = source.Shape;
            OfficeTransform transform = OfficeTransform.Translate(source.X, source.Y).Then(toPage);
            if (shape.Transform is { } own) transform = own.Then(transform);
            if (shape.ClipPath != null || shape.FillGradient != null || shape.FillRadialGradient != null || shape.StrokeGradient != null || shape.StrokeRadialGradient != null ||
                shape.Shadow != null || shape.Glow != null || !TryPlaceShape(shape, transform, out OfficeDrawingShape? placed)) {
                return Keep(canvas, source, order, toPage, window, opacity, covers: true);
            }
            if (placed == null || !TryTrim(ref placed, window, out bool visible)) return placed == null ? Settle() : Keep(canvas, source, order, toPage, window, opacity, covers: true);
            if (!visible) return Settle();

            if (opacity < 1D) {
                placed.Shape.FillOpacity = (placed.Shape.FillOpacity ?? 1D) * opacity;
                placed.Shape.StrokeOpacity = (placed.Shape.StrokeOpacity ?? 1D) * opacity;
            }
            EditableBounds bounds = _placement.Map(placed.X, placed.Y, placed.Shape.Width, placed.Shape.Height);
            bool inTable = _tableBounds.Any(table => !IsBehind(table, bounds) &&
                (table.Inflate(2D * _placement.Scale).ContainsCenterOf(bounds) || table.OverlapFractionOf(bounds) >= 0.6D));
            if (BelongsToText(placed, inTable)) return Settle();
            if (inTable) {
                // Cell fills and rules are carried by the native table.
                return Settle();
            }
            Graphics.Add(new EditableGraphic {
                Order = order,
                Bounds = bounds,
                Shape = placed,
                Covers = placed.Shape.Kind != OfficeShapeKind.Line && placed.Shape.FillColor is { A: > 0 } && (placed.Shape.FillOpacity ?? 1D) > 0D
            });
            return true;

            bool Settle() {
                Settled++;
                return true;
            }
        }

        /// <summary>Whether a shape, such as the page background, a card or a frame, holds the whole table and shows around it.</summary>
        private bool IsBehind(EditableBounds table, EditableBounds shape) {
            double margin = 2D * _placement.Scale;
            return shape.OverlapFractionOf(table) >= 0.99D && (shape.Width > table.Width + margin * 2D || shape.Height > table.Height + margin * 2D);
        }

        /// <summary>Whether a line is drawn right under or through whole pieces of text, which carry it from then on.</summary>
        private bool BelongsToText(OfficeDrawingShape line, bool inTable) {
            OfficeShape shape = line.Shape;
            double left = line.X, right = line.X + shape.Width, middle = line.Y + shape.Height / 2D;
            double thickness = shape.Kind == OfficeShapeKind.Line ? Math.Max(shape.Height, shape.StrokeWidth) : shape.Height;
            if (_strict || _page.RotationDegrees != 0 || shape.Width < 3D || shape.StrokeDashStyle != OfficeStrokeDashStyle.Solid ||
                shape.Kind != OfficeShapeKind.Line && (shape.Kind is not (OfficeShapeKind.Rectangle or OfficeShapeKind.Path) || shape.FillColor is not { A: > 0 })) return false;
            foreach (PdfCore.PdfLogicalTextBlock text in _page.TextBlocks) {
                double size = text.FontSize;
                if (shape.Height > size * 0.15D || text.Spans.Count == 0) continue;
                double baseline = _page.TransformBoundsToVisual(text.XStart, text.BaselineY, text.XEnd, text.BaselineY + 0.01D).Bottom, below = (middle - baseline) / size;
                bool struck = below is <= -0.15D and >= -0.45D;
                if (!struck && below is not (>= 0.03D and <= 0.3D)) continue;
                PdfCore.PdfTextSpan[] covered = FindCoveredSpans(text, left, right, size * 0.25D);
                if (covered.Length == 0) continue;
                OfficeColor color = (shape.Kind == OfficeShapeKind.Line ? shape.StrokeColor : shape.FillColor) ?? OfficeColor.Black;
                double opacity = color.A / 255D * ((shape.Kind == OfficeShapeKind.Line ? shape.StrokeOpacity : shape.FillOpacity) ?? 1D);
                bool ownColor = covered.Any(span => !SameColor(span.Color ?? OfficeColor.Black, color));
                // A slide draws its underline a twentieth of the letters thick. A bar, one in another colour that is clearly
                // thicker or lower, and one that shows through more than the text stay lines. A table has no lines of its own, so these become the underline in it.
                if (thickness > size * 0.15D && (ownColor || !inTable) || !inTable && covered.Any(span => (span.Color?.A ?? byte.MaxValue) / 255D - opacity > 0.02D) ||
                    ownColor && (struck || opacity < 1D || thickness > size * 0.09D || below > 0.2D)) {
                    _links.AddDrawnLine(covered, new DrawnLine(left, right, struck, color, Kept: true));
                    return false;
                }
                _links.AddDrawnLine(covered, new DrawnLine(left, right, struck, ownColor ? color : null));
                return true;
            }
            return false;
        }

        /// <summary>The spans with the characters that a line covers, or none where it begins or ends away from them.</summary>
        private static PdfCore.PdfTextSpan[] FindCoveredSpans(PdfCore.PdfLogicalTextBlock text, double left, double right, double tolerance) {
            (PdfCore.PdfTextSpan? Span, double Left, double Right)[] characters = PdfCore.PdfLogicalInlineText.MeasureCharacters(text).Where(static character => character.Span != null).ToArray();
            int first = Array.FindIndex(characters, character => DrawnLine.Covers(left, right, character.Left, character.Right));
            if (first < 0) return Array.Empty<PdfCore.PdfTextSpan>();
            int last = Array.FindLastIndex(characters, character => DrawnLine.Covers(left, right, character.Left, character.Right));
            // The line may go on below the spaces beside the words, but not below their neighbours.
            double before = first > 0 ? Math.Min(characters[first - 1].Right, characters[first].Left) : characters[first].Left;
            double after = last + 1 < characters.Length ? Math.Max(characters[last + 1].Left, characters[last].Right)
                : text.Spans.Max(static span => span.X + span.Advance) + tolerance;
            if (left < before - tolerance || left > characters[first].Left + tolerance || right > after + tolerance || right < characters[last].Right - tolerance) return Array.Empty<PdfCore.PdfTextSpan>();
            return characters.Skip(first).Take(last - first + 1).Select(static character => character.Span!).Distinct().ToArray();
        }

        private static bool SameColor(OfficeColor left, OfficeColor right) =>
            Math.Abs(left.R - right.R) + Math.Abs(left.G - right.G) + Math.Abs(left.B - right.B) <= 48;

        private bool VisitImage(OfficeDrawing canvas, OfficeDrawingImage image, double order, OfficeTransform toPage, VisibleWindow window, double opacity) {
            if (_strict) return false;
            if (!_images.TryGetValue(order, out Queue<PlacedImage>? queue) || queue.Count == 0) return Keep(canvas, image, order, toPage, window, opacity, covers: true);
            PlacedImage placed = queue.Dequeue();
            if (placed.Assessment.IsSuppressed) return true;
            var fallback = new KeptRegion(canvas, new List<OfficeDrawingElement> { image }, toPage, window, HoldsImage: true);
            // The policy reads the opacity of the placement; a group around it can add its own.
            if (!placed.Assessment.CanImport || opacity < 1D) return AddKept(fallback, order, covers: true);
            placed.Fallback = fallback;
            Graphics.Add(CreateImageGraphic(placed, order));
            return true;
        }

        private EditableGraphic CreateImageGraphic(PlacedImage image, double order) {
            (double x, double y, double width, double height) = image.Assessment.GetVisibleBounds(image.Placement);
            PdfCore.PdfVisualBounds visual = _page.TransformBoundsToVisual(x, y, x + width, y + height);
            return new EditableGraphic { Order = order, Bounds = _placement.Map(visual.Left, visual.Top, visual.Width, visual.Height), Covers = true, Image = image };
        }

        // Pictures inside a region that is kept as a whole are part of it.
        private void TakeImages(OfficeDrawingElement element, double order) {
            order = element.SourcePaintOrder ?? order;
            if (((element as OfficeDrawingGroup)?.InnerDrawing ?? (element as OfficeDrawingEffectGroup)?.InnerDrawing) is not { } inner) {
                if (HoldsImage(element)) _images.Remove(order);
                return;
            }
            _images.Remove(order);
            foreach (OfficeDrawingElement child in inner.Elements) TakeImages(child, order);
        }

        private bool Keep(OfficeDrawing canvas, OfficeDrawingElement element, double order, OfficeTransform toPage, VisibleWindow window, double opacity, bool covers) {
            if (_strict) return false;
            if (KeepsRegions && element is OfficeDrawingGroup or OfficeDrawingEffectGroup) TakeImages(element, order);
            if (opacity < 1D) {
                // The opacity belongs to a group around the element.
                var layer = new OfficeDrawing(canvas.Width, canvas.Height);
                layer.AddEffectDrawing(canvas.CreateElementWithoutText(element, KeepsText), OfficeTransform.Identity, opacity);
                canvas = layer;
                element = layer.Elements[0];
            }
            return AddKept(new KeptRegion(canvas, new List<OfficeDrawingElement> { element }, toPage, window, HoldsImage(element)) { KeepsText = KeepsText, Page = _drawing }, order, covers);
        }

        private bool AddKept(KeptRegion region, double order, bool covers) {
            if (!KeepsRegions) return true;
            (double Left, double Top, double Right, double Bottom) bounds = MeasureKept(region, _pageWidth, _pageHeight, _cancellationToken);
            if (bounds.Right <= bounds.Left || bounds.Bottom <= bounds.Top) {
                Settled++;
                return true;
            }
            EditableBounds mapped = _placement.Map(bounds.Left, bounds.Top, bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
            // Pieces of one drawing that follow each other and overlap, such as the bands of a shading, stay one picture.
            if (Graphics.Count > 0 && Graphics[Graphics.Count - 1] is { Kept: { } previous } last && ReferenceEquals(previous.Canvas, region.Canvas) &&
                previous.Window == region.Window && last.Covers == covers && previous.BlendMode == OfficeBlendMode.Normal && region.BlendMode == OfficeBlendMode.Normal && previous.HoldsImage == region.HoldsImage) {
                EditableBounds union = last.Bounds.Union(mapped);
                double pieces = last.Bounds.Width * last.Bounds.Height + mapped.Width * mapped.Height;
                // The letters of a word belong together too.
                if (union.Width * union.Height <= pieces || last.Order.Equals(order) && previous.Elements[0] is OfficeDrawingText && region.Elements[0] is OfficeDrawingText) {
                    previous.Elements.AddRange(region.Elements);
                    last.Bounds = union;
                    last.Order = order;
                    return true;
                }
            }
            Graphics.Add(new EditableGraphic { Order = order, Bounds = mapped, Covers = covers, Kept = region });
            return true;
        }
    }

    private static bool HoldsImage(OfficeDrawingElement element) => element switch {
        OfficeDrawingImage or OfficeDrawingImagePattern => true,
        OfficeDrawingGroup group => group.InnerDrawing.Elements.Any(HoldsImage),
        OfficeDrawingEffectGroup effect => effect.InnerDrawing.Elements.Any(HoldsImage),
        _ => false
    };

    private static int CountPainted(OfficeDrawing drawing) => drawing.Elements.Sum(static element => element switch {
        OfficeDrawingText or OfficeDrawingRichText or OfficeDrawingLink => 0,
        OfficeDrawingGroup group => CountPainted(group.InnerDrawing),
        OfficeDrawingEffectGroup effect => CountPainted(effect.InnerDrawing),
        _ => 1
    });

    /// <summary>Whether a transform only moves and scales, so that rectangles, clips and pictures stay as they are.</summary>
    private static bool IsUpright(OfficeTransform transform) =>
        Math.Abs(transform.M12) < 0.000001D && Math.Abs(transform.M21) < 0.000001D && transform.M11 > 0D && transform.M22 > 0D;

    private static bool TryGetRectangle(OfficeClipPath clip, out (double Left, double Top, double Right, double Bottom) bounds) {
        bounds = (0D, 0D, clip.Width, clip.Height);
        return clip.Kind == OfficeClipPathKind.Rectangle || clip.Kind == OfficeClipPathKind.Path && TryGetRectangle(clip.Commands, out bounds);
    }

    // One closed outline with four corners along the axes, whatever points lie between them.
    private static bool TryGetRectangle(IReadOnlyList<OfficePathCommand> commands, out (double Left, double Top, double Right, double Bottom) bounds) {
        bounds = default;
        var points = new List<OfficePoint>();
        foreach (OfficePathCommand command in commands) {
            if (command.Kind == OfficePathCommandKind.Close) continue;
            if (command.Kind != OfficePathCommandKind.LineTo && (command.Kind != OfficePathCommandKind.MoveTo || points.Count > 0)) return false;
            points.Add(command.Point);
        }
        if (points.Count < 4) return false;
        double left = points.Min(static point => point.X), top = points.Min(static point => point.Y);
        double right = points.Max(static point => point.X), bottom = points.Max(static point => point.Y), area = 0D;
        for (int index = 0; index < points.Count; index++) {
            OfficePoint point = points[index], next = points[(index + 1) % points.Count];
            if (Math.Abs(point.X - next.X) > 0.01D && Math.Abs(point.Y - next.Y) > 0.01D) return false;
            area += point.X * next.Y - next.X * point.Y;
        }
        bounds = (left, top, right, bottom);
        double full = (right - left) * (bottom - top);
        return full > 0D && Math.Abs(Math.Abs(area) / 2D - full) <= full * 0.001D;
    }

    /// <summary>
    /// Places a shape on the page. The result is null when nothing of it can show; false means that PowerPoint has no
    /// shape for it.
    /// </summary>
    private static bool TryPlaceShape(OfficeShape source, OfficeTransform transform, out OfficeDrawingShape? placed) {
        placed = null;
        bool filled = source.Kind != OfficeShapeKind.Line && source.FillColor is { A: > 0 } && (source.FillOpacity ?? 1D) > 0D;
        bool stroked = source.StrokeColor is { A: > 0 } && source.StrokeWidth > 0D && (source.StrokeOpacity ?? 1D) > 0D;
        if (!filled && !stroked) return true;
        bool alongAxes = Math.Abs(transform.M12) < 0.000001D && Math.Abs(transform.M21) < 0.000001D;
        if (source.Kind is OfficeShapeKind.Rectangle or OfficeShapeKind.RoundedRectangle or OfficeShapeKind.Ellipse && alongAxes) {
            var bounds = transform.TransformRectangleBounds(0D, 0D, source.Width, source.Height);
            double width = Math.Max(0.01D, bounds.Right - bounds.Left), height = Math.Max(0.01D, bounds.Bottom - bounds.Top);
            OfficeShape shape = source.Kind switch {
                OfficeShapeKind.Rectangle => OfficeShape.Rectangle(width, height),
                OfficeShapeKind.Ellipse => OfficeShape.Ellipse(width, height),
                _ => OfficeShape.RoundedRectangle(width, height, Math.Min(source.CornerRadius * Math.Abs(transform.M11), Math.Min(width, height) / 2D))
            };
            placed = new OfficeDrawingShape(CopyStyle(source, shape, transform, filled, stroked), bounds.Left, bounds.Top);
            return true;
        }

        List<OfficePathCommand> commands;
        switch (source.Kind) {
            case OfficeShapeKind.Line when source.Points.Count >= 2:
                return TryPlaceLine(source, transform.TransformPoint(source.Points[0]), transform.TransformPoint(source.Points[source.Points.Count - 1]), transform, out placed);
            case OfficeShapeKind.Rectangle:
                commands = Outline(new[] { new OfficePoint(0D, 0D), new OfficePoint(source.Width, 0D), new OfficePoint(source.Width, source.Height), new OfficePoint(0D, source.Height) });
                break;
            case OfficeShapeKind.Polygon when source.Points.Count >= 3:
                commands = Outline(source.Points);
                break;
            case OfficeShapeKind.Path when source.PathCommands.Count is > 1 and <= PptCore.PowerPointSlide.MaximumCustomGeometryCommands:
                commands = source.PathCommands.Select(command => TransformCommand(command, transform)).ToList();
                break;
            default:
                return false;
        }

        double left = double.PositiveInfinity, top = double.PositiveInfinity, right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        foreach (OfficePoint point in PptCore.PowerPointSlide.FlattenContour(commands)) {
            left = Math.Min(left, point.X); right = Math.Max(right, point.X);
            top = Math.Min(top, point.Y); bottom = Math.Max(bottom, point.Y);
        }
        if (!(right >= left) || !(bottom >= top) || double.IsInfinity(right - left) || double.IsInfinity(bottom - top)) return false;
        // A path without height or width is a line, and its fill has no area.
        if (right - left < 0.01D || bottom - top < 0.01D) {
            return !stroked || TryPlaceLine(source, new OfficePoint(left, top), new OfficePoint(right, bottom), transform, out placed);
        }
        OfficeFillRule rule = OfficeFillRule.NonZero;
        if (filled && source.FillRule == OfficeFillRule.EvenOdd && !TryWindForNonZero(ref commands)) return false;
        OfficeTransform toOrigin = OfficeTransform.Translate(-left, -top);
        OfficeShape path = OfficeShape.Path(right - left, bottom - top, commands.Select(command => TransformCommand(command, toOrigin)));
        path.FillRule = rule;
        placed = new OfficeDrawingShape(CopyStyle(source, path, transform, filled, stroked), left, top);
        return true;

        List<OfficePathCommand> Outline(IReadOnlyList<OfficePoint> points) {
            var outline = new List<OfficePathCommand>(points.Count + 1);
            for (int index = 0; index < points.Count; index++) {
                OfficePoint point = transform.TransformPoint(points[index]);
                outline.Add(index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point));
            }
            outline.Add(OfficePathCommand.Close());
            return outline;
        }
    }

    private static bool TryPlaceLine(OfficeShape source, OfficePoint start, OfficePoint end, OfficeTransform transform, out OfficeDrawingShape? placed) {
        double left = Math.Min(start.X, end.X), top = Math.Min(start.Y, end.Y);
        placed = null;
        if (start.X.Equals(end.X) && start.Y.Equals(end.Y)) return true;
        OfficeShape line = OfficeShape.Line(new OfficePoint(start.X - left, start.Y - top), new OfficePoint(end.X - left, end.Y - top));
        placed = new OfficeDrawingShape(CopyStyle(source, line, transform, filled: false, stroked: true), left, top);
        return true;
    }

    private static OfficePathCommand TransformCommand(OfficePathCommand command, OfficeTransform transform) => command.Kind switch {
        OfficePathCommandKind.MoveTo => OfficePathCommand.MoveTo(transform.TransformPoint(command.Point)),
        OfficePathCommandKind.LineTo => OfficePathCommand.LineTo(transform.TransformPoint(command.Point)),
        OfficePathCommandKind.QuadraticBezierTo => OfficePathCommand.QuadraticBezierTo(transform.TransformPoint(command.ControlPoint1), transform.TransformPoint(command.Point)),
        OfficePathCommandKind.CubicBezierTo => OfficePathCommand.CubicBezierTo(transform.TransformPoint(command.ControlPoint1), transform.TransformPoint(command.ControlPoint2), transform.TransformPoint(command.Point)),
        _ => OfficePathCommand.Close()
    };

    private static OfficeShape CopyStyle(OfficeShape source, OfficeShape target, OfficeTransform transform, bool filled, bool stroked) {
        target.FillColor = filled ? source.FillColor : null;
        target.FillOpacity = source.FillOpacity;
        target.StrokeColor = stroked ? source.StrokeColor : null;
        target.StrokeOpacity = source.StrokeOpacity;
        double scale = Math.Sqrt(Math.Abs(transform.M11 * transform.M22 - transform.M12 * transform.M21));
        target.StrokeWidth = Math.Min(MaximumOutlineWidth, source.StrokeWidth * scale);
        target.StrokeDashStyle = source.StrokeDashStyle;
        target.StrokeLineCap = source.StrokeLineCap;
        target.StrokeLineJoin = source.StrokeLineJoin;
        return target;
    }

    /// <summary>
    /// Winds the outlines of a shape so that the non-zero rule, the only one a slide knows, leaves the same holes as the
    /// even-odd rule: each outline runs against the one around it. Outlines that cross are refused.
    /// </summary>
    private static bool TryWindForNonZero(ref List<OfficePathCommand> commands) {
        const int MaximumContours = 64;
        var contours = new List<List<OfficePathCommand>>();
        foreach (OfficePathCommand command in commands) {
            if (command.Kind == OfficePathCommandKind.MoveTo) contours.Add(new List<OfficePathCommand>());
            if (contours.Count == 0 || contours.Count > MaximumContours) return false;
            contours[contours.Count - 1].Add(command);
        }
        contours.RemoveAll(static contour => contour.Count < 3);
        if (contours.Count == 0) return false;
        var outlines = contours.Select(static contour => PptCore.PowerPointSlide.FlattenContour(contour)).ToList();
        // An outline that crosses itself, such as a star, has holes of its own.
        if (!contours.All(static contour => PptCore.PowerPointSlide.CanEncodeEvenOddFillAsNonZero(contour))) return false;
        if (contours.Count == 1) return true;
        var bounds = outlines.Select(static outline => (Left: outline.Min(static point => point.X), Top: outline.Min(static point => point.Y),
            Right: outline.Max(static point => point.X), Bottom: outline.Max(static point => point.Y))).ToList();
        var result = new List<OfficePathCommand>(commands.Count);
        for (int index = 0; index < contours.Count; index++) {
            int around = 0;
            for (int other = 0; other < contours.Count; other++) {
                if (other == index) continue;
                var (a, b) = (bounds[index], bounds[other]);
                if (a.Right <= b.Left || b.Right <= a.Left || a.Bottom <= b.Top || b.Bottom <= a.Top) continue;
                bool inside = a.Left > b.Left && a.Top > b.Top && a.Right < b.Right && a.Bottom < b.Bottom;
                bool contains = b.Left > a.Left && b.Top > a.Top && b.Right < a.Right && b.Bottom < a.Bottom;
                if (!inside && !contains) return false;
                if (!inside) continue;
                int corners = outlines[index].Count(point => IsInside(point, outlines[other]));
                if (corners != 0 && corners != outlines[index].Count) return false;
                if (corners > 0) around++;
            }
            double area = 0D;
            for (int point = 0; point < outlines[index].Count; point++) {
                OfficePoint current = outlines[index][point], next = outlines[index][(point + 1) % outlines[index].Count];
                area += current.X * next.Y - next.X * current.Y;
            }
            result.AddRange(area > 0D == (around % 2 == 0) ? contours[index] : Reverse(contours[index]));
        }
        commands = result;
        return true;
    }

    private static bool IsInside(OfficePoint point, List<OfficePoint> outline) {
        bool inside = false;
        for (int index = 0, previous = outline.Count - 1; index < outline.Count; previous = index++) {
            OfficePoint a = outline[index], b = outline[previous];
            if (a.Y > point.Y != b.Y > point.Y && point.X < (b.X - a.X) * (point.Y - a.Y) / (b.Y - a.Y) + a.X) inside = !inside;
        }
        return inside;
    }

    private static List<OfficePathCommand> Reverse(List<OfficePathCommand> contour) {
        var drawn = contour.Where(static command => command.Kind != OfficePathCommandKind.Close).ToList();
        var reversed = new List<OfficePathCommand>(contour.Count) { OfficePathCommand.MoveTo(drawn[drawn.Count - 1].Point) };
        for (int index = drawn.Count - 1; index > 0; index--) {
            OfficePoint end = drawn[index - 1].Point;
            reversed.Add(drawn[index].Kind switch {
                OfficePathCommandKind.QuadraticBezierTo => OfficePathCommand.QuadraticBezierTo(drawn[index].ControlPoint1, end),
                OfficePathCommandKind.CubicBezierTo => OfficePathCommand.CubicBezierTo(drawn[index].ControlPoint2, drawn[index].ControlPoint1, end),
                _ => OfficePathCommand.LineTo(end)
            });
        }
        reversed.Add(OfficePathCommand.Close());
        return reversed;
    }

    /// <summary>Cuts a placed shape to the visible window. False means that the cut has no editable form.</summary>
    private static bool TryTrim(ref OfficeDrawingShape placed, VisibleWindow window, out bool visible) {
        OfficeShape shape = placed.Shape;
        double left = placed.X, top = placed.Y, right = left + shape.Width, bottom = top + shape.Height;
        double reach = shape.StrokeColor.HasValue ? shape.StrokeWidth / 2D : 0D;
        visible = !window.Misses(left - reach, top - reach, right + reach, bottom + reach);
        if (!visible || window.Contains(left, top, right, bottom, reach + ClipTolerance)) return true;
        bool line = shape.Kind == OfficeShapeKind.Line && (shape.Width < 0.01D || shape.Height < 0.01D);
        if (!line && (shape.Kind != OfficeShapeKind.Rectangle || shape.StrokeColor.HasValue)) return false;
        left = Math.Max(left, window.Left);
        top = Math.Max(top, window.Top);
        right = Math.Min(right, window.Right);
        bottom = Math.Min(bottom, window.Bottom);
        if (right < left || bottom < top || line && right - left < 0.01D && bottom - top < 0.01D) {
            visible = false;
            return true;
        }
        OfficeShape trimmed = line ? OfficeShape.Line(new OfficePoint(0D, 0D), new OfficePoint(right - left, bottom - top))
            : OfficeShape.Rectangle(Math.Max(0.01D, right - left), Math.Max(0.01D, bottom - top));
        placed = new OfficeDrawingShape(CopyStyle(shape, trimmed, OfficeTransform.Identity, shape.FillColor.HasValue, shape.StrokeColor.HasValue), left, top);
        return true;
    }
}
