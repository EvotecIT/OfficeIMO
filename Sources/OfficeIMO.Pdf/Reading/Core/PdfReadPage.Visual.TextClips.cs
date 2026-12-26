using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    // Every run painted with a pattern keeps its own outline and surface.
    private const int MaximumPatternTextRuns = 4096;

    /// <summary>
    /// Replaces text filled with a pattern by the pattern, clipped to the outlines of the same glyphs. The pattern comes
    /// from the content operator that shows the text, so both carry the same source position.
    /// </summary>
    private static List<PdfPageDrawingElement> PaintPatternText(OfficeDrawing drawing, double pageHeight,
        List<PdfPageDrawingElement> elements, PageContentBudget budget) {
        static bool IsTextPattern(PdfPageDrawingElement element) =>
            element.Kind == PdfPageDrawingElementKind.Primitive && element.Primitive.IsTextPattern;
        if (!elements.Any(IsTextPattern)) return elements;
        var result = new List<PdfPageDrawingElement>(elements.Count);
        int runCount = 0;
        for (int start = 0, end; start < elements.Count; start = end) {
            budget.CancellationToken.ThrowIfCancellationRequested();
            PdfContentOrderKey? key = elements[start].ContentOrderKey;
            end = start + 1;
            while (key != null && end < elements.Count && elements[end].ContentOrderKey is { } next && next.CompareTo(key) == 0) end++;
            List<PdfPageDrawingElement> shown = elements.GetRange(start, end - start);
            PdfPageDrawingElement? pattern = shown.Find(IsTextPattern);
            if (pattern == null) {
                result.AddRange(shown);
                continue;
            }
            List<PdfTextSpan> runs = shown.Where(static element => element.TextSpan is { IsVisible: true, IsType3Font: false, TextRenderingMode: 0 or 2 or 4 or 6 })
                .Select(static element => element.TextSpan!).ToList();
            var replaceable = new HashSet<PdfTextSpan>(runs);
            bool replaced = false;
            if (runs.Count > 0 && runCount++ < MaximumPatternTextRuns &&
                TextClipReplay.TryCreateOutlineClip(drawing, pageHeight, runs, budget, out OfficeClipPath glyphs)) {
                result.Add(pattern.WithTextClip(glyphs));
                replaced = true;
            }
            foreach (PdfPageDrawingElement element in shown) {
                if (IsTextPattern(element)) continue;
                if (!replaced || element.TextSpan is not { } span || !replaceable.Contains(span)) {
                    result.Add(element);
                } else if (!pattern.Primitive.HasStrokePattern && span is { TextRenderingMode: 2 or 6, OutlineStroke: not null }) {
                    // The pattern stands for the fill alone.
                    result.Add(PdfPageDrawingElement.FromText(span.WithStrokeOnly(), element.Sequence).WithEffect(element.Effect));
                }
            }
        }
        return result;
    }

    /// <summary>
    /// Clips paint by the glyphs of text rendering modes 4 to 7. Each clip is the outline of its text object's
    /// runs, taken from the fonts the page draws with, and applies to the paint inside its scope.
    /// </summary>
    private sealed class TextClipReplay {
        // Every group retains its own copy of the clips in force, so a page that alternates
        // many clips with many paints is held to this many path commands.
        private const long MaximumRetainedCommands = 4_000_000L;

        private readonly OfficeDrawing _drawing;
        private readonly double _pageHeight;
        private readonly PageContentBudget _budget;
        private readonly TextContentParser.DrawingTextClipScope[] _scopes;
        private readonly Dictionary<PdfContentOrderKey, List<PdfTextSpan>> _runs = new();
        private readonly Stack<(TextContentParser.DrawingTextClipScope Scope, OfficeClipPath Clip)> _active = new();
        private int _nextScope;
        private long _retainedCommands;
        private OfficeClipPath? _combined;
        private OfficeDrawing? _pending;
        private OfficeDrawing? _pendingDestination;

        internal TextClipReplay(OfficeDrawing drawing, double pageHeight, List<PdfPageDrawingElement> elements,
            TextContentParser.DrawingTextClipScope[] scopes, PageContentBudget budget) {
            _drawing = drawing;
            _pageHeight = pageHeight;
            _budget = budget;
            _scopes = scopes;
            Array.Sort(_scopes, static (left, right) => left.Start.CompareTo(right.Start));
            foreach (PdfPageDrawingElement element in elements) {
                if (element.TextSpan is not { TextRenderingMode: >= 4, IsType3Font: false, TextObjectOrderKey: { } textObject } span) continue;
                if (!_runs.TryGetValue(textObject, out List<PdfTextSpan>? runs)) _runs.Add(textObject, runs = new List<PdfTextSpan>());
                runs.Add(span);
            }
        }

        /// <summary>Applies the clips in force at an element before it is painted.</summary>
        internal void Paint(OfficeDrawing destination, PdfPageDrawingElement element, Action<OfficeDrawing, PdfPageDrawingElement> paint) {
            MoveTo(element.ContentOrderKey!);
            if (_active.Count == 0) {
                paint(destination, element);
                return;
            }
            if (!element.Effect.IsDefault) {
                // Blend modes and masks composite the clipped paint with what is behind it.
                Flush();
                OfficeClipPath clip = RetainClip();
                paint(destination, element.WithTextClip(element.TextClip == null ? clip : Intersect(new[] { element.TextClip, clip })));
                return;
            }
            if (!ReferenceEquals(_pendingDestination, destination)) Flush();
            if (_pending == null) {
                _pending = CreateSurface(destination);
                _pendingDestination = destination;
            }
            paint(_pending, element);
        }

        internal void Flush() {
            if (_pending is { Elements.Count: > 0 } && _pendingDestination != null) {
                _pendingDestination.AddClippedDrawing(_pending, 0D, 0D, RetainClip());
            }
            _pending = null;
            _pendingDestination = null;
        }

        private void MoveTo(PdfContentOrderKey key) {
            while (_active.Count > 0 && _active.Peek().Scope.End.CompareTo(key) <= 0) {
                Flush();
                _active.Pop();
                _combined = null;
            }
            while (_nextScope < _scopes.Length && _scopes[_nextScope].Start.CompareTo(key) < 0) {
                TextContentParser.DrawingTextClipScope scope = _scopes[_nextScope++];
                if (scope.End.CompareTo(key) <= 0) continue;
                OfficeClipPath clip = CreateClip(scope);
                Flush();
                _active.Push((scope, clip));
                _combined = null;
            }
        }

        private OfficeClipPath RetainClip() {
            if (_combined == null) {
                _combined = Intersect(_active.Select(static active => active.Clip));
            }
            _retainedCommands += _combined.Commands.Count + _combined.Intersections.Sum(static clip => (long)clip.Commands.Count);
            if (_retainedCommands <= MaximumRetainedCommands) return _combined;
            _budget.RecordRenderDegradation(PdfRenderCapabilities.TextClippingId, "clip path limit");
            return Intersect(_active.Select(active => CreateFrameClip(active.Scope.TextFrames)));
        }

        private static OfficeClipPath Intersect(IEnumerable<OfficeClipPath> source) {
            OfficeClipPath[] clips = source.ToArray();
            return clips.Any(static clip => clip.Kind == OfficeClipPathKind.Empty) ? OfficeClipPath.Empty()
                : clips.Length == 1 ? clips[0] : clips[0].WithIntersections(clips.Skip(1));
        }

        // The parser opens a scope only for glyphs that are not blank, so runs without any outline are ones
        // whose font could not supply it.
        private OfficeClipPath CreateClip(TextContentParser.DrawingTextClipScope scope) {
            _budget.CancellationToken.ThrowIfCancellationRequested();
            if (_runs.TryGetValue(scope.TextObject, out List<PdfTextSpan>? runs) &&
                !scope.HasUnnamedGlyph) {
                if (TryCreateOutlineClip(_drawing, _pageHeight, runs, _budget, out OfficeClipPath clip)) return clip;
            }
            _budget.RecordRenderDegradation(PdfRenderCapabilities.TextClippingId, "glyph outlines unavailable");
            return CreateFrameClip(scope.TextFrames);
        }

        internal static bool TryCreateOutlineClip(OfficeDrawing drawing, double pageHeight, IEnumerable<PdfTextSpan> runs,
            PageContentBudget budget, out OfficeClipPath clip) {
            OfficeDrawing outlines = CreateSurface(drawing);
            foreach (PdfTextSpan run in runs) AddTextSpan(outlines, pageHeight, run.WithClipOutlinePaint(), budget, budget.CancellationToken);
            clip = OfficeClipPath.Empty();
            // Runs outside the page are left out of the scene, so they clip everything on it.
            if (outlines.Elements.Count == 0) return true;
            if (!OfficeDrawingRasterRenderer.TryCreateTextClip(outlines, budget.CancellationToken, out OfficeClipPath? glyphs) || glyphs == null) return false;
            clip = glyphs;
            return true;
        }

        private OfficeClipPath CreateFrameClip(PdfPageClipPath frames) {
            if (!TryFitClipToDrawing(frames, _drawing.Width, _drawing.Height, out PdfPageClipPath fitted) ||
                fitted.Width <= 0D || fitted.Height <= 0D) return OfficeClipPath.Empty();
            IEnumerable<OfficePathCommand> commands = !fitted.IsRectangle && fitted.Commands.Count > 0 ? fitted.Commands : new[] {
                OfficePathCommand.MoveTo(new OfficePoint(fitted.X, fitted.Y)),
                OfficePathCommand.LineTo(new OfficePoint(fitted.X + fitted.Width, fitted.Y)),
                OfficePathCommand.LineTo(new OfficePoint(fitted.X + fitted.Width, fitted.Y + fitted.Height)),
                OfficePathCommand.LineTo(new OfficePoint(fitted.X, fitted.Y + fitted.Height)),
                OfficePathCommand.Close()
            };
            return OfficeClipPath.Path(_drawing.Width, _drawing.Height, commands, OfficeFillRule.NonZero);
        }

        internal static OfficeDrawing CreateSurface(OfficeDrawing source) {
            var surface = new OfficeDrawing(source.Width, source.Height) {
                TextShapingProvider = source.TextShapingProvider,
                TextShapingLanguage = source.TextShapingLanguage
            };
            surface.Fonts.AddRange(source.Fonts);
            return surface;
        }
    }
}
