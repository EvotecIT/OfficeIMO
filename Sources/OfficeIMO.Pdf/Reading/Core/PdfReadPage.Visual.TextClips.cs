using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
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
                paint(destination, element.WithTextClip(RetainClip()));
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
                !runs.Any(static run => run.Text.Contains(PdfPaintedGlyphRuns.UndecodedGlyphText))) {
                OfficeDrawing outlines = CreateSurface(_drawing);
                foreach (PdfTextSpan run in runs) AddTextSpan(outlines, _pageHeight, run.WithClipOutlinePaint(), _budget, _budget.CancellationToken);
                // Runs outside the page are left out of the scene, so they clip everything on it.
                if (outlines.Elements.Count == 0) return OfficeClipPath.Empty();
                if (OfficeDrawingRasterRenderer.TryCreateTextClip(outlines, _budget.CancellationToken, out OfficeClipPath? clip) && clip != null) return clip;
            }
            _budget.RecordRenderDegradation(PdfRenderCapabilities.TextClippingId, "glyph outlines unavailable");
            return CreateFrameClip(scope.TextFrames);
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

        private static OfficeDrawing CreateSurface(OfficeDrawing source) {
            var surface = new OfficeDrawing(source.Width, source.Height) {
                TextShapingProvider = source.TextShapingProvider,
                TextShapingLanguage = source.TextShapingLanguage
            };
            surface.Fonts.AddRange(source.Fonts);
            return surface;
        }
    }
}
