using Avalonia;
using Avalonia.Automation.Peers;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.VisualTree;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Editor;

namespace OfficeIMO.Studio.Features.Reader;

/// <summary>Interactive retained PDF page surface with text selection, copy, and link activation.</summary>
public sealed partial class PdfPageCanvas : Control, IDisposable {
    public static readonly StyledProperty<PdfPageScene?> SceneProperty =
        AvaloniaProperty.Register<PdfPageCanvas, PdfPageScene?>(nameof(Scene));

    public static readonly StyledProperty<Bitmap?> FallbackImageProperty =
        AvaloniaProperty.Register<PdfPageCanvas, Bitmap?>(nameof(FallbackImage));

    public static readonly StyledProperty<PdfEditorTool> EditorToolProperty =
        AvaloniaProperty.Register<PdfPageCanvas, PdfEditorTool>(nameof(EditorTool), PdfEditorTool.Select);

    public static readonly StyledProperty<PdfEditorSelection?> SelectedObjectProperty =
        AvaloniaProperty.Register<PdfPageCanvas, PdfEditorSelection?>(nameof(SelectedObject));

    public static readonly StyledProperty<PdfEditorSelectionMode> SelectionModeProperty =
        AvaloniaProperty.Register<PdfPageCanvas, PdfEditorSelectionMode>(nameof(SelectionMode));

    /// <summary>Where a pending change would put the selected object, outlined before it is applied.</summary>
    public static readonly StyledProperty<Rect?> PendingObjectPreviewProperty =
        AvaloniaProperty.Register<PdfPageCanvas, Rect?>(nameof(PendingObjectPreview));

    public static readonly StyledProperty<IReadOnlyList<Rect>> PendingRedactionAreasProperty =
        AvaloniaProperty.Register<PdfPageCanvas, IReadOnlyList<Rect>>(nameof(PendingRedactionAreas), Array.Empty<Rect>());

    private readonly OfficeDrawingAvaloniaRenderer _renderer = new();
    private readonly Cursor _textCursor = new(StandardCursorType.Ibeam);
    private readonly Cursor _handCursor = new(StandardCursorType.Hand);
    private readonly Cursor _crossCursor = new(StandardCursorType.Cross);
    private readonly List<Point> _editorPath = new();
    private Point? _selectionStart;
    private Point? _selectionEnd;
    private PdfPageInteractionRegion? _hoverRegion;
    private bool _selecting;
    private bool _editing;
    private bool _disposed;
    private int _keyboardInteractionIndex = -1;
    private PdfPageCanvasAutomationPeer? _automationPeer;

    static PdfPageCanvas() {
        AffectsRender<PdfPageCanvas>(
            SceneProperty,
            SearchHighlightsProperty,
            ActiveSearchHighlightProperty,
            ActiveSearchHighlightsProperty,
            FallbackImageProperty,
            EditorToolProperty,
            SelectedObjectProperty,
            SelectedAnnotationsProperty,
            CommentAnchorObjectNumberProperty,
            FormAnchorFieldNameProperty,
            SelectionModeProperty,
            PendingRedactionAreasProperty,
            PendingObjectPreviewProperty);
    }

    public PdfPageCanvas() {
        Focusable = true;
        Cursor = _textCursor;
    }

    public PdfPageScene? Scene {
        get => GetValue(SceneProperty);
        set => SetValue(SceneProperty, value);
    }

    public Bitmap? FallbackImage {
        get => GetValue(FallbackImageProperty);
        set => SetValue(FallbackImageProperty, value);
    }

    public PdfEditorTool EditorTool {
        get => GetValue(EditorToolProperty);
        set => SetValue(EditorToolProperty, value);
    }

    public PdfEditorSelection? SelectedObject {
        get => GetValue(SelectedObjectProperty);
        set => SetValue(SelectedObjectProperty, value);
    }

    public PdfEditorSelectionMode SelectionMode {
        get => GetValue(SelectionModeProperty);
        set => SetValue(SelectionModeProperty, value);
    }

    public Rect? PendingObjectPreview {
        get => GetValue(PendingObjectPreviewProperty);
        set => SetValue(PendingObjectPreviewProperty, value);
    }

    public IReadOnlyList<Rect> PendingRedactionAreas {
        get => GetValue(PendingRedactionAreasProperty);
        set => SetValue(PendingRedactionAreasProperty, value);
    }

    internal string SelectedText {
        get {
            if (Scene is null || !_selectionStart.HasValue || !_selectionEnd.HasValue) return string.Empty;
            Point start = ToPagePoint(_selectionStart.Value);
            Point end = ToPagePoint(_selectionEnd.Value);
            return Scene.Interactions?.GetSelectedText(start.X, start.Y, end.X, end.Y) ?? string.Empty;
        }
    }

    internal event Action<string>? LinkActivated;

    internal event Action<PdfEditorGesture>? EditorGestureCompleted;

    internal event Action<PdfEditorSelection?>? ObjectSelected;

    /// <summary>Raised when a reader text selection finishes, so the page can offer quick actions near it.</summary>
    internal event Action? TextSelectionCompleted;

    /// <summary>Raised when the reader asks to copy from a document that denies copying.</summary>
    internal event Action? CopyDenied;

    internal bool HasTextSelection => !string.IsNullOrEmpty(SelectedText);

    /// <summary>The selected text regions in page-space, for markup created from a selection.</summary>
    internal PdfEditorGesture? CreateSelectionGesture() {
        if (Scene?.Interactions is null || !_selectionStart.HasValue || !_selectionEnd.HasValue) return null;
        Point start = ToPagePoint(_selectionStart.Value);
        Point end = ToPagePoint(_selectionEnd.Value);
        IReadOnlyList<PdfPageInteractionRegion> regions = Scene.Interactions.SelectText(start.X, start.Y, end.X, end.Y);
        IReadOnlyList<PdfEditorVisualBounds> quads = MergeSelectedTextRegions(regions);
        if (quads.Count == 0) return null;
        return new PdfEditorGesture(Scene.PageNumber,
            quads.Min(static quad => quad.Left), quads.Min(static quad => quad.Top),
            quads.Max(static quad => quad.Right), quads.Max(static quad => quad.Bottom),
            [new PdfEditorVisualPoint(start.X, start.Y), new PdfEditorVisualPoint(end.X, end.Y)],
            TextQuads: quads);
    }

    internal static IReadOnlyList<PdfEditorVisualBounds> MergeSelectedTextRegions(IReadOnlyList<PdfPageInteractionRegion> regions) {
        var quads = new List<PdfEditorVisualBounds>();
        foreach (PdfPageInteractionRegion region in regions.OrderBy(static item => item.Quad.Top).ThenBy(static item => item.Quad.Left)) {
            PdfSelectionQuad current = region.Quad;
            if (current.Width <= 0D || current.Height <= 0D) continue;
            if (quads.Count > 0) {
                PdfEditorVisualBounds previous = quads[^1];
                double height = Math.Max(previous.Height, current.Height);
                if (Math.Abs(previous.Top - current.Top) <= height * 0.45D &&
                    current.Left - previous.Right <= Math.Max(3D, height * 0.7D)) {
                    quads[^1] = new PdfEditorVisualBounds(Math.Min(previous.Left, current.Left),
                        Math.Min(previous.Top, current.Top), Math.Max(previous.Right, current.Right),
                        Math.Max(previous.Bottom, current.Bottom));
                    continue;
                }
            }
            quads.Add(new PdfEditorVisualBounds(current.Left, current.Top, current.Right, current.Bottom));
        }
        return quads;
    }

    /// <summary>A single-point gesture at a canvas position, used to place a note from the context menu.</summary>
    internal PdfEditorGesture? CreatePointGesture(Point canvasPoint) {
        if (Scene is null) return null;
        Point point = ToPagePoint(canvasPoint);
        Rect bounds = EnsureUsableBounds(new Rect(point.X, point.Y, 0D, 0D), PdfEditorTool.Note);
        return new PdfEditorGesture(Scene.PageNumber, bounds.Left, bounds.Top, bounds.Right, bounds.Bottom,
            [new PdfEditorVisualPoint(point.X, point.Y)]);
    }

    internal Task CopySelectedTextAsync() => CopySelectionAsync();

    internal void SelectAllPageText() => SelectAllText();

    public override void Render(DrawingContext context) {
        base.Render(context);
        context.DrawRectangle(Brushes.White, null, Bounds);
        PdfPageScene? scene = Scene;
        if (scene is null) return;

        double scaleX = Bounds.Width / Math.Max(1D, scene.Drawing.Width);
        double scaleY = Bounds.Height / Math.Max(1D, scene.Drawing.Height);
        using IDisposable scale = context.PushTransform(Matrix.CreateScale(scaleX, scaleY));
        if (scene.RequiresRasterFallback && FallbackImage is not null) {
            context.DrawImage(FallbackImage, new Rect(0, 0, scene.Drawing.Width, scene.Drawing.Height));
        } else if (!scene.RequiresRasterFallback) {
            _renderer.Render(context, scene.Drawing);
        }

        DrawSearchHighlights(context);
        DrawSelection(context, scene);
        DrawInteractionOverlay(context);
        DrawSelectedObject(context);
        DrawAnnotationSelections(context);
        DrawObjectTransform(context);
        DrawCommentAnchor(context);
        DrawFormAnchor(context);
        DrawPendingRedaction(context);
        DrawPendingObjectPreview(context);
        DrawEditorPreview(context);
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _renderer.Dispose();
        _textCursor.Dispose();
        _handCursor.Dispose();
        _crossCursor.Dispose();
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change) {
        base.OnPropertyChanged(change);
        if (_annotationMarqueePointer is not null && (change.Property == SceneProperty || change.Property == SelectionModeProperty)) CancelAnnotationMarquee();
        if (change.Property == SelectedObjectProperty || change.Property == SelectedAnnotationsProperty || change.Property == SceneProperty || change.Property == SelectionModeProperty) ResetObjectTransform();
        if (change.Property == ActiveSearchHighlightProperty || change.Property == SceneProperty) QueueSearchReveal();
        if (change.Property == CommentAnchorObjectNumberProperty || change.Property == SceneProperty) QueueCommentAnchorReveal();
        if (change.Property == FormAnchorFieldNameProperty || change.Property == FormAnchorObjectNumberProperty || change.Property == SceneProperty) QueueFormAnchorReveal();
        if (change.Property == EditorToolProperty) {
            Cursor = EditorTool == PdfEditorTool.Select ? _textCursor : _crossCursor;
            ResetPointerState();
            InvalidateVisual();
            return;
        }
        if (change.Property != SceneProperty) return;
        _renderer.ClearImages();
        _selectionStart = null;
        _selectionEnd = null;
        _hoverRegion = null;
        _editorPath.Clear();
        _keyboardInteractionIndex = -1;
        _automationPeer?.RefreshChildren();
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e) {
        base.OnDetachedFromVisualTree(e);
        ResetObjectTransform();
        _renderer.ClearImages();
        _selecting = false;
        _editing = false;
        _selectionStart = null;
        _selectionEnd = null;
        _hoverRegion = null;
        _editorPath.Clear();
    }

    protected override void OnTapped(TappedEventArgs e) {
        base.OnTapped(e);
        if (e.Pointer.Type != PointerType.Touch || EditorTool != PdfEditorTool.Select || Scene is null) return;
        // Recognized taps still activate links; a scrolling gesture never reaches this path.
        ActivateLink(e.GetPosition(this));
    }

    protected override void OnPointerPressed(PointerPressedEventArgs e) {
        base.OnPointerPressed(e);
        // A finger navigates the scroll viewport; pointer/Pencil input retains selection and drawing.
        if (e.Pointer.Type == PointerType.Touch && EditorTool == PdfEditorTool.Select) return;
        if (Scene is null || !e.GetCurrentPoint(this).Properties.IsLeftButtonPressed) return;
        Focus();
        _additiveAnnotationSelection = IsAdditive(e.KeyModifiers);
        if (EditorTool == PdfEditorTool.Select && BeginObjectTransform(e)) return;
        if (EditorTool != PdfEditorTool.Select) {
            _editorPath.Clear();
            _editorPath.Add(ToPagePoint(e.GetPosition(this)));
            _editing = true;
            e.Pointer.Capture(this);
            e.Handled = true;
            InvalidateVisual();
            return;
        }
        _selectionStart = e.GetPosition(this);
        _selectionEnd = _selectionStart;
        _selecting = true;
        if (SelectionMode == PdfEditorSelectionMode.Annotations) _annotationMarqueePointer = e.Pointer;
        e.Pointer.Capture(this);
        e.Handled = true;
        InvalidateVisual();
    }

    protected override void OnPointerMoved(PointerEventArgs e) {
        base.OnPointerMoved(e);
        if (UpdateObjectTransform(e)) return;
        if (_editing) {
            Point point = ToPagePoint(e.GetPosition(this));
            if (_editorPath.Count == 0 || Distance(_editorPath[^1], point) >= 1D) _editorPath.Add(point);
            e.Handled = true;
            InvalidateVisual();
            return;
        }
        if (_selecting) {
            _selectionEnd = e.GetPosition(this);
            if (SelectionMode == PdfEditorSelectionMode.Annotations) RaiseAnnotationMarquee();
            e.Handled = true;
            InvalidateVisual();
            return;
        }

        PdfPageInteractionRegion? previous = _hoverRegion;
        _hoverRegion = HitTestInteractive(e.GetPosition(this));
        if (!ReferenceEquals(previous, _hoverRegion)) {
            Cursor = _hoverRegion?.Kind == PdfInteractionKind.Link ? _handCursor : _textCursor;
            InvalidateVisual();
        }
    }

    protected override void OnPointerReleased(PointerReleasedEventArgs e) {
        base.OnPointerReleased(e);
        if (CompleteObjectTransform(e)) return;
        if (_editing) {
            Point point = ToPagePoint(e.GetPosition(this));
            if (_editorPath.Count == 0 || Distance(_editorPath[^1], point) > 0.1D) _editorPath.Add(point);
            _editing = false;
            e.Pointer.Capture(null);
            e.Handled = true;
            EmitEditorGesture();
            _editorPath.Clear();
            InvalidateVisual();
            return;
        }
        if (!_selecting || !_selectionStart.HasValue) return;
        _selectionEnd = e.GetPosition(this);
        _selecting = false;
        e.Pointer.Capture(null);
        e.Handled = true;

        double horizontalDistance = _selectionEnd.Value.X - _selectionStart.Value.X;
        double verticalDistance = _selectionEnd.Value.Y - _selectionStart.Value.Y;
        if (Math.Sqrt((horizontalDistance * horizontalDistance) + (verticalDistance * verticalDistance)) < 4D) {
            if (!SelectObjectAt(_selectionEnd.Value, _additiveAnnotationSelection)) ActivateLink(_selectionEnd.Value);
            _selectionStart = null; _selectionEnd = null;
        } else if (SelectionMode == PdfEditorSelectionMode.Annotations) {
            SelectAnnotationsInRectangle();
        } else if (SelectionMode == PdfEditorSelectionMode.PageContent) {
            SelectTextObject();
        } else if (HasTextSelection) {
            TextSelectionCompleted?.Invoke();
        }
        InvalidateVisual();
    }

    protected override void OnPointerExited(PointerEventArgs e) {
        base.OnPointerExited(e);
        if (_selecting || _hoverRegion is null) return;
        _hoverRegion = null;
        Cursor = _textCursor;
        InvalidateVisual();
    }

    protected override void OnKeyDown(KeyEventArgs e) {
        base.OnKeyDown(e);
        if (PlaceWithKeyboard(e) || HandleObjectNudge(e) || HandleAnnotationKey(e)) { e.Handled = true; return; }
        if (e.Key == Key.C &&
            (e.KeyModifiers.HasFlag(KeyModifiers.Control) || e.KeyModifiers.HasFlag(KeyModifiers.Meta)) &&
            (!string.IsNullOrEmpty(SelectedText) || Scene?.DeniesCopying == true)) {
            _ = CopySelectionAsync();
            e.Handled = true;
        } else if (e.Key == Key.Escape) {
            if (SelectionMode == PdfEditorSelectionMode.Annotations) CancelAnnotationMarquee();
            _selecting = false;
            _editing = false;
            _editorPath.Clear();
            _selectionStart = null;
            _selectionEnd = null;
            ObjectSelected?.Invoke(null);
            InvalidateVisual();
            e.Handled = true;
        } else if (e.Key == Key.A &&
                   (e.KeyModifiers.HasFlag(KeyModifiers.Control) || e.KeyModifiers.HasFlag(KeyModifiers.Meta))) {
            SelectAllText();
            e.Handled = true;
        } else if (e.Key is Key.Left or Key.Up) {
            MoveKeyboardInteraction(-1);
            e.Handled = true;
        } else if (e.Key is Key.Right or Key.Down) {
            MoveKeyboardInteraction(1);
            e.Handled = true;
        } else if (e.Key is Key.Home) {
            MoveKeyboardInteractionTo(0);
            e.Handled = true;
        } else if (e.Key is Key.End) {
            MoveKeyboardInteractionTo(GetKeyboardInteractions().Count - 1);
            e.Handled = true;
        } else if (e.Key is Key.Enter or Key.Space) {
            ActivateKeyboardInteraction();
            e.Handled = true;
        }
    }

    protected override AutomationPeer OnCreateAutomationPeer() =>
        _automationPeer ??= new PdfPageCanvasAutomationPeer(this);

    private IReadOnlyList<PdfPageInteractionRegion> GetKeyboardInteractions() =>
        Scene?.Interactions?.Regions.Where(region => SelectionMode == PdfEditorSelectionMode.Forms
            ? region.Kind == PdfInteractionKind.FormWidget : SelectionMode == PdfEditorSelectionMode.Annotations
                ? region.Kind == PdfInteractionKind.Annotation && region.ObjectNumber.HasValue : region.Kind != PdfInteractionKind.Text).ToArray()
        ?? Array.Empty<PdfPageInteractionRegion>();

    private void MoveKeyboardInteraction(int offset) {
        IReadOnlyList<PdfPageInteractionRegion> interactions = GetKeyboardInteractions();
        if (interactions.Count == 0) return;
        int next = _keyboardInteractionIndex < 0
            ? offset < 0 ? interactions.Count - 1 : 0
            : (_keyboardInteractionIndex + offset + interactions.Count) % interactions.Count;
        MoveKeyboardInteractionTo(next);
    }

    private void MoveKeyboardInteractionTo(int index) {
        IReadOnlyList<PdfPageInteractionRegion> interactions = GetKeyboardInteractions();
        if (index < 0 || index >= interactions.Count) return;
        _keyboardInteractionIndex = index;
        _hoverRegion = interactions[index];
        if (SelectionMode != PdfEditorSelectionMode.Annotations) SelectRegion(interactions[index], activateLink: false);
        InvalidateVisual();
    }

    private void ActivateKeyboardInteraction() {
        IReadOnlyList<PdfPageInteractionRegion> interactions = GetKeyboardInteractions();
        if (_keyboardInteractionIndex < 0 || _keyboardInteractionIndex >= interactions.Count) return;
        SelectRegion(interactions[_keyboardInteractionIndex], activateLink: true);
    }

    internal void SelectRegion(PdfPageInteractionRegion region, bool activateLink) {
        if (region.Kind == PdfInteractionKind.Link) {
            if (activateLink && !string.IsNullOrWhiteSpace(region.Target)) LinkActivated?.Invoke(region.Target!);
            return;
        }
        if (region.Kind == PdfInteractionKind.Annotation && Scene is not null) {
            SelectAnnotationRegion(region, false);
            return;
        }
        if (Scene is not null) ObjectSelected?.Invoke(CreateSelection(Scene.PageNumber, region));
    }

    private void SelectAllText() {
        IReadOnlyList<PdfPageInteractionRegion>? regions = Scene?.Interactions?.TextRegions;
        if (regions is null || regions.Count == 0) return;
        double left = regions.Min(static region => region.Quad.Left);
        double top = regions.Min(static region => region.Quad.Top);
        double right = regions.Max(static region => region.Quad.Right);
        double bottom = regions.Max(static region => region.Quad.Bottom);
        _selectionStart = ToControlPoint(new Point(left, top));
        _selectionEnd = ToControlPoint(new Point(right, bottom));
        if (SelectionMode == PdfEditorSelectionMode.PageContent) SelectTextObject();
        else TextSelectionCompleted?.Invoke();
        InvalidateVisual();
    }

    private Point ToControlPoint(Point pagePoint) {
        PdfPageScene? scene = Scene;
        if (scene is null) return pagePoint;
        return new Point(
            pagePoint.X * Bounds.Width / Math.Max(1D, scene.Drawing.Width),
            pagePoint.Y * Bounds.Height / Math.Max(1D, scene.Drawing.Height));
    }

    private void ActivateLink(Point controlPoint) {
        PdfPageScene? scene = Scene;
        if (scene?.Interactions is null) return;
        Point point = ToPagePoint(controlPoint);
        PdfPageInteractionRegion? link = scene.Interactions
            .HitTest(point.X, point.Y, tolerance: 1D)
            .FirstOrDefault(static region => region.Kind == PdfInteractionKind.Link);
        if (!string.IsNullOrWhiteSpace(link?.Target)) LinkActivated?.Invoke(link.Target!);
    }

    private PdfPageInteractionRegion? HitTestInteractive(Point controlPoint) {
        PdfPageScene? scene = Scene;
        if (scene?.Interactions is null) return null;
        Point point = ToPagePoint(controlPoint);
        return scene.Interactions.HitTest(point.X, point.Y, tolerance: 1D)
            .FirstOrDefault(static region => region.Kind != PdfInteractionKind.Text);
    }

    private bool SelectObjectAt(Point controlPoint, bool additive = false) {
        PdfPageScene? scene = Scene;
        if (scene?.Interactions is null) return false;
        Point point = ToPagePoint(controlPoint);
        IReadOnlyList<PdfPageInteractionRegion> matches = scene.Interactions.HitTest(point.X, point.Y, tolerance: 2D);
        PdfPageInteractionRegion? selected = SelectionMode switch {
            PdfEditorSelectionMode.Forms => matches.FirstOrDefault(static region => region.Kind == PdfInteractionKind.FormWidget),
            PdfEditorSelectionMode.Annotations => matches.FirstOrDefault(static region =>
                region.Kind == PdfInteractionKind.Annotation && region.ObjectNumber.HasValue),
            PdfEditorSelectionMode.PageContent => matches.FirstOrDefault(static region => region.WatermarkId is not null)
                ?? matches.FirstOrDefault(static region =>
                    (region.Kind == PdfInteractionKind.Annotation && region.ObjectNumber.HasValue) ||
                    (region.Kind == PdfInteractionKind.Image && region.ImagePlacement is not null) ||
                    region.Kind == PdfInteractionKind.Text),
            _ => null
        };
        if (selected is null) {
            if (SelectionMode == PdfEditorSelectionMode.Annotations) AnnotationSelectionRequested?.Invoke(new([], additive));
            else ObjectSelected?.Invoke(null);
            return false;
        }

        if (selected.WatermarkId is not null) {
            ObjectSelected?.Invoke(CreateSelection(scene.PageNumber, selected));
            return true;
        }
        if (selected.Kind == PdfInteractionKind.Annotation) {
            SelectAnnotationRegion(selected, additive);
            return true;
        }
        if (selected.Kind == PdfInteractionKind.Text) {
            IReadOnlyList<PdfPageInteractionRegion> word = scene.Interactions.SelectWord(point.X, point.Y, tolerance: 2D);
            if (word.Count > 0) {
                ObjectSelected?.Invoke(new PdfEditorSelection(PdfEditorSelectionKind.Text, scene.PageNumber,
                    new PdfEditorVisualBounds(word.Min(region => region.Quad.Left), word.Min(region => region.Quad.Top),
                        word.Max(region => region.Quad.Right), word.Max(region => region.Quad.Bottom)),
                    Text: string.Concat(word.Select(region => region.Text))));
                return true;
            }
            ObjectSelected?.Invoke(null);
            return false;
        }
        ObjectSelected?.Invoke(CreateSelection(scene.PageNumber, selected));
        return true;
    }

    private void SelectTextObject() {
        PdfPageScene? scene = Scene;
        if (scene?.Interactions is null || !_selectionStart.HasValue || !_selectionEnd.HasValue) return;
        Point start = ToPagePoint(_selectionStart.Value);
        Point end = ToPagePoint(_selectionEnd.Value);
        IReadOnlyList<PdfPageInteractionRegion> regions = scene.Interactions.SelectText(start.X, start.Y, end.X, end.Y);
        if (regions.Count == 0) {
            ObjectSelected?.Invoke(null);
            return;
        }

        double left = regions.Min(static region => region.Quad.Left);
        double top = regions.Min(static region => region.Quad.Top);
        double right = regions.Max(static region => region.Quad.Right);
        double bottom = regions.Max(static region => region.Quad.Bottom);
        ObjectSelected?.Invoke(new PdfEditorSelection(
            PdfEditorSelectionKind.Text,
            scene.PageNumber,
            new PdfEditorVisualBounds(left, top, right, bottom),
            Text: string.Concat(regions.Select(static region => region.Text))));
    }

    private static PdfEditorSelection CreateSelection(int pageNumber, PdfPageInteractionRegion region) => new(
        region.Kind switch {
            PdfInteractionKind.Image => PdfEditorSelectionKind.Image,
            PdfInteractionKind.Annotation => PdfEditorSelectionKind.Annotation,
            PdfInteractionKind.FormWidget => PdfEditorSelectionKind.FormField,
            _ => PdfEditorSelectionKind.Text
        },
        pageNumber,
        new PdfEditorVisualBounds(region.Quad.Left, region.Quad.Top, region.Quad.Right, region.Quad.Bottom),
        Text: region.Text,
        ObjectNumber: region.ObjectNumber,
        Subtype: region.Subtype,
        ImagePlacement: region.ImagePlacement,
        FieldName: region.FieldName,
        WatermarkId: region.WatermarkId);

    private async Task CopySelectionAsync() {
        if (Scene?.DeniesCopying == true) {
            CopyDenied?.Invoke();
            return;
        }
        try {
            IClipboard? clipboard = TopLevel.GetTopLevel(this)?.Clipboard;
            if (clipboard is not null) await clipboard.SetTextAsync(SelectedText);
        } catch (Exception error) {
            System.Diagnostics.Trace.TraceWarning("Could not copy selected PDF text: {0}", error.Message);
        }
    }

    private void DrawSelection(DrawingContext context, PdfPageScene scene) {
        if (SelectionMode == PdfEditorSelectionMode.Annotations && AnnotationMarqueePreview is { } preview) {
            context.DrawRectangle(new SolidColorBrush(Color.FromArgb(28, PageAccent.R, PageAccent.G, PageAccent.B)),
                new Pen(new SolidColorBrush(PageAccent), 1D), preview);
            return;
        }
        if (scene.Interactions is null || !_selectionStart.HasValue || !_selectionEnd.HasValue) return;
        Point start = ToPagePoint(_selectionStart.Value);
        Point end = ToPagePoint(_selectionEnd.Value);
        if (SelectionMode == PdfEditorSelectionMode.Annotations) {
            context.DrawRectangle(new SolidColorBrush(Color.FromArgb(28, PageAccent.R, PageAccent.G, PageAccent.B)),
                new Pen(new SolidColorBrush(PageAccent), 1D), new Rect(start, end).Normalize());
            return;
        }
        var brush = new SolidColorBrush(Color.FromArgb(72, 53, 106, 230));
        foreach (PdfPageInteractionRegion region in scene.Interactions.SelectText(start.X, start.Y, end.X, end.Y)) {
            context.DrawRectangle(
                brush,
                null,
                new Rect(region.Quad.Left, region.Quad.Top, region.Quad.Width, region.Quad.Height));
        }
    }

    /// <summary>Studio's accent on white paper; pages are white in every theme.</summary>
    internal static readonly Color PageAccent = Color.FromRgb(47, 99, 233);

    private void DrawInteractionOverlay(DrawingContext context) {
        if (_hoverRegion is null) return;
        // Every selectable object uses the one Studio accent, so handles and hovers read the same everywhere.
        Color color = PageAccent;
        var fill = new SolidColorBrush(Color.FromArgb(28, color.R, color.G, color.B));
        var stroke = new Pen(new SolidColorBrush(Color.FromArgb(190, color.R, color.G, color.B)), 1D);
        context.DrawRectangle(
            fill,
            stroke,
            new Rect(_hoverRegion.Quad.Left, _hoverRegion.Quad.Top, _hoverRegion.Quad.Width, _hoverRegion.Quad.Height));
    }

    private void DrawSelectedObject(DrawingContext context) {
        if (SelectedObject is not PdfEditorSelection selected) return;
        PdfEditorVisualBounds bounds = selected.Bounds;
        if (bounds.Width <= 0D || bounds.Height <= 0D) return;
        Color accent = PageAccent;
        var fill = new SolidColorBrush(Color.FromArgb(32, accent.R, accent.G, accent.B));
        var stroke = new Pen(new SolidColorBrush(accent), 2D);
        var area = new Rect(bounds.Left, bounds.Top, bounds.Width, bounds.Height);
        context.DrawRectangle(fill, stroke, area);
        if (SelectedAnnotations.Count <= 1) DrawSelectionHandles(context, area, accent);
    }

    private static void DrawSelectionHandles(DrawingContext context, Rect area, Color accent) {
        const double handleSize = 7D;
        double half = handleSize / 2D;
        var fill = new SolidColorBrush(Colors.White);
        var stroke = new Pen(new SolidColorBrush(accent), 1.5D);
        Point[] handles = {
            area.TopLeft,
            new(area.Center.X, area.Top),
            area.TopRight,
            new(area.Right, area.Center.Y),
            area.BottomRight,
            new(area.Center.X, area.Bottom),
            area.BottomLeft,
            new(area.Left, area.Center.Y)
        };
        foreach (Point handle in handles) {
            context.DrawRectangle(fill, stroke, new Rect(handle.X - half, handle.Y - half, handleSize, handleSize));
        }
    }

    private void DrawPendingObjectPreview(DrawingContext context) {
        if (PendingObjectPreview is not { Width: > 0D, Height: > 0D } area) return;
        var stroke = new Pen(new SolidColorBrush(PageAccent), 1.5D, new DashStyle([4D, 3D], 0D));
        context.DrawRectangle(null, stroke, area);
    }

    private void DrawPendingRedaction(DrawingContext context) {
        foreach (Rect area in PendingRedactionAreas) DrawPendingRedactionArea(context, area);
    }

    private static void DrawPendingRedactionArea(DrawingContext context, Rect area) {
        if (area.Width <= 0D || area.Height <= 0D) return;
        var fill = new SolidColorBrush(Color.FromArgb(58, 220, 38, 38));
        var stroke = new Pen(new SolidColorBrush(Color.FromArgb(235, 220, 38, 38)), 2D);
        context.DrawRectangle(fill, stroke, area);

        double corner = Math.Min(10D, Math.Min(area.Width, area.Height) / 3D);
        if (corner <= 1D) return;
        context.DrawLine(stroke, area.TopLeft, area.TopLeft + new Vector(corner, corner));
        context.DrawLine(stroke, area.BottomRight, area.BottomRight - new Vector(corner, corner));
    }

    private void DrawEditorPreview(DrawingContext context) {
        if (!_editing || _editorPath.Count == 0) return;
        Color ink = EditorTool == PdfEditorTool.Redact ? Color.FromRgb(220, 38, 38) : PageAccent;
        var stroke = new Pen(new SolidColorBrush(Color.FromArgb(220, ink.R, ink.G, ink.B)), 1.5D);
        if (EditorTool is PdfEditorTool.Ink or PdfEditorTool.Line or PdfEditorTool.Polygon) {
            for (int index = 1; index < _editorPath.Count; index++) {
                context.DrawLine(stroke, _editorPath[index - 1], _editorPath[index]);
            }
            return;
        }
        Rect bounds = GetEditorBounds();
        var fill = new SolidColorBrush(Color.FromArgb(EditorTool == PdfEditorTool.Redact ? (byte)90 : (byte)28, ink.R, ink.G, ink.B));
        context.DrawRectangle(fill, stroke, bounds);
    }

    private void EmitEditorGesture() {
        if (Scene is null || _editorPath.Count == 0) return;
        Rect bounds = EnsureUsableBounds(GetEditorBounds(), EditorTool);
        EditorGestureCompleted?.Invoke(new PdfEditorGesture(
            Scene.PageNumber,
            bounds.Left,
            bounds.Top,
            bounds.Right,
            bounds.Bottom,
            _editorPath.Select(static point => new PdfEditorVisualPoint(point.X, point.Y)).ToArray()));
    }

    private Rect GetEditorBounds() {
        double left = _editorPath.Min(static point => point.X);
        double top = _editorPath.Min(static point => point.Y);
        double right = _editorPath.Max(static point => point.X);
        double bottom = _editorPath.Max(static point => point.Y);
        return new Rect(left, top, Math.Max(0D, right - left), Math.Max(0D, bottom - top));
    }

    /// <summary>
    /// The keyboard alternative to clicking a placement: with a placing tool active, Enter puts a new note, text, stamp,
    /// image, signature or link in the middle of the page, where the keyboard or the pointer can then move it.
    /// </summary>
    private bool PlaceWithKeyboard(KeyEventArgs e) {
        if (e.Key != Key.Enter || e.KeyModifiers != KeyModifiers.None || Scene is null || _editing) return false;
        if (EditorTool is not (PdfEditorTool.Note or PdfEditorTool.FreeText or PdfEditorTool.Stamp or PdfEditorTool.AddText or
            PdfEditorTool.AddImage or PdfEditorTool.Link or PdfEditorTool.SignatureAppearance)) return false;
        Rect size = EnsureUsableBounds(default, EditorTool);
        _editorPath.Clear();
        _editorPath.Add(new Point(Math.Max(0D, (Scene.Drawing.Width - size.Width) / 2D), Math.Max(0D, (Scene.Drawing.Height - size.Height) / 2D)));
        EmitEditorGesture();
        _editorPath.Clear();
        return true;
    }

    private static Rect EnsureUsableBounds(Rect bounds, PdfEditorTool tool) {
        if (bounds.Width >= 4D && bounds.Height >= 4D) return bounds;
        (double Width, double Height) size = tool switch {
            PdfEditorTool.Note => (18D, 18D),
            PdfEditorTool.AddText => (160D, 30D),
            PdfEditorTool.Stamp => (144D, 48D),
            PdfEditorTool.Link => (140D, 24D),
            PdfEditorTool.AddImage => (160D, 100D),
            _ => (48D, 28D)
        };
        return new Rect(bounds.X, bounds.Y, size.Width, size.Height);
    }

    private static double Distance(Point left, Point right) {
        double x = right.X - left.X;
        double y = right.Y - left.Y;
        return Math.Sqrt((x * x) + (y * y));
    }

    private void ResetPointerState() {
        ResetObjectTransform();
        _selecting = false;
        _editing = false;
        _selectionStart = null;
        _selectionEnd = null;
        _hoverRegion = null;
        _editorPath.Clear();
    }

    private Point ToPagePoint(Point controlPoint) {
        PdfPageScene? scene = Scene;
        if (scene is null) return default;
        double scaleX = Bounds.Width / Math.Max(1D, scene.Drawing.Width);
        double scaleY = Bounds.Height / Math.Max(1D, scene.Drawing.Height);
        return new Point(controlPoint.X / Math.Max(scaleX, 0.000001D), controlPoint.Y / Math.Max(scaleY, 0.000001D));
    }
}
