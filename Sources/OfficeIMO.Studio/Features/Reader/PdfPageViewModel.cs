using Avalonia;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using OfficeIMO.Studio.Features.Editor;
using OfficeIMO.Studio.Infrastructure.Localization;

namespace OfficeIMO.Studio.Features.Reader;

/// <summary>
/// Presentation state for one virtualized PDF page. Retained scenes and decoded fallback images are exposed only
/// while the page is realized by the viewport.
/// </summary>
public sealed partial class PdfPageViewModel : ObservableObject, IDisposable {
    private readonly PageSceneCoordinator _sceneCoordinator;
    private readonly PageRenderCoordinator _renderCoordinator;
    private readonly IStudioLocalizer _localizer;
    private readonly double _pageWidth;
    private readonly double _pageHeight;
    private CancellationTokenSource? _loadCancellation;
    private long _loadGeneration;
    private bool _isAttached;
    private bool _disposed;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasScene))]
    [NotifyPropertyChangedFor(nameof(IsImageOnly))]
    private PdfPageScene? _scene;

    /// <summary>True once the page has loaded and turned out to be an image without a text layer.</summary>
    public bool IsImageOnly => Scene?.IsImageOnly == true;

    [ObservableProperty]
    private Bitmap? _pageImage;

    [ObservableProperty]
    private bool _isRendering;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasRenderError))]
    private string? _renderError;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasDiagnostics))]
    [NotifyPropertyChangedFor(nameof(DiagnosticsExplanation))]
    [NotifyPropertyChangedFor(nameof(HasDiagnosticsExplanation))]
    private string? _diagnosticsSummary;

    [ObservableProperty]
    private string? _diagnosticsDetails;

    [ObservableProperty]
    private double _displayWidth;

    [ObservableProperty]
    private double _displayHeight;

    [ObservableProperty]
    private double _renderedScale;

    [ObservableProperty]
    private PdfEditorTool _editorTool;

    [ObservableProperty]
    private PdfEditorSelection? _selectedObject;

    [ObservableProperty]
    private IReadOnlyList<PdfEditorSelection> _selectedAnnotations = Array.Empty<PdfEditorSelection>();

    [ObservableProperty]
    private int? _commentAnchorObjectNumber;

    [ObservableProperty]
    private string? _formAnchorFieldName;

    [ObservableProperty]
    private PdfEditorSelectionMode _selectionMode;

    [ObservableProperty]
    private IReadOnlyList<Rect> _pendingRedactionAreas = Array.Empty<Rect>();

    [ObservableProperty]
    private Rect? _pendingObjectPreview;

    [ObservableProperty]
    private bool _isNightMode;

    [ObservableProperty]
    private IReadOnlyList<Rect> _searchHighlights = Array.Empty<Rect>();

    [ObservableProperty]
    private Rect? _activeSearchHighlight;

    [ObservableProperty]
    private IReadOnlyList<Rect> _activeSearchHighlights = Array.Empty<Rect>();

    private double _zoom;
    private double _renderScaling = 1D;

    internal PdfPageViewModel(
        int pageNumber,
        double width,
        double height,
        int rotationDegrees,
        double zoom,
        PageSceneCoordinator sceneCoordinator,
        PageRenderCoordinator renderCoordinator,
        IStudioLocalizer? localizer = null,
        OfficeIMO.Pdf.PdfPageGeometry? geometry = null) {
        PageNumber = pageNumber;
        bool swapsAxes = Math.Abs(rotationDegrees) % 180 == 90;
        double visualWidth = (geometry?.EffectiveBox?.Width ?? width) * (geometry?.UserUnit ?? 1);
        double visualHeight = (geometry?.EffectiveBox?.Height ?? height) * (geometry?.UserUnit ?? 1);
        _visualWidth = Math.Max(1, swapsAxes ? visualHeight : visualWidth);
        _visualHeight = Math.Max(1, swapsAxes ? visualWidth : visualHeight);
        _pageWidth = _visualWidth;
        _pageHeight = _visualHeight;
        _sceneCoordinator = sceneCoordinator;
        _renderCoordinator = renderCoordinator;
        _localizer = localizer ?? new StudioLocalizer(System.Globalization.CultureInfo.GetCultureInfo("en"));
        _zoom = zoom;
        UpdateDisplaySize();
    }

    public int PageNumber { get; }

    /// <summary>The page identity used by item containers and assistive technology.</summary>
    public override string ToString() => PageLabel;

    public string PageLabel => _localizer.Format("PdfPage.Label", PageNumber);

    public bool HasScene => Scene is not null;

    public bool HasRenderError => !string.IsNullOrWhiteSpace(RenderError);

    public bool HasDiagnostics => !string.IsNullOrWhiteSpace(DiagnosticsSummary);

    /// <summary>The most significant rendering note on the page, classified from the renderer's support levels.</summary>
    public PdfPageRenderingNote RenderingNote { get; private set; }

    /// <summary>What the rendering notes mean for the reader; the engine's own wording stays in the details.</summary>
    public string? DiagnosticsExplanation =>
        HasDiagnostics && PdfPageRenderingNotes.ExplanationKey(RenderingNote) is { } key ? _localizer.Get(key) : null;

    public bool HasDiagnosticsExplanation => DiagnosticsExplanation is not null;

    internal event Action<string>? LinkActivated;

    internal event Action<PdfEditorGesture>? EditorGestureCompleted;

    internal event Action? CopyDenied;

    internal event Action<PdfEditorSelection?>? ObjectSelected;
    internal event Action<PdfAnnotationSelectionRequest>? AnnotationSelectionRequested;
    internal event Action<Avalonia.Input.Key, Avalonia.Input.KeyModifiers>? AnnotationKeyRequested;
    internal event Action<PdfObjectTransformGesture>? ObjectTransformCompleted;

    internal void AttachToViewport() {
        if (_disposed || _isAttached) return;
        _isAttached = true;
        BeginLoad();
    }

    internal void DetachFromViewport() {
        if (!_isAttached) return;
        _isAttached = false;
        CancelLoad();
        Scene = null;
        ReplaceImage(null);
        IsRendering = false;
    }

    internal void SetZoom(double zoom) {
        if (_disposed || Math.Abs(_zoom - zoom) < 0.001D) return;
        double previousRenderScale = GetRenderScale();
        _zoom = zoom;
        UpdateDisplaySize();
        RerenderIfRasterScaleChanged(previousRenderScale);
    }

    /// <summary>Applies the presenting display's scaling, for example after the window moved to another monitor.</summary>
    internal void SetRenderScaling(double renderScaling) {
        renderScaling = PdfRasterScale.NormalizeRenderScaling(renderScaling);
        if (_disposed || Math.Abs(_renderScaling - renderScaling) < 0.001D) return;
        double previousRenderScale = GetRenderScale();
        _renderScaling = renderScaling;
        RerenderIfRasterScaleChanged(previousRenderScale);
    }

    private void RerenderIfRasterScaleChanged(double previousRenderScale) {
        // Until the scene arrives, a presentation change must supersede the captured first load.
        if (Scene is { RequiresRasterFallback: false } ||
            (Scene is not null && Math.Abs(previousRenderScale - GetRenderScale()) < 0.001D)) {
            return;
        }

        CancelLoad();
        if (_isAttached) BeginLoad();
    }

    internal void ActivateLink(string target) {
        if (!string.IsNullOrWhiteSpace(target)) LinkActivated?.Invoke(target);
    }

    internal void ReportCopyDenied() => CopyDenied?.Invoke();

    internal void CompleteEditorGesture(PdfEditorGesture gesture) => EditorGestureCompleted?.Invoke(gesture);

    /// <summary>Raised when the reader asks to mark up a selection or place a note without first choosing a tool.</summary>
    internal event Action<PdfEditorTool, PdfEditorGesture>? MarkupRequested;

    internal void RequestMarkup(PdfEditorTool tool, PdfEditorGesture gesture) => MarkupRequested?.Invoke(tool, gesture);

    internal void SelectObject(PdfEditorSelection? selection) => ObjectSelected?.Invoke(selection);
    internal void SelectAnnotations(PdfAnnotationSelectionRequest request) => AnnotationSelectionRequested?.Invoke(request);
    internal void RequestAnnotationKey(Avalonia.Input.Key key, Avalonia.Input.KeyModifiers modifiers) => AnnotationKeyRequested?.Invoke(key, modifiers);
    internal void TransformObject(PdfObjectTransformGesture gesture) => ObjectTransformCompleted?.Invoke(gesture);

    internal async Task EnsureRenderedAsync() {
        if (_disposed || !_isAttached) return;

        Dispatcher uiDispatcher = Dispatcher.UIThread;
        CancelLoad();
        var cancellation = new CancellationTokenSource();
        CancellationToken token = cancellation.Token;
        _loadCancellation = cancellation;
        long generation = ++_loadGeneration;
        double zoom = _zoom;
        double renderScaling = _renderScaling;

        IsRendering = true;
        RenderError = null;
        RenderingNote = PdfPageRenderingNote.None;
        DiagnosticsSummary = null;
        DiagnosticsDetails = null;

        try {
            PdfPageScene scene = await _sceneCoordinator
                .GetPageAsync(PageNumber, token)
                .ConfigureAwait(false);
            token.ThrowIfCancellationRequested();

            await uiDispatcher.InvokeAsync(() => {
                if (!_disposed && _isAttached && generation == _loadGeneration && !token.IsCancellationRequested) {
                    Scene = scene;
                }
            });
            token.ThrowIfCancellationRequested();

            Bitmap? bitmap = null;
            IReadOnlyList<string> diagnostics = scene.Diagnostics;
            double requestedScale = GetRenderScale(scene, zoom, renderScaling);
            if (scene.RequiresRasterFallback) {
                PdfRenderedPage rendered = await _renderCoordinator
                    .GetPageAsync(PageNumber, requestedScale, token)
                    .ConfigureAwait(false);
                token.ThrowIfCancellationRequested();
                using var stream = new MemoryStream(rendered.Bytes, writable: false);
                bitmap = new Bitmap(stream);
                diagnostics = diagnostics.Concat(rendered.Diagnostics).Distinct(StringComparer.Ordinal).ToArray();
            }

            await uiDispatcher.InvokeAsync(() => {
                if (_disposed || !_isAttached || generation != _loadGeneration || token.IsCancellationRequested) {
                    bitmap?.Dispose();
                    return;
                }

                Scene = scene;
                ReplaceImage(bitmap);
                RenderedScale = scene.RequiresRasterFallback ? requestedScale : 0D;
                RenderingNote = PdfPageRenderingNotes.Classify(scene.Capabilities, diagnostics);
                DiagnosticsSummary = diagnostics.Count == 0 ? null : diagnostics[0];
                DiagnosticsDetails = diagnostics.Count == 0
                    ? null
                    : string.Join(Environment.NewLine, diagnostics);
            });
        } catch (OperationCanceledException) {
            // A detached page, zoom change, document close, or newer generation superseded this result.
        } catch (Exception ex) {
            await uiDispatcher.InvokeAsync(() => {
                if (!_disposed && _isAttached && generation == _loadGeneration) RenderError = Infrastructure.StudioMessages.Describe(ex);
            });
        } finally {
            if (!_disposed) {
                await uiDispatcher.InvokeAsync(() => {
                    if (!_disposed && generation == _loadGeneration) IsRendering = false;
                });
            }
        }
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _isAttached = false;
        CancelLoad();
        Scene = null;
        ReplaceImage(null);
    }

    private void BeginLoad() => _ = EnsureRenderedAsync();

    private void CancelLoad() {
        ++_loadGeneration;
        CancellationTokenSource? cancellation = _loadCancellation;
        _loadCancellation = null;
        if (cancellation is null) return;
        cancellation.Cancel();
        cancellation.Dispose();
    }

    private void ReplaceImage(Bitmap? replacement) {
        Bitmap? previous = PageImage;
        PageImage = replacement;
        if (!ReferenceEquals(previous, replacement)) previous?.Dispose();
    }

    private void UpdateDisplaySize() {
        bool swapsAxes = _viewRotationDegrees % 180 == 90;
        OnPropertyChanged(nameof(ContentDisplayWidth));
        OnPropertyChanged(nameof(ContentDisplayHeight));
        DisplayWidth = Math.Round((swapsAxes ? _pageHeight : _pageWidth) * _zoom, 2);
        DisplayHeight = Math.Round((swapsAxes ? _pageWidth : _pageHeight) * _zoom, 2);
    }

    private double GetRenderScale() => GetRenderScale(Scene, _zoom, _renderScaling);

    // The canvas stretches the drawing over the zoomed page box, so the bitmap matches it in device pixels.
    private double GetRenderScale(PdfPageScene? scene, double zoom, double renderScaling) {
        double drawingWidth = scene?.Drawing.Width ?? _visualWidth;
        double drawingHeight = scene?.Drawing.Height ?? _visualHeight;
        return PdfRasterScale.Compose(
            _pageWidth * zoom / Math.Max(1D, drawingWidth),
            renderScaling,
            drawingWidth,
            drawingHeight,
            StudioPdfSecurityPolicy.MaxRasterPixels);
    }
}
