using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.VisualTree;
using OfficeIMO.Studio.Features.Editor;

namespace OfficeIMO.Studio.Features.Reader;

public sealed partial class PdfPageView : UserControl {
    private PdfPageViewModel? _viewModel;
    private TopLevel? _topLevel;
    private bool _attached;

    public PdfPageView() {
        InitializeComponent();
        if (OperatingSystem.IsMacOS()) {
            foreach (var item in PageMenu.Items.OfType<MenuItem>()) {
                if (item.InputGesture is { } gesture && gesture.KeyModifiers == KeyModifiers.Control)
                    item.InputGesture = new KeyGesture(gesture.Key, KeyModifiers.Meta);
            }
        }
        PageCanvas.LinkActivated += OnLinkActivated;
        PageCanvas.EditorGestureCompleted += OnEditorGestureCompleted;
        PageCanvas.ObjectSelected += OnObjectSelected;
        PageCanvas.AnnotationSelectionRequested += request => _viewModel?.SelectAnnotations(request);
        PageCanvas.AnnotationKeyRequested += (key, modifiers) => _viewModel?.RequestAnnotationKey(key, modifiers);
        PageCanvas.CopyDenied += () => _viewModel?.ReportCopyDenied();
        PageCanvas.TextSelectionCompleted += OnTextSelectionCompleted;
        PageCanvas.ObjectTransformCompleted += gesture => _viewModel?.TransformObject(gesture);
        PageCanvas.SizeChanged += (_, args) => _viewModel?.UpdateCanvasSize(args.NewSize);
        DataContextChanged += OnDataContextChanged;
        AttachedToVisualTree += (_, _) => {
            _attached = true;
            TrackRenderScaling(TopLevel.GetTopLevel(this));
            UpdateViewModel();
        };
        DetachedFromVisualTree += (_, _) => {
            _attached = false;
            TrackRenderScaling(null);
            _viewModel?.DetachFromViewport();
        };
    }

    // Fallback bitmaps are requested in device pixels; moving between displays changes how many that is.
    private void TrackRenderScaling(TopLevel? topLevel) {
        if (ReferenceEquals(_topLevel, topLevel)) return;
        if (_topLevel is not null) _topLevel.ScalingChanged -= OnTopLevelScalingChanged;
        _topLevel = topLevel;
        if (_topLevel is not null) _topLevel.ScalingChanged += OnTopLevelScalingChanged;
    }

    private void OnTopLevelScalingChanged(object? sender, EventArgs e) => ApplyRenderScaling();

    private void ApplyRenderScaling() {
        if (_topLevel is not null) _viewModel?.SetRenderScaling(_topLevel.RenderScaling);
    }

    private void OnLinkActivated(string target) => _viewModel?.ActivateLink(target);

    private void OnEditorGestureCompleted(PdfEditorGesture gesture) => _viewModel?.CompleteEditorGesture(gesture);

    private void OnObjectSelected(PdfEditorSelection? selection) => _viewModel?.SelectObject(selection);

    private Point? _contextPoint;

    private Flyout SelectionActions => (Flyout)Resources["SelectionActions"]!;

    private MenuFlyout PageMenu => (MenuFlyout)Resources["PageMenu"]!;

    // A finished text selection gets a small action bar at the pointer: copy or mark it up in one click.
    private void OnTextSelectionCompleted() {
        if (_viewModel is null || !PageCanvas.HasTextSelection) return;
        SelectionActions.ShowAt(PageCanvas, showAtPointer: true);
    }

    private void OnCanvasContextRequested(object? sender, ContextRequestedEventArgs e) {
        if (_viewModel is null) return;
        _contextPoint = e.TryGetPosition(PageCanvas, out Point point) ? point : null;
        bool hasSelection = PageCanvas.HasTextSelection;
        bool annotations = PageCanvas.SelectionMode == PdfEditorSelectionMode.Annotations;
        foreach (MenuItem item in PageMenu.Items.OfType<MenuItem>()) {
            if (Equals(item.Tag, "selection")) item.IsEnabled = hasSelection;
            // Copy stays available on a document that denies copying, so choosing it can say why.
            if (Equals(item.Tag, "copy")) item.IsEnabled = hasSelection || PageCanvas.Scene?.DeniesCopying == true;
            if (Equals(item.Tag, "annotations")) item.IsVisible = annotations;
            // The markup names Ctrl; Apple platforms show and answer the Command key.
            if (item.InputGesture is { KeyModifiers: KeyModifiers.Control } gesture) item.InputGesture = Shell.StudioShortcuts.Primary(gesture.Key);
        }
        SelectionActions.Hide();
        PageMenu.ShowAt(PageCanvas, showAtPointer: true);
        e.Handled = true;
    }

    private async void OnCopySelectionClick(object? sender, RoutedEventArgs e) {
        SelectionActions.Hide();
        if (PageCanvas.HasTextSelection || PageCanvas.Scene?.DeniesCopying == true) await PageCanvas.CopySelectedTextAsync();
    }

    private void OnSelectAllClick(object? sender, RoutedEventArgs e) => PageCanvas.SelectAllPageText();

    private void OnSelectAllAnnotationsClick(object? sender, RoutedEventArgs e) => PageCanvas.SelectAllAnnotations();

    private void OnHighlightSelectionClick(object? sender, RoutedEventArgs e) => RequestSelectionMarkup(PdfEditorTool.Highlight);

    private void OnUnderlineSelectionClick(object? sender, RoutedEventArgs e) => RequestSelectionMarkup(PdfEditorTool.Underline);

    private void OnStrikeSelectionClick(object? sender, RoutedEventArgs e) => RequestSelectionMarkup(PdfEditorTool.StrikeOut);

    private void RequestSelectionMarkup(PdfEditorTool tool) {
        SelectionActions.Hide();
        if (PageCanvas.CreateSelectionGesture() is { } gesture) _viewModel?.RequestMarkup(tool, gesture);
    }

    private void OnAddNoteClick(object? sender, RoutedEventArgs e) {
        Point point = _contextPoint ?? new Point(PageCanvas.Bounds.Width / 2D, PageCanvas.Bounds.Height / 2D);
        if (PageCanvas.CreatePointGesture(point) is { } gesture) _viewModel?.RequestMarkup(PdfEditorTool.Note, gesture);
    }

    public static readonly Avalonia.Data.Converters.IValueConverter WrapWhenMultiline =
        new Avalonia.Data.Converters.FuncValueConverter<bool, Avalonia.Media.TextWrapping>(multiline =>
            multiline ? Avalonia.Media.TextWrapping.Wrap : Avalonia.Media.TextWrapping.NoWrap);

    // The on-page editor takes focus when a page click or Tab put it there, not when the list picked the field.
    private void OnViewModelPropertyChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e) {
        if (e.PropertyName != nameof(PdfPageViewModel.HasInlineFormEditor) &&
            e.PropertyName != nameof(PdfPageViewModel.InlineFormField) &&
            e.PropertyName != nameof(PdfPageViewModel.InlineFormWidgets) &&
            e.PropertyName != nameof(PdfPageViewModel.FocusInlineFormEditorRequested)) return;
        FocusPendingInlineFormEditor();
    }

    private void FocusPendingInlineFormEditor() {
        if (!_attached) return;
        if (_viewModel is not { HasInlineFormEditor: true, FocusInlineFormEditorRequested: true } model) return;
        this.Dispatcher.Post(() => {
            if (!_attached || !ReferenceEquals(_viewModel, model) || !model.HasInlineFormEditor ||
                !model.FocusInlineFormEditorRequested) return;
            var editors = InlineFormEditors.GetVisualDescendants().OfType<PdfInlineFormWidgetView>()
                .Where(view => view.DataContext is PdfInlineFormWidgetViewModel widget && ReferenceEquals(widget.Field, model.InlineFormField)).ToArray();
            var editor = editors.FirstOrDefault(view => view.DataContext is PdfInlineFormWidgetViewModel widget && widget.ObjectNumber == model.FormAnchorObjectNumber)
                ?? editors.FirstOrDefault(view => view.DataContext is PdfInlineFormWidgetViewModel { RadioChoice.IsSelected: true })
                ?? editors.FirstOrDefault();
            if (editor is null || !editor.FocusEditor()) return;
            model.CompleteInlineFormEditorFocus();
        }, Avalonia.Threading.DispatcherPriority.Loaded);
    }

    private void OnDataContextChanged(object? sender, EventArgs e) {
        UpdateViewModel();
    }

    private void UpdateViewModel() {
        if (ReferenceEquals(_viewModel, DataContext)) {
            ApplyRenderScaling();
            if (_attached) {
                _viewModel?.AttachToViewport();
                FocusPendingInlineFormEditor();
            }
            return;
        }

        _viewModel?.DetachFromViewport();
        if (_viewModel is not null) _viewModel.PropertyChanged -= OnViewModelPropertyChanged;
        _viewModel = DataContext as PdfPageViewModel;
        if (_viewModel is not null) _viewModel.PropertyChanged += OnViewModelPropertyChanged;
        _viewModel?.UpdateCanvasSize(PageCanvas.Bounds.Size);
        ApplyRenderScaling();
        if (_attached) {
            _viewModel?.AttachToViewport();
            FocusPendingInlineFormEditor();
        }
    }
}
