using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Organizer;
using OfficeIMO.Studio.Features.Editor;
using OfficeIMO.Studio.Features.Home;
using OfficeIMO.Studio.Features.Reader;
using OfficeIMO.Studio.Features.Workspace;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Features.Settings;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Studio.Infrastructure.Localization;

namespace OfficeIMO.Studio.Features.Shell;

public sealed partial class MainWindowViewModel : ObservableObject, IDisposable {
    private readonly Func<CancellationToken, Task<string?>> _pickPdf;
    private readonly Func<CancellationToken, Task<string?>> _pickSavePdf;
    private readonly Func<CancellationToken, Task<string?>> _pickSaveRedactionReport;
    private readonly Func<CancellationToken, Task<string?>> _pickSaveComparisonReport;
    private readonly Func<CancellationToken, Task<IReadOnlyList<string>>> _pickImportPdfs;
    private readonly Func<CancellationToken, Task<string?>> _pickOutputFolder;
    private readonly Func<CancellationToken, Task<byte[]?>> _pickImage;
    private readonly Func<string, Task<bool>> _confirmProviderWrite;
    private readonly Func<Uri, Task> _openUri;
    private readonly Func<Task<UnsavedChangesDecision>> _confirmUnsavedChanges;
    private readonly Func<int, Task<bool>> _confirmPageDeletion;
    private readonly Func<string, bool, CancellationToken, Task<string?>> _promptPdfPassword;
    private readonly Func<string, bool> _canSaveAsPath;
    private readonly OfficeIMO.IOfficePublicationGuard _publicationGuard;
    private readonly Func<string, CancellationToken, Task>? _openDocumentInTab;
    private readonly IRecentDocumentStore? _recentDocumentStore;
    private PdfWorkspace? _workspace;
    private PdfDocumentSession? _session;
    private PageSceneCoordinator? _sceneCoordinator;
    private PageRenderCoordinator? _renderCoordinator;
    private CancellationTokenSource? _openCancellation;
    private double _viewportWidth = 1000D;
    private double _viewportHeight = 700D;
    private ViewerZoomMode _zoomMode = ViewerZoomMode.FitWidth;
    private bool _disposed;
    private bool _discardOnNextTransition;
    private readonly StudioApplicationServices _services;
    // Background completions belong to this application, even after its dispatcher shuts down.
    private readonly Avalonia.Threading.Dispatcher _uiDispatcher = Avalonia.Threading.Dispatcher.UIThread;
    private readonly IStudioLocalizer _localizer;
    private StudioCommandCatalog? _commands;
    private readonly bool _persistDocumentViews;

    /// <summary>The shared command surface used by discovery, tool cards, and keyboard actions.</summary>
    public StudioCommandCatalog Commands => _commands ??= new StudioCommandCatalog(this, _localizer);

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsEmpty))]
    [NotifyPropertyChangedFor(nameof(ShowPdfDocumentControls))]
    private bool _hasDocument;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsEmpty))]
    [NotifyPropertyChangedFor(nameof(CanReviewComment))]
    [NotifyPropertyChangedFor(nameof(CanReplyToComment))]
    [NotifyPropertyChangedFor(nameof(CanResolveComment))]
    [NotifyPropertyChangedFor(nameof(CanReopenComment))]
    [NotifyCanExecuteChangedFor(nameof(ReplyToCommentCommand))]
    [NotifyCanExecuteChangedFor(nameof(ResolveCommentCommand))]
    [NotifyCanExecuteChangedFor(nameof(ReopenCommentCommand))]
    private bool _isOpening;

    [ObservableProperty]
    private string _documentName = "OfficeIMO Studio";

    [ObservableProperty]
    private string _documentDescription = "Open a PDF to begin";

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(SelectedPagePosition))]
    [NotifyPropertyChangedFor(nameof(CanGoPrevious))]
    [NotifyPropertyChangedFor(nameof(CanGoNext))]
    private PdfPageViewModel? _selectedPage;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ZoomLabel))]
    [NotifyPropertyChangedFor(nameof(ComparisonDifferenceWidth))]
    [NotifyPropertyChangedFor(nameof(ComparisonDifferenceHeight))]
    private double _zoom = 1D;

    internal MainWindowViewModel(
        Func<CancellationToken, Task<string?>> pickPdf,
        Func<CancellationToken, Task<string?>>? pickSavePdf = null,
        Func<CancellationToken, Task<IReadOnlyList<string>>>? pickImportPdfs = null,
        Func<CancellationToken, Task<string?>>? pickOutputFolder = null,
        Func<Uri, Task>? openUri = null,
        Func<Task<UnsavedChangesDecision>>? confirmUnsavedChanges = null,
        Func<CancellationToken, Task<byte[]?>>? pickImage = null,
        Func<int, Task<bool>>? confirmPageDeletion = null,
        Func<CancellationToken, Task<IReadOnlyList<string>>>? pickWorkflowFiles = null,
        IRecentDocumentStore? recentDocumentStore = null,
        Func<string, bool, CancellationToken, Task<string?>>? promptPdfPassword = null,
        Func<string, bool>? canSaveAsPath = null,
        Func<string, CancellationToken, Task>? openDocumentInTab = null,
        Func<CancellationToken, Task<string?>>? pickAssemblyFolder = null,
        ISearchablePdfOcrService? ocrService = null,
        StudioApplicationServices? services = null,
        Func<string, bool>? canPublishPath = null,
        OfficeIMO.IOfficePublicationGuard? publicationGuard = null,
        Func<string, Task<bool>>? confirmProviderWrite = null,
        Func<string, Task<bool>>? confirmWorkflowProviderWrite = null,
        Func<CancellationToken, Task<IReadOnlyList<string>>>? pickOcrFiles = null,
        Func<PageMovePreviewViewModel, Task<bool>>? reviewPageMove = null,
        Func<PageSplitPreviewViewModel, Task<bool>>? reviewPageSplit = null,
        Func<PageSplitPreviewViewModel, Task>? showPageSplitResult = null,
        Func<PageImportPreviewViewModel, Task<bool>>? reviewPageImport = null,
        Func<PageExtractionPreviewViewModel, Task<bool>>? reviewPageExtraction = null,
        Func<PageExtractionPreviewViewModel, Task>? showPageExtractionResult = null,
        Func<PdfProtectionPreviewViewModel, Task<bool>>? reviewProtection = null,
        Func<PdfProtectionPreviewViewModel, Task>? showProtectionResult = null,
        Func<PdfSigningPreviewViewModel, Task<bool>>? reviewSigning = null,
        Func<PdfSigningPreviewViewModel, Task>? showSigningResult = null,
        Func<string, System.Security.Cryptography.X509Certificates.X509Certificate2>? loadSigningCertificate = null,
        Func<CancellationToken, Task<string?>>? pickSaveRedactionReport = null,
        IScanTextRecognitionService? scanTextRecognition = null,
        Func<CancellationToken, Task<string?>>? pickPrintOutput = null,
        Func<WatermarkPreviewViewModel, Task<bool>>? reviewWatermark = null,
        Func<CancellationToken, Task<string?>>? pickProvenanceFile = null,
        Func<Task<UnsavedChangesDecision>>? confirmBookChanges = null,
        OfficeIMO.IOfficePublicationGuard? bookPublicationGuard = null,
        bool supportsFolderNavigation = true,
        Func<CancellationToken, Task<string?>>? pickSaveComparisonReport = null,
        MainWindowViewModel? sharedWorkbenches = null,
        Func<CancellationToken, Task<OfficeIMO.Ocr.IOcrEngine>>? orientationEngineFactory = null,
        Func<OfficeIMO.Pdf.PdfEmbeddedFont>? loadSigningAppearanceFont = null) {
        _services = services ?? (Avalonia.Application.Current as App)?.Services ?? StudioApplicationServices.CreateDefault();
        _createOrientationEngine = orientationEngineFactory ?? CreateOrientationEngineAsync;
        _hasOrientationProvider = orientationEngineFactory is not null;
        _services.Signatures.Changed += OnSavedSignaturesChanged;
        _persistDocumentViews = services is not null;
        _localizer = _services.Localizer;
        DocumentName = _localizer.Get("App.Name");
        DocumentDescription = _localizer.Get("Document.EmptyDescription");
        InitializeLocalizedEditorChoices();
        InitializeLocalizedReaderLayouts();
        _pickPdf = pickPdf ?? throw new ArgumentNullException(nameof(pickPdf));
        _pickSavePdf = pickSavePdf ?? (_ => Task.FromResult<string?>(null));
        _pickSaveComparisonReport = pickSaveComparisonReport ?? (_ => Task.FromResult<string?>(null));
        _pickSaveRedactionReport = pickSaveRedactionReport ?? (_ => Task.FromResult<string?>(null));
        _pickImportPdfs = pickImportPdfs ?? (_ => Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>()));
        _pickOutputFolder = pickOutputFolder ?? (_ => Task.FromResult<string?>(null));
        _pickImage = pickImage ?? (_ => Task.FromResult<byte[]?>(null));
        _openUri = openUri ?? (_ => Task.CompletedTask);
        _confirmUnsavedChanges = confirmUnsavedChanges ?? (() => Task.FromResult(UnsavedChangesDecision.Discard));
        _confirmPageDeletion = confirmPageDeletion ?? (_ => Task.FromResult(false));
        _reviewPageMove = reviewPageMove ?? (_ => Task.FromResult(false));
        _reviewPageSplit = reviewPageSplit ?? (_ => Task.FromResult(false));
        _showPageSplitResult = showPageSplitResult ?? (_ => Task.CompletedTask);
        _reviewPageImport = reviewPageImport ?? (_ => Task.FromResult(false));
        _reviewProtection = reviewProtection ?? (_ => Task.FromResult(false));
        _showProtectionResult = showProtectionResult ?? (_ => Task.CompletedTask);
        _reviewSigning = reviewSigning ?? (_ => Task.FromResult(false));
        _reviewWatermark = reviewWatermark ?? (_ => Task.FromResult(false));
        _showSigningResult = showSigningResult ?? (_ => Task.CompletedTask);
        _loadSigningCertificate = loadSigningCertificate ?? LoadSigningCertificate;
        _loadSigningAppearanceFont = loadSigningAppearanceFont ?? LoadSigningAppearanceFont;
        _reviewPageExtraction = reviewPageExtraction ?? (_ => Task.FromResult(false));
        _showPageExtractionResult = showPageExtractionResult ?? (_ => Task.CompletedTask);
        _promptPdfPassword = promptPdfPassword ?? ((_, _, _) => Task.FromResult<string?>(null));
        _canSaveAsPath = canSaveAsPath ?? (_ => true);
        _confirmProviderWrite = confirmProviderWrite ?? (_ => Task.FromResult(false));
        publicationGuard = new StudioProtectedPublicationGuard(_services.Storage, publicationGuard);
        _publicationGuard = publicationGuard;
        _openDocumentInTab = openDocumentInTab;
        _recentDocumentStore = recentDocumentStore;
        Func<string, CancellationToken, Task> openWorkflowOutput = (path, token) =>
            string.Equals(Path.GetExtension(_services.Storage.Describe(path).Name), ".pdf", StringComparison.OrdinalIgnoreCase) && _openDocumentInTab is not null
                ? _openDocumentInTab(path, token)
                : _openUri(new Uri(path));
        OutputActions = new StudioOutputActions(openWorkflowOutput, folder => _openUri(new Uri(folder)), message => ErrorMessage = message, supportsFolderNavigation);
        // Desktop tabs share one set of application workbenches; a standalone document (tests, mobile) owns its own.
        _ownsWorkbenches = sharedWorkbenches is null;
        if (sharedWorkbenches is not null) {
            UseSharedWorkbenches(sharedWorkbenches);
        } else {
            Jobs = new StudioJobsViewModel(_services.Jobs, openWorkflowOutput, _services.Storage.UsesProviderPublication,
                supportsFolderNavigation ? folder => _openUri(new Uri(folder)) : null);
            BookWorkbench = new BookWorkbenchViewModel(() => FileDialogs, _services.Storage,
                bookPublicationGuard == null ? publicationGuard : new StudioProtectedPublicationGuard(_services.Storage, bookPublicationGuard),
                confirmBookChanges ?? _confirmUnsavedChanges, _localizer);
            ConversionWorkbench = new ConversionWorkbenchViewModel(
                pickWorkflowFiles ?? (_ => Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>())),
                _pickOutputFolder,
                runner: _services.ConversionRunner,
                localizer: _localizer,
                publicationGuard: publicationGuard,
                jobHistory: _services.Jobs, storage: _services.Storage,
                openOutput: openWorkflowOutput,
                pickPackage: token => FileDialogs.PickFolderAsync(_localizer.GetOrDefault("Conversion.Package.Picker", "Choose an Apple document package"), token),
                fileDialogs: () => FileDialogs);
            InitializeSavedJobReview();
            ProjectWorkbench = new ProjectWorkbenchViewModel(() => FileDialogs, _services.Storage, publicationGuard, _localizer);
            ShareCleaner = new ShareCleanerViewModel(() => FileDialogs, _services.Storage, publicationGuard, _localizer);
            InvoiceWorkbench = new InvoiceWorkbenchViewModel(
                token => FileDialogs.PickOpenFileAsync(_localizer.GetOrDefault("Invoice.ChooseInput", "Choose invoice XML"),
                    new StudioFileType("Invoice XML", ["xml"], "application/xml"), token),
                _pickOutputFolder, runner: null, localizer: _localizer, storage: _services.Storage, guard: publicationGuard,
                jobs: _services.Jobs, openOutput: openWorkflowOutput,
                pickFont: token => FileDialogs.PickOpenFileAsync(_localizer.GetOrDefault("Invoice.ChooseFontTitle", "Choose a font to embed"),
                    new StudioFileType(_localizer.GetOrDefault("Invoice.FontFiles", "Fonts"), ["ttf", "otf"], "font/ttf"), token));
            OutputWorkbench = new OutputIntakeWorkbenchViewModel(
                _pickPdf,
                _pickOutputFolder,
                pickWorkflowFiles ?? (_ => Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>())),
                pickAssemblyFolder ?? _pickOutputFolder,
                _pickSavePdf,
                localizer: _localizer,
                publicationGuard: publicationGuard,
                jobHistory: _services.Jobs, storage: _services.Storage,
                recoveryStore: _services.WorkflowRecovery, confirmProviderWrite: confirmWorkflowProviderWrite ?? _confirmProviderWrite,
                readPrintSnapshot: ReadPrintSnapshotAsync, pickPrintOutput: pickPrintOutput);
            ProvenanceWorkbench = new ProvenanceWorkbenchViewModel(pickProvenanceFile ?? _pickPdf, _pickOutputFolder, runner: null,
                publicationGuard: publicationGuard, jobHistory: _services.Jobs);
            DocumentHealth = new DocumentHealthViewModel(_pickPdf, _pickOutputFolder, runner: null, localizer: _localizer,
                publicationGuard: publicationGuard, jobHistory: _services.Jobs, storage: _services.Storage);
            OcrWorkbench = new SearchablePdfOcrViewModel(
                _pickPdf,
                _pickOutputFolder,
                openDocumentInTab,
                ocrService,
                path => !_services.Storage.IsRecoveryLocation(path) && (canPublishPath ?? _canSaveAsPath)(path),
                _localizer, jobHistory: _services.Jobs, publicationGuard: publicationGuard, storage: _services.Storage,
                pickOutputPdf: _pickSavePdf, recoveryStore: _services.WorkflowRecovery,
                confirmProviderWrite: confirmWorkflowProviderWrite ?? _confirmProviderWrite, textRecognition: scanTextRecognition, ocrRuntime: _services.Ocr);
            Settings = new StudioSettingsViewModel(_services.Preferences, _services.Localizer, _services.Diagnostics, _services.Recovery, _services.DocumentHistory,
                token => FileDialogs.PickOpenFileAsync(_localizer.Get("OcrSetup.ChooseExecutable"), StudioFileType.Any("Tesseract"), token), _services.Ocr);
            OcrSession = new OcrSessionViewModel(pickOcrFiles ?? pickWorkflowFiles ?? (_ => Task.FromResult<IReadOnlyList<string>>([])),
                _pickOutputFolder, _localizer, _services.Storage, _services.Jobs, publicationGuard,
                createEngine: _services.Ocr.CreateEngineAsync, openOutput: openWorkflowOutput);
            OcrReadiness = new OcrReadinessViewModel(_services.Preferences, _localizer);
            OcrSession.Readiness = OcrReadiness;
            ConversionWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            ConversionWorkbench.BatchExport.PropertyChanged += OnWorkflowPropertyChanged;
            ProjectWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            ShareCleaner.PropertyChanged += OnWorkflowPropertyChanged;
            InvoiceWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            BookWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            OutputWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            DocumentHealth.PropertyChanged += OnWorkflowPropertyChanged;
            ProvenanceWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            OcrWorkbench.PropertyChanged += OnWorkflowPropertyChanged;
            OcrSession.PropertyChanged += OnWorkflowPropertyChanged;
        }
        _services.DocumentHistory.Cleared += OnDocumentHistoryCleared;
        OcrReadiness.PropertyChanged += OnOcrReadinessChanged;
        _services.DocumentHistory.RecentDocumentsChanged += OnRecentDocumentsChanged;
        _services.Preferences.Changed += OnPreferencesChanged;
        _services.Recovery.MaintenanceCompleted += OnRecoveryMaintenanceCompleted;
        foreach (RecentDocumentViewModel document in _recentDocumentStore?.Load() ?? []) RecentDocuments.Add(document);
    }

    public ObservableCollection<PdfPageViewModel> Pages { get; } = new();

    public ObservableCollection<PdfOrganizerPageViewModel> OrganizerPages { get; } = new();

    public ObservableCollection<RecentDocumentViewModel> RecentDocuments { get; } = new();

    internal StudioSettingsViewModel Settings { get; private set; } = null!;

    public bool HasRecentDocuments => RecentDocuments.Count > 0;

    internal bool ShowRecentPreviews => _services.Preferences.Current.ShowRecentPreviews;

    public bool IsEmpty => !HasDocument && !IsOpening;

    public bool HasError => !string.IsNullOrWhiteSpace(ErrorMessage);

    public string SelectedPagePosition => SelectedPage is null
        ? _localizer.Get("Document.NoPage")
        : _localizer.Format("Document.PagePosition", SelectedPage.PageNumber, Pages.Count);

    public string ZoomLabel => $"{Zoom:P0}";

    private string UiText(string key) => _localizer.Get(key);

    private string UiFormat(string key, params object?[] arguments) => _localizer.Format(key, arguments);

    public bool CanGoPrevious => SelectedPage is { PageNumber: > 1 };

    public bool CanGoNext => SelectedPage is not null && SelectedPage.PageNumber < Pages.Count;

    public bool IsDirty => _workspace?.IsDirty == true || HasFormDrafts;

    public bool CanUndo => _workspace?.CanUndo == true;

    public bool CanRedo => _workspace?.CanRedo == true;

    public bool HasRecovery => _workspace?.HasRecovery == true;

    public bool CanMutatePages => _workspace?.CanMutatePages == true;

    public bool CanRotatePages => _workspace?.CanRotatePages == true;

    public bool CanCropPages => _workspace?.CanCropPages == true;

    public bool CanExtractPages => _workspace?.CanExtractPages == true;

    public bool CanImportPages => _workspace?.CanImportPages == true;

    public bool CanSearchDocument => _session?.CanSearch == true;
    public string ReaderHint => _session is { ViewInfo.CanExtractContent: false }
        ? _localizer.Get(CanSearchDocument ? "Capability.RestrictedReaderSearchHint" : "Capability.RestrictedReaderHint")
        : _localizer.Get("DocumentWorkspace.SelectTextFollowLinksSearchAndNavigateBookmarks");

    public bool HasSecurityWarning => !string.IsNullOrWhiteSpace(SecurityWarning) && !string.Equals(SecurityWarning, _dismissedSecurityWarning, StringComparison.Ordinal);

    public string? SecurityWarning {
        get {
            if (!IsPdfWorkspaceMode || _workspace is null) return null;
            if (!_workspace.ViewInfo.CanExtractContent) return _localizer.Get(CanSearchDocument ? "Capability.RestrictedViewingSearch" : "Capability.RestrictedViewing");
            if (DocumentMode == StudioDocumentMode.View) return null;
            if (_workspace.HasSignatures) return _localizer.Get("Capability.SignedDocument");
            if (_workspace.HasEncryption) return _localizer.Get("Capability.EncryptedDocument");
            if (_workspace.HasCertifiedRestrictions) return _localizer.Get("Capability.RestrictedDocument");
            return DocumentMode switch {
                StudioDocumentMode.Annotate when !CanEditAnnotations => _localizer.Get("Capability.AnnotationsUnavailable"),
                StudioDocumentMode.Edit when !CanEditPageContent => _localizer.Get("Capability.ContentEditingUnavailable"),
                StudioDocumentMode.Pages when !CanMutatePages && !CanRotatePages => _localizer.Get("Capability.PageEditingUnavailable"),
                StudioDocumentMode.Forms when !CanFillForms && !CanFlattenForms && !CanAuthorForms => _localizer.Get("Capability.FormsUnavailable"),
                StudioDocumentMode.Protect when !CanRedact && !CanChangeProtection => _localizer.Get("Capability.ProtectionUnavailable"),
                _ => null
            };
        }
    }

    public bool CanStartDocumentTransition => !IsWorkspaceBusy && !IsOpening;

    public bool CanCancelOperation => IsWorkspaceBusy || IsOpening || IsFormOcrBusy || (_ownsWorkbenches && AreWorkbenchesBusy);

    internal bool AreWorkbenchesBusy => ConversionWorkbench.IsBusy || ConversionWorkbench.BatchExport.IsBusy ||
                                        OutputWorkbench.IsBusy || DocumentHealth.IsBusy || ProvenanceWorkbench.IsBusy || OcrWorkbench.IsBusy || OcrSession.IsBusy || ProjectWorkbench.IsBusy || ShareCleaner.IsBusy || InvoiceWorkbench.IsBusy || BookWorkbench.IsBusy;

    internal string? DocumentPath => _workspace?.Path ?? _session?.Path;

    partial void OnIsOpeningChanged(bool value) {
        OnPropertyChanged(nameof(CanStartDocumentTransition));
        OnPropertyChanged(nameof(CanCancelOperation));
        NotifyFormNavigation();
    }

    partial void OnSelectedPageChanged(PdfPageViewModel? oldValue, PdfPageViewModel? newValue) {
        if (oldValue is not null) oldValue.PropertyChanged -= OnSelectedPageStateChanged;
        if (newValue is not null) newValue.PropertyChanged += OnSelectedPageStateChanged;
        OnPropertyChanged(nameof(ShowOcrPrompt));
        RetargetBookmarkCommand.NotifyCanExecuteChanged();
    }

    private void OnSelectedPageStateChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e) {
        if (e.PropertyName == nameof(PdfPageViewModel.IsImageOnly)) OnPropertyChanged(nameof(ShowOcrPrompt));
    }

    partial void OnSelectedPageChanged(PdfPageViewModel? value) {
        OnPropertyChanged(nameof(PageStatusText));
        _assistant?.CheckSource();
        UpdateFormAnchor();
        RefreshReaderPages();
        OnPropertyChanged(nameof(SelectedReaderGridRow));
        SynchronizeComparisonToPrimary(value);
        SynchronizeDifferenceToPage(value?.PageNumber);
        if (value is not null && _zoomMode != ViewerZoomMode.Custom) {
            ApplyFitZoom();
        }
    }

    [RelayCommand]
    private async Task OpenAsync(CancellationToken cancellationToken) {
        string? path = await _pickPdf(cancellationToken).ConfigureAwait(true);
        if (!string.IsNullOrWhiteSpace(path)) {
            await OpenRequestedDocumentAsync(path, cancellationToken).ConfigureAwait(true);
        }
    }

    private Task OpenRequestedDocumentAsync(string path, CancellationToken cancellationToken) =>
        _openDocumentInTab is null
            ? OpenDocumentAsync(path, cancellationToken)
            : _openDocumentInTab(path, cancellationToken);

    internal async Task OpenDocumentAsync(string path, CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        if (!await PrepareDocumentTransitionAsync().ConfigureAwait(true)) return;
        _openCancellation?.Cancel();
        _openCancellation?.Dispose();
        _openCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        CancellationTokenSource currentCancellation = _openCancellation;

        IsOpening = true;
        ErrorMessage = null;
        PdfWorkspace? candidateWorkspace = null;
        PageSceneCoordinator? candidateSceneCoordinator = null;
        PageRenderCoordinator? candidateRenderCoordinator = null;
        PdfPageViewModel[] candidatePages = [];
        PdfOrganizerPageViewModel[] candidateOrganizerPages = [];
        bool installed = false;

        try {
            candidateWorkspace = await OpenWorkspaceWithPasswordAsync(path, currentCancellation.Token).ConfigureAwait(true);
            if (candidateWorkspace is null) return;
            currentCancellation.Token.ThrowIfCancellationRequested();

            PdfDocumentSession session = PdfDocumentSession.FromWorkspace(candidateWorkspace);

            candidateSceneCoordinator = new PageSceneCoordinator((page, token) => session.LoadPageSceneAsync(page, token, OfficeDrawingAvaloniaRenderer.AnalyzeRasterFallback));
            candidateRenderCoordinator = new PageRenderCoordinator(session.RenderPageAsync);
            candidatePages = session.Pages
                .Select(page => new PdfPageViewModel(
                    page.PageNumber,
                    page.Width,
                    page.Height,
                    page.RotationDegrees,
                     Zoom,
                     candidateSceneCoordinator,
                     candidateRenderCoordinator,
                     _localizer, page.Geometry))
                .ToArray();
            candidateOrganizerPages = session.Pages
                .Select(page => new PdfOrganizerPageViewModel(
                    page.PageNumber,
                    page.Width,
                    page.Height,
                     page.RotationDegrees,
                     candidateSceneCoordinator,
                     candidateRenderCoordinator,
                     _localizer, page.Geometry))
                .ToArray();

            if (!ReferenceEquals(currentCancellation, _openCancellation)) return;

            if (!await CommitPreparedDiscardAsync().ConfigureAwait(true)) return;
            if (!ReferenceEquals(currentCancellation, _openCancellation)) return;
            ReplaceDocument(
                candidateWorkspace,
                session,
                candidateSceneCoordinator,
                candidateRenderCoordinator,
                candidatePages,
                candidateOrganizerPages);
            RestoreDocumentViewState();
            RecordRecentDocument(path);
            WorkspaceMode = StudioWorkspaceMode.PdfWorkspace;
            installed = true;
        } catch (OperationCanceledException) when (currentCancellation.IsCancellationRequested) {
            // A newer open request, document close, or application shutdown superseded this operation.
            _discardOnNextTransition = false;
        } catch (Exception ex) {
            _discardOnNextTransition = false;
            if (ReferenceEquals(currentCancellation, _openCancellation)) {
                ErrorMessage = Infrastructure.StudioMessages.Describe(ex);
            }
        } finally {
            if (!installed) {
                foreach (PdfPageViewModel page in candidatePages) page.Dispose();
                foreach (PdfOrganizerPageViewModel page in candidateOrganizerPages) page.Dispose();
                candidateSceneCoordinator?.Dispose();
                candidateRenderCoordinator?.Dispose();
                candidateWorkspace?.Dispose();
            }
            if (ReferenceEquals(currentCancellation, _openCancellation)) {
                IsOpening = false;
                _openCancellation = null;
                currentCancellation.Dispose();
            }
        }
    }

    [RelayCommand]
    private async Task CloseDocumentAsync() {
        await RequestCloseDocumentAsync().ConfigureAwait(true);
    }

    private async Task<PdfWorkspace?> OpenWorkspaceWithPasswordAsync(string path, CancellationToken cancellationToken) {
        string? password = null;
        bool invalidPassword = false;
        while (true) {
            try {
                return await PdfWorkspace.OpenAsync(path, cancellationToken,
                    recoveryStore: _services.Recovery, password: password, storage: _services.Storage,
                    canPublishOutput: (destination, token) => new ValueTask<bool>(_publicationGuard.CanPublishAsync(destination, false, token))).ConfigureAwait(true);
            } catch (OfficePasswordException exception) when (exception.IsPasswordFailure) {
                invalidPassword = exception.Reason == OfficePasswordFailureReason.Incorrect;
            }

            password = await _promptPdfPassword(
                _services.Storage.Describe(path).Name,
                invalidPassword,
                cancellationToken).ConfigureAwait(true);
            if (password is null) return null;
        }
    }

    internal async Task<bool> RequestCloseDocumentAsync() {
        if (!await PrepareCloseDocumentAsync().ConfigureAwait(true)) return false;
        if (!await CommitPreparedDiscardAsync().ConfigureAwait(true)) return false;
        CompletePreparedClose();
        return true;
    }

    internal async Task<bool> PrepareCloseDocumentAsync() =>
        (!_ownsWorkbenches || await BookWorkbench.PrepareCloseAsync().ConfigureAwait(true)) && await PrepareDocumentTransitionAsync().ConfigureAwait(true);

    internal void CancelPreparedClose() => _discardOnNextTransition = false;

    internal async Task<bool> CommitPreparedDiscardAsync() {
        using var notifications = BeginNotificationScope();
        if (!_discardOnNextTransition || _workspace is null) return true;
        bool succeeded = await RunStandaloneAsync(token => _workspace.DiscardRecoveryAsync(token), CancellationToken.None).ConfigureAwait(true);
        if (succeeded) _discardOnNextTransition = false;
        return succeeded;
    }

    internal void CompletePreparedClose() {
        LastClosedDocumentPath = DocumentPath;
        _openCancellation?.Cancel();
        ReplaceDocument(null, null, null, null, Array.Empty<PdfPageViewModel>(), Array.Empty<PdfOrganizerPageViewModel>());
        ErrorMessage = null;
    }

    internal string? LastClosedDocumentPath { get; private set; }

    [RelayCommand]
    private void DismissError() {
        ErrorMessage = null;
    }

    [RelayCommand]
    private async Task OpenRecentAsync(RecentDocumentViewModel? document, CancellationToken cancellationToken) {
        if (document is null) return;
        if (document.StorageReference is { } reference) _services.Storage.Remember(reference);
        if (document.StorageReference?.Bookmark is null && OfficeIMO.Internal.OfficeStorageIdentity.GetLocalPath(document.Path) is not null && !File.Exists(document.Path)) {
            ForgetRecentDocument(document);
            ErrorMessage = _localizer.Get("Recent.Unavailable");
            return;
        }
        await OpenRequestedDocumentAsync(document.Path, cancellationToken).ConfigureAwait(true);
    }

    [RelayCommand]
    private void RemoveRecentDocument(RecentDocumentViewModel? document) {
        if (document is not null) ForgetRecentDocument(document);
    }

    private void ForgetRecentDocument(RecentDocumentViewModel document) {
        string key = OfficeIMO.Internal.OfficeStorageIdentity.GetPersistenceKey(document.Path);
        _recentDocumentStore?.Remove(document.Path);
        foreach (RecentDocumentViewModel stale in RecentDocuments.Where(entry =>
            OfficeIMO.Internal.OfficeStorageIdentity.GetPersistenceKey(entry.Path) == key).ToArray()) {
            stale.ClearThumbnail();
            RecentDocuments.Remove(stale);
        }
        OnPropertyChanged(nameof(HasRecentDocuments));
        _services.DocumentHistory.NotifyRecentDocumentsChanged(this);
    }

    [RelayCommand]
    private void ClearRecentDocuments() {
        try {
            if (_recentDocumentStore is null) RecentDocuments.Clear();
            else if (ReferenceEquals(_recentDocumentStore, _services.DocumentHistory.RecentDocuments)) _services.DocumentHistory.ClearRecentDocuments(this);
            else _recentDocumentStore.Clear();
            RecentDocuments.Clear();
            OnPropertyChanged(nameof(HasRecentDocuments));
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
            ErrorMessage = _localizer.Get("Settings.HistoryClearFailed");
        }
    }

    // Every tab shows the same list. Start from the stored copy so another tab's recent changes survive this write.
    private void UpdateRecentDocuments(Action change) {
        ReloadRecentDocuments();
        change();
        try {
            _recentDocumentStore?.Save(RecentDocuments);
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
            _services.Diagnostics.Write(Infrastructure.Diagnostics.StudioDiagnosticLevel.Warning, "History", "RecentSaveFailed", error);
        }
        OnPropertyChanged(nameof(HasRecentDocuments));
        _services.DocumentHistory.NotifyRecentDocumentsChanged(this);
    }

    private void ReloadRecentDocuments() {
        if (_recentDocumentStore is null) return;
        IReadOnlyList<RecentDocumentViewModel> stored = !_services.DocumentHistory.RememberHistory && RecentDocuments.Count > 0
            ? _recentDocumentStore.LoadRetained() : _recentDocumentStore.Load();
        RecentDocuments.Clear();
        foreach (RecentDocumentViewModel document in stored) RecentDocuments.Add(document);
        OnPropertyChanged(nameof(HasRecentDocuments));
    }

    // Turning previews off hides them at once in every window, not when Home next refreshes its previews.
    private void OnPreferencesChanged(object? sender, EventArgs e) {
        if (ShowRecentPreviews) return;
        foreach (RecentDocumentViewModel document in RecentDocuments) document.ClearThumbnail();
    }

    private void OnRecentDocumentsChanged(object? writer, EventArgs e) {
        if (!ReferenceEquals(writer, this)) ReloadRecentDocuments();
    }

    [RelayCommand]
    private void PreviousPage() {
        if (!CanGoPrevious || SelectedPage is null) return;
        SelectedPage = Pages[SelectedPage.PageNumber - 2];
    }

    [RelayCommand]
    private void NextPage() {
        if (!CanGoNext || SelectedPage is null) return;
        SelectedPage = Pages[SelectedPage.PageNumber];
    }

    [RelayCommand]
    private void ZoomIn() {
        _zoomMode = ViewerZoomMode.Custom;
        ApplyZoom(Math.Min(3D, Zoom + 0.25D));
    }

    /// <summary>Applies bounded touch zoom through the same page and render-cache policy as toolbar zoom.</summary>
    internal void SetTouchZoom(double zoom) {
        if (!double.IsFinite(zoom)) return;
        _zoomMode = ViewerZoomMode.Custom;
        ApplyZoom(Math.Clamp(zoom, 0.25D, 3D));
    }

    [RelayCommand]
    private void ZoomOut() {
        _zoomMode = ViewerZoomMode.Custom;
        ApplyZoom(Math.Max(0.25D, Zoom - 0.25D));
    }

    [RelayCommand]
    private void ActualSize() {
        _zoomMode = ViewerZoomMode.Custom;
        ApplyZoom(1D);
    }

    [RelayCommand]
    private void FitWidth() {
        _zoomMode = ViewerZoomMode.FitWidth;
        ApplyFitZoom();
    }

    [RelayCommand]
    private void FitPage() {
        _zoomMode = ViewerZoomMode.FitPage;
        ApplyFitZoom();
    }

    internal void SetViewportSize(double width, double height) {
        if (width <= 0 || height <= 0) return;
        int previousGridColumns = GetReaderGridColumnCount();
        _viewportWidth = width;
        _viewportHeight = height;
        if (ReaderLayout == ReaderLayoutMode.Grid && previousGridColumns != GetReaderGridColumnCount()) {
            RefreshReaderPages();
        }
        if (_zoomMode != ViewerZoomMode.Custom) ApplyFitZoom();
    }

    public void Dispose() {
        ClearFormOcrReview();
        _assistant?.Dispose();
        ClearFormPreview();
        _commands?.Dispose();
        if (_disposed) return;
        SaveDocumentViewState();
        _disposed = true;
        _services.Signatures.Changed -= OnSavedSignaturesChanged;
        DisposeSavedSignaturePreviews();
        ClearTextReview();
        ClearOrientationReview();
        _services.Recovery.MaintenanceCompleted -= OnRecoveryMaintenanceCompleted;
        _services.DocumentHistory.Cleared -= OnDocumentHistoryCleared;
        _services.DocumentHistory.RecentDocumentsChanged -= OnRecentDocumentsChanged;
        _services.Preferences.Changed -= OnPreferencesChanged;
        OcrReadiness.PropertyChanged -= OnOcrReadinessChanged;
        if (_ownsWorkbenches) DisposeWorkbenches();

        CancelCurrentOperation();
        if (IsWorkspaceBusy) {
            _disposeWhenIdle = true;
            return;
        }
        _openCancellation?.Cancel();
        _openCancellation?.Dispose();
        _openCancellation = null;
        ReplaceDocument(null, null, null, null, Array.Empty<PdfPageViewModel>(), Array.Empty<PdfOrganizerPageViewModel>());
    }

    private async Task<bool> PrepareDocumentTransitionAsync() {
        _assistant?.Deactivate();
        if (CanCancelOperation) {
            OperationStatus = _localizer.Get("Document.WaitForOperation");
            return false;
        }
        if (!IsDirty) return true;

        UnsavedChangesDecision decision = await _confirmUnsavedChanges().ConfigureAwait(true);
        if (decision == UnsavedChangesDecision.Save) {
            bool saved = await RunSaveAsync(path: null, CancellationToken.None).ConfigureAwait(true);
            return saved && !IsDirty;
        }
        if (decision == UnsavedChangesDecision.Discard) {
            _discardOnNextTransition = true;
            return true;
        }
        return false;
    }

    private void ReplaceDocument(
        PdfWorkspace? workspace,
        PdfDocumentSession? session,
        PageSceneCoordinator? sceneCoordinator,
        PageRenderCoordinator? renderCoordinator,
        IReadOnlyList<PdfPageViewModel> pages,
        IReadOnlyList<PdfOrganizerPageViewModel> organizerPages,
        IReadOnlyCollection<int>? organizerSelection = null) {
        IsReplacingReaderPresentation = true;
        bool isDocumentTransition = !ReferenceEquals(_workspace, workspace);
        ClearOrientationReview();
        ClearFormPreview();
        if (isDocumentTransition) {
            SaveDocumentViewState();
            _dismissedSecurityWarning = null;
        }
        CancelPendingRedaction();
        LastRedactionSummary = null;
        LastRedactionCopyPath = null;
        ClearObjectSelection();
        ResetRenderingNotices(isDocumentTransition, workspace);
        foreach (PdfPageViewModel page in Pages) page.Dispose();
        foreach (PdfOrganizerPageViewModel page in OrganizerPages) page.Dispose();
        Pages.Clear();
        OrganizerPages.Clear();
        _organizerSelection.Clear();
        _sceneCoordinator?.Dispose();
        _renderCoordinator?.Dispose();
        if (!ReferenceEquals(_workspace, workspace)) {
            _workspace?.Dispose();
            _discardOnNextTransition = false;
        }

        _workspace = workspace;
        _assistant?.CheckSource();
        _session = session;
        ClearComparisonDifferences();
        OutputWorkbench.PrintPreview.InvalidateDocument(workspace?.Path);
        ClearSearchResults();
        _sceneCoordinator = sceneCoordinator;
        _renderCoordinator = renderCoordinator;
        ApplyPresentationCachePolicy();

        if (isDocumentTransition) {
            _viewRotationDegrees = 0;
            OnPropertyChanged(nameof(ViewRotationDegrees));
            OrganizerPageRange = string.Empty;
            IsOrganizerRangeExpanded = false;
            OrganizerRangeError = null;
            CloseComparisonSession(restoreLayout: true);
            ResetDocumentSecurityState();
            SearchQuery = string.Empty;
            SelectedBookmark = null;
            OperationStatus = null;
            OperationProgressFraction = 0D;
        }

        foreach (PdfPageViewModel page in pages) {
            page.LinkActivated += OnPageLinkActivated;
            page.CopyDenied += ExplainDeniedCopying;
            page.EditorGestureCompleted += OnPageEditorGestureCompleted;
            page.MarkupRequested += OnPageMarkupRequested;
            page.InlineFormNavigationRequested += OnInlineFormNavigationRequested;
            page.ObjectSelected += OnPageObjectSelected;
            page.AnnotationSelectionRequested += OnPageAnnotationsSelected;
            page.AnnotationKeyRequested += OnAnnotationKeyRequested;
            page.ObjectTransformCompleted += OnPageObjectTransform;
            page.EditorTool = ActiveEditorTool;
            page.SelectionMode = GetEditorSelectionMode();
            page.IsNightMode = IsPageNightMode;
            page.SetViewRotation(_viewRotationDegrees);
            TrackRenderingNotices(page);
            Pages.Add(page);
        }
        if (organizerSelection is not null) {
            foreach (int pageNumber in organizerSelection.Where(pageNumber => pageNumber >= 1 && pageNumber <= organizerPages.Count)) {
                _organizerSelection.Add(pageNumber);
            }
        }
        foreach (PdfOrganizerPageViewModel page in organizerPages) {
            page.IsSelected = _organizerSelection.Contains(page.PageNumber);
            OrganizerPages.Add(page);
        }

        HasDocument = session is not null;
        DocumentName = session?.FileName ?? _localizer.Get("App.Name");
        DocumentDescription = session is null
            ? _localizer.Get("Document.EmptyDescription")
            : _localizer.Format(
                "Document.Summary",
                session.Pages.Count,
                _localizer.Get(session.Pages.Count == 1 ? "Document.Page" : "Document.Pages"),
                FormatByteSize(session.FileSize));
        SelectedPage = Pages.FirstOrDefault();
        RefreshCommentThreads(isDocumentTransition);
        OnPropertyChanged(nameof(SelectedPagePosition));
        OnPropertyChanged(nameof(HasOrganizerSelection));
        OnPropertyChanged(nameof(CanDeleteSelection));
        OnPropertyChanged(nameof(OrganizerSelectionLabel));
        NotifyWorkspaceStateChanged();

        if (session is not null) ApplyFitZoom();
        IsReplacingReaderPresentation = false;
        ReaderPresentationReplaced?.Invoke(this, EventArgs.Empty);
    }

    private void ApplyFitZoom() {
        if (Pages.Count == 0 || _zoomMode == ViewerZoomMode.Custom) return;
        PdfPageViewModel page = SelectedPage ?? Pages[0];
        double unscaledWidth = page.DisplayWidth / Math.Max(Zoom, 0.01D);
        double unscaledHeight = page.DisplayHeight / Math.Max(Zoom, 0.01D);
        double availableWidth = Math.Max(200D, _viewportWidth - 72D);
        double availableHeight = Math.Max(200D, _viewportHeight - 72D);
        double target = _zoomMode switch {
            ViewerZoomMode.FitPage when ReaderLayout == ReaderLayoutMode.TwoPage =>
                GetTwoPageFitZoom(availableWidth, availableHeight),
            ViewerZoomMode.FitPage => Math.Min(availableWidth / unscaledWidth, availableHeight / unscaledHeight),
            ViewerZoomMode.Grid => GetGridFitZoom(availableWidth, unscaledWidth),
            // On wide screens fit-width stops at a comfortable reading size instead of filling the window.
            _ => Math.Min(Math.Min(availableWidth, MaximumReadableWidth) / unscaledWidth, MaximumFitWidthZoom)
        };
        ApplyZoom(Math.Clamp(target, 0.25D, 3D));
    }

    private const double MaximumReadableWidth = 880D;
    private const double MaximumFitWidthZoom = 2D;

    private double GetTwoPageFitZoom(double availableWidth, double availableHeight) {
        IReadOnlyList<PdfPageViewModel> spread = ReaderPages.Count > 0 ? ReaderPages : [SelectedPage ?? Pages[0]];
        double totalWidth = spread.Sum(current => current.DisplayWidth / Math.Max(Zoom, 0.01D));
        double maximumHeight = spread.Max(current => current.DisplayHeight / Math.Max(Zoom, 0.01D));
        const double spreadSpacing = 96D;
        return Math.Min(availableWidth / (totalWidth + spreadSpacing), availableHeight / maximumHeight);
    }

    private double GetGridFitZoom(double availableWidth, double unscaledWidth) {
        int columns = GetGridColumnCount(availableWidth);
        double itemWidth = Math.Max(120D, (availableWidth - ((columns + 1) * 24D)) / columns);
        return itemWidth / unscaledWidth;
    }

    private static int GetGridColumnCount(double availableWidth) =>
        PdfReaderViewportLayout.GridColumnCount(availableWidth);

    private void ApplyZoom(double zoom) {
        zoom = Math.Round(zoom, 2);
        if (Math.Abs(Zoom - zoom) < 0.001D) return;
        Zoom = zoom;
        foreach (PdfPageViewModel page in Pages) page.SetZoom(zoom);
        foreach (PdfPageViewModel page in ComparisonPages) page.SetZoom(zoom);
    }

    private static string FormatByteSize(long bytes) {
        string[] units = ["B", "KB", "MB", "GB"];
        double value = bytes;
        int unit = 0;
        while (value >= 1024D && unit < units.Length - 1) {
            value /= 1024D;
            unit++;
        }

        return $"{value:0.#} {units[unit]}";
    }

    private void RecordRecentDocument(string path) {
        if (!_services.DocumentHistory.RememberHistory) return;
        string fullPath = OfficeIMO.Internal.OfficeStorageIdentity.Normalize(path);
        UpdateRecentDocuments(() => {
            RecentDocumentViewModel? existing = RecentDocuments.FirstOrDefault(document =>
                OfficeIMO.Internal.OfficeStorageIdentity.GetPersistenceKey(document.Path) == OfficeIMO.Internal.OfficeStorageIdentity.GetPersistenceKey(fullPath));
            if (existing is not null) RecentDocuments.Remove(existing);
            RecentDocuments.Insert(0, new RecentDocumentViewModel(fullPath, DateTimeOffset.UtcNow) {
                StorageReference = _services.Storage.Describe(fullPath), LocalDocuments = _services.LocalDocuments
            });
            while (RecentDocuments.Count > 12) RecentDocuments.RemoveAt(RecentDocuments.Count - 1);
        });
    }

    internal static StringComparison RecentDocumentPathComparison =>
        OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

    private void ThrowIfDisposed() {
        ObjectDisposedException.ThrowIf(_disposed, this);
    }

}
