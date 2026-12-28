using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Studio.Features.Editor;
using OfficeIMO.Studio.Features.Reader;
using OfficeIMO.Studio.Features.Settings;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Workflows;
using System.ComponentModel;

namespace OfficeIMO.Studio.Features.Shell;

public enum StudioWorkspaceMode {
    Home,
    PdfWorkspace,
    Tools,
    Ocr,
    Convert,
    Output,
    DocumentHealth,
    Provenance,
    Settings,
    Jobs,
    Invoices,
    Publishing,
    Project,
    CleanForSharing
}

public sealed partial class MainWindowViewModel {
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsHomeMode))]
    [NotifyPropertyChangedFor(nameof(IsPdfWorkspaceMode))]
    [NotifyPropertyChangedFor(nameof(IsToolsMode))]
    [NotifyPropertyChangedFor(nameof(IsOcrMode))]
    [NotifyPropertyChangedFor(nameof(IsConversionMode))]
    [NotifyPropertyChangedFor(nameof(IsOutputMode))]
    [NotifyPropertyChangedFor(nameof(IsDocumentHealthMode))]
    [NotifyPropertyChangedFor(nameof(IsProvenanceMode))]
    [NotifyPropertyChangedFor(nameof(IsSettingsMode))]
    [NotifyPropertyChangedFor(nameof(IsJobsMode))]
    [NotifyPropertyChangedFor(nameof(IsProjectMode))]
    [NotifyPropertyChangedFor(nameof(IsShareCleanerMode))]
    [NotifyPropertyChangedFor(nameof(IsInvoiceMode))]
    [NotifyPropertyChangedFor(nameof(IsPublishingMode))]
    [NotifyPropertyChangedFor(nameof(ShowPdfDocumentControls))]
    private StudioWorkspaceMode _workspaceMode;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsViewDocumentMode))]
    [NotifyPropertyChangedFor(nameof(IsAnnotateDocumentMode))]
    [NotifyPropertyChangedFor(nameof(IsEditDocumentMode))]
    [NotifyPropertyChangedFor(nameof(IsPagesDocumentMode))]
    [NotifyPropertyChangedFor(nameof(IsFormsDocumentMode))]
    [NotifyPropertyChangedFor(nameof(IsProtectDocumentMode))]
    private StudioDocumentMode _documentMode = StudioDocumentMode.View;

    public ConversionWorkbenchViewModel ConversionWorkbench { get; private set; } = null!;

    public ProjectWorkbenchViewModel ProjectWorkbench { get; private set; } = null!;
    public bool IsProjectMode => WorkspaceMode == StudioWorkspaceMode.Project;
    public ShareCleanerViewModel ShareCleaner { get; private set; } = null!;
    public bool IsShareCleanerMode => WorkspaceMode == StudioWorkspaceMode.CleanForSharing;
    public InvoiceWorkbenchViewModel InvoiceWorkbench { get; private set; } = null!;
    public BookWorkbenchViewModel BookWorkbench { get; private set; } = null!;
    public bool IsPublishingMode => WorkspaceMode == StudioWorkspaceMode.Publishing;

    [RelayCommand] private void ShowBookWorkbench() => WorkspaceMode = StudioWorkspaceMode.Publishing;

    public OutputIntakeWorkbenchViewModel OutputWorkbench { get; private set; } = null!;

    public ProvenanceWorkbenchViewModel ProvenanceWorkbench { get; private set; } = null!;
    public bool IsProvenanceMode => WorkspaceMode == StudioWorkspaceMode.Provenance;

    public DocumentHealthViewModel DocumentHealth { get; private set; } = null!;

    public SearchablePdfOcrViewModel OcrWorkbench { get; private set; } = null!;
    public OcrSessionViewModel OcrSession { get; private set; } = null!;
    public OcrReadinessViewModel OcrReadiness { get; private set; } = null!;

    public StudioJobsViewModel Jobs { get; private set; } = null!;

    public bool IsHomeMode => WorkspaceMode == StudioWorkspaceMode.Home;
    public bool IsPdfWorkspaceMode => WorkspaceMode == StudioWorkspaceMode.PdfWorkspace;
    public bool IsToolsMode => WorkspaceMode == StudioWorkspaceMode.Tools;
    public bool IsOcrMode => WorkspaceMode == StudioWorkspaceMode.Ocr;
    public bool ShowPdfDocumentControls => IsPdfWorkspaceMode && HasDocument;
    public bool IsConversionMode => WorkspaceMode == StudioWorkspaceMode.Convert;
    public bool IsInvoiceMode => WorkspaceMode == StudioWorkspaceMode.Invoices;
    public bool IsOutputMode => WorkspaceMode == StudioWorkspaceMode.Output;
    public bool IsDocumentHealthMode => WorkspaceMode == StudioWorkspaceMode.DocumentHealth;
    public bool IsSettingsMode => WorkspaceMode == StudioWorkspaceMode.Settings;
    public bool IsJobsMode => WorkspaceMode == StudioWorkspaceMode.Jobs;
    public bool IsViewDocumentMode => DocumentMode == StudioDocumentMode.View;
    public bool IsAnnotateDocumentMode => DocumentMode == StudioDocumentMode.Annotate;
    public bool IsEditDocumentMode => DocumentMode == StudioDocumentMode.Edit;
    public bool IsPagesDocumentMode => DocumentMode == StudioDocumentMode.Pages;
    public bool IsFormsDocumentMode => DocumentMode == StudioDocumentMode.Forms;
    public bool IsProtectDocumentMode => DocumentMode == StudioDocumentMode.Protect;

    partial void OnDocumentModeChanged(StudioDocumentMode value) {
        ResetNotificationScopeForNavigation();
        NotifyVisibleNotifications();
        OnPropertyChanged(nameof(SelectedDocumentModeCommand));
        if (value is not StudioDocumentMode.Annotate and not StudioDocumentMode.Edit and not StudioDocumentMode.Forms) CancelFillSignPlacement();
        if (value is not StudioDocumentMode.Annotate and not StudioDocumentMode.Edit &&
            !IsFillSignPlacement(SelectedEditorToolChoice.Tool) &&
            SelectedEditorToolChoice.Tool != PdfEditorTool.Select) {
            SelectedEditorToolChoice = EditorTools[0];
        }
        foreach (PdfPageViewModel page in Pages) page.SelectionMode = GetEditorSelectionMode();
        // The outline shows only in Pages; a pending crop survives a visit to another task until it is applied or cancelled.
        UpdateCropPreview();
        OnPropertyChanged(nameof(EditorInstruction));
        UpdateFormAnchor();
        if ((value == StudioDocumentMode.Annotate && SelectedObject?.Kind != PdfEditorSelectionKind.Annotation) ||
            value is not StudioDocumentMode.Annotate and not StudioDocumentMode.Edit) {
            ClearObjectSelection();
        }
        OnPropertyChanged(nameof(SecurityWarning));
        OnPropertyChanged(nameof(HasSecurityWarning));
    }

    partial void OnWorkspaceModeChanged(StudioWorkspaceMode value) {
        if (value == StudioWorkspaceMode.Jobs) Jobs.RefreshHistoryCommand.Execute(null);
        // Opening an OCR screen checks for the engine, so a missing prerequisite is explained before recognition starts.
        if (value == StudioWorkspaceMode.Ocr) OcrReadiness?.Refresh();
        OnPropertyChanged(nameof(ShowOcrPrompt));
        ResetNotificationScopeForNavigation();
        NotifyVisibleNotifications();
        OnPropertyChanged(nameof(SecurityWarning));
        OnPropertyChanged(nameof(HasSecurityWarning));
    }

    private PdfEditorSelectionMode GetEditorSelectionMode() => DocumentMode switch {
        StudioDocumentMode.Annotate => PdfEditorSelectionMode.Annotations,
        StudioDocumentMode.Edit => PdfEditorSelectionMode.PageContent,
        StudioDocumentMode.Forms => PdfEditorSelectionMode.Forms,
        _ => PdfEditorSelectionMode.None
    };

    [RelayCommand]
    private void ShowHome() => WorkspaceMode = StudioWorkspaceMode.Home;

    [RelayCommand]
    private void ShowPdfWorkspace() => WorkspaceMode = StudioWorkspaceMode.PdfWorkspace;

    [RelayCommand]
    private void ShowTools() => WorkspaceMode = StudioWorkspaceMode.Tools;

    [RelayCommand]
    private void ShowOcr() {
        OcrWorkbench.UseDocument(DocumentPath);
        WorkspaceMode = StudioWorkspaceMode.Ocr;
    }

    [RelayCommand]
    private void ShowJobs() => WorkspaceMode = StudioWorkspaceMode.Jobs;

    [RelayCommand]
    private void ShowSettings() => WorkspaceMode = StudioWorkspaceMode.Settings;

    /// <summary>Shows Settings scrolled to text recognition setup.</summary>
    [RelayCommand]
    internal void ShowTextRecognitionSetup() => ShowSettingsSection(StudioSettingsViewModel.TextRecognitionSection);

    /// <summary>Shows Settings scrolled to one of its sections.</summary>
    internal void ShowSettingsSection(string section) {
        Settings.RequestedSection = section;
        WorkspaceMode = StudioWorkspaceMode.Settings;
    }

    [RelayCommand]
    private void ShowProvenance() => WorkspaceMode = StudioWorkspaceMode.Provenance;

    [RelayCommand]
    private void ShowConversionWorkbench() => WorkspaceMode = StudioWorkspaceMode.Convert;

    [RelayCommand]
    private void ShowProjectWorkbench() => WorkspaceMode = StudioWorkspaceMode.Project;

    [RelayCommand]
    private void ShowShareCleaner() => WorkspaceMode = StudioWorkspaceMode.CleanForSharing;

    [RelayCommand]
    private void ShowInvoiceWorkbench() => WorkspaceMode = StudioWorkspaceMode.Invoices;

    [RelayCommand]
    private void ShowPrintPreview() {
        OutputWorkbench.Prepare(OutputWorkbenchSection.PrintPreview, DocumentPath);
        WorkspaceMode = StudioWorkspaceMode.Output;
    }

    [RelayCommand]
    private void ShowPageExport() {
        OutputWorkbench.Prepare(OutputWorkbenchSection.ExportPages, DocumentPath);
        WorkspaceMode = StudioWorkspaceMode.Output;
    }

    [RelayCommand]
    private void ShowAssembly() {
        OutputWorkbench.Prepare(OutputWorkbenchSection.AssemblePdf, DocumentPath);
        WorkspaceMode = StudioWorkspaceMode.Output;
    }

    [RelayCommand]
    private void ShowDocumentHealth() {
        DocumentHealth.PrepareRepairWorkflow();
        WorkspaceMode = StudioWorkspaceMode.DocumentHealth;
    }

    [RelayCommand]
    private void ShowInspect() {
        DocumentHealth.PrepareWorkflow(OfficeWorkflowOperation.Inspect);
        WorkspaceMode = StudioWorkspaceMode.DocumentHealth;
    }

    [RelayCommand]
    private void ShowOptimize() {
        DocumentHealth.PrepareWorkflow(OfficeWorkflowOperation.Optimize);
        WorkspaceMode = StudioWorkspaceMode.DocumentHealth;
    }

    [RelayCommand]
    private void ShowCompare() {
        DocumentHealth.PrepareWorkflow(OfficeWorkflowOperation.Compare);
        WorkspaceMode = StudioWorkspaceMode.DocumentHealth;
    }

    [RelayCommand]
    private void ShowRepairPlan() {
        DocumentHealth.PrepareWorkflow(OfficeWorkflowOperation.RepairPlan);
        WorkspaceMode = StudioWorkspaceMode.DocumentHealth;
    }

    [RelayCommand]
    private void ShowSanitize() {
        DocumentHealth.PrepareWorkflow(OfficeWorkflowOperation.Sanitize);
        WorkspaceMode = StudioWorkspaceMode.DocumentHealth;
    }

    [RelayCommand]
    private void ShowProtect() {
        DocumentMode = StudioDocumentMode.Protect;
        WorkspaceMode = StudioWorkspaceMode.PdfWorkspace;
    }

    [RelayCommand]
    private void ShowPageTools() {
        DocumentMode = StudioDocumentMode.Pages;
        WorkspaceMode = StudioWorkspaceMode.PdfWorkspace;
    }

    [RelayCommand]
    private void ShowViewMode() => DocumentMode = StudioDocumentMode.View;

    [RelayCommand]
    private void ShowAnnotateMode() => DocumentMode = StudioDocumentMode.Annotate;

    [RelayCommand]
    private void ShowEditMode() => DocumentMode = StudioDocumentMode.Edit;

    [RelayCommand]
    private void ShowPagesMode() => DocumentMode = StudioDocumentMode.Pages;

    [RelayCommand]
    private void ShowFormsMode() {
        if (SelectedPage is not null) NewFormFieldPageNumber = SelectedPage.PageNumber;
        DocumentMode = StudioDocumentMode.Forms;
        ShowDocumentProperties();
    }

    [RelayCommand]
    private void ShowProtectMode() {
        if (SelectedPage is not null) SignaturePageNumber = SelectedPage.PageNumber;
        DocumentMode = StudioDocumentMode.Protect;
        if (SigningCertificates.Count == 0) RefreshSigningCertificatesCommand.Execute(null);
    }

    [RelayCommand]
    private void BeginRedaction() {
        DocumentMode = StudioDocumentMode.Protect;
        SelectedEditorToolChoice = EditorTools.Single(choice => choice.Tool == PdfEditorTool.Redact);
    }

    [RelayCommand]
    private void BeginSignatureAppearance() {
        DocumentMode = StudioDocumentMode.Edit;
        SelectedEditorToolChoice = EditorTools.Single(choice => choice.Tool == PdfEditorTool.SignatureAppearance);
    }

    private void OnWorkflowPropertyChanged(object? sender, PropertyChangedEventArgs e) {
        if (e.PropertyName == nameof(ConversionWorkbenchViewModel.IsBusy) ||
            e.PropertyName == nameof(OutputIntakeWorkbenchViewModel.IsBusy) ||
            e.PropertyName == nameof(InvoiceWorkbenchViewModel.IsBusy) ||
            e.PropertyName == nameof(BookWorkbenchViewModel.IsBusy) ||
            e.PropertyName == nameof(DocumentHealthViewModel.IsBusy) ||
            e.PropertyName == nameof(ProvenanceWorkbenchViewModel.IsBusy) ||
            e.PropertyName == nameof(SearchablePdfOcrViewModel.IsBusy)) {
            OnPropertyChanged(nameof(CanCancelOperation));
        }
    }
}
