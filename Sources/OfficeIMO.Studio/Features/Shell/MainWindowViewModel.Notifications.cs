namespace OfficeIMO.Studio.Features.Shell;

public sealed partial class MainWindowViewModel {
    private string? _errorMessage;
    private StudioWorkspaceMode _errorWorkspace;
    private StudioDocumentMode _errorDocumentMode;
    private StudioWorkspaceMode _statusWorkspace;
    private StudioDocumentMode _statusDocumentMode;
    private (StudioWorkspaceMode Workspace, StudioDocumentMode Document)? _activeNotificationScope;
    private readonly AsyncLocal<(StudioWorkspaceMode Workspace, StudioDocumentMode Document)?> _notificationContext = new();

    // Async command continuations retain their origin without giving unrelated
    // UI actions ownership of the completed command's notifications.
    private IDisposable BeginNotificationScope() {
        var previous = _notificationContext.Value;
        _notificationContext.Value = previous ?? (WorkspaceMode, DocumentMode);
        return new NotificationScope(() => _notificationContext.Value = previous);
    }

    private sealed class NotificationScope(Action restore) : IDisposable {
        public void Dispose() => restore();
    }

    public bool HasVisibleError => HasError && IsNotificationScope(_errorWorkspace, _errorDocumentMode);

    public bool HasVisibleOperationStatus => HasOperationStatus && !HasVisibleError &&
        IsNotificationScope(_statusWorkspace, _statusDocumentMode);

    private bool IsNotificationScope(StudioWorkspaceMode workspace, StudioDocumentMode documentMode) =>
        WorkspaceMode == workspace && (workspace != StudioWorkspaceMode.PdfWorkspace || DocumentMode == documentMode);

    /// <summary>The last error. Reporting the same text again shows it in the task that reports it now.</summary>
    public string? ErrorMessage {
        get => _errorMessage;
        set {
            bool changed = _errorMessage != value;
            if (!changed && value is null) return;
            _errorMessage = value;
            if (value is null) CanRecoverWithSaveAs = false;
            (_errorWorkspace, _errorDocumentMode) = _notificationContext.Value ?? _activeNotificationScope ?? (WorkspaceMode, DocumentMode);
            NotifyVisibleNotifications();
            if (!changed) return;
            OnPropertyChanged();
            OnPropertyChanged(nameof(HasError));
        }
    }

    partial void OnOperationStatusChanged(string? value) {
        _undoOperationForStatus = null;
        OnPropertyChanged(nameof(CanUndoOperationStatus));
        (_statusWorkspace, _statusDocumentMode) = _notificationContext.Value ?? _activeNotificationScope ?? (WorkspaceMode, DocumentMode);
        NotifyVisibleNotifications();
    }

    partial void OnIsWorkspaceBusyChanged(bool value) {
        OnPropertyChanged(nameof(CanExportComparisonReport));
        OnPropertyChanged(nameof(CanEditSelectedAnnotations));
        OnPropertyChanged(nameof(CanGroupAnnotations));
        OnPropertyChanged(nameof(CanUngroupAnnotations));
        NotifyFormNavigation();
        NotifyDocumentStructureActions();
        ExportCommentSummaryCommand.NotifyCanExecuteChanged();
        if (value) {
            _activeNotificationScope = (WorkspaceMode, DocumentMode);
            OperationStatus = null;
        } else {
            _activeNotificationScope = null;
        }
    }

    private void ResetNotificationScopeForNavigation() {
        if (!IsWorkspaceBusy) _activeNotificationScope = null;
    }

    private string? _dismissedSecurityWarning;

    /// <summary>A restriction notice offers a way back to reading when the current task cannot run.</summary>
    public bool CanReturnToReading => HasDocument && DocumentMode != StudioDocumentMode.View;

    // Dismissing hides this restriction for the document until a different one applies.
    [CommunityToolkit.Mvvm.Input.RelayCommand]
    private void DismissSecurityWarning() {
        _dismissedSecurityWarning = SecurityWarning;
        OnPropertyChanged(nameof(HasSecurityWarning));
    }

    private void NotifyVisibleNotifications() {
        OnPropertyChanged(nameof(CanReturnToReading));
        OnPropertyChanged(nameof(HasVisibleError));
        OnPropertyChanged(nameof(HasVisibleOperationStatus));
        OnPropertyChanged(nameof(IsQuietOperationStatus));
        OnPropertyChanged(nameof(HasRenderingNotice));
    }
}
