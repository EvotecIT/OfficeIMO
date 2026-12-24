using System.Collections.ObjectModel;
using System.ComponentModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Editor;
using OfficeIMO.Studio.Features.Workspace;

namespace OfficeIMO.Studio.Features.Shell;

public sealed partial class MainWindowViewModel {
    public ObservableCollection<PdfRedactionMarkViewModel> RedactionMarks { get; } = new();

    [ObservableProperty] private string _redactionSearchText = string.Empty;
    [ObservableProperty] private bool _redactionSearchExpanded = true;
    [ObservableProperty] private bool _redactionSearchRegex;
    [ObservableProperty] private bool _redactionSearchMatchCase;
    [ObservableProperty] private bool _redactionSearchSelectedPagesOnly;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(RedactionSearchScopeDescription))]
    private bool _redactionSearchMatchedTextOnly;
    [ObservableProperty] private bool _redactionSearchPreserveUnderlay;
    [ObservableProperty] private PdfRedactionMarkViewModel? _selectedRedactionMark;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasRedactionEvidence))]
    private PdfRedactionShareableSummary? _lastRedactionSummary;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanExportRedactionEvidence))]
    private string? _lastRedactionCopyPath;
    [ObservableProperty] private bool _sanitizeAfterRedaction;

    partial void OnSanitizeAfterRedactionChanged(bool value) => InvalidateReviewedRedactions();

    public bool CanReviewRedactions => RedactionMarks.Any(mark => mark.IsIncluded);
    public bool CanApplyReviewedRedactions => _pendingRedactionPlan is { IsReviewable: true } && CanReviewRedactions;
    public bool HasRedactionEvidence => LastRedactionSummary is not null;
    public bool CanExportRedactionEvidence => LastRedactionCopyPath is not null && HasRedactionEvidence;
    public string RedactionSearchScopeDescription => RedactionSearchMatchedTextOnly
        ? _localizer.GetOrDefault("Redaction.PreciseSearchScope", "Search marks only the matched text. Unsupported glyph mappings are refused. Options apply to new search marks.")
        : _localizer.GetOrDefault("Redaction.SearchScope", "Search marks each matching line, including surrounding text on that line. Inspect the highlighted areas before applying.");

    [RelayCommand]
    private async Task SaveVerifiedRedactionCopyAsync(CancellationToken cancellationToken) {
        using var notifications = BeginNotificationScope();
        if (_workspace is not { } workspace || LastRedactionSummary is not { } summary) return;
        string? destination = null;
        bool succeeded = await RunStandaloneAsync(async token => {
            destination = await _pickSavePdf(token).ConfigureAwait(true);
            if (destination is null) return;
            if (!ReferenceEquals(_workspace, workspace) || !ReferenceEquals(LastRedactionSummary, summary)) return;
            await workspace.SaveVerifiedRedactionCopyAsync(destination, summary, token).ConfigureAwait(true);
        }, cancellationToken).ConfigureAwait(true);
        if (succeeded && destination is not null && ReferenceEquals(_workspace, workspace) && ReferenceEquals(LastRedactionSummary, summary)) {
            LastRedactionCopyPath = destination;
            OperationStatus = _localizer.GetOrDefault("Redaction.CopySaved", "Saved the verified PDF copy. Its evidence report is ready to export.");
        }
    }

    [RelayCommand]
    private async Task ExportRedactionEvidenceAsync(CancellationToken cancellationToken) {
        using var notifications = BeginNotificationScope();
        if (_workspace is not { } workspace || LastRedactionSummary is not { } summary || LastRedactionCopyPath is not { } copy) return;
        await RunStandaloneAsync(async token => {
            string? destination = await _pickSaveRedactionReport(token).ConfigureAwait(true);
            if (destination is null || !ReferenceEquals(_workspace, workspace) || !ReferenceEquals(LastRedactionSummary, summary)) return;
            await workspace.ExportRedactionEvidenceAsync(destination, copy, summary, token).ConfigureAwait(true);
        }, cancellationToken).ConfigureAwait(true);
    }

    partial void OnSelectedRedactionMarkChanged(PdfRedactionMarkViewModel? value) {
        if (value is not null) SelectedPage = Pages.FirstOrDefault(page => page.PageNumber == value.PageNumber);
    }

    [RelayCommand]
    private async Task SearchRedactionsAsync(CancellationToken cancellationToken) {
        using var notifications = BeginNotificationScope();
        if (_workspace is null || !CanRedact || string.IsNullOrWhiteSpace(RedactionSearchText)) return;
        PdfWorkspace workspace = _workspace;
        long revision = workspace.Revision;
        long generation = _redactionPlanGeneration;
        string text = RedactionSearchText;
        bool regex = RedactionSearchRegex;
        bool matchCase = RedactionSearchMatchCase;
        PdfRedactionTextSelection textSelection = RedactionSearchMatchedTextOnly
            ? PdfRedactionTextSelection.MatchedGlyphs : PdfRedactionTextSelection.LogicalBlocks;
        PdfRedactionContentScope contentScope = RedactionSearchPreserveUnderlay
            ? PdfRedactionContentScope.TextOnly : PdfRedactionContentScope.TextAndUnderlay;
        int[]? pages = RedactionSearchSelectedPagesOnly
            ? OrganizerPages.Where(page => page.IsSelected).Select(page => page.PageNumber).ToArray() : null;
        if (pages is { Length: 0 }) {
            ErrorMessage = _localizer.GetOrDefault("Redaction.SelectPages", "Select at least one page in the page organizer.");
            return;
        }
        IReadOnlyList<PdfRedactionCandidate>? marks = null;
        bool succeeded = await RunStandaloneAsync(async token => {
            marks = await workspace.SearchRedactionMarksAsync(text, regex, matchCase, pages, token, textSelection, contentScope).ConfigureAwait(true);
        }, cancellationToken).ConfigureAwait(true);
        if (!succeeded || marks is null || generation != _redactionPlanGeneration ||
            !ReferenceEquals(_workspace, workspace) || revision != workspace.Revision) return;
        PdfRedactionMarkViewModel[] candidates = marks.Select((mark, index) => new PdfRedactionMarkViewModel(mark.Area,
            new Avalonia.Rect(mark.Bounds.X, mark.Bounds.Y, mark.Bounds.Width, mark.Bounds.Height),
            mark.Description + " · " + _localizer.FormatOrDefault("Search.Position", "Match {0} of {1}", index + 1, marks.Count),
            textSelection, _localizer)).ToArray();
        PdfRedactionMarkViewModel? conflict = candidates.Select(FindRedactionPolicyConflict).FirstOrDefault(existing => existing is not null);
        if (conflict is not null) {
            ReportRedactionPolicyConflict(conflict);
            return;
        }
        HashSet<(int PageNumber, Avalonia.Rect Bounds)> existingBounds = RedactionMarks.Select(mark => (mark.PageNumber, mark.Bounds)).ToHashSet();
        PdfRedactionMarkViewModel[] additions = candidates.DistinctBy(mark => (mark.PageNumber, mark.Bounds))
            .Where(mark => !existingBounds.Contains((mark.PageNumber, mark.Bounds))).ToArray();
        if (RedactionMarks.Count + additions.Length > 2000) {
            ErrorMessage = _localizer.GetOrDefault("Redaction.TooManyMarks", "A review can contain at most 2,000 marks. Narrow the search or remove some marks.");
            return;
        }
        _pendingRedactionWorkspace = workspace;
        _pendingRedactionRevision = revision;
        foreach (PdfRedactionMarkViewModel mark in additions) AddRedactionMark(mark, update: false);
        InvalidateReviewedRedactions();
        if (marks.Count > 0) RedactionSearchExpanded = false;
        OperationStatus = _localizer.FormatOrDefault("Redaction.SearchResult", "Found {0:N0} matching area(s). Review the marked areas before applying.", marks.Count);
    }

    private void AddRedactionMark(PdfRedactionMarkViewModel mark, bool update = true) {
        if (FindRedactionPolicyConflict(mark) is { } conflict) {
            ReportRedactionPolicyConflict(conflict);
            return;
        }
        if (RedactionMarks.Any(existing => existing.PageNumber == mark.PageNumber && existing.Bounds == mark.Bounds)) return;
        if (RedactionMarks.Count >= 2000) {
            ErrorMessage = _localizer.GetOrDefault("Redaction.TooManyMarks", "A review can contain at most 2,000 marks. Narrow the search or remove some marks.");
            return;
        }
        mark.PropertyChanged += OnRedactionMarkChanged;
        RedactionMarks.Add(mark);
        SelectedRedactionMark ??= mark;
        if (update) InvalidateReviewedRedactions();
    }

    private PdfRedactionMarkViewModel? FindRedactionPolicyConflict(PdfRedactionMarkViewModel mark) {
        // Ignore numerical noise at shared edges; touching areas do not overlap.
        const double tolerance = 1e-7;
        return RedactionMarks.FirstOrDefault(existing => existing.PageNumber == mark.PageNumber &&
            existing.Bounds.Left < mark.Bounds.Right - tolerance && existing.Bounds.Right > mark.Bounds.Left + tolerance &&
            existing.Bounds.Top < mark.Bounds.Bottom - tolerance && existing.Bounds.Bottom > mark.Bounds.Top + tolerance &&
            (existing.Area.ContentScope != mark.Area.ContentScope || existing.Area.AppearanceMode != mark.Area.AppearanceMode ||
             existing.TextSelection != mark.TextSelection));
    }

    private void ReportRedactionPolicyConflict(PdfRedactionMarkViewModel conflict) {
        InvalidateReviewedRedactions();
        SelectedRedactionMark = conflict;
        RedactionSearchExpanded = true;
        ErrorMessage = _localizer.GetOrDefault("Redaction.SearchPolicyConflict",
            "This area overlaps a mark with different redaction options. Remove the selected mark and add the area again to use the new options, then review.");
    }

    private void OnRedactionMarkChanged(object? sender, PropertyChangedEventArgs args) {
        if (args.PropertyName is nameof(PdfRedactionMarkViewModel.IsIncluded) or nameof(PdfRedactionMarkViewModel.Reason)) InvalidateReviewedRedactions();
    }

    private void InvalidateReviewedRedactions() {
        _redactionPlanGeneration++;
        _pendingRedactionPlan = null;
        UpdateRedactionOverlays();
        PendingRedactionSummary = RedactionMarks.Count == 0 ? null : _localizer.FormatOrDefault(
            "Redaction.PendingSummary", "{0:N0} of {1:N0} marks selected. Review their impact before applying.",
            RedactionMarks.Count(mark => mark.IsIncluded), RedactionMarks.Count);
        OnPropertyChanged(nameof(CanReviewRedactions));
        OnPropertyChanged(nameof(CanApplyReviewedRedactions));
    }

    [RelayCommand]
    private void RemoveRedactionMark() {
        if (SelectedRedactionMark is not { } mark) return;
        mark.PropertyChanged -= OnRedactionMarkChanged;
        RedactionMarks.Remove(mark);
        SelectedRedactionMark = RedactionMarks.FirstOrDefault();
        InvalidateReviewedRedactions();
    }

    [RelayCommand]
    private async Task ReviewRedactionsAsync(CancellationToken cancellationToken) {
        using var notifications = BeginNotificationScope();
        if (_workspace is not { } workspace || !CanReviewRedactions) return;
        long generation = _redactionPlanGeneration;
        long revision = workspace.Revision;
        if (!ReferenceEquals(workspace, _pendingRedactionWorkspace) || revision != _pendingRedactionRevision) {
            CancelPendingRedaction();
            ErrorMessage = UiText("Editor.RedactionReviewStale");
            return;
        }
        PdfRedactionArea[] areas = RedactionMarks.Where(mark => mark.IsIncluded)
            .Select(mark => mark.Area.WithLabel(mark.Reason.Trim())).ToArray();
        PdfRedactionPlan? plan = null;
        bool succeeded = await RunStandaloneAsync(async token => {
            plan = await workspace.PlanRedactionsAsync(areas, token).ConfigureAwait(true);
        }, cancellationToken).ConfigureAwait(true);
        if (!succeeded || plan is null || generation != _redactionPlanGeneration ||
            !ReferenceEquals(workspace, _workspace) || workspace.Revision != revision) return;
        _pendingRedactionPlan = plan;
        PendingRedactionSummary = _localizer.FormatOrDefault("Redaction.ReviewedSummary",
            "Reviewed {0:N0} areas across {1:N0} pages: {2:N0} text, {3:N0} image, {4:N0} annotation, {5:N0} vector and {6:N0} form field matches.",
            plan.Areas.Count, plan.Areas.Select(area => area.PageNumber).Distinct().Count(),
            plan.Matches.Count(match => match.Kind == PdfRedactionMatchKind.TextBlock),
            plan.Matches.Count(match => match.Kind == PdfRedactionMatchKind.ImagePlacement),
            plan.Matches.Count(match => match.Kind == PdfRedactionMatchKind.Annotation),
            plan.Matches.Count(match => match.Kind == PdfRedactionMatchKind.VectorPath),
            plan.Matches.Count(match => match.Kind == PdfRedactionMatchKind.FormField));
        if (plan.Findings.Count > 0) PendingRedactionSummary += " " + string.Join(" ", plan.Findings.Select(
            finding => finding.Code == PdfWorkspace.RedactedTextCopiesCode ? UiText("Redaction.TextCopies") : finding.Message));
        OnPropertyChanged(nameof(CanApplyReviewedRedactions));
    }
}
