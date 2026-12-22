using CommunityToolkit.Mvvm.ComponentModel;
using OfficeIMO.Workflows;
using OfficeIMO.Studio.Features.Conversion;
using OfficeIMO.Studio.Infrastructure.Localization;

namespace OfficeIMO.Studio.Features.Workflows;

/// <summary>Presentation state of an in-memory conversion attempt.</summary>
public enum ConversionJobState {
    /// <summary>Waiting for its first execution or an explicitly requested retry.</summary>
    Queued,
    /// <summary>The owner has reported execution progress without a terminal result.</summary>
    Running,
    /// <summary>The owner confirmed completion and any output publication.</summary>
    Completed,
    /// <summary>The owner confirmed failure without a committed output.</summary>
    Failed,
    /// <summary>The owner confirmed cancellation or left this request unstarted.</summary>
    Cancelled,
    /// <summary>No trustworthy terminal result was received; publication must be checked before repeating.</summary>
    Unconfirmed
}

public sealed partial class ConversionJobViewModel : ObservableObject {
    private readonly IStudioLocalizer _localizer;

    public ConversionJobViewModel(string inputPath, ConversionRouteChoice route) : this(inputPath, route, null) { }

    internal ConversionJobViewModel(string inputPath, ConversionRouteChoice route, IStudioLocalizer? localizer, string? fileName = null,
        IReadOnlyList<ConversionRouteChoice>? targets = null) {
        Id = Guid.NewGuid().ToString("N");
        InputPath = inputPath;
        FileName = fileName ?? Path.GetFileName(inputPath);
        _route = route;
        Targets = targets ?? [route];
        _localizer = localizer ?? StudioLocalization.Current;
        Status = _localizer.GetOrDefault("Conversion.Job.Queued", "Ready");
    }

    public string Id { get; }
    public string InputPath { get; }
    public string FileName { get; }

    /// <summary>What this file can become, one conversion per format.</summary>
    public IReadOnlyList<ConversionRouteChoice> Targets { get; }

    private ConversionRouteChoice _route;

    /// <summary>What this file becomes. It can change until the file is converted; a failed file then waits to be converted again.</summary>
    public ConversionRouteChoice Route {
        get => _route;
        set {
            // A combo box clears its selection while its list is replaced.
            if (value is null || ReferenceEquals(value, _route) || !Targets.Contains(value) || !CanEditOptions) return;
            _route = value;
            if (!value.Route.SupportedOutputProfiles.Contains(OutputProfile)) OutputProfile = value.Route.SupportedOutputProfiles.First();
            if (State != ConversionJobState.Queued) PrepareAttempt();
            // Every option, limit and label follows the format.
            OnPropertyChanged(string.Empty);
        }
    }

    /// <summary>True while the format can still be chosen from several.</summary>
    public bool CanChooseTarget => CanEditOptions && Targets.Count > 1;
    public string Engine => Route.Engine;
    public string Fidelity {
        get {
            if (IsPdfEpubExport && EpubLayout == PdfEpubLayout.Auto)
                return T("EpubAutoFidelity", "Reflowable text or fixed page images");
            return UsesRasterPages || IsPdfEpubExport && EpubLayout == PdfEpubLayout.FixedLayout ||
                SupportsIWorkOptions && IWorkMode == OfficeIMO.IWork.IWorkConversionMode.VisualOnly
                ? T("VisualFidelity", "Visual page images · review rendering and editability limits") : Route.Fidelity;
        }
    }
    public string KnownLimitations => Route.KnownLimitations;

    [ObservableProperty]
    private OfficeConversionProfile _outputProfile = OfficeConversionProfile.Faithful;

    [ObservableProperty]
    private string _status = string.Empty;

    [ObservableProperty]
    private double _progressFraction;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasOutput))]
    private string? _outputPath;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasSummary))]
    private string? _summary;

    public bool HasSummary => !string.IsNullOrWhiteSpace(Summary);

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(Notices))]
    [NotifyPropertyChangedFor(nameof(RoutineDiagnostics))]
    private IReadOnlyList<OfficeDiagnostic> _diagnostics = Array.Empty<OfficeDiagnostic>();

    /// <summary>What the person should know about the result; routine steps stay under the details.</summary>
    public IEnumerable<OfficeDiagnostic> Notices => Diagnostics.Where(IsNotice);
    public IEnumerable<OfficeDiagnostic> RoutineDiagnostics => Diagnostics.Where(item => !IsNotice(item));
    private bool IsNotice(OfficeDiagnostic item) => item.Severity != OfficeDiagnosticSeverity.Information && !NeedsPassword;

    public bool HasWarnings => Diagnostics.Any(item => item.Severity == OfficeDiagnosticSeverity.Warning);

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasOutput))]
    [NotifyPropertyChangedFor(nameof(HasStarted))]
    private ConversionJobState _state;


    /// <summary>Progress is shown once a job has started; a waiting job only shows its status.</summary>
    public bool HasStarted => State != ConversionJobState.Queued;

    public bool HasOutput => State == ConversionJobState.Completed && !string.IsNullOrWhiteSpace(OutputPath);

    /// <summary>The finished state shared with OCR and Jobs; warnings and fidelity loss make a completion one to review.</summary>
    internal Infrastructure.StudioOutcome Outcome => State switch {
        ConversionJobState.Completed => HasWarnings || HasLoss ? Infrastructure.StudioOutcome.CompletedWithNotes : Infrastructure.StudioOutcome.Succeeded,
        ConversionJobState.Failed => Infrastructure.StudioOutcome.Failed,
        ConversionJobState.Cancelled => Infrastructure.StudioOutcome.Cancelled,
        ConversionJobState.Unconfirmed => Infrastructure.StudioOutcome.NeedsChecking,
        _ => Infrastructure.StudioOutcome.None
    };
    public bool IsSucceeded => Outcome == Infrastructure.StudioOutcome.Succeeded;
    public bool HasNotes => Outcome == Infrastructure.StudioOutcome.CompletedWithNotes;
    public bool IsFailed => Outcome == Infrastructure.StudioOutcome.Failed;
    public bool IsCancelled => Outcome == Infrastructure.StudioOutcome.Cancelled;
    public bool NeedsChecking => Outcome == Infrastructure.StudioOutcome.NeedsChecking;

    private void NotifyOutcome() {
        foreach (string name in new[] { nameof(IsSucceeded), nameof(HasNotes), nameof(IsFailed), nameof(IsCancelled), nameof(NeedsChecking) }) OnPropertyChanged(name);
    }

    /// <summary>Completed, but the conversion's fidelity evidence reports approximated or omitted content.</summary>
    public bool HasLoss => State == ConversionJobState.Completed && ConversionEvidence?.HasLoss == true;

    /// <summary>Waiting to be converted: queued, or protected and now given a password.</summary>
    internal bool IsPending => State == ConversionJobState.Queued || CanRetry && NeedsPassword && Password.Length > 0;

    internal bool CanRetry => State is ConversionJobState.Failed or ConversionJobState.Cancelled;

    /// <summary>Trying again as is could work; a protected document needs its password first.</summary>
    internal bool OffersRetry => CanRetry && !NeedsPassword;

    internal void PrepareAttempt() {
        State = ConversionJobState.Queued;
        Status = T("Queued", "Ready");
        ProgressFraction = 0D;
        OutputPath = null;
        Summary = null;
        Diagnostics = Array.Empty<OfficeDiagnostic>();
        ConversionEvidence = null;
        OnPropertyChanged(nameof(SourceFingerprint));
        OnPropertyChanged(nameof(HasWarnings));
        OnPropertyChanged(nameof(HasLoss));
    }

    internal void ReportProgress(OfficeWorkflowProgress progress) {
        if (State is not (ConversionJobState.Queued or ConversionJobState.Running)) return;
        State = ConversionJobState.Running;
        Status = _localizer.FormatOrDefault("Conversion.Job.Running", "Running · {0}", progress.Stage.Replace('-', ' '));
        ProgressFraction = progress.Fraction;
    }

    internal void EndWithoutResult(bool cancelled, string message) {
        State = cancelled ? ConversionJobState.Cancelled : ConversionJobState.Unconfirmed;
        Status = cancelled ? T("Cancelled", "Cancelled") : T("Unconfirmed", "Check output");
        Summary = message;
    }

    internal void FailBeforeExecution(string message) {
        State = ConversionJobState.Failed;
        Status = T("Failed", "Failed");
        Summary = message;
    }

    internal void Apply(OfficeWorkflowResult result) {
        State = result.Status switch {
            OfficeWorkflowStatus.Completed => ConversionJobState.Completed,
            OfficeWorkflowStatus.Canceled => ConversionJobState.Cancelled,
            OfficeWorkflowStatus.Unconfirmed => ConversionJobState.Unconfirmed,
            _ => ConversionJobState.Failed
        };
        OutputPath = result.OutputPath;
        Summary = result.Summary;
        Diagnostics = result.Diagnostics;
        ConversionEvidence = result.ConversionEvidence;
        OnPropertyChanged(nameof(SourceFingerprint));
        ProgressFraction = result.Status == OfficeWorkflowStatus.Canceled ? ProgressFraction : 1D;
        OfficePasswordFailureReason? password = State == ConversionJobState.Failed ? DocumentConversion.PasswordFailure(result, Password.Length > 0) : null;
        NeedsPassword = password is OfficePasswordFailureReason.Required or OfficePasswordFailureReason.Incorrect;
        if (NeedsPassword) {
            Summary = password == OfficePasswordFailureReason.Incorrect
                ? T("PasswordIncorrect", "That password doesn’t open this document for conversion. Try again.")
                : T("PasswordRequired", "This document is protected. Enter its password, then convert it again.");
        }
        if (IsSucceeded) Summary = T("Done", "Converted. The new file opened correctly when checked.");
        OnPropertyChanged(nameof(Notices));
        OnPropertyChanged(nameof(RoutineDiagnostics));
        Status = result.Status switch {
            OfficeWorkflowStatus.Completed when HasWarnings || HasLoss => T("CompletedWithWarnings", "Completed with warnings"),
            OfficeWorkflowStatus.Completed => T("Completed", "Completed"),
            OfficeWorkflowStatus.Canceled => T("Cancelled", "Cancelled"),
            OfficeWorkflowStatus.Unconfirmed => T("Unconfirmed", "Check output"),
            _ when NeedsPassword => T("PasswordNeeded", "Password needed"),
            _ => T("Failed", "Failed")
        };
        OnPropertyChanged(nameof(HasWarnings));
        OnPropertyChanged(nameof(HasLoss));
        NotifyOutcome();
    }

    private string T(string suffix, string fallback) =>
        _localizer.GetOrDefault("Conversion.Job." + suffix, fallback);
}
