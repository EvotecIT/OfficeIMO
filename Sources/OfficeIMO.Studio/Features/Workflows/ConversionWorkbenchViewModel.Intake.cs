using System.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace OfficeIMO.Studio.Features.Workflows;

/// <summary>Files that wait for their format to be chosen, and one choice for every file in the list.</summary>
public sealed partial class ConversionWorkbenchViewModel {
    private IReadOnlyList<string> _unmatchedInputs = [];

    public bool HasUnmatchedInputs => _unmatchedInputs.Count > 0;

    /// <summary>True when the empty list should invite files; a file waiting for its format takes its place.</summary>
    public bool ShowsInvitation => !HasJobs && !HasUnmatchedInputs;

    public string UnmatchedInputTitle => MatchingInputRoutes.Count == 0
        ? T("Intake.UnsupportedTitle", "These files can’t be converted")
        : _unmatchedInputs.Count == 1
        ? _localizer.FormatOrDefault("Conversion.Intake.ConvertOne", "Convert “{0}” to", InputName(_unmatchedInputs[0]))
        : _localizer.FormatOrDefault("Conversion.Intake.ConvertMany", "Convert {0:N0} files to", _unmatchedInputs.Count);

    public string UnmatchedInputMessage => MatchingInputRoutes.Count == 0
        ? _localizer.FormatOrDefault("Conversion.Intake.Unsupported", "No available conversion accepts these files: {0}",
            string.Join(", ", _unmatchedInputs.Take(5).Select(InputName)) + (_unmatchedInputs.Count > 5 ? "…" : string.Empty))
        : T("Intake.ChooseFormat", "Choose what you want. You can still change it before converting.");

    /// <summary>The formats the waiting files can become, one entry per format.</summary>
    public IReadOnlyList<ConversionRouteChoice> MatchingInputRoutes =>
        _unmatchedInputs.SelectMany(TargetsFor).DistinctBy(choice => choice.Route.TargetExtension, StringComparer.OrdinalIgnoreCase).ToArray();

    private string InputName(string path) => _storage?.Describe(path).Name ?? Path.GetFileName(path);

    private void SetUnmatchedInputs(IReadOnlyList<string> paths) {
        _unmatchedInputs = paths;
        OnPropertyChanged(nameof(HasUnmatchedInputs));
        OnPropertyChanged(nameof(ShowsInvitation));
        OnPropertyChanged(nameof(UnmatchedInputTitle));
        OnPropertyChanged(nameof(UnmatchedInputMessage));
        OnPropertyChanged(nameof(MatchingInputRoutes));
    }

    [RelayCommand(CanExecute = nameof(CanEditQueue))]
    private void UseInputRoute(ConversionRouteChoice? route) {
        if (route is null || !Routes.Contains(route) || !HasUnmatchedInputs) return;
        AddPaths(_unmatchedInputs, route);
    }

    [RelayCommand(CanExecute = nameof(CanEditQueue))]
    private void DismissUnmatchedInputs() => SetUnmatchedInputs([]);

    /// <summary>The formats every file still waiting can become, offered once for all of them.</summary>
    public IReadOnlyList<ConversionRouteChoice> SharedTargets { get; private set; } = [];

    public bool HasSharedTargets => SharedTargets.Count > 1;

    /// <summary>The format all waiting files have, or none when they differ.</summary>
    public ConversionRouteChoice? SharedTarget {
        get {
            string[] chosen = PendingTargets().Select(job => job.Route.Route.TargetExtension).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            return chosen.Length == 1 ? SharedTargets.FirstOrDefault(choice => SameTarget(choice, chosen[0])) : null;
        }
        set {
            if (value is null || !CanEditQueue || ReferenceEquals(value, SharedTarget)) return;
            foreach (ConversionJobViewModel job in PendingTargets().ToArray())
                if (job.Targets.FirstOrDefault(choice => SameTarget(choice, value.Route.TargetExtension)) is { } target) job.Route = target;
            OnPropertyChanged();
        }
    }

    private IEnumerable<ConversionJobViewModel> PendingTargets() => Jobs.Where(job => job.CanEditOptions);

    private static bool SameTarget(ConversionRouteChoice choice, string extension) =>
        string.Equals(choice.Route.TargetExtension, extension, StringComparison.OrdinalIgnoreCase);

    private void RefreshSharedTargets() {
        ConversionJobViewModel[] pending = PendingTargets().ToArray();
        ConversionRouteChoice[] shared = pending.Length < 2 ? [] : pending[0].Targets
            .Where(choice => pending.All(job => job.Targets.Any(other => SameTarget(other, choice.Route.TargetExtension)))).ToArray();
        // Replacing an unchanged list would make the combo box drop its selection.
        if (!shared.SequenceEqual(SharedTargets)) {
            SharedTargets = shared;
            OnPropertyChanged(nameof(SharedTargets));
            OnPropertyChanged(nameof(HasSharedTargets));
        }
        OnPropertyChanged(nameof(SharedTarget));
    }

    private void OnJobChanged(object? sender, PropertyChangedEventArgs change) {
        bool everything = string.IsNullOrEmpty(change.PropertyName);
        if (everything) OnPropertyChanged(nameof(SharedTarget));
        if (ReferenceEquals(sender, SelectedJob) && (everything || change.PropertyName == nameof(ConversionJobViewModel.OutputProfile))) NotifyProfiles();
        if (!everything && change.PropertyName is not (nameof(ConversionJobViewModel.State) or nameof(ConversionJobViewModel.Password))) return;
        OnPropertyChanged(nameof(CanRun));
        OnPropertyChanged(nameof(RunLabel));
        OnPropertyChanged(nameof(CanRetryFailed));
        RunQueueCommand.NotifyCanExecuteChanged();
        RetryFailedCommand.NotifyCanExecuteChanged();
    }

    private void NotifyProfiles() {
        OnPropertyChanged(nameof(AvailableProfiles));
        OnPropertyChanged(nameof(SelectedProfile));
    }
}
