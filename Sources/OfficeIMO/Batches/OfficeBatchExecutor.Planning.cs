using OfficeIMO.Internal;

namespace OfficeIMO;

internal static partial class OfficeBatchExecutor {
    /// <summary>Collects the distinct routes in a bounded selection for host option binding, without rendering or writes.</summary>
    internal static IReadOnlyList<OfficeConversionCapability> SelectCapabilities(OfficeBatchOptions request, CancellationToken token) {
        var routes = OfficeConverter.ExecutionRoutes.Where(route => route.CanExecute && (request?.RouteFilter?.Invoke(route.Id) ?? true)).ToArray();
        var settings = Snapshot(request, routes);
        var selected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long count = 0;
        foreach (string input in SelectInputs(settings, token)) {
            token.ThrowIfCancellationRequested();
            if (++count > settings.MaxFiles) throw new OfficeLimitExceededException("batch", "MaxFiles", settings.MaxFiles, message: "Conversion selection exceeds its file limit.");
            if (SelectRoute(settings, input, routes) is { } route) selected.Add(route.Id);
        }
        return OfficeConverter.Routes.Where(route => selected.Contains(route.Id)).ToArray();
    }

    /// <summary>Replaces the final source extension while preserving the selected relative directory.</summary>
    private static string GetOutputPath(OfficeBatchOptions settings, string input) {
        string relative = settings.InputDirectory == null ? Path.GetFileName(input)
            : OfficeRuntimeCompatibility.GetRelativePath(settings.InputDirectory, input);
        string extension = settings.TargetExtension;
        if (extension.Equals(".epub", StringComparison.OrdinalIgnoreCase) && settings.ConversionOptions.EpubProfile == Epub.EpubReaderProfile.Kobo) {
            extension = Epub.EpubSaveOptions.KoboExtension;
            if (relative.EndsWith(extension, StringComparison.OrdinalIgnoreCase))
                return Path.Combine(settings.OutputDirectory, relative);
        }
        return Path.Combine(settings.OutputDirectory, Path.ChangeExtension(relative, extension));
    }

    /// <summary>One discovered input with its route and the output this run gives it.</summary>
    /// <param name="Input">Full input path.</param>
    /// <param name="Route">Conversion route, or null when the input does not match.</param>
    /// <param name="Output">Path the run writes.</param>
    /// <param name="Occupied">Whether the plain name was taken by a file or by another input.</param>
    /// <param name="Conflict">Why the whole run is refused, or null.</param>
    private sealed record SelectedInput(string Input, OfficeConversionExecutionRoute? Route, string Output, bool Occupied, string? Conflict);

    /// <summary>Names every output in one order, so a plan and its run agree. The caller counts the inputs.</summary>
    private static IEnumerable<SelectedInput> SelectOutputs(OfficeBatchOptions settings, IReadOnlyList<OfficeConversionExecutionRoute> routes, CancellationToken token) {
        bool rename = settings.FileConflict == OfficeFileConflictPolicy.Rename;
        var claims = new OfficeOutputClaims(rename);
        foreach (string input in SelectInputs(settings, token)) {
            token.ThrowIfCancellationRequested();
            if (SelectRoute(settings, input, routes) is not { } route) {
                yield return new SelectedInput(input, null, string.Empty, false, null);
                continue;
            }
            string preferred = GetOutputPath(settings, input);
            string output = claims.Claim(input, preferred, out string? owner, path => BlocksName(input, path, settings.SkipExistingOutputs, settings.SkipUpToDate));
            yield return new SelectedInput(input, route, output, owner != null || Exists(preferred), owner == null || rename ? null
                : OfficeOutputClaims.Conflict(owner, input, preferred, settings.CheckpointDirectory == null
                    ? "Choose the Rename file conflict policy to number them, or convert them to separate folders."
                    : "Convert them to separate folders."));
        }
    }

    private static bool Exists(string path) => File.Exists(path) || Directory.Exists(path);

    // An output the run would skip keeps its name, so running the same batch again finds it. A linked path keeps its name too:
    // the conversion refuses it.
    internal static bool BlocksName(string input, string path, bool skipExisting, bool skipUpToDate) {
        if (!Exists(path)) return false;
        try {
            EnsureNoLinks(path);
            return OfficeBatchOutputSelection.ObserveSkip(input, path, skipExisting, skipUpToDate) == null;
        } catch (Exception error) when (error is IOException or InvalidDataException or UnauthorizedAccessException) { return false; }
    }

    /// <summary>Shares validation and discovery with execution, while never creating output or checkpoint state.</summary>
    internal static Task<OfficeBatchPlan> PlanAsync(IOfficeConversionExecutor runner, OfficeBatchOptions request,
        IProgress<OfficeBatchPlanItem>? progress, CancellationToken token) =>
        Task.Run(() => CreatePlan(runner, request, progress, token), token);

    private static OfficeBatchPlan CreatePlan(IOfficeConversionExecutor runner, OfficeBatchOptions request,
        IProgress<OfficeBatchPlanItem>? progress, CancellationToken token) {
        var result = new OfficeBatchPlan();
        var items = new List<OfficeBatchPlanItem>();
        var notes = new List<string>();
        try {
            token.ThrowIfCancellationRequested();
            OfficeConversionExecutionRoute[] routes = runner.ConversionRoutes.Where(route => route.CanExecute && (request?.RouteFilter?.Invoke(route.Id) ?? true)).ToArray();
            OfficeBatchOptions settings = Snapshot(request, routes);
            if (settings.CheckpointDirectory != null) notes.Add("Checkpoint receipts and output hashes are verified during execution; this plan does not reserve or resume artifacts.");
            foreach (SelectedInput selection in SelectOutputs(settings, routes, token)) {
                if (++result.Discovered > settings.MaxFiles) throw new OfficeLimitExceededException("batch", "MaxFiles", settings.MaxFiles, message: "Conversion selection exceeds its file limit.");
                string input = selection.Input;
                OfficeConversionExecutionRoute? route = selection.Route;
                string? output = null;
                string disposition = "Skipped", message = "No selected executable conversion route.";
                if (route == null) result.Skipped++;
                else {
                    result.Selected++;
                    output = selection.Output;
                    if (selection.Occupied) result.Collisions++;
                    try {
                        if (selection.Conflict != null) throw new IOException(selection.Conflict);
                        EnsureNoLinks(input); EnsureNoLinks(output);
                        bool directoryPackage = ValidateSelectedInput(runner, settings, route, input);
                        OfficeBatchItemReport? skip = OfficeBatchOutputSelection.ObserveSkip(input, output, settings.SkipExistingOutputs, settings.SkipUpToDate);
                        if (skip == null && selection.Occupied && settings.FileConflict == OfficeFileConflictPolicy.Fail && settings.CheckpointDirectory == null)
                            throw new IOException("The proposed output already exists.");
                        if (skip != null) {
                            result.Skipped++;
                            disposition = "Skipped";
                            message = skip.SkippedReason + ": " + skip.Summary;
                        } else {
                            disposition = "Selected";
                            message = selection.Occupied ? settings.FileConflict == OfficeFileConflictPolicy.Rename
                                ? "The plain output name is taken, so this input gets a numbered name."
                                : "Output collision requires the configured conflict policy or checkpoint verification during execution."
                            : directoryPackage ? "Directory package admitted by its registered owner; member, byte-budget and conversion validation occur during execution."
                            : "Eligible for conversion; document decoding and rendering occur during execution.";
                        }
                    } catch (Exception error) when (error is IOException or InvalidDataException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
                        result.Failed++; disposition = "Blocked"; message = error.Message;
                    }
                }
                var item = new OfficeBatchPlanItem(input, output, route?.Id, disposition, message);
                if (items.Count < 250) items.Add(item); else result.ItemsTruncated = true;
                progress?.Report(item);
            }
            if (result.Selected == 0) notes.Add("No input files match an executable conversion route.");
        } catch (Exception error) when (error is IOException or InvalidDataException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
            result.Failed++; notes.Add(error.Message);
        }
        result.Items = items.AsReadOnly();
        result.Diagnostics = notes.Take(32).ToArray();
        return result;
    }

    /// <summary>Keeps preflight and execution admission identical before an output-selection skip.</summary>
    private static bool ValidateSelectedInput(IOfficeConversionExecutor runner, OfficeBatchOptions settings,
        OfficeConversionExecutionRoute route, string input) {
        bool directoryPackage = Directory.Exists(input) && runner.SupportsDirectoryPackageInput(route.Id);
        if (!directoryPackage && !File.Exists(input)) throw new FileNotFoundException("Input file was not found or the configured route does not admit directory packages.");
        if (!directoryPackage && new FileInfo(input).Length > settings.MaxInputBytes) throw new OfficeLimitExceededException("batch", "MaxInputBytes", settings.MaxInputBytes, message: "The input exceeds the configured byte limit.");
        if (!route.SupportedOutputProfiles.Contains(settings.OutputProfile))
            throw new ArgumentException("The selected output profile is not supported by this conversion route.");
        _ = settings.ConversionOptions.ForRoute(route);
        if (settings.CheckpointDirectory != null && !route.Checkpointable)
            throw new NotSupportedException("Registered conversion routes require an ordinary batch without checkpoints.");
        return directoryPackage;
    }
}
