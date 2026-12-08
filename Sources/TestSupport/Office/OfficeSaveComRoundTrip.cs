using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Runs a test only when desktop Office open-and-save validation is requested.</summary>
internal sealed class OfficeSaveComFactAttribute : FactAttribute {
    public OfficeSaveComFactAttribute() {
        if (!OfficeSaveComRoundTrip.IsRequested()) {
            Skip = "Set " + OfficeSaveComRoundTrip.RunVariable + "=1 to open and save OfficeIMO documents in desktop Office over COM.";
        }
    }
}

/// <summary>How desktop Office treated one document.</summary>
internal enum OfficeSaveComOutcome {
    /// <summary>Opened without repair, saved, and OfficeIMO loaded the saved copy.</summary>
    Pass,
    /// <summary>Office opened the document only after repairing or dropping content.</summary>
    Repair,
    /// <summary>Office refused the document, hung on a dialog, or the saved copy did not load in OfficeIMO.</summary>
    Fail
}

/// <summary>Where a document's validation failed.</summary>
internal enum OfficeSaveComStage {
    /// <summary>No failure was recorded.</summary>
    None,
    /// <summary>Starting or configuring Office, or another automation error outside open and save.</summary>
    Automation,
    /// <summary>Office refused to open the document.</summary>
    Open,
    /// <summary>Office opened the document but could not save it, or wrote no file.</summary>
    Save,
    /// <summary>Office did not finish in time.</summary>
    Timeout,
    /// <summary>OfficeIMO could not load the Office-saved copy.</summary>
    Reload,
    /// <summary>The document was not opened because an earlier worker could not be stopped.</summary>
    NotRun
}

/// <summary>One document to open in Office.</summary>
internal sealed class OfficeSaveComCase {
    public OfficeSaveComCase(string name, string path, int expectedPartCount, bool calibration = false) {
        Name = name;
        Path = path;
        ExpectedPartCount = expectedPartCount;
        Calibration = calibration;
    }

    /// <summary>Short scenario name.</summary>
    public string Name { get; }
    /// <summary>Document written by OfficeIMO.</summary>
    public string Path { get; }
    /// <summary>Worksheets or slides OfficeIMO wrote; Office must report the same number.</summary>
    public int ExpectedPartCount { get; }
    /// <summary>A deliberately damaged document used to prove that repair detection works.</summary>
    public bool Calibration { get; }
}

/// <summary>Result for one document.</summary>
internal sealed class OfficeSaveComResult {
    public OfficeSaveComResult(OfficeSaveComCase source) => Case = source;

    public OfficeSaveComCase Case { get; }
    public OfficeSaveComOutcome Outcome { get; set; } = OfficeSaveComOutcome.Pass;
    public string? SavedPath { get; set; }
    public int? OfficePartCount { get; set; }
    public List<string> Evidence { get; } = new();
    /// <summary>The stage of the first failure, if any.</summary>
    public OfficeSaveComStage FailureStage { get; private set; }
    /// <summary>Office itself reported a repair: a repaired caption or name, a repair log, or a changed part count.</summary>
    public bool OfficeDetectedRepair { get; private set; }

    /// <summary>
    /// Whether this result proves Office noticed the damage: a repair Office reported, or a refusal to open the
    /// file. A failure while starting, saving, reloading or timing out proves nothing about repair detection.
    /// </summary>
    public bool IsCalibrationEvidence => OfficeDetectedRepair || FailureStage == OfficeSaveComStage.Open;

    public void Downgrade(OfficeSaveComOutcome outcome, string evidence) {
        if (outcome > Outcome) Outcome = outcome;
        Evidence.Add(evidence);
    }

    public void Fail(OfficeSaveComStage stage, string evidence) {
        if (FailureStage == OfficeSaveComStage.None) FailureStage = stage;
        Downgrade(OfficeSaveComOutcome.Fail, evidence);
    }

    public void OfficeRepair(string evidence) {
        OfficeDetectedRepair = true;
        Downgrade(OfficeSaveComOutcome.Repair, evidence);
    }

    /// <summary>Takes over what a finished Office worker recorded.</summary>
    public void Merge(OfficeSaveComResult worker) {
        if (worker.Outcome > Outcome) Outcome = worker.Outcome;
        if (FailureStage == OfficeSaveComStage.None) FailureStage = worker.FailureStage;
        OfficeDetectedRepair |= worker.OfficeDetectedRepair;
        OfficePartCount = worker.OfficePartCount;
        Evidence.AddRange(worker.Evidence);
    }
}

/// <summary>
/// Opens documents in desktop Excel or PowerPoint over COM, detects repair, saves them back through Office, and
/// reloads the Office-saved copy with OfficeIMO. Each document gets its own Office process so a hung repair dialog
/// cannot affect the next one. Only an Office process this helper started is ever quit or killed.
/// </summary>
internal static class OfficeSaveComRoundTrip {
    internal const string RunVariable = "OFFICEIMO_RUN_OFFICE_SAVE_COM_VALIDATION";
    internal const string OutputVariable = "OFFICEIMO_OFFICE_SAVE_COM_OUTPUT";
    internal const string CollectionName = "Desktop Office save COM validation";

    private const int XlOpenXmlWorkbook = 51;
    private const int PpSaveAsOpenXmlPresentation = 24;
    private const int MsoFalse = 0;
    private const int MsoAutomationSecurityForceDisable = 3;
    private const int PpAlertsNone = 1;

    private static readonly TimeSpan IdlePollInterval = TimeSpan.FromSeconds(20);
    private static readonly TimeSpan IdleWaitLimit = TimeSpan.FromMinutes(15);
    private static readonly TimeSpan DocumentTimeout = TimeSpan.FromSeconds(120);
    private static readonly TimeSpan ExitTimeout = TimeSpan.FromSeconds(30);

    internal static bool IsRequested() {
        string? value = Environment.GetEnvironmentVariable(RunVariable);
        return string.Equals(value, "1", StringComparison.Ordinal)
            || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Returns the output directory for one application and target framework.</summary>
    internal static string ResolveOutputDirectory(string application) {
        string? root = Environment.GetEnvironmentVariable(OutputVariable);
        if (string.IsNullOrWhiteSpace(root)) {
            root = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OfficeIMO-OfficeSaveCom");
        }

        // Only the files a run writes are replaced (see FreshPath); other files in the folder are left alone.
        string directory = System.IO.Path.Combine(System.IO.Path.GetFullPath(root!), application, TargetFrameworkLabel);
        Directory.CreateDirectory(directory);
        return directory;
    }

    /// <summary>Returns the path of a document this run writes, removing an earlier run's copy of that file only.</summary>
    internal static string FreshPath(string directory, string fileName) {
        string path = System.IO.Path.Combine(directory, fileName);
        if (File.Exists(path)) File.Delete(path);
        return path;
    }

    internal static string TargetFrameworkLabel =>
#if NETFRAMEWORK
        "net472";
#else
        "net" + Environment.Version.Major.ToString(CultureInfo.InvariantCulture) + ".0";
#endif

    /// <summary>The sibling path Office saves to.</summary>
    internal static string SavedPath(string source, string suffix) =>
        System.IO.Path.Combine(System.IO.Path.GetDirectoryName(source)!,
            System.IO.Path.GetFileNameWithoutExtension(source) + suffix + System.IO.Path.GetExtension(source));

    /// <summary>Opens, saves and reloads each workbook through desktop Excel.</summary>
    internal static IReadOnlyList<OfficeSaveComResult> RunExcel(IEnumerable<OfficeSaveComCase> cases,
        Func<string, int> reloadPartCount) =>
        Run("EXCEL", "Excel.Application", cases, "-excel-saved", ExcelRoundTrip, reloadPartCount);

    /// <summary>Opens, saves and reloads each presentation through desktop PowerPoint.</summary>
    internal static IReadOnlyList<OfficeSaveComResult> RunPowerPoint(IEnumerable<OfficeSaveComCase> cases,
        Func<string, int> reloadPartCount) =>
        Run("POWERPNT", "PowerPoint.Application", cases, "-powerpoint-saved", PowerPointRoundTrip, reloadPartCount);

    private delegate void RoundTripStep(OfficeSaveComCase source, string savedPath, ProcessOwnership ownership,
        OfficeSaveComResult result);

    private sealed class ProcessOwnership {
        public int? ProcessId;
        public bool StartedByTest;
    }

    private static IReadOnlyList<OfficeSaveComResult> Run(string processName, string progId,
        IEnumerable<OfficeSaveComCase> cases, string savedSuffix, RoundTripStep step, Func<string, int> reloadPartCount) {
        Assert.True(RuntimeInformation.IsOSPlatform(OSPlatform.Windows), "Desktop Office COM validation requires Windows.");
        Assert.True(Type.GetTypeFromProgID(progId) != null, progId + " is not registered on this machine.");
        WaitUntilNotRunning(processName);

        var results = new List<OfficeSaveComResult>();
        List<OfficeSaveComCase> pending = cases.ToList();
        for (int index = 0; index < pending.Count; index++) {
            OfficeSaveComCase source = pending[index];
            var result = new OfficeSaveComResult(source);
            string savedPath = SavedPath(source.Path, savedSuffix);
            if (File.Exists(savedPath)) File.Delete(savedPath);
            if (!RunOne(processName, source, savedPath, step, result)) {
                // The worker may still drive Office and write files; opening more documents could mix their results.
                results.Add(result);
                foreach (OfficeSaveComCase skipped in pending.Skip(index + 1)) {
                    var notRun = new OfficeSaveComResult(skipped);
                    notRun.Fail(OfficeSaveComStage.NotRun,
                        "Not opened: Office automation for " + System.IO.Path.GetFileName(source.Path) + " could not be stopped.");
                    results.Add(notRun);
                }
                break;
            }

            if (result.Outcome != OfficeSaveComOutcome.Fail && File.Exists(savedPath)) {
                result.SavedPath = savedPath;
                try {
                    int reloaded = reloadPartCount(savedPath);
                    if (reloaded != source.ExpectedPartCount) {
                        result.Downgrade(OfficeSaveComOutcome.Repair,
                            "OfficeIMO found " + reloaded + " part(s) in the Office-saved copy; expected " + source.ExpectedPartCount + ".");
                    }
                } catch (Exception exception) {
                    result.Fail(OfficeSaveComStage.Reload, "OfficeIMO could not load the Office-saved copy: " + RootMessage(exception));
                }
            } else if (result.Outcome != OfficeSaveComOutcome.Fail) {
                result.Fail(OfficeSaveComStage.Save, "Office reported a successful save but no file was written.");
            }

            results.Add(result);
        }

        return results;
    }

    /// <summary>
    /// Runs one document on its own STA worker. Returns false when the worker could not be stopped after a timeout;
    /// its result is then never read, and the caller must not open further documents.
    /// </summary>
    private static bool RunOne(string processName, OfficeSaveComCase source, string savedPath, RoundTripStep step,
        OfficeSaveComResult result) {
        var ownership = new ProcessOwnership();
        var workerResult = new OfficeSaveComResult(source);
        var failures = new ConcurrentQueue<Exception>();
        var worker = new Thread(() => {
            try {
                step(source, savedPath, ownership, workerResult);
            } catch (Exception exception) {
                failures.Enqueue(exception);
            }
        }) { IsBackground = true };
        worker.SetApartmentState(ApartmentState.STA);
        worker.Start();

        bool timedOut = !worker.Join(DocumentTimeout);
        if (timedOut) {
            result.Fail(OfficeSaveComStage.Timeout,
                "Office did not finish within " + DocumentTimeout.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
                + " s; a modal repair or error dialog is the usual cause.");
            KillOwnedProcess(processName, ownership, result);
            if (!worker.Join(ExitTimeout)) {
                result.Fail(OfficeSaveComStage.Timeout,
                    "The Office automation thread was still running " + ExitTimeout.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
                    + " s after the timeout, so validation stopped here.");
                return false;
            }
        }

        // The worker has finished, so its result is no longer changing.
        if (!timedOut) result.Merge(workerResult);
        while (failures.TryDequeue(out Exception? failure)) {
            result.Fail(OfficeSaveComStage.Automation, RootMessage(failure));
        }

        WaitForOwnedProcessExit(processName, ownership, result);
        return true;
    }

    private static void ExcelRoundTrip(OfficeSaveComCase source, string savedPath, ProcessOwnership ownership,
        OfficeSaveComResult result) {
        HashSet<int> before = ProcessIds("EXCEL");
        DateTime activationStarted = DateTime.Now;
        object? application = null, workbooks = null, workbook = null, worksheets = null, windows = null, window = null;
        try {
            application = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")!)
                ?? throw new InvalidOperationException("Excel.Application could not be created.");
            RecordOwnership(ownership, before, activationStarted, "EXCEL",
                Convert.ToInt64(Get(application, "Hwnd"), CultureInfo.InvariantCulture));
            Set(application, "DisplayAlerts", false);
            Set(application, "Visible", false);
            Set(application, "AutomationSecurity", MsoAutomationSecurityForceDisable);
            workbooks = Get(application, "Workbooks")!;

            Dictionary<string, DateTime> earlierLogs = SnapshotExcelRepairLogs();
            object missing = Missing.Value;
            try {
                // Filename, UpdateLinks, ReadOnly, Format, Password, WriteResPassword, IgnoreReadOnlyRecommended,
                // Origin, Delimiter, Editable, Notify, Converter, AddToMru, Local, CorruptLoad (xlNormalLoad).
                workbook = Invoke(workbooks, "Open", source.Path, 0, false, missing, missing, missing, missing,
                    missing, missing, missing, missing, missing, false, missing, 0);
            } catch (Exception exception) {
                result.Fail(OfficeSaveComStage.Open, "Excel refused to open the workbook: " + RootMessage(exception));
                return;
            }

            CheckRepairMarker(result, "workbook name", Get(workbook!, "Name"));
            CheckRepairMarker(result, "application caption", Get(application, "Caption"));
            windows = Get(workbook!, "Windows");
            if (windows != null && Convert.ToInt32(Get(windows, "Count"), CultureInfo.InvariantCulture) > 0) {
                window = Get(windows, "Item", 1);
                CheckRepairMarker(result, "window caption", Get(window!, "Caption"));
            }
            foreach (string log in NewExcelRepairLogs(earlierLogs)) {
                result.OfficeRepair("Excel wrote a repair log: " + log);
            }

            worksheets = Get(workbook!, "Worksheets");
            int sheets = Convert.ToInt32(Get(worksheets!, "Count"), CultureInfo.InvariantCulture);
            result.OfficePartCount = sheets;
            if (sheets != source.ExpectedPartCount) {
                result.OfficeRepair(
                    "Excel opened " + sheets + " worksheet(s); OfficeIMO wrote " + source.ExpectedPartCount + ".");
            }

            try {
                Invoke(workbook!, "SaveAs", savedPath, XlOpenXmlWorkbook);
            } catch (Exception exception) {
                result.Fail(OfficeSaveComStage.Save, "Excel could not save the workbook: " + RootMessage(exception));
            }
        } finally {
            if (workbook != null) TryInvoke(workbook, "Close", false);
            Release(window);
            Release(windows);
            Release(worksheets);
            Release(workbook);
            Release(workbooks);
            if (application != null && ownership.StartedByTest) TryInvoke(application, "Quit");
            Release(application);
        }
    }

    private static void PowerPointRoundTrip(OfficeSaveComCase source, string savedPath, ProcessOwnership ownership,
        OfficeSaveComResult result) {
        HashSet<int> before = ProcessIds("POWERPNT");
        DateTime activationStarted = DateTime.Now;
        object? application = null, presentations = null, presentation = null, slides = null;
        try {
            application = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application")!)
                ?? throw new InvalidOperationException("PowerPoint.Application could not be created.");
            long hwnd = 0;
            try { hwnd = Convert.ToInt64(Get(application, "HWND"), CultureInfo.InvariantCulture); } catch (Exception) { }
            RecordOwnership(ownership, before, activationStarted, "POWERPNT", hwnd);
            if (ownership.StartedByTest) {
                // Session settings of an instance this helper started; never applied to a user's PowerPoint.
                Set(application, "DisplayAlerts", PpAlertsNone);
                Set(application, "AutomationSecurity", MsoAutomationSecurityForceDisable);
            }
            presentations = Get(application, "Presentations")!;

            try {
                presentation = Invoke(presentations, "Open", source.Path, MsoFalse, MsoFalse, MsoFalse);
            } catch (Exception exception) {
                result.Fail(OfficeSaveComStage.Open, "PowerPoint refused to open the presentation: " + RootMessage(exception));
                return;
            }

            CheckRepairMarker(result, "presentation name", Get(presentation!, "Name"));
            slides = Get(presentation!, "Slides");
            int count = Convert.ToInt32(Get(slides!, "Count"), CultureInfo.InvariantCulture);
            result.OfficePartCount = count;
            if (count != source.ExpectedPartCount) {
                result.OfficeRepair(
                    "PowerPoint opened " + count + " slide(s); OfficeIMO wrote " + source.ExpectedPartCount + ".");
            }

            try {
                Invoke(presentation!, "SaveAs", savedPath, PpSaveAsOpenXmlPresentation);
            } catch (Exception exception) {
                result.Fail(OfficeSaveComStage.Save, "PowerPoint could not save the presentation: " + RootMessage(exception));
            }
        } finally {
            if (presentation != null) TryInvoke(presentation, "Close");
            Release(slides);
            Release(presentation);
            Release(presentations);
            if (application != null && ownership.StartedByTest) TryInvoke(application, "Quit");
            Release(application);
        }
    }

    private static void CheckRepairMarker(OfficeSaveComResult result, string label, object? value) {
        string text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        if (text.IndexOf("Repaired", StringComparison.OrdinalIgnoreCase) >= 0) {
            result.OfficeRepair("Office marked the " + label + " as repaired: '" + text + "'.");
        }
    }

    private static IEnumerable<string> ExcelRepairLogFiles() {
        var directories = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string? candidate in new[] {
                     Environment.GetEnvironmentVariable("TEMP", EnvironmentVariableTarget.User),
                     Environment.GetEnvironmentVariable("TEMP"),
                     System.IO.Path.GetTempPath() }) {
            if (!string.IsNullOrWhiteSpace(candidate) && Directory.Exists(Environment.ExpandEnvironmentVariables(candidate!))) {
                directories.Add(System.IO.Path.GetFullPath(Environment.ExpandEnvironmentVariables(candidate!)));
            }
        }

        foreach (string directory in directories) {
            foreach (string file in Directory.GetFiles(directory, "error*.xml")) yield return file;
        }
    }

    /// <summary>Records the repair logs that exist before a workbook opens, so logs from earlier documents are ignored.</summary>
    private static Dictionary<string, DateTime> SnapshotExcelRepairLogs() {
        var snapshot = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        foreach (string file in ExcelRepairLogFiles()) snapshot[file] = File.GetLastWriteTimeUtc(file);
        return snapshot;
    }

    /// <summary>Summarizes repair logs Excel created or rewrote since the snapshot.</summary>
    private static IEnumerable<string> NewExcelRepairLogs(Dictionary<string, DateTime> earlier) {
        foreach (string file in ExcelRepairLogFiles()) {
            if (earlier.TryGetValue(file, out DateTime written) && File.GetLastWriteTimeUtc(file) == written) continue;
            string text;
            try { text = File.ReadAllText(file); } catch (IOException) { continue; }
            if (text.IndexOf("recoveryLog", StringComparison.OrdinalIgnoreCase) < 0) continue;
            yield return SummarizeRepairLog(text);
        }
    }

    private static string SummarizeRepairLog(string text) {
        var builder = new StringBuilder();
        foreach (string tag in new[] { "removedParts", "removedRecords", "repairedRecords", "removedFeatures", "repairedParts" }) {
            int start = 0;
            while ((start = text.IndexOf("<" + tag.TrimEnd('s'), start, StringComparison.Ordinal)) >= 0) {
                int close = text.IndexOf('>', start);
                int end = text.IndexOf("</", close + 1, StringComparison.Ordinal);
                if (close < 0 || end < 0) break;
                if (builder.Length > 0) builder.Append(" | ");
                builder.Append(text.Substring(close + 1, end - close - 1).Trim());
                start = end;
            }
        }

        return builder.Length == 0 ? text.Substring(0, Math.Min(text.Length, 400)) : builder.ToString();
    }

    /// <summary>
    /// Records the Office process behind the returned application. It counts as started by this test only when it
    /// was not running before and started after activation began: PowerPoint attaches to a running instance, so a
    /// process merely missing from the earlier snapshot may still be one a user opened in the meantime.
    /// </summary>
    private static void RecordOwnership(ProcessOwnership ownership, HashSet<int> before, DateTime activationStarted,
        string processName, long hwnd) {
        int? processId = null;
        if (hwnd != 0 && GetWindowThreadProcessId(new IntPtr(hwnd), out uint windowProcessId) != 0 && windowProcessId != 0) {
            processId = (int)windowProcessId;
        } else {
            int[] started = ProcessIds(processName).Where(id => !before.Contains(id)).ToArray();
            if (started.Length == 1) processId = started[0];
        }

        ownership.ProcessId = processId;
        ownership.StartedByTest = processId.HasValue && !before.Contains(processId.Value)
            && StartedAtOrAfter(processId.Value, processName, activationStarted);
    }

    private static bool StartedAtOrAfter(int processId, string processName, DateTime moment) {
        Process? process = TryGetProcess(processId, processName);
        if (process == null) return false;
        using (process) {
            try {
                return process.StartTime >= moment;
            } catch (Exception exception) when (exception is InvalidOperationException or System.ComponentModel.Win32Exception) {
                return false;
            }
        }
    }

    private static void WaitForOwnedProcessExit(string processName, ProcessOwnership ownership, OfficeSaveComResult result) {
        if (!ownership.StartedByTest || !ownership.ProcessId.HasValue) {
            result.Evidence.Add("The Office process (" + (ownership.ProcessId?.ToString(CultureInfo.InvariantCulture) ?? "unknown id")
                + ") was not started by this test, so it was left running.");
            return;
        }
        GC.Collect();
        GC.WaitForPendingFinalizers();
        Process? process = TryGetProcess(ownership.ProcessId.Value, processName);
        if (process == null) return;
        using (process) {
            if (process.WaitForExit((int)ExitTimeout.TotalMilliseconds)) return;
        }

        result.Evidence.Add("The Office process this test started did not exit after Quit; it was stopped.");
        KillOwnedProcess(processName, ownership, result);
    }

    private static void KillOwnedProcess(string processName, ProcessOwnership ownership, OfficeSaveComResult result) {
        if (!ownership.StartedByTest || !ownership.ProcessId.HasValue) {
            result.Evidence.Add("Office was already running before the test; it was left running.");
            return;
        }

        Process? process = TryGetProcess(ownership.ProcessId.Value, processName);
        if (process == null) return;
        using (process) {
            try {
                process.Kill();
                process.WaitForExit((int)ExitTimeout.TotalMilliseconds);
            } catch (InvalidOperationException) {
            } catch (System.ComponentModel.Win32Exception exception) {
                result.Evidence.Add("Could not stop Office process " + ownership.ProcessId.Value + ": " + exception.Message);
            }
        }
    }

    private static Process? TryGetProcess(int processId, string processName) {
        try {
            Process process = Process.GetProcessById(processId);
            if (string.Equals(process.ProcessName, processName, StringComparison.OrdinalIgnoreCase)) return process;
            process.Dispose();
        } catch (ArgumentException) {
        } catch (InvalidOperationException) {
        }

        return null;
    }

    private static HashSet<int> ProcessIds(string processName) {
        var ids = new HashSet<int>();
        foreach (Process process in Process.GetProcessesByName(processName)) {
            using (process) ids.Add(process.Id);
        }
        return ids;
    }

    /// <summary>Waits until no instance of the Office application is running, so another validation run keeps it.</summary>
    private static void WaitUntilNotRunning(string processName) {
        var elapsed = Stopwatch.StartNew();
        while (ProcessIds(processName).Count > 0) {
            Assert.True(elapsed.Elapsed < IdleWaitLimit,
                processName + ".EXE was still running after " + IdleWaitLimit.TotalMinutes.ToString("0", CultureInfo.InvariantCulture)
                + " minutes. Desktop Office validation runs only when no other session is using the application.");
            Thread.Sleep(IdlePollInterval);
        }
    }

    /// <summary>Writes the Markdown and JSON summary next to the documents and returns the Markdown path.</summary>
    internal static string WriteSummary(string directory, string application, IReadOnlyList<OfficeSaveComResult> results) {
        string stem = application.ToLowerInvariant() + "-save-com-summary";
        var markdown = new StringBuilder();
        markdown.AppendLine("# " + application + " open-and-save validation (" + TargetFrameworkLabel + ")");
        markdown.AppendLine();
        markdown.AppendLine("| File | Kind | Result | Office parts | Evidence |");
        markdown.AppendLine("| --- | --- | --- | --- | --- |");
        foreach (OfficeSaveComResult result in results) {
            markdown.Append("| ").Append(System.IO.Path.GetFileName(result.Case.Path))
                .Append(" | ").Append(result.Case.Calibration ? "calibration (damaged on purpose)" : "OfficeIMO output")
                .Append(" | ").Append(result.Outcome.ToString().ToLowerInvariant())
                .Append(" | ").Append(result.OfficePartCount?.ToString(CultureInfo.InvariantCulture) ?? "-")
                .Append(" | ").Append(string.Join("<br>", result.Evidence.Select(EscapeMarkdown)))
                .AppendLine(" |");
        }

        var json = new StringBuilder();
        json.Append("{\n  \"application\": ").Append(JsonString(application))
            .Append(",\n  \"targetFramework\": ").Append(JsonString(TargetFrameworkLabel))
            .Append(",\n  \"generatedUtc\": ").Append(JsonString(DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture)))
            .Append(",\n  \"files\": [");
        for (int index = 0; index < results.Count; index++) {
            OfficeSaveComResult result = results[index];
            json.Append(index == 0 ? "\n" : ",\n")
                .Append("    {\"name\": ").Append(JsonString(result.Case.Name))
                .Append(", \"file\": ").Append(JsonString(System.IO.Path.GetFileName(result.Case.Path)))
                .Append(", \"calibration\": ").Append(result.Case.Calibration ? "true" : "false")
                .Append(", \"result\": ").Append(JsonString(result.Outcome.ToString().ToLowerInvariant()))
                .Append(", \"failureStage\": ").Append(result.FailureStage == OfficeSaveComStage.None ? "null" : JsonString(result.FailureStage.ToString().ToLowerInvariant()))
                .Append(", \"officeDetectedRepair\": ").Append(result.OfficeDetectedRepair ? "true" : "false")
                .Append(", \"expectedParts\": ").Append(result.Case.ExpectedPartCount.ToString(CultureInfo.InvariantCulture))
                .Append(", \"officeParts\": ").Append(result.OfficePartCount?.ToString(CultureInfo.InvariantCulture) ?? "null")
                .Append(", \"savedFile\": ").Append(result.SavedPath == null ? "null" : JsonString(System.IO.Path.GetFileName(result.SavedPath)))
                .Append(", \"evidence\": [").Append(string.Join(", ", result.Evidence.Select(JsonString))).Append("]}");
        }
        json.Append("\n  ]\n}\n");

        string markdownPath = System.IO.Path.Combine(directory, stem + ".md");
        File.WriteAllText(markdownPath, markdown.ToString());
        File.WriteAllText(System.IO.Path.Combine(directory, stem + ".json"), json.ToString());
        return markdownPath;
    }

    /// <summary>Fails unless calibration files were caught and every OfficeIMO document passed.</summary>
    internal static void AssertResults(IReadOnlyList<OfficeSaveComResult> results, string summaryPath) {
        string Describe(OfficeSaveComResult result) =>
            System.IO.Path.GetFileName(result.Case.Path) + ": " + result.Outcome.ToString().ToLowerInvariant()
            + (result.FailureStage == OfficeSaveComStage.None ? string.Empty : " at " + result.FailureStage.ToString().ToLowerInvariant())
            + (result.Evidence.Count == 0 ? string.Empty : " - " + string.Join(" ", result.Evidence));

        // A calibration file counts only when Office reported a repair or refused to open it; a failure while
        // starting, saving or timing out never reached repair detection.
        string[] missedCalibration = results.Where(result => result.Case.Calibration && !result.IsCalibrationEvidence)
            .Select(Describe).ToArray();
        string[] problems = results.Where(result => !result.Case.Calibration && result.Outcome != OfficeSaveComOutcome.Pass)
            .Select(Describe).ToArray();
        Assert.True(missedCalibration.Length == 0,
            "Repair detection did not catch a deliberately damaged document; results cannot be trusted. Summary: " + summaryPath
            + Environment.NewLine + string.Join(Environment.NewLine, missedCalibration));
        Assert.True(problems.Length == 0,
            "Desktop Office repaired or refused OfficeIMO output. Summary: " + summaryPath
            + Environment.NewLine + string.Join(Environment.NewLine, problems));
    }

    /// <summary>Removes documents once the summary records their outcome; keeps the summary.</summary>
    internal static void DeleteDocuments(IEnumerable<OfficeSaveComResult> results) {
        foreach (OfficeSaveComResult result in results) {
            if (result.Outcome != OfficeSaveComOutcome.Pass && !result.Case.Calibration) continue;
            TryDelete(result.Case.Path);
            if (result.SavedPath != null) TryDelete(result.SavedPath);
        }
    }

    private static void TryDelete(string path) {
        try {
            if (File.Exists(path)) File.Delete(path);
        } catch (IOException) {
        } catch (UnauthorizedAccessException) {
        }
    }

    private static string EscapeMarkdown(string value) => value.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");

    private static string JsonString(string value) {
        var builder = new StringBuilder("\"");
        foreach (char character in value) {
            switch (character) {
                case '"': builder.Append("\\\""); break;
                case '\\': builder.Append("\\\\"); break;
                case '\n': builder.Append("\\n"); break;
                case '\r': builder.Append("\\r"); break;
                case '\t': builder.Append("\\t"); break;
                default:
                    if (character < ' ') builder.Append("\\u").Append(((int)character).ToString("x4", CultureInfo.InvariantCulture));
                    else builder.Append(character);
                    break;
            }
        }
        return builder.Append('"').ToString();
    }

    private static string RootMessage(Exception exception) {
        Exception root = exception is TargetInvocationException { InnerException: not null } invocation
            ? invocation.InnerException!
            : exception;
        return root.GetType().Name + ": " + root.Message;
    }

    private static object? Get(object target, string name, params object[] arguments) =>
        target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, arguments.Length == 0 ? null : arguments);

    private static void Set(object target, string name, object value) =>
        target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { value });

    private static object? Invoke(object target, string name, params object[] arguments) =>
        target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, arguments.Length == 0 ? null : arguments);

    private static void TryInvoke(object target, string name, params object[] arguments) {
        try {
            Invoke(target, name, arguments);
        } catch (Exception exception) when (exception is COMException or TargetInvocationException or MissingMethodException) {
        }
    }

    private static void Release(object? value) {
        if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
    }

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
