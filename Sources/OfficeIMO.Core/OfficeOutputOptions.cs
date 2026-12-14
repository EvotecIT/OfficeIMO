using System.Globalization;

namespace OfficeIMO;

/// <summary>
/// Settings every export, conversion, render and save shares: loss handling, what happens to an existing file,
/// the formatting culture, progress reporting and the output size limit.
/// </summary>
/// <remarks>
/// Every public options type that controls an export, conversion, render or save derives from this type, directly or
/// through <see cref="Drawing.OfficeImageExportOptions"/>. A format that has no use for a member yet still carries it;
/// its validation rejects a value it cannot honour instead of ignoring it. Entry points work on a copy and validate
/// the copy, so a call never changes the caller's instance.
/// <para>
/// Canceling a save before its destination changes leaves the old file or stream content untouched. Once a stream that can
/// seek has started to change, the save finishes, so it never holds a cut-off document; a stream that can't seek, such as a
/// network response, stops where it is.
/// </para>
/// </remarks>
public abstract class OfficeOutputOptions {
    /// <summary>Default for <see cref="MaxOutputBytes"/>: 1 GiB.</summary>
    public static long DefaultMaxOutputBytes => 1024L * 1024L * 1024L;

    /// <summary>Initializes the shared settings with their defaults.</summary>
    protected OfficeOutputOptions() {
    }

    /// <summary>
    /// What happens when the output cannot carry all of the source. <see cref="OfficeLossPolicy.Report"/> writes the output and
    /// lists the loss in the result's diagnostics; <see cref="OfficeLossPolicy.Fail"/> throws instead.
    /// </summary>
    /// <remarks>
    /// This covers the binary Excel (.xls and .xlsb) and PowerPoint (.ppt) writers too: under
    /// <see cref="OfficeLossPolicy.Fail"/> content they can't hold refuses the save with <see cref="OfficeConversionException"/>,
    /// listing all of it, before anything is written; under <see cref="OfficeLossPolicy.Report"/> they leave that content out,
    /// write the file and report what they left out. Only content no valid file of that format can hold, such as more rows
    /// than the format allows, refuses the save under either policy. The binary Word (.doc) writer can't leave content out yet:
    /// content it can't hold refuses the save with <see cref="OfficeConversionException"/> under either policy, and nothing is written.
    /// </remarks>
    public OfficeLossPolicy LossPolicy { get; set; }

    /// <summary>What a path save does when the destination file already exists. Defaults to <see cref="OfficeFileConflictPolicy.Replace"/>.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Replace;

    /// <summary>
    /// Culture used to format values in the output. Null keeps the source's culture where the source carries one,
    /// otherwise the invariant culture. Formats that write no culture-dependent values reject a non-null value.
    /// </summary>
    public CultureInfo? Culture { get; set; }

    /// <summary>Optional observer for rendering and saving progress.</summary>
    public IProgress<OfficeProgress>? Progress { get; set; }

    /// <summary>
    /// Receives the report of a call that does not return it: <c>Save</c>, <c>SaveAs…</c> and async document conversions
    /// return the report and don't use this callback, while calls that return only their value, such as <c>ToWord</c>,
    /// <c>ToImages</c>, <c>ToImagesAsync</c>, <c>ToBytes</c> and <c>Load</c>, pass it here. It runs once for each such call, also when nothing was lost, and before a refused conversion
    /// throws. An exception thrown by the callback reaches the caller.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    private long? _maxOutputBytes;

    /// <summary>Maximum total encoded bytes one call may produce. Defaults to <see cref="DefaultMaxOutputBytes"/>.</summary>
    public long MaxOutputBytes { get => _maxOutputBytes ?? DefaultMaxOutputBytes; set => _maxOutputBytes = value; }

    /// <summary>Whether <see cref="MaxOutputBytes"/> was assigned, whatever the value.</summary>
    internal bool HasMaxOutputBytes => _maxOutputBytes.HasValue;

    /// <summary>
    /// Checks every setting, including nested options, and throws <see cref="ArgumentException"/> or
    /// <see cref="ArgumentOutOfRangeException"/> for the first invalid one. Entry points call this on their copy before any work;
    /// setters never validate.
    /// </summary>
    public void Validate() {
        if (!Enum.IsDefined(typeof(OfficeLossPolicy), LossPolicy)) throw new ArgumentOutOfRangeException(nameof(LossPolicy));
        if (!Enum.IsDefined(typeof(OfficeFileConflictPolicy), FileConflict)) throw new ArgumentOutOfRangeException(nameof(FileConflict));
        if (MaxOutputBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes), "The output byte limit must be positive.");
        ValidateCore();
    }

    /// <summary>Validates the settings a derived type adds. Called by <see cref="Validate"/> after the shared settings.</summary>
    protected abstract void ValidateCore();

    /// <summary>Creates an independent copy of a derived type's settings, including nested options. Never validates.</summary>
    protected abstract OfficeOutputOptions CloneCore();

    /// <summary>Copies the shared settings to <paramref name="target"/>. Derived <see cref="CloneCore"/> implementations call this.</summary>
    /// <remarks>
    /// Options of another type are a settings group inside this one, whose findings end up in the report of the whole operation,
    /// so their <see cref="OnReport"/> is cleared instead.
    /// </remarks>
    protected void CopyOutputOptionsTo(OfficeOutputOptions target) {
        if (target == null) throw new ArgumentNullException(nameof(target));
        target.LossPolicy = LossPolicy;
        target.FileConflict = FileConflict;
        target.Culture = Culture;
        target.Progress = Progress;
        target.OnReport = target.GetType() == GetType() ? OnReport : null;
        target._maxOutputBytes = _maxOutputBytes;
    }

    /// <summary>Rejects a culture on a format that writes no culture-dependent values.</summary>
    protected void RejectCulture(string format) {
        if (Culture != null) throw new ArgumentException(format + " output has no culture-dependent values, so Culture must stay null.", nameof(Culture));
    }

    /// <summary>
    /// Rejects the file and stream settings on a target that writes no local output, such as a remote document service
    /// whose own options pick the destination and decide what happens to unsupported content.
    /// </summary>
    protected void RejectLocalOutputSettings(string target) {
        if (FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException(target + " writes no local file, so FileConflict must stay Replace.", nameof(FileConflict));
        if (HasMaxOutputBytes)
            throw new ArgumentException(target + " writes no local output, so MaxOutputBytes must stay unset.", nameof(MaxOutputBytes));
        if (LossPolicy != OfficeLossPolicy.Report)
            throw new ArgumentException(target + " reports unsupported content through its fidelity policy, so LossPolicy must stay Report.", nameof(LossPolicy));
        if (Progress != null)
            throw new ArgumentException(target + " reports no progress, so Progress must stay null.", nameof(Progress));
        RejectCulture(target);
    }

    /// <summary>The independent copy an entry point works on.</summary>
    internal OfficeOutputOptions CloneOutputOptions() => CloneCore();
}
