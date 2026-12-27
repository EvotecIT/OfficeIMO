using System.Globalization;

namespace OfficeIMO;

/// <summary>
/// Settings every export, conversion, render and save shares: loss handling, what happens to an existing file,
/// the formatting culture, progress reporting and the output size limit.
/// </summary>
/// <remarks>
/// Every public options type that controls an export, conversion, render or save derives from this type, directly or
/// through <see cref="OfficeIMO.OfficeImageExportOptions"/>. A format that has no use for a member yet still carries it;
/// its validation rejects a value it cannot honour instead of ignoring it. Entry points work on a copy and validate
/// the copy, so a call never changes the caller's instance.
/// <para>
/// Canceling a save before its destination changes leaves the old file or stream content untouched. Once a stream that can
/// seek has started to change, the save finishes, so it never holds a cut-off document; a stream that can't seek, such as a
/// network response, stops where it is.
/// </para>
/// </remarks>
[PowerForge.Fluent.Fluent]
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
    /// This covers the binary Word (.doc), Excel (.xls and .xlsb) and PowerPoint (.ppt) writers too: under
    /// <see cref="OfficeLossPolicy.Fail"/> content they can't hold refuses the save with <see cref="OfficeConversionException"/>,
    /// listing all of it, before anything is written; under <see cref="OfficeLossPolicy.Report"/> they leave that content out,
    /// write the file and report what they left out. Only content no valid file of that format can hold, such as more rows
    /// than the format allows, refuses the save under either policy.
    ///
    /// Many writers start with <see cref="OfficeLossPolicy.Fail"/>. For mail there is one difference between that default and
    /// setting <see cref="OfficeLossPolicy.Fail"/> yourself: by default a DKIM, DomainKeys or ARC signature that no longer
    /// matches the message is removed with a warning, because nearly every received message has one and writing the message
    /// again always breaks it. When you set <see cref="OfficeLossPolicy.Fail"/>, such a message is refused.
    /// </remarks>
    public OfficeLossPolicy LossPolicy { get => _lossPolicy ?? _defaultLossPolicy; set => _lossPolicy = value; }

    private OfficeLossPolicy? _lossPolicy;
    private OfficeLossPolicy _defaultLossPolicy;

    /// <summary>Whether the caller set <see cref="LossPolicy"/>, instead of leaving the default.</summary>
    internal bool HasLossPolicy => _lossPolicy.HasValue;

    /// <summary>Sets the policy that counts until the caller sets one.</summary>
    internal void UseDefaultLossPolicy(OfficeLossPolicy policy) => _defaultLossPolicy = policy;

    /// <summary>Hands the policy to the options of another writer, with the knowledge whether the caller set it.</summary>
    internal void CopyLossPolicyTo(OfficeOutputOptions target) {
        target._lossPolicy = _lossPolicy;
        target._defaultLossPolicy = _defaultLossPolicy;
    }

    /// <summary>What a path save does when the destination file already exists. Defaults to <see cref="OfficeFileConflictPolicy.Replace"/>.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Replace;

    /// <summary>
    /// Culture used to format values in the output. Null keeps the source's culture where the source carries one,
    /// otherwise the invariant culture. Formats that write no culture-dependent values reject a non-null value.
    /// </summary>
    [PowerForge.Fluent.NoFluent]
    public CultureInfo? Culture { get; set; }

    /// <summary>Optional observer for rendering and saving progress.</summary>
    public IProgress<OfficeProgress>? Progress { get; set; }

    /// <summary>
    /// Receives the report of a call that returns only its value, such as <c>ToWord</c>, <c>ToImages</c>, <c>ToBytes</c>
    /// and <c>Load</c>. It runs once per call, even when nothing was lost, and before a refused conversion throws.
    /// An exception thrown by the callback reaches the caller. Saves and async document conversions such as
    /// <c>ToImagesAsync</c> return their reports directly and leave this callback unused.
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
        if (!Internal.OfficeRuntimeCompatibility.IsDefined(LossPolicy)) throw new ArgumentOutOfRangeException(nameof(LossPolicy));
        if (!Internal.OfficeRuntimeCompatibility.IsDefined(FileConflict)) throw new ArgumentOutOfRangeException(nameof(FileConflict));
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
        CopyLossPolicyTo(target);
        target.FileConflict = FileConflict;
        target.Culture = Culture is { IsReadOnly: false } ? (System.Globalization.CultureInfo)Culture.Clone() : Culture;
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
    /// whose own options pick the destination. <see cref="LossPolicy"/> is left to the target.
    /// </summary>
    protected void RejectLocalOutputSettings(string target) {
        if (FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException(target + " writes no local file, so FileConflict must stay Replace.", nameof(FileConflict));
        if (HasMaxOutputBytes)
            throw new ArgumentException(target + " writes no local output, so MaxOutputBytes must stay unset.", nameof(MaxOutputBytes));
        if (Progress != null)
            throw new ArgumentException(target + " reports no progress, so Progress must stay null.", nameof(Progress));
        RejectCulture(target);
    }

    /// <summary>The independent copy an entry point works on.</summary>
    internal OfficeOutputOptions CloneOutputOptions() => CloneCore();
}
