using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Workflows;

/// <summary>One export of a Project report or table set: builds the model, checks loss and the size limit, then writes the bytes.</summary>
internal sealed class ProjectExportOutput<T> {
    private readonly string _target;
    private readonly long _items;
    private readonly IEnumerable<OfficeDiagnostic> _diagnostics;
    private readonly OfficeOutputOptions _options;
    private readonly Func<CancellationToken, T> _build;
    private readonly Func<T, byte[]> _encode;
    private readonly Stopwatch _timer = Stopwatch.StartNew();

    // Options are the validated copy of the call's settings.
    internal ProjectExportOutput(string target, long items, IEnumerable<OfficeDiagnostic> diagnostics, OfficeOutputOptions options,
        Func<CancellationToken, T> build, Func<T, byte[]> encode) {
        _target = target; _items = items; _diagnostics = diagnostics; _options = options; _build = build; _encode = encode;
    }

    internal T Create(out OfficeConversionReport report, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (_options.LossPolicy == OfficeLossPolicy.Fail) Report().ThrowIfLoss();
        T value = _build(token);
        report = Report();
        return value;
    }

    internal Task<OfficeConversionResult<T>> CreateAsync(CancellationToken token) => Task.Run(() => {
        T value = Create(out OfficeConversionReport report, token);
        return new OfficeConversionResult<T>(value, report);
    }, token);

    internal OfficeConversionReport Save(string path, CancellationToken token) {
        string fullPath = FullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, "options", fullPath);
        byte[] bytes = Encode(token);
        OfficeConversionFailures.Run(Report(fullPath), () => OfficeFileCommit.WriteAllBytes(fullPath, bytes, conflict));
        return Report(fullPath);
    }

    internal OfficeConversionReport Save(Stream stream, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(stream);
        byte[] bytes = Encode(token);
        OfficeConversionFailures.Run(Report(), () => OfficeStreamWriter.WriteAllBytes(stream, bytes));
        return Report();
    }

    internal async Task<OfficeConversionReport> SaveAsync(string path, CancellationToken token) {
        string fullPath = FullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, "options", fullPath);
        byte[] bytes = await Task.Run(() => Encode(token), token).ConfigureAwait(false);
        await OfficeConversionFailures.RunAsync(Report(fullPath),
            () => OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes, conflict, token)).ConfigureAwait(false);
        return Report(fullPath);
    }

    internal async Task<OfficeConversionReport> SaveAsync(Stream stream, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(stream);
        byte[] bytes = await Task.Run(() => Encode(token), token).ConfigureAwait(false);
        await OfficeConversionFailures.RunAsync(Report(), () => OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, token)).ConfigureAwait(false);
        return Report();
    }

    private byte[] Encode(CancellationToken token) {
        T value = Create(out _, token);
        byte[] bytes;
        try { bytes = _encode(value); }
        finally { (value as IDisposable)?.Dispose(); }
        token.ThrowIfCancellationRequested();
        if (bytes.LongLength > _options.MaxOutputBytes)
            throw new InvalidDataException("The " + _target + " output is " + bytes.LongLength.ToString(CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + _options.MaxOutputBytes.ToString(CultureInfo.InvariantCulture) + ") allows.");
        return bytes;
    }

    private static string FullPath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Path.GetFullPath(path);
    }

    private OfficeConversionReport Report(string? path = null) =>
        new OfficeConversionReport("Project", _target, path, _items, _timer.Elapsed, _diagnostics);
}
