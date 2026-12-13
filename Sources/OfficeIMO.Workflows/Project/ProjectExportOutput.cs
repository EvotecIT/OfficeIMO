using System.Diagnostics;
using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Workflows;

/// <summary>One export of a Project report or table set: builds the model, checks loss and the size limit, then writes the bytes.</summary>
internal sealed class ProjectExportOutput<T> {
    private readonly string _target;
    private readonly long _items;
    private readonly List<OfficeDiagnostic> _diagnostics;
    private readonly OfficeOutputOptions _options;
    private readonly Func<ICollection<OfficeDiagnostic>, CancellationToken, T> _build;
    private readonly Func<T, byte[]> _encode;
    private readonly Stopwatch _timer = Stopwatch.StartNew();

    // Options are the validated copy of the call's settings. The build adds what it finds while rendering to the collection it receives.
    internal ProjectExportOutput(string target, long items, IEnumerable<OfficeDiagnostic> diagnostics, OfficeOutputOptions options,
        Func<ICollection<OfficeDiagnostic>, CancellationToken, T> build, Func<T, byte[]> encode) {
        _target = target; _items = items; _diagnostics = diagnostics.ToList(); _options = options; _build = build; _encode = encode;
    }

    internal T Create(out OfficeConversionReport report, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (_options.LossPolicy == OfficeLossPolicy.Fail) Report().ThrowIfLoss();
        T value = _build(_diagnostics, token);
        try {
            report = Report();
            if (_options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            // Text is complete here; documents have a size only once they are encoded.
            if (value is string text) CheckSize(Encoding.UTF8.GetByteCount(text));
            return value;
        } catch { (value as IDisposable)?.Dispose(); throw; }
    }

    internal Task<OfficeConversionResult<T>> CreateAsync(CancellationToken token) => Task.Run(() => {
        T value = Create(out OfficeConversionReport report, token);
        return new OfficeConversionResult<T>(value, report);
    }, token);

    internal OfficeConversionReport Save(string path, CancellationToken token) {
        string fullPath = FullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, "options", fullPath);
        byte[] bytes = Encode(token);
        OfficeConversionFailures.Run(Report(fullPath), () => OfficeFileCommit.Write(fullPath,
            stream => OfficeStreamWriter.CopyBytes(stream, bytes, token), token, conflict));
        return Report(fullPath);
    }

    internal OfficeConversionReport Save(Stream stream, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(stream);
        byte[] bytes = Encode(token);
        OfficeConversionFailures.Run(Report(), () => OfficeStreamWriter.WriteAllBytesWithCancellation(stream, bytes, token));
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
        CheckSize(bytes.LongLength);
        return bytes;
    }

    private void CheckSize(long length) {
        if (length > _options.MaxOutputBytes)
            throw new InvalidDataException("The " + _target + " output is " + length.ToString(CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + _options.MaxOutputBytes.ToString(CultureInfo.InvariantCulture) + ") allows.");
    }

    private static string FullPath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Path.GetFullPath(path);
    }

    private OfficeConversionReport Report(string? path = null) =>
        new OfficeConversionReport("Project", _target, path, _items, _timer.Elapsed, _diagnostics);
}
