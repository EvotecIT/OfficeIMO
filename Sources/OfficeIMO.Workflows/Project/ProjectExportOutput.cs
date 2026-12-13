using System.Diagnostics;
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
        T value = OfficeConversionOutput.Complete(_build(_diagnostics, token), Report(), _options, out report);
        // Text is complete here; documents have a size only once they are encoded.
        if (value is string text) OfficeConversionOutput.CompleteText(text, report, _options, null, out _);
        return value;
    }

    internal Task<OfficeConversionResult<T>> CreateAsync(CancellationToken token) => Task.Run(() => {
        T value = Create(out OfficeConversionReport report, token);
        return new OfficeConversionResult<T>(value, report);
    }, token);

    internal OfficeConversionReport Save(string path, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        byte[] bytes = Encode(token);
        return OfficeConversionOutput.Save(Report(), path, bytes, _options, token);
    }

    internal OfficeConversionReport Save(Stream stream, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(stream);
        byte[] bytes = Encode(token);
        return OfficeConversionOutput.Save(Report(), stream, bytes, _options, token);
    }

    internal async Task<OfficeConversionReport> SaveAsync(string path, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        byte[] bytes = await Task.Run(() => Encode(token), token).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(Report(), path, bytes, _options, token).ConfigureAwait(false);
    }

    internal async Task<OfficeConversionReport> SaveAsync(Stream stream, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(stream);
        byte[] bytes = await Task.Run(() => Encode(token), token).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(Report(), stream, bytes, _options, token).ConfigureAwait(false);
    }

    private byte[] Encode(CancellationToken token) {
        T value = Create(out _, token);
        byte[] bytes;
        try { bytes = _encode(value); }
        finally { (value as IDisposable)?.Dispose(); }
        token.ThrowIfCancellationRequested();
        return bytes;
    }

    private OfficeConversionReport Report() =>
        new OfficeConversionReport("Project", _target, null, _items, _timer.Elapsed, _diagnostics);
}
