using System.Diagnostics;

namespace OfficeIMO.Core.Internal;

/// <summary>Hands a finished report to the caller's <c>OnReport</c> callback for calls that return only their value.</summary>
internal static class OfficeReportDelivery {
    /// <summary>An operation that produces a value and its report.</summary>
    internal delegate T Operation<out T>(out OfficeConversionReport report);

    internal static T Run<T>(OfficeOutputOptions? options, Operation<T> operation) => Run(options?.OnReport, operation);

    /// <summary>
    /// Runs the operation and delivers its report once: before a refusal is rethrown, or before the value is returned. A value
    /// the caller can no longer receive because the callback threw is disposed.
    /// </summary>
    internal static T Run<T>(Action<OfficeConversionReport>? onReport, Operation<T> operation) {
        if (onReport == null) return operation(out _);
        T value;
        OfficeConversionReport report;
        try {
            value = operation(out report);
        } catch (OfficeConversionException refused) {
            onReport(refused.Report);
            throw;
        }
        try {
            onReport(report);
        } catch {
            (value as IDisposable)?.Dispose();
            throw;
        }
        return value;
    }

    /// <summary>Delivers the report of a writer that keeps everything the document holds, such as a text form.</summary>
    internal static T Complete<T>(OfficeOutputOptions? options, string format, Func<T> write) =>
        Run(options, (out OfficeConversionReport report) => {
            var saved = new OfficeSaveReport(format);
            T value = write();
            report = saved.ToStream(format, 1);
            return value;
        });

    /// <inheritdoc cref="Complete{T}"/>
    internal static void Complete(OfficeOutputOptions? options, string format, Action write) =>
        Complete(options, format, () => {
            write();
            return true;
        });

    /// <summary>Saves to memory and delivers the report the save returns, for <c>ToBytes</c> calls that set a callback.</summary>
    internal static byte[] Bytes(Action<OfficeConversionReport> onReport, Func<Stream, OfficeConversionReport> save) =>
        Run(onReport, (out OfficeConversionReport report) => {
            using var output = new MemoryStream();
            report = save(output);
            return output.ToArray();
        });

    /// <summary>Runs a load and delivers its report. A loaded document the caller cannot receive is discarded without being saved.</summary>
    internal static T Load<T>(Action<OfficeConversionReport>? onReport, Func<T> load,
        Func<T, TimeSpan, OfficeConversionReport> report, Action<T> discard) {
        if (onReport == null) return load();
        var timer = Stopwatch.StartNew();
        T value;
        try {
            value = load();
        } catch (OfficeConversionException refused) {
            onReport(refused.Report);
            throw;
        }
        return Deliver(onReport, value, timer.Elapsed, report, discard);
    }

    /// <inheritdoc cref="Load{T}"/>
    internal static async Task<T> LoadAsync<T>(Action<OfficeConversionReport>? onReport, Func<Task<T>> load,
        Func<T, TimeSpan, OfficeConversionReport> report, Action<T> discard) {
        if (onReport == null) return await load().ConfigureAwait(false);
        var timer = Stopwatch.StartNew();
        T value;
        try {
            value = await load().ConfigureAwait(false);
        } catch (OfficeConversionException refused) {
            onReport(refused.Report);
            throw;
        }
        return Deliver(onReport, value, timer.Elapsed, report, discard);
    }

    /// <summary>Translates parser errors inside the read boundary, leaving callback exceptions untouched.</summary>
    internal static T LoadDocument<T>(string format, Action<OfficeConversionReport>? onReport, Func<T> read,
        Func<T, IEnumerable<OfficeDiagnostic>>? diagnostics = null) {
        if (onReport == null) return OfficeInvalidFile.Read(format, read);
        return LoadValue(format, onReport, () => OfficeInvalidFile.Read(format, read), diagnostics);
    }

    /// <summary>Delivers an input report without translating errors from a text parser or a format-specific reader.</summary>
    internal static T LoadValue<T>(string format, Action<OfficeConversionReport>? onReport, Func<T> read,
        Func<T, IEnumerable<OfficeDiagnostic>>? diagnostics = null) {
        if (onReport == null) return read();
        return Load(onReport, read,
            (value, elapsed) => LoadReport(format, value, elapsed, diagnostics), static value => (value as IDisposable)?.Dispose());
    }

    /// <inheritdoc cref="LoadDocument{T}"/>
    internal static Task<T> LoadDocumentAsync<T>(string format, Action<OfficeConversionReport>? onReport, Func<Task<T>> read,
        Func<T, IEnumerable<OfficeDiagnostic>>? diagnostics = null) {
        if (onReport == null) return OfficeInvalidFile.ReadAsync(format, read);
        return LoadValueAsync(format, onReport, () => OfficeInvalidFile.ReadAsync(format, read), diagnostics);
    }

    /// <inheritdoc cref="LoadValue{T}"/>
    internal static Task<T> LoadValueAsync<T>(string format, Action<OfficeConversionReport>? onReport, Func<Task<T>> read,
        Func<T, IEnumerable<OfficeDiagnostic>>? diagnostics = null) {
        if (onReport == null) return read();
        return LoadAsync(onReport, read,
            (value, elapsed) => LoadReport(format, value, elapsed, diagnostics), static value => (value as IDisposable)?.Dispose());
    }

    private static OfficeConversionReport LoadReport<T>(string format, T value, TimeSpan elapsed,
        Func<T, IEnumerable<OfficeDiagnostic>>? diagnostics) =>
        new(format, format, itemsWritten: 1, elapsed: elapsed, diagnostics: diagnostics?.Invoke(value));

    private static T Deliver<T>(Action<OfficeConversionReport> onReport, T value, TimeSpan elapsed,
        Func<T, TimeSpan, OfficeConversionReport> report, Action<T> discard) {
        try {
            onReport(report(value, elapsed));
        } catch {
            discard(value);
            throw;
        }
        return value;
    }
}
