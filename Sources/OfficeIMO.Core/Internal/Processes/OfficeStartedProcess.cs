namespace OfficeIMO.Processes.Internal;

/// <summary>Owns a started process and its redirected readers.</summary>
internal sealed class OfficeStartedProcess : IDisposable {
    private bool _disposed;

    internal OfficeStartedProcess(System.Diagnostics.Process process, TextReader standardOutput, TextReader standardError) {
        Process = process;
        StandardOutput = standardOutput;
        StandardError = standardError;
    }

    internal System.Diagnostics.Process Process { get; }

    internal TextReader StandardOutput { get; }

    internal TextReader StandardError { get; }

    internal void CloseRedirectedStreams() {
        try { StandardOutput.Dispose(); } catch (ObjectDisposedException) { }
        try { StandardError.Dispose(); } catch (ObjectDisposedException) { }
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        CloseRedirectedStreams();
        Process.Dispose();
    }
}
