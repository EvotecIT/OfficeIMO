namespace OfficeIMO.Jupyter.PowerShell;

/// <summary>Runs notebook cells for one session and reports each cell's outputs and completion in order.</summary>
internal interface IPowerShellJupyterWorker : IDisposable {
    bool IsOpen { get; }

    string Version { get; }

    /// <summary>Starts one cell. Frames for the cell follow through <see cref="ReadAsync"/> until a completion frame.</summary>
    Task SendAsync(string source, int executionCount, int outputCharactersLimit, int outputRecordsLimit, CancellationToken cancellationToken);

    /// <summary>Returns the next frame of the active cell. A lost worker throws <see cref="PowerShellJupyterConnectionException"/>.</summary>
    Task<PowerShellJupyterFrame> ReadAsync();

    /// <summary>Closes the worker when the token is canceled, which ends any pending read.</summary>
    CancellationTokenRegistration InterruptWhenCanceled(CancellationToken token);
}

internal enum PowerShellJupyterFrameKind {
    Output,
    Truncated,
    Complete
}

/// <summary>One cell update: an output, a truncation notice or the cell's completion.</summary>
internal readonly struct PowerShellJupyterFrame {
    private PowerShellJupyterFrame(PowerShellJupyterFrameKind kind, JupyterOutput? output, bool failed, bool truncated) {
        Kind = kind;
        Output = output;
        Failed = failed;
        Truncated = truncated;
    }

    internal PowerShellJupyterFrameKind Kind { get; }

    internal JupyterOutput? Output { get; }

    internal bool Failed { get; }

    internal bool Truncated { get; }

    internal static PowerShellJupyterFrame ForOutput(JupyterOutput output) =>
        new(PowerShellJupyterFrameKind.Output, output, false, false);

    internal static PowerShellJupyterFrame TruncationNotice => new(PowerShellJupyterFrameKind.Truncated, null, false, true);

    internal static PowerShellJupyterFrame Completed(bool failed, bool truncated) =>
        new(PowerShellJupyterFrameKind.Complete, null, failed, truncated);
}

/// <summary>The worker stopped, closed or sent a frame the session cannot use.</summary>
internal sealed class PowerShellJupyterConnectionException : IOException {
    internal PowerShellJupyterConnectionException(string message, Exception? innerException = null) : base(message, innerException) { }
}
