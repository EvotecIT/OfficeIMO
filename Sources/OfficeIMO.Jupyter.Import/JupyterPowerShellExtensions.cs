using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter.Import;

/// <summary>Converts PowerShell and Markdown notebook cells into a static PowerShell script.</summary>
/// <remarks>Import the generated script with <see cref="JupyterImportFormat.PowerShellScript"/> to recover the supported cells.
/// Conversion reads saved source and never invokes PowerShell.</remarks>
public static class JupyterPowerShellExtensions {
    /// <summary>Returns the script text. Omissions and approximations go to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
    public static string ToPowerShell(this JupyterDocument notebook, JupyterPowerShellExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            OfficeConversionResult<string> converted = JupyterPowerShellScript.Convert(notebook, options, cancellationToken);
            report = converted.Report;
            return converted.Value;
        });

    /// <summary>Asynchronously returns the script text with its omissions and approximations.</summary>
    public static Task<OfficeConversionResult<string>> ToPowerShellAsync(this JupyterDocument notebook,
        JupyterPowerShellExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        return Task.Run(() => JupyterPowerShellScript.Convert(notebook, options, cancellationToken), cancellationToken);
    }

    /// <summary>Writes a UTF-8 PowerShell script with a byte-order mark and publishes it atomically.</summary>
    public static OfficeConversionReport SaveAsPowerShell(this JupyterDocument notebook, string path,
        JupyterPowerShellExportOptions? options = null, CancellationToken cancellationToken = default) =>
        JupyterPowerShellScript.Save(notebook, path, options, cancellationToken);

    /// <summary>Writes a UTF-8 PowerShell script with a byte-order mark and leaves the stream open.</summary>
    /// <remarks>A seekable destination is replaced and rewound.</remarks>
    public static OfficeConversionReport SaveAsPowerShell(this JupyterDocument notebook, Stream stream,
        JupyterPowerShellExportOptions? options = null, CancellationToken cancellationToken = default) =>
        JupyterPowerShellScript.Save(notebook, stream, options, cancellationToken);

    /// <summary>Asynchronously writes and publishes a UTF-8 PowerShell script with a byte-order mark.</summary>
    public static Task<OfficeConversionReport> SaveAsPowerShellAsync(this JupyterDocument notebook, string path,
        JupyterPowerShellExportOptions? options = null, CancellationToken cancellationToken = default) =>
        JupyterPowerShellScript.SaveAsync(notebook, path, options, cancellationToken);

    /// <summary>Asynchronously writes a UTF-8 PowerShell script with a byte-order mark and leaves the stream open.</summary>
    /// <remarks>A seekable destination is replaced and rewound.</remarks>
    public static Task<OfficeConversionReport> SaveAsPowerShellAsync(this JupyterDocument notebook, Stream stream,
        JupyterPowerShellExportOptions? options = null, CancellationToken cancellationToken = default) =>
        JupyterPowerShellScript.SaveAsync(notebook, stream, options, cancellationToken);
}
