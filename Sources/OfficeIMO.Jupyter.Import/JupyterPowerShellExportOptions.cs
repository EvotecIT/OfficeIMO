namespace OfficeIMO.Jupyter.Import;

/// <summary>Controls how a notebook is written as a PowerShell script.</summary>
/// <remarks>
/// The script holds the stored cell text, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/>
/// must stay null. A script can also never be larger than the 64 MiB the importer reads back.
/// </remarks>
public sealed class JupyterPowerShellExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy.</summary>
    public JupyterPowerShellExportOptions Clone() => (JupyterPowerShellExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new JupyterPowerShellExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PowerShell script");
        if (Progress != null) throw new ArgumentException("Jupyter to PowerShell reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static JupyterPowerShellExportOptions CreateEffective(JupyterPowerShellExportOptions? options) {
        JupyterPowerShellExportOptions effective = options?.Clone() ?? new JupyterPowerShellExportOptions();
        effective.Validate();
        return effective;
    }
}
