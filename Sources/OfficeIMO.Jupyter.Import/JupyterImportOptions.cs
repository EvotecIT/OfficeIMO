namespace OfficeIMO.Jupyter.Import;

/// <summary>Controls resource limits and caller-selected inputs for notebook import.</summary>
[PowerForge.Fluent.Fluent]
public sealed class JupyterImportOptions {
    /// <summary>Resource limits for the individual input and the imported notebook.</summary>
    public JupyterLoadOptions Limits { get; set; } = JupyterLoadOptions.UntrustedDefaults;

    /// <summary>Language used for Jupytext comment markers. When omitted, the importer uses the script metadata or its default.</summary>
    public string? ScriptLanguage { get; set; }

    /// <summary>Optional caller-owned Jupyter companion for Jupytext. The import verifies cell alignment before using saved results.</summary>
    public JupyterDocument? PairedNotebook { get; set; }

    /// <summary>Exact notebook identifier when selecting a notebook from a Deepnote project.</summary>
    public string? DeepnoteNotebookId { get; set; }

    /// <summary>Receives the import report, with its diagnostics, once for each load.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal JupyterImportOptions Snapshot(JupyterImportFormat format) {
        ArgumentNullException.ThrowIfNull(Limits);
        if (!Enum.IsDefined(typeof(JupyterImportFormat), format)) throw new ArgumentOutOfRangeException(nameof(format));
        if (format != JupyterImportFormat.JupytextPercent && (ScriptLanguage != null || PairedNotebook != null)) {
            throw new ArgumentException("A script language and paired notebook require the Jupytext percent profile.");
        }
        if (format != JupyterImportFormat.Deepnote && DeepnoteNotebookId != null) {
            throw new ArgumentException("A Deepnote notebook ID requires the Deepnote profile.");
        }
        var copy = (JupyterImportOptions)MemberwiseClone();
        copy.Limits = Limits.Snapshot();
        return copy;
    }
}
