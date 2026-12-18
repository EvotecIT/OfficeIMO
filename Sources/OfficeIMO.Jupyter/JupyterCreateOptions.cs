namespace OfficeIMO.Jupyter;

/// <summary>Options for <see cref="JupyterDocument.Create(JupyterCreateOptions?)"/>: the kernel a new notebook runs with.</summary>
/// <remarks>
/// When <see cref="KernelName"/> or <see cref="Language"/> is set, the notebook gets <c>kernelspec</c> and
/// <c>language_info</c> metadata, so Jupyter opens it with that kernel instead of asking for one.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class JupyterCreateOptions {
    /// <summary>The kernel name, such as <c>python3</c>, or <see langword="null"/> for none.</summary>
    public string? KernelName { get; set; }

    /// <summary>The name shown for the kernel, such as <c>Python 3</c>, or <see langword="null"/> to use <see cref="KernelName"/>.</summary>
    public string? KernelDisplayName { get; set; }

    /// <summary>The programming language, such as <c>python</c>, or <see langword="null"/> for none.</summary>
    public string? Language { get; set; }
}
