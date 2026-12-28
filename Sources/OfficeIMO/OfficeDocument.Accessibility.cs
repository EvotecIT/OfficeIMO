using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO;

public static partial class OfficeDocument {
    private static readonly string[] AccessibilityExtensions = {
        ".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot",
        ".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlt", ".xlsb",
        ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppt", ".pps", ".pot"
    };

    /// <summary>Returns whether <see cref="InspectAccessibility(string, OfficeAccessibilityOptions?, CancellationToken)"/> supports the file extension.</summary>
    public static bool SupportsAccessibility(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Array.IndexOf(AccessibilityExtensions, Path.GetExtension(path).ToLowerInvariant()) >= 0;
    }

    /// <summary>
    /// Inspects a Word, Excel or PowerPoint file against the built-in accessibility policy.
    /// Every format returns the same report, finding codes and severities, so one CI gate covers all three.
    /// </summary>
    /// <param name="path">The file to inspect. It opens read-only; legacy binary files are inspected through their loaded model.</param>
    /// <param name="options">Policy profile, and the password of an encrypted file.</param>
    /// <param name="cancellationToken">Cancels loading the file.</param>
#pragma warning disable RS0026 // The path and open-document overloads take different required inputs.
    public static OfficeAccessibilityReport InspectAccessibility(string path, OfficeAccessibilityOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) => InspectAccessibility(path, options, open: null, cancellationToken);

    /// <summary>Inspects a file that <paramref name="open"/> opens, for hosts that limit which folders may be read.</summary>
    internal static OfficeAccessibilityReport InspectAccessibility(string path, OfficeAccessibilityOptions? options, Func<string, FileStream>? open,
        CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options ??= new OfficeAccessibilityOptions();
        if (!File.Exists(path)) throw new FileNotFoundException("Document not found.", path);
        string extension = Path.GetExtension(path).ToLowerInvariant();
        using FileStream? source = open?.Invoke(path);
        using IDisposable model = LoadOfficeModelReadOnly(path, extension, options.Password, cancellationToken, source)
            ?? throw new NotSupportedException("Accessibility inspection supports Word, Excel and PowerPoint files, not '" + extension + "'.");
        cancellationToken.ThrowIfCancellationRequested();
        return InspectModel(model, options.Profile);
    }

    /// <summary>
    /// Inspects an open Word, Excel or PowerPoint document against the built-in accessibility policy without changing it.
    /// Other formats throw <see cref="NotSupportedException"/>.
    /// </summary>
    /// <param name="document">An open <see cref="WordDocument"/>, <see cref="ExcelDocument"/> or <see cref="PowerPointDocument"/>.</param>
    /// <param name="options">Policy profile. The password is not used for an open document.</param>
#pragma warning disable RS0026 // The path and open-document overloads take different required inputs.
    public static OfficeAccessibilityReport InspectAccessibility(IOfficeDocument document, OfficeAccessibilityOptions? options = null) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(document);
        return InspectModel(document, (options ?? new OfficeAccessibilityOptions()).Profile);
    }

    private static OfficeAccessibilityReport InspectModel(object document, OfficeAccessibilityPolicyProfile profile) => document switch {
        WordDocument word => word.InspectAccessibility(new WordAccessibilityOptions { Profile = profile }),
        ExcelDocument workbook => workbook.InspectAccessibility(ExcelAccessibilityOptions.ForProfile(profile)),
        PowerPointDocument presentation => presentation.InspectAccessibility(PowerPointAccessibilityOptions.ForProfile(profile)),
        _ => throw new NotSupportedException("Accessibility inspection supports WordDocument, ExcelDocument and PowerPointDocument, not " + document.GetType().Name + ".")
    };
}

/// <summary>Settings for <see cref="OfficeDocument.InspectAccessibility(string, OfficeAccessibilityOptions?, CancellationToken)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeAccessibilityOptions {
    /// <summary>Built-in policy profile. Strict turns structural warnings into errors and requires a document title.</summary>
    public OfficeAccessibilityPolicyProfile Profile { get; set; } = OfficeAccessibilityPolicyProfile.Default;

    /// <summary>Password used only while opening an encrypted file. It is never copied to the report.</summary>
    public string? Password { get; set; }
}
