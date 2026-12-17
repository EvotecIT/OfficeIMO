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

    /// <summary>Returns whether <see cref="InspectAccessibility(object, OfficeAccessibilityOptions?, CancellationToken)"/> supports the file extension.</summary>
    public static bool SupportsAccessibility(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Array.IndexOf(AccessibilityExtensions, Path.GetExtension(path).ToLowerInvariant()) >= 0;
    }

    /// <summary>
    /// Inspects a Word, Excel or PowerPoint file or open model against the built-in accessibility policy.
    /// Every format returns the same report, finding codes and severities, so one CI gate covers all three.
    /// </summary>
    /// <param name="document">A file path, or an open <see cref="WordDocument"/>, <see cref="ExcelDocument"/> or <see cref="PowerPointDocument"/>.
    /// Paths open read-only; legacy binary files are inspected through their loaded model. Open models are not changed.</param>
    /// <param name="options">Policy profile, and the password of an encrypted file. The password applies only to a path.</param>
    /// <param name="cancellationToken">Cancels loading a path input.</param>
    public static OfficeAccessibilityReport InspectAccessibility(object document, OfficeAccessibilityOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        options ??= new OfficeAccessibilityOptions();
        if (document is not string path) return InspectModel(document, options.Profile);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        if (!File.Exists(path)) throw new FileNotFoundException("Document not found.", path);
        string extension = Path.GetExtension(path).ToLowerInvariant();
        using IDisposable model = LoadOfficeModelReadOnly(path, extension, options.Password, cancellationToken)
            ?? throw new NotSupportedException("Accessibility inspection supports Word, Excel and PowerPoint files, not '" + extension + "'.");
        cancellationToken.ThrowIfCancellationRequested();
        return InspectModel(model, options.Profile);
    }

    private static OfficeAccessibilityReport InspectModel(object document, OfficeAccessibilityPolicyProfile profile) => document switch {
        WordDocument word => word.InspectAccessibility(new WordAccessibilityOptions { Profile = profile }),
        ExcelDocument workbook => workbook.InspectAccessibility(ExcelAccessibilityOptions.ForProfile(profile)),
        PowerPointDocument presentation => presentation.InspectAccessibility(PowerPointAccessibilityOptions.ForProfile(profile)),
        _ => throw new NotSupportedException("Accessibility inspection supports WordDocument, ExcelDocument and PowerPointDocument, not " + document.GetType().Name + ".")
    };
}

/// <summary>Settings for <see cref="OfficeDocument.InspectAccessibility(object, OfficeAccessibilityOptions?, CancellationToken)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeAccessibilityOptions {
    /// <summary>Built-in policy profile. Strict turns structural warnings into errors and requires a document title.</summary>
    public OfficeAccessibilityPolicyProfile Profile { get; set; } = OfficeAccessibilityPolicyProfile.Default;

    /// <summary>Password used only while opening an encrypted file. It is never copied to the report.</summary>
    public string? Password { get; set; }
}
