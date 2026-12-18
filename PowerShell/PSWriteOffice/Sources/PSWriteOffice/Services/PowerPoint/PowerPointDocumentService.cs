using OfficeIMO;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services.PowerPoint;

/// <summary>Thin lifecycle adapters for PowerShell commands; native paths and encryption remain with OfficeIMO.</summary>
public static partial class PowerPointDocumentService {
    /// <summary>Creates a live presentation with explicit persistence and an associated path.</summary>
    public static PowerPointDocument CreateDocument(string filePath) =>
        PowerPointDocument.Create(Path.GetFullPath(filePath), new PowerPointCreateOptions { PersistenceMode = OfficeDocumentPersistenceMode.Explicit });

    /// <summary>Loads a presentation for explicit editing, preserving native source security.</summary>
    public static PowerPointDocument LoadDocument(string filePath, string? password = null) =>
        LoadDocument(filePath, password, readOnly: false);

    /// <summary>Loads a presentation with the requested access mode.</summary>
    public static PowerPointDocument LoadDocument(string filePath, bool readOnly) =>
        LoadDocument(filePath, password: null, readOnly);

    /// <summary>Loads through the native password and access policy without a separate decrypted-document registry.</summary>
    public static PowerPointDocument LoadDocument(string filePath, string? password, bool readOnly) =>
        LoadDocument(filePath, password, readOnly, loadOptions: null, untrusted: false);

    /// <summary>
    /// Loads with a copy of the caller's options and the command's access mode. Untrusted replaces the package policy with the
    /// engine's untrusted defaults; an omitted password keeps the one in the options.
    /// </summary>
    public static PowerPointDocument LoadDocument(string filePath, string? password, bool readOnly, PowerPointLoadOptions? loadOptions, bool untrusted) {
        var options = loadOptions?.Clone() ?? new PowerPointLoadOptions();
        if (password != null || loadOptions == null) options.Password = password;
        options.AccessMode = readOnly ? OfficeDocumentAccessMode.ReadOnly : OfficeDocumentAccessMode.ReadWrite;
        options.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
        if (untrusted) options.PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults;
        return PowerPointDocument.Load(Path.GetFullPath(filePath), options);
    }

    /// <summary>Returns the native document's associated destination.</summary>
    public static string? GetAssociatedPath(PowerPointDocument presentation) =>
        (presentation ?? throw new ArgumentNullException(nameof(presentation))).FilePath;

    /// <summary>Saves through the native owner without closing the document.</summary>
    public static void SaveDocument(PowerPointDocument presentation, bool show, string? password = null) =>
        SaveDocument(presentation, show, password, filePath: null);

    /// <summary>Saves to the associated or supplied path, retaining loaded encryption unless a password override is supplied.</summary>
    public static string SaveDocument(PowerPointDocument presentation, bool show, string? password, string? filePath) {
        EnsureExplicitPersistence(presentation);
        string? destination = filePath ?? presentation.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) throw new InvalidOperationException("Supply a destination path before saving the presentation.");
        destination = Path.GetFullPath(destination!);
        var options = new PowerPointSaveOptions();
        if (!string.IsNullOrEmpty(password)) options.Password = password;
        presentation.Save(destination, options);
        if (show) OfficeShow.Open(destination);
        return destination;
    }

    /// <summary>Closes a presentation, optionally performing an explicitly requested native save first.</summary>
    public static void CloseDocument(PowerPointDocument presentation, bool save, bool show, string? password = null) =>
        CloseDocument(presentation, save, show, password, filePath: null);

    /// <summary>Closes an explicitly persisted presentation after any requested save and show operation.</summary>
    public static void CloseDocument(PowerPointDocument presentation, bool save, bool show, string? password, string? filePath) {
        EnsureExplicitPersistence(presentation);
        string? destination = save || show ? SaveDocument(presentation, show: false, password, filePath) : null;
        presentation.Dispose();
        if (show && destination != null) OfficeShow.Open(destination);
    }

    private static void EnsureExplicitPersistence(PowerPointDocument presentation) {
        ArgumentNullException.ThrowIfNull(presentation);
        if (presentation.PersistenceMode != OfficeDocumentPersistenceMode.Explicit)
            throw new InvalidOperationException("Use OfficeDocumentPersistenceMode.Explicit before saving or closing a presentation through PSWriteOffice.");
    }
}
