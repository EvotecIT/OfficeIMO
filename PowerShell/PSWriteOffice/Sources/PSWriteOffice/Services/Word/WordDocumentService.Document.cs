using System.Runtime.CompilerServices;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;

namespace PSWriteOffice.Services.Word;

/// <summary>Bridges DSL cmdlets with OfficeIMO.Word document operations.</summary>
public static partial class WordDocumentService
{
    private static readonly AsyncLocal<WeakReference<WordDocument>[]?> TrackedDocuments = new();
    private static readonly ConditionalWeakTable<WordDocument, DocumentAssociation> Associations = new();

    private sealed class DocumentAssociation {
        internal string Path { get; set; } = string.Empty;
        internal bool Encrypted { get; set; }
    }

    /// <summary>Creates an editable detached copy without modifying the template.</summary>
    public static WordDocument CreateFromTemplate(string templatePath) =>
        RegisterDocument(WordDocument.Create(new WordCreateOptions { Template = templatePath }));

    /// <summary>Loads an existing Word document.</summary>
    public static WordDocument LoadDocument(string filePath, bool readOnly, bool autoSave, string? password = null,
        WordLoadOptions? loadOptions = null, bool untrusted = false)
    {
        var resolvedPath = Path.GetFullPath(filePath);
        if (!File.Exists(resolvedPath))
        {
            throw new FileNotFoundException($"File {resolvedPath} doesn't exist.", resolvedPath);
        }

        var options = CreateLoadOptions(readOnly, autoSave, loadOptions, untrusted);
        if (password != null || loadOptions == null) options.Password = password;
        var document = RegisterDocument(WordDocument.Load(resolvedPath, options));
        UpdateSaveAssociation(document, resolvedPath, encrypted: options.Password != null);
        return document;
    }

    /// <summary>Creates a new Word document at the specified path.</summary>
    public static WordDocument CreateDocument(string filePath, bool autoSave)
    {
        return RegisterDocument(WordDocument.Create(Path.GetFullPath(filePath), new WordCreateOptions
        {
            PersistenceMode = autoSave ? OfficeDocumentPersistenceMode.SaveOnDispose : OfficeDocumentPersistenceMode.Explicit
        }));
    }

    /// <summary>Creates a new in-memory Word document without creating a package on disk.</summary>
    public static WordDocument CreateInMemoryDocument()
    {
        return RegisterDocument(WordDocument.Create());
    }

    /// <summary>Disposes the Word document.</summary>
    public static void CloseDocument(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);

        try
        {
            document.Dispose();
        }
        finally
        {
            Associations.Remove(document);
            UnregisterDocument(document);
        }
    }

    /// <summary>Saves the document, optionally to a new path, and closes it.</summary>
    public static void SaveDocument(WordDocument document, bool show, string? filePath, string? password = null)
    {
        var associatedPath = GetAssociatedPath(document);
        if (string.IsNullOrWhiteSpace(associatedPath) && string.IsNullOrWhiteSpace(filePath))
        {
            throw new InvalidOperationException("No file path provided.");
        }

        if (!string.IsNullOrWhiteSpace(filePath))
        {
            var targetPath = Path.GetFullPath(filePath!);
            if (!string.Equals(targetPath, associatedPath, StringComparison.OrdinalIgnoreCase))
            {
                SaveDocumentToPath(document, targetPath, false, password);
                CloseDocument(document);
                if (show)
                {
                    FileOpenService.Open(targetPath);
                }
                return;
            }
        }

        if (!string.IsNullOrEmpty(password))
        {
            var targetPath = associatedPath!;
            OfficeEncryptedPackageService.SaveWord(document, targetPath, password!, false);
        }
        else
        {
            if (IsEncryptedSource(document))
            {
                throw new InvalidOperationException("Provide -Password when saving a document loaded from an encrypted package.");
            }

            document.Save(associatedPath!, new WordSaveOptions { Password = null });
        }

        var savedPath = associatedPath ?? throw new InvalidOperationException("No saved file path was available.");
        CloseDocument(document);

        if (show)
        {
            FileOpenService.Open(savedPath);
        }
    }

    private static void SaveDocumentToPath(WordDocument document, string path, bool openWord, string? password)
    {
        if (!string.IsNullOrEmpty(password))
        {
            OfficeEncryptedPackageService.SaveWord(document, path, password!, openWord);
            return;
        }

        document.Save(path, new WordSaveOptions { Password = null });
    }

    /// <summary>
    /// Copies the caller's load options (secure package defaults when none are given) and applies the command's access mode.
    /// Untrusted replaces the package policy with the engine's untrusted defaults.
    /// </summary>
    private static WordLoadOptions CreateLoadOptions(bool readOnly, bool autoSave, WordLoadOptions? source = null, bool untrusted = false)
    {
        var options = source?.Clone() ?? new WordLoadOptions { PackageSecurity = OfficePackageSecurityOptions.SecureDefaults };
        options.AccessMode = readOnly ? OfficeDocumentAccessMode.ReadOnly : OfficeDocumentAccessMode.ReadWrite;
        options.PersistenceMode = autoSave ? OfficeDocumentPersistenceMode.SaveOnDispose : OfficeDocumentPersistenceMode.Explicit;
        if (untrusted) options.PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults;
        return options;
    }

    /// <summary>Returns the most recently tracked Word document for the current runspace.</summary>
    public static WordDocument? GetCurrentTrackedDocument()
    {
        var tracked = GetAliveTrackedDocuments();
        return tracked.Length == 0
            ? null
            : tracked[tracked.Length - 1];
    }

    /// <summary>Returns tracked Word documents for the current runspace.</summary>
    public static IReadOnlyList<WordDocument> GetTrackedDocuments()
    {
        return GetAliveTrackedDocuments();
    }

    internal static WordDocument RegisterDocument(WordDocument document)
    {
        var tracked = GetAliveTrackedDocuments();
        TrackedDocuments.Value = tracked
            .Where(existing => !ReferenceEquals(existing, document))
            .Append(document)
            .Select(item => new WeakReference<WordDocument>(item))
            .ToArray();
        return document;
    }

    private static void UnregisterDocument(WordDocument document) {
        TrackedDocuments.Value = GetAliveTrackedDocuments()
            .Where(existing => !ReferenceEquals(existing, document))
            .Select(item => new WeakReference<WordDocument>(item))
            .ToArray();
    }

    private static WordDocument[] GetAliveTrackedDocuments() {
        var alive = (TrackedDocuments.Value ?? Array.Empty<WeakReference<WordDocument>>())
            .Select(reference => reference.TryGetTarget(out var document) ? document : null)
            .Where(document => document != null && !document.IsDisposed)
            .Cast<WordDocument>()
            .ToArray();
        TrackedDocuments.Value = alive.Select(item => new WeakReference<WordDocument>(item)).ToArray();
        return alive;
    }

    internal static string? GetAssociatedPath(WordDocument document) =>
        Associations.TryGetValue(document, out var association) ? association.Path : document.FilePath;

    internal static bool IsEncryptedSource(WordDocument document) =>
        Associations.TryGetValue(document, out var association) && association.Encrypted;

    internal static void UpdateSaveAssociation(WordDocument document, string path, bool encrypted) {
        var association = Associations.GetValue(document, _ => new DocumentAssociation());
        association.Path = Path.GetFullPath(path);
        association.Encrypted = encrypted;
    }
}
