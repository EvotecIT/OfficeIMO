using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Data;

/// <summary>
/// One email-data file or directory whose type is not known in advance: a message, calendar, contact file, mailbox store or
/// Offline Address Book. <see cref="Open(string, EmailDataOpenOptions?, CancellationToken)"/> detects the type and sets the matching property.
/// </summary>
public sealed partial class EmailDataArtifact : IDisposable {
    private const int ContentLinePrefixBytes = 4096;
    private readonly IDisposable? _ownedResource;
    private bool _disposed;

    private EmailDataArtifact(string sourcePath, EmailDocument email, EmailLoadReport? report) {
        SourcePath = sourcePath;
        Kind = EmailDataArtifactKind.EmailDocument;
        Email = email;
        EmailReport = report;
        _ownedResource = email;
    }

    private EmailDataArtifact(string sourcePath, IcsDocument calendar) {
        SourcePath = sourcePath;
        Kind = EmailDataArtifactKind.Calendar;
        Calendar = calendar;
    }

    private EmailDataArtifact(string sourcePath, VCardDocument contact) {
        SourcePath = sourcePath;
        Kind = EmailDataArtifactKind.Contact;
        Contact = contact;
    }

    private EmailDataArtifact(string sourcePath, EmailStore store) {
        SourcePath = sourcePath;
        Kind = EmailDataArtifactKind.Store;
        Store = store;
        _ownedResource = store;
    }

    private EmailDataArtifact(string sourcePath, OfflineAddressBook addressBook) {
        SourcePath = sourcePath;
        Kind = EmailDataArtifactKind.OfflineAddressBook;
        AddressBook = addressBook;
        _ownedResource = addressBook;
    }

    /// <summary>Full path of the opened file or directory.</summary>
    public string SourcePath { get; }
    /// <summary>What the file or directory holds, which says which of the following properties is set.</summary>
    public EmailDataArtifactKind Kind { get; }
    /// <summary>Loaded message, when <see cref="Kind"/> is <see cref="EmailDataArtifactKind.EmailDocument"/>.</summary>
    public EmailDocument? Email { get; }
    /// <summary>What loading <see cref="Email"/> found and could not keep.</summary>
    public EmailLoadReport? EmailReport { get; }
    /// <summary>Parsed iCalendar document.</summary>
    public IcsDocument? Calendar { get; }
    /// <summary>Parsed vCard document.</summary>
    public VCardDocument? Contact { get; }
    /// <summary>Open mailbox store.</summary>
    public EmailStore? Store { get; }
    /// <summary>Open Offline Address Book.</summary>
    public OfflineAddressBook? AddressBook { get; }

    /// <summary>Closes the store or address book, or releases the temporary attachment content of the message.</summary>
    public void Dispose() {
        if (_disposed) return;
        _ownedResource?.Dispose();
        _disposed = true;
    }

    /// <summary>Opens a supported file or directory with the existing artifact owner's bounded policy.</summary>
    public static EmailDataArtifact Open(string path, EmailDataOpenOptions? options = null,
        CancellationToken cancellationToken = default) => Open(path, options, open: null, cancellationToken);

    /// <summary>Opens an artifact. A host that limits which folders may be read supplies <paramref name="open"/>, which opens the file of the artifact.</summary>
    internal static EmailDataArtifact Open(string path, EmailDataOpenOptions? options, Func<string, FileStream>? open,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath) && !Directory.Exists(fullPath))
            throw new FileNotFoundException("The email-data artifact does not exist.", fullPath);

        EmailDataOpenOptions effective = (options ?? EmailDataOpenOptions.Defaults).Validated();
        if (effective.ExpectedKind.HasValue)
            return OpenExpected(fullPath, effective.ExpectedKind.Value, effective, open, cancellationToken);

        if (Directory.Exists(fullPath))
            return OpenDirectory(fullPath, effective, open, cancellationToken);

        EmailStoreFormat storeFormat = EmailStore.DetectFormat(fullPath, open);
        if (storeFormat != EmailStoreFormat.Unknown)
            return OpenStore(fullPath, effective, open, cancellationToken);

        if (string.Equals(Path.GetExtension(fullPath), ".oab", StringComparison.OrdinalIgnoreCase))
            return OpenAddressBook(fullPath, effective, open, cancellationToken);

        EmailDataArtifactKind contentLineKind = DetectContentLineKind(fullPath, open, cancellationToken);
        if (contentLineKind == EmailDataArtifactKind.Calendar ||
            string.Equals(Path.GetExtension(fullPath), ".ics", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Path.GetExtension(fullPath), ".ical", StringComparison.OrdinalIgnoreCase))
            return OpenCalendar(fullPath, effective, open, cancellationToken);
        if (contentLineKind == EmailDataArtifactKind.Contact ||
            string.Equals(Path.GetExtension(fullPath), ".vcf", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(Path.GetExtension(fullPath), ".vcard", StringComparison.OrdinalIgnoreCase))
            return OpenContact(fullPath, effective, open, cancellationToken);

        return OpenEmail(fullPath, effective, open, cancellationToken);
    }

    private static EmailDataArtifact OpenDirectory(string path, EmailDataOpenOptions options,
        Func<string, FileStream>? open, CancellationToken cancellationToken) {
        OabDiscoveryResult discovery;
        try {
            discovery = OabFileDiscovery.Discover(path, options.AddressBook.Validated(), cancellationToken, open);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.OfflineAddressBook &&
            string.Equals(
                exception.LimitName,
                nameof(OfflineAddressBookReaderOptions.MaxDirectoryEntries),
                StringComparison.Ordinal)) {
            EmailDataArtifact boundedStore = OpenStore(path, options, open, cancellationToken);
            if (boundedStore.Store!.EnumerateItems().Any()) return boundedStore;
            boundedStore.Dispose();
            throw;
        }
        if (discovery.Files.Any(static file => file.CanEnumerateEntries))
            return OpenAddressBook(path, options, open, cancellationToken);
        EmailDataArtifact store = OpenStore(path, options, open, cancellationToken);
        if (discovery.Files.Count == 0 || store.Store!.EnumerateItems().Any()) {
            return store;
        }
        store.Dispose();
        throw new NotSupportedException(
            "The directory contains OAB components, but none is a supported version 4 Full Details file.");
    }

    private static EmailDataArtifact OpenExpected(string path, EmailDataArtifactKind kind,
        EmailDataOpenOptions options, Func<string, FileStream>? open, CancellationToken cancellationToken) {
        switch (kind) {
            case EmailDataArtifactKind.EmailDocument:
                return OpenEmail(path, options, open, cancellationToken);
            case EmailDataArtifactKind.Calendar:
                return OpenCalendar(path, options, open, cancellationToken);
            case EmailDataArtifactKind.Contact:
                return OpenContact(path, options, open, cancellationToken);
            case EmailDataArtifactKind.Store:
                return OpenStore(path, options, open, cancellationToken);
            case EmailDataArtifactKind.OfflineAddressBook:
                return OpenAddressBook(path, options, open, cancellationToken);
            default:
                throw new ArgumentOutOfRangeException(nameof(kind));
        }
    }

    private static EmailDataArtifact OpenEmail(string path, EmailDataOpenOptions options,
        Func<string, FileStream>? open, CancellationToken cancellationToken) {
        if (Directory.Exists(path))
            throw new InvalidDataException("An individual email artifact must be a file.");
        EmailLoadOptions loadOptions = options.Email.Validated();
        var reader = new EmailDocumentReader(loadOptions);
        EmailReadResult result;
        using (FileStream stream = (open ?? File.OpenRead)(path)) {
            result = reader.ReadDocument(stream, loadOptions.ContentStorage, path, cancellationToken);
        }
        if (result.Document.Format != EmailFileFormat.Unknown) {
            var report = new EmailLoadReport(result);
            var artifact = new EmailDataArtifact(path, EmailDocument.TakeOver(result, path), report);
            try {
                loadOptions.OnReport?.Invoke(report);
            } catch {
                artifact.Dispose();
                throw;
            }
            return artifact;
        }
        string detail = result.Diagnostics.FirstOrDefault(diagnostic =>
            diagnostic.Severity == OfficeDiagnosticSeverity.Error)?.Message ?? "The artifact format is unknown.";
        result.Dispose();
        throw new InvalidDataException(detail);
    }

    private static EmailDataArtifact OpenCalendar(string path, EmailDataOpenOptions options,
        Func<string, FileStream>? open, CancellationToken cancellationToken) {
        if (Directory.Exists(path)) throw new InvalidDataException("An iCalendar artifact must be a file.");
        using FileStream stream = (open ?? File.OpenRead)(path);
        IcsDocument calendar = IcsDocument.Load(stream, options.ContentLines, cancellationToken);
        calendar.FilePath = path;
        return new EmailDataArtifact(path, calendar);
    }

    private static EmailDataArtifact OpenContact(string path, EmailDataOpenOptions options,
        Func<string, FileStream>? open, CancellationToken cancellationToken) {
        if (Directory.Exists(path)) throw new InvalidDataException("A vCard artifact must be a file.");
        using FileStream stream = (open ?? File.OpenRead)(path);
        VCardDocument contact = VCardDocument.Load(stream, options.ContentLines, cancellationToken);
        contact.FilePath = path;
        return new EmailDataArtifact(path, contact);
    }

    private static EmailDataArtifact OpenStore(string path, EmailDataOpenOptions options,
        Func<string, FileStream>? open, CancellationToken cancellationToken) => new EmailDataArtifact(path,
            EmailStore.Open(path, options.Store, open, cancellationToken));

    private static EmailDataArtifact OpenAddressBook(string path, EmailDataOpenOptions options,
        Func<string, FileStream>? open, CancellationToken cancellationToken) => new EmailDataArtifact(path,
            OfflineAddressBook.Open(path, options.AddressBook, open, cancellationToken));

    private static EmailDataArtifactKind DetectContentLineKind(string path,
        Func<string, FileStream>? open, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var bytes = new byte[ContentLinePrefixBytes];
        int count = 0;
        using (FileStream stream = open?.Invoke(path) ?? new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read,
                   ContentLinePrefixBytes, FileOptions.SequentialScan)) {
            while (count < bytes.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(bytes, count, bytes.Length - count);
                if (read == 0) break;
                count += read;
            }
        }
        string prefix = Encoding.UTF8.GetString(bytes, 0, count).TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
        int lineEnd = prefix.IndexOfAny(new[] { '\r', '\n' });
        string firstLine = (lineEnd < 0 ? prefix : prefix.Substring(0, lineEnd)).Trim();
        if (string.Equals(firstLine, "BEGIN:VCALENDAR", StringComparison.OrdinalIgnoreCase))
            return EmailDataArtifactKind.Calendar;
        if (string.Equals(firstLine, "BEGIN:VCARD", StringComparison.OrdinalIgnoreCase))
            return EmailDataArtifactKind.Contact;
        return EmailDataArtifactKind.Unknown;
    }
}
