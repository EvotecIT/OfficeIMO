using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>Common package lifecycle for ODT, ODS, and ODP documents.</summary>
[PowerForge.Fluent.Fluent]
public abstract partial class OdfDocument {
    /// <summary>Creates an empty ODF 1.4 model with an optional associated save path, without writing a file.</summary>
    public static OdfDocument Create(OdfDocumentKind kind, string? path = null) {
        if (path != null) EnsurePath(path);
        return CreateForPackage(OdfPackage.Create(kind), path == null ? null : Path.GetFullPath(path));
    }

    private string? _sourcePath;

    internal OdfDocument(OdfPackage package, string? sourcePath) {
        Package = package ?? throw new ArgumentNullException(nameof(package));
        _sourcePath = sourcePath;
        Properties = new OdfDocumentMetadata(this);
        Styles = new OdfStyleRepository(this);
    }

    internal OdfPackage Package { get; }

    /// <summary>Loads an ODT, ODS, or ODP package and returns its native document type.</summary>
    public static OdfDocument Load(string path, OdfLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath);
        return CreateForPackage(package, fullPath);
    });

    /// <summary>Loads an ODT, ODS, or ODP stream and returns its native document type.</summary>
    public static OdfDocument Load(Stream stream, OdfLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => {
        return CreateForPackage(OdfPackage.Load(stream, options), null);
    });

    /// <summary>Asynchronously loads an ODT, ODS, or ODP package from a path.</summary>
    public static Task<OdfDocument> LoadAsync(
        string path,
        OdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.OpenDocument, async () => {
        EnsurePath(path);
        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath)) throw new FileNotFoundException($"OpenDocument file '{fullPath}' does not exist.", fullPath);
        using var stream = new FileStream(
            fullPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete,
            81920,
            useAsync: true);
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return CreateForPackage(package, fullPath);
    });

    /// <summary>Asynchronously loads an ODT, ODS, or ODP package from a caller-owned stream.</summary>
    public static Task<OdfDocument> LoadAsync(
        Stream stream,
        OdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.OpenDocument, async () => {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return CreateForPackage(package, null);
    });

    /// <summary>Document kind.</summary>
    public OdfDocumentKind Kind => Package.Kind;
    /// <summary>Gets the file path associated with the document, if any.</summary>
    public string? FilePath => _sourcePath;
    /// <summary>Source or current output version.</summary>
    public OdfVersion Version => Package.Version;
    /// <summary>Standard and user-defined document properties stored in meta.xml.</summary>
    public OdfDocumentMetadata Properties { get; }
    /// <summary>Named and automatic styles stored in the document.</summary>
    public OdfStyleRepository Styles { get; }
    /// <summary>Non-fatal diagnostics produced while opening the package.</summary>
    public IReadOnlyList<OdfDiagnostic> Diagnostics => Package.Diagnostics;
    /// <summary>Password-protection state for the package loaded or most recently saved.</summary>
    public OdfSecurityInfo Security => new OdfSecurityInfo(Package.SourceIsEncrypted);

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport Save(OdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(_sourcePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    private static readonly string[] OdfExtensions = {
        ".odt", ".ott", ".fodt", ".ods", ".ots", ".fods", ".odp", ".otp", ".fodp", ".odg", ".otg", ".fodg", ".odf", ".odc", ".odb"
    };

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport Save(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "OpenDocument", OdfExtensions, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage output);
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken);
        _sourcePath = Path.GetFullPath(path);
        CompleteSave(output);
        return (OdfSaveReport)report.WithOutputPath(_sourcePath);
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport Save(Stream stream, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage output);
        OfficeOutputBytes.ToStream(stream, bytes, options, cancellationToken);
        if (_sourcePath == null) CompleteSave(output);
        return report;
    }

    /// <summary>Saves an independent copy of the document. The associated file does not change.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport SaveCopy(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "OpenDocument", OdfExtensions, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report);
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken);
        return (OdfSaveReport)report.WithOutputPath(Path.GetFullPath(path));
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public Task<OdfSaveReport> SaveAsync(OdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(_sourcePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public async Task<OdfSaveReport> SaveAsync(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "OpenDocument", OdfExtensions, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage output);
        await OfficeOutputBytes.ToPathAsync(path, bytes, options, cancellationToken).ConfigureAwait(false);
        _sourcePath = Path.GetFullPath(path);
        CompleteSave(output);
        return (OdfSaveReport)report.WithOutputPath(_sourcePath);
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public async Task<OdfSaveReport> SaveAsync(Stream stream, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage output);
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeOutputBytes.ToStreamAsync(stream, bytes, options, cancellationToken).ConfigureAwait(false);
        if (_sourcePath == null) CompleteSave(output);
        return report;
    }

    /// <summary>Asynchronously saves an independent copy of the document. The associated file does not change.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public async Task<OdfSaveReport> SaveCopyAsync(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "OpenDocument", OdfExtensions, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report);
        await OfficeOutputBytes.ToPathAsync(path, bytes, options, cancellationToken).ConfigureAwait(false);
        return (OdfSaveReport)report.WithOutputPath(Path.GetFullPath(path));
    }

    /// <summary>Returns the document as package bytes without accepting its pending changes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            byte[] bytes = Render(options, out OdfSaveReport saved);
            report = saved;
            return bytes;
        });
    }

    private static void EnsurePath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
    }

    /// <summary>
    /// Serializes without accepting the current dirty state and returns the bytes with entry-level diagnostics.
    /// </summary>
    public OdfSaveResult Serialize(OdfSaveOptions? options = null) {
        byte[] bytes = Render(options, out OdfSaveReport report);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Validates package and supported semantic invariants.</summary>
    public OdfValidationResult Validate() {
        return OdfValidator.Validate(Package.ForValidation());
    }

    /// <summary>Inspects supported, preserved, and unsupported document features.</summary>
    public OdfFeatureReport InspectFeatures() {
        return OdfFeatureInspector.Inspect(this);
    }

    /// <summary>Inspects native package features with cancellation between XML parts, without executing preserved content.</summary>
    public OdfFeatureReport InspectFeatures(CancellationToken cancellationToken) => OdfFeatureInspector.Inspect(this, cancellationToken);

    internal XDocument GetXml(string partPath) {
        return Package.GetXml(partPath);
    }

    internal XDocument? GetExistingXml(string partPath) => Package.Entries.Any(entry => entry.Name == partPath) ? GetXml(partPath) : null;

    /// <summary>Resolves the style scope of an XML-backed drawing or text element.</summary>
    internal string GetPartPath(XElement element) => Package.ContainsEntry("styles.xml") &&
        ReferenceEquals(element.Document, GetXml("styles.xml")) ? "styles.xml" : "content.xml";

    internal void MarkPartDirty(string partPath) {
        Package.MarkXmlDirtyFromDocument(partPath);
    }

    internal void AddDiagnostic(OdfDiagnostic diagnostic) {
        Package.AddDiagnostic(diagnostic);
    }

    internal XElement GetBody(XName expectedBodyName) {
        XDocument content = GetXml("content.xml");
        XElement root = content.Root ?? throw new InvalidDataException("OpenDocument content has no root element.");
        XElement officeBody = root.Element(OdfNamespaces.Office + "body") ?? throw new InvalidDataException("OpenDocument content has no office:body.");
        return officeBody.Element(expectedBodyName) ?? throw new InvalidDataException($"OpenDocument body does not contain '{expectedBodyName}'.");
    }

    private byte[] Render(OdfSaveOptions? options, out OdfSaveReport report) => Render(options, out report, out _);

    private byte[] Render(OdfSaveOptions? options, out OdfSaveReport report, out OdfPackage output) {
        OdfSaveOptions settings = OdfSaveOptions.Snapshot(options);
        OdfCompatibilityProfile profile = settings.CompatibilityProfile;
        EnsureFirstPageStoriesAreSupported(profile);
        output = Package.CloneForSerialization(profile);
        byte[] bytes = output.Write(settings);
        report = output.CreateSaveReport();
        OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.LongLength, settings);
        return bytes;
    }

    private void EnsureFirstPageStoriesAreSupported(OdfCompatibilityProfile profile) {
        if (Kind == OdfDocumentKind.Text &&
            (profile == OdfCompatibilityProfile.Odf13 ||
             profile == OdfCompatibilityProfile.PreserveSource && Version != OdfVersion.V1_4) &&
            Package.ContainsEntry("styles.xml") &&
            Package.GetXml("styles.xml").Descendants().Any(element =>
                element.Name == OdfNamespaces.Style + "header-first" ||
                element.Name == OdfNamespaces.Style + "footer-first")) {
            throw new InvalidOperationException("First-page header and footer stories require ODF 1.4 output.");
        }
    }

    private void CompleteSave(OdfPackage output) {
        Package.AcceptSerializedChanges(output);
    }

    private static OdfDocument CreateForPackage(OdfPackage package, string? sourcePath) {
        switch (package.Kind) {
            case OdfDocumentKind.Text: return new OdtDocument(package, sourcePath);
            case OdfDocumentKind.Spreadsheet: return new OdsDocument(package, sourcePath);
            case OdfDocumentKind.Presentation: return new OdpPresentation(package, sourcePath);
            case OdfDocumentKind.Graphics: return new OdgDocument(package, sourcePath);
            default: throw new InvalidDataException("Unsupported OpenDocument package kind.");
        }
    }

    internal static async Task<OdfPackage> LoadPackageAsync(
        Stream stream,
        OdfLoadOptions? options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("OpenDocument stream must be readable.", nameof(stream));
        OdfLoadOptions effective = (options ?? new OdfLoadOptions()).Normalize();
        try {
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(
                stream,
                cancellationToken,
                effective.MaxPackageBytes).ConfigureAwait(false);
            return OdfPackage.LoadOwnedSnapshot(bytes, effective);
        } catch (InvalidDataException ex) when (OfficeStreamReader.IsSizeLimitException(ex)) {
            throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxPackageBytes), effective.MaxPackageBytes, ex);
        }
    }

}
