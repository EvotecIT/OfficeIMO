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
    public static OdfDocument Load(string path, OdfLoadOptions? options = null) {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath);
        return CreateForPackage(package, fullPath);
    }

    /// <summary>Loads an ODT, ODS, or ODP stream and returns its native document type.</summary>
    public static OdfDocument Load(Stream stream, OdfLoadOptions? options = null) {
        return CreateForPackage(OdfPackage.Load(stream, options), null);
    }

    /// <summary>Asynchronously loads an ODT, ODS, or ODP package from a path.</summary>
    public static async Task<OdfDocument> LoadAsync(
        string path,
        OdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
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
    }

    /// <summary>Asynchronously loads an ODT, ODS, or ODP package from a caller-owned stream.</summary>
    public static async Task<OdfDocument> LoadAsync(
        Stream stream,
        OdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return CreateForPackage(package, null);
    }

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
    /// <summary>Saves to the current path and returns the serialized bytes with entry-level diagnostics.</summary>
    public OdfSaveResult Save(OdfSaveOptions? options = null) {
        if (string.IsNullOrEmpty(_sourcePath)) throw new InvalidOperationException("This document has no source path. Supply a destination path or stream.");
        return Save(_sourcePath!, options);
    }

    /// <summary>Saves to a path and returns the serialized bytes with entry-level diagnostics. An existing file is handled by <see cref="OfficeOutputOptions.FileConflict"/>.</summary>
    public OdfSaveResult Save(string path, OdfSaveOptions? options = null) {
        EnsurePath(path);
        string fullPath = Path.GetFullPath(path);
        OdfSaveOptions settings = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(settings, out OdfSaveReport report, out OdfPackage output);
        OfficeFileCommit.WriteAllBytes(fullPath, bytes, ConflictPolicy(settings));
        _sourcePath = fullPath;
        CompleteSave(output);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Saves an independent copy and returns entry-level diagnostics without changing the associated path.</summary>
    public OdfSaveResult SaveCopy(string path, OdfSaveOptions? options = null) {
        EnsurePath(path);
        string fullPath = Path.GetFullPath(path);
        OdfSaveOptions settings = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(settings, out OdfSaveReport report);
        OfficeFileCommit.WriteAllBytes(fullPath, bytes, ConflictPolicy(settings));
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Writes to a stream and returns the serialized bytes with entry-level diagnostics.</summary>
    public OdfSaveResult Save(Stream destination, OdfSaveOptions? options = null) {
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage output);
        OfficeStreamWriter.WriteAllBytes(destination, bytes);
        if (_sourcePath == null) CompleteSave(output);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Asynchronously saves to the original path used to load or first save the document.</summary>
    public Task<OdfSaveResult> SaveAsync(CancellationToken cancellationToken = default) =>
        SaveAsync(options: null, cancellationToken);

    /// <summary>Asynchronously saves to the original path with optional save settings.</summary>
    public Task<OdfSaveResult> SaveAsync(OdfSaveOptions? options, CancellationToken cancellationToken = default) {
        if (string.IsNullOrEmpty(_sourcePath)) {
            throw new InvalidOperationException("This document has no source path. Supply a destination path or stream.");
        }
        return SaveAsync(_sourcePath!, options, cancellationToken);
    }

    /// <summary>Asynchronously saves to a path and returns the serialized bytes with entry-level diagnostics.</summary>
    public async Task<OdfSaveResult> SaveAsync(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsurePath(path);
        string fullPath = Path.GetFullPath(path);
        OdfSaveOptions settings = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(settings, out OdfSaveReport report, out OdfPackage output);
        await OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes, ConflictPolicy(settings), cancellationToken).ConfigureAwait(false);
        _sourcePath = fullPath;
        CompleteSave(output);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Asynchronously saves an independent copy and returns entry-level diagnostics without changing the associated path.</summary>
    public async Task<OdfSaveResult> SaveCopyAsync(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsurePath(path);
        string fullPath = Path.GetFullPath(path);
        OdfSaveOptions settings = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(settings, out OdfSaveReport report);
        await OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes, ConflictPolicy(settings), cancellationToken).ConfigureAwait(false);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Asynchronously writes to a stream and returns the serialized bytes with entry-level diagnostics.</summary>
    public async Task<OdfSaveResult> SaveAsync(Stream destination, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage output);
        await OfficeStreamWriter.WriteAllBytesAsync(destination, bytes, cancellationToken).ConfigureAwait(false);
        if (_sourcePath == null) CompleteSave(output);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Serializes the document to a byte array.</summary>
    public byte[] ToBytes(OdfSaveOptions? options = null) {
        return Serialize(options).RequireValue();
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

    private static OfficeFileCommit.ConflictPolicy ConflictPolicy(OdfSaveOptions settings) =>
        OfficeFileCommit.ForSave(settings.FileConflict, nameof(OdfSaveOptions.FileConflict));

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
