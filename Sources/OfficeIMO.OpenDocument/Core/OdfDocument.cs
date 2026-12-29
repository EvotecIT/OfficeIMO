using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>Common package lifecycle for ODT, ODS, and ODP documents.</summary>
[PowerForge.Fluent.Fluent]
public abstract partial class OdfDocument {
    private protected System.IO.Stream? _destinationStream;

    internal static OdfDocument CreateAt(string path, OdfDocumentKind kind, OdfCreateOptions? options) {
        EnsurePath(path);
        RequireDestination(path, kind, null);
        return CreateForPackage(OdfPackage.Create(kind, (options ?? new OdfCreateOptions()).Version), Path.GetFullPath(path));
    }

    private string? _sourcePath;

    internal OdfDocument(OdfPackage package, string? sourcePath) {
        Package = package ?? throw new ArgumentNullException(nameof(package));
        _sourcePath = sourcePath;
        Properties = new OdfDocumentProperties(this);
        Styles = new OdfStyleRepository(this);
    }

    internal OdfPackage Package { get; }

    internal OdfImageChecks ImageChecks { get; } = new();

    /// <summary>Loads an OpenDocument package or flat XML file and returns its native document type.</summary>
    /// <param name="path">An ODT, ODS, ODP or ODG package, a template, or a flat .fodt, .fods, .fodp or .fodg file. The content decides which.</param>
    /// <param name="options">Load limits and password, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    public static OdfDocument Load(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath, cancellationToken);
        return CreateForPackage(package, fullPath);
    }, LoadDiagnostics);

    /// <summary>Loads an OpenDocument package or flat XML stream and returns its native document type.</summary>
    /// <param name="stream">A readable stream holding a package or flat XML. The content decides which.</param>
    /// <param name="options">Load limits and password, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    public static OdfDocument Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => {
        return CreateForPackage(OdfPackage.Load(stream, options, cancellationToken), null);
    }, LoadDiagnostics);

    /// <summary>Asynchronously loads an OpenDocument package or flat XML file from a path.</summary>
    public static Task<OdfDocument> LoadAsync(
        string path,
        OdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, () => LoadPathAsync(path, options, cancellationToken), LoadDiagnostics);

    internal static async Task<OdfDocument> LoadPathAsync(string path, OdfLoadOptions? options, CancellationToken cancellationToken) {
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

    /// <summary>Asynchronously loads an OpenDocument package or flat XML document from a caller-owned stream.</summary>
    public static Task<OdfDocument> LoadAsync(
        Stream stream,
        OdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return CreateForPackage(package, null);
    }, LoadDiagnostics);

    internal static IEnumerable<OfficeDiagnostic> LoadDiagnostics(OdfDocument document) =>
        document.Diagnostics.Select(d => new OfficeDiagnostic(d.Id, d.Severity, d.Message, d.PartPath));

    /// <summary>Document kind.</summary>
    public OdfDocumentKind Kind => Package.Kind;
    /// <summary>Gets the file path associated with the document, if any.</summary>
    public string? FilePath => _sourcePath;
    /// <summary>Source or current output version.</summary>
    public OdfVersion Version => Package.Version;
    /// <summary>Standard and user-defined document properties stored in meta.xml.</summary>
    public OdfDocumentProperties Properties { get; }
    /// <summary>Named and automatic styles stored in the document.</summary>
    public OdfStyleRepository Styles { get; }
    /// <summary>Non-fatal diagnostics produced while opening the package.</summary>
    public IReadOnlyList<OdfDiagnostic> Diagnostics => Package.Diagnostics;
    /// <summary>Password-protection state of the current package. Saving an independent copy does not change it.</summary>
    public OdfSecurityInfo Security => new OdfSecurityInfo(Package.SourceIsEncrypted);

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport Save(OdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(_sourcePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    private static readonly Dictionary<OdfDocumentKind, string[]> ExtensionsByKind = new() {
        [OdfDocumentKind.Text] = new[] { ".odt", ".ott", ".fodt" },
        [OdfDocumentKind.Spreadsheet] = new[] { ".ods", ".ots", ".fods" },
        [OdfDocumentKind.Presentation] = new[] { ".odp", ".otp", ".fodp" },
        [OdfDocumentKind.Graphics] = new[] { ".odg", ".otg", ".fodg" }
    };

    /// <summary>Checks a converter's path destination before any work: the format it names, and an existing file when conflicts fail.</summary>
    internal static void RequireDestination(string path, OdfDocumentKind kind, OfficeFileConflictPolicy conflict) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RequireDestination(path, kind, (string?)null);
        if (conflict is not (OfficeFileConflictPolicy.Replace or OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Rename)) {
            throw new ArgumentOutOfRangeException(nameof(conflict), conflict, "File conflict policy is not supported.");
        }
        string fullPath = Path.GetFullPath(path);
        if (Directory.Exists(fullPath)) throw new ArgumentException("Path refers to a directory; a file path is required.", nameof(path));
        if (conflict == OfficeFileConflictPolicy.Fail && File.Exists(fullPath)) {
            throw new IOException("The destination file already exists and FileConflict is Fail: " + fullPath);
        }
    }

    private static void RequireDestination(string path, OdfDocumentKind kind, string? associatedPath) {
        string[] allowed = ExtensionsByKind[kind];
        string extension = Path.GetExtension(path);
        if (allowed.Contains(extension, StringComparer.OrdinalIgnoreCase)) return;
        // Flat files and templates may be absent from the conversion catalog.
        if (ExtensionsByKind.Values.Any(group => group.Contains(extension, StringComparer.OrdinalIgnoreCase)) ||
            extension.ToLowerInvariant() is ".odf" or ".odc" or ".odb") {
            if (associatedPath != null && OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(path, associatedPath)) return;
            throw new NotSupportedException($"OpenDocument {kind} cannot write '{extension}' files. Use {string.Join(", ", allowed)}.");
        }
        OfficeDestinationFormat.RequireExtension(path, "OpenDocument " + kind, allowed, associatedPath);
    }

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport Save(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RequireDestination(path, Kind, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage? output, path);
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken);
        _sourcePath = Path.GetFullPath(path);
        _destinationStream = null;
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
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage? output);
        OfficeOutputBytes.ToStream(stream, bytes, options, cancellationToken);
        if (_sourcePath == null && (_destinationStream == null || ReferenceEquals(stream, _destinationStream))) CompleteSave(output);
        return report;
    }

    /// <summary>Saves an independent copy of the document. The associated file does not change.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public OdfSaveReport SaveCopy(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RequireDestination(path, Kind, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, path);
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken);
        return (OdfSaveReport)report.WithOutputPath(Path.GetFullPath(path));
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public Task<OdfSaveReport> SaveAsync(OdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(_sourcePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public async Task<OdfSaveReport> SaveAsync(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RequireDestination(path, Kind, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage? output, path);
        await OfficeOutputBytes.ToPathAsync(path, bytes, options, cancellationToken).ConfigureAwait(false);
        _sourcePath = Path.GetFullPath(path);
        _destinationStream = null;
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
        byte[] bytes = Render(options, out OdfSaveReport report, out OdfPackage? output);
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeOutputBytes.ToStreamAsync(stream, bytes, options, cancellationToken).ConfigureAwait(false);
        if (_sourcePath == null && (_destinationStream == null || ReferenceEquals(stream, _destinationStream))) CompleteSave(output);
        return report;
    }

    /// <summary>Asynchronously saves an independent copy of the document. The associated file does not change.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The package entries written, copied and removed.</returns>
    public async Task<OdfSaveReport> SaveCopyAsync(string path, OdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RequireDestination(path, Kind, _sourcePath);
        cancellationToken.ThrowIfCancellationRequested();
        options = OdfSaveOptions.Snapshot(options);
        byte[] bytes = Render(options, out OdfSaveReport report, path);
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

    // Serializes without accepting the current dirty state and returns the bytes with entry-level diagnostics.
    internal OdfSaveResult Serialize(OdfSaveOptions? options = null) {
        byte[] bytes = Render(options, out OdfSaveReport report);
        return new OdfSaveResult(bytes, report);
    }

    /// <summary>Validates package and supported semantic invariants.</summary>
    public OdfValidationResult Validate() {
        return OdfValidator.Validate(Package.ForValidation());
    }

    /// <summary>Inspects supported, preserved, and unsupported document features without executing preserved content.</summary>
    /// <param name="cancellationToken">Cancels the inspection between XML parts.</param>
    public OdfFeatureReport InspectFeatures(CancellationToken cancellationToken = default) => OdfFeatureInspector.Inspect(this, cancellationToken);

    internal XDocument GetXml(string partPath) {
        return Package.GetXml(partPath);
    }

    internal XDocument? GetExistingXml(string partPath) => Package.Entries.Any(entry => entry.Name == partPath) ? GetXml(partPath) : null;

    /// <summary>Resolves the style scope of an XML-backed drawing or text element.</summary>
    internal string GetPartPath(XElement element) => Package.ContainsEntry("styles.xml") &&
        ReferenceEquals(OdtDocument.DocumentOf(element), GetXml("styles.xml")) ? "styles.xml" : "content.xml";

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

    private byte[] Render(OdfSaveOptions? options, out OdfSaveReport report, string? path = null) => Render(options, out report, out _, path);

    // A path's extension selects the package or flat XML form; streams and bytes follow OdfSaveOptions.Format.
    // A flat XML save leaves the package's pending changes in place, so output is null.
    private byte[] Render(OdfSaveOptions? options, out OdfSaveReport report, out OdfPackage? output, string? path = null) {
        OdfSaveOptions settings = OdfSaveOptions.Snapshot(options);
        OdfFileFormat format = path == null ? settings.Format : OdfFlatXml.IsFlatPath(path) ? OdfFileFormat.FlatXml : OdfFileFormat.Package;
        if (format == OdfFileFormat.FlatXml) {
            output = null;
            return RenderFlatXml(settings, out report);
        }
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

    private void CompleteSave(OdfPackage? output) {
        if (output != null) Package.AcceptSerializedChanges(output);
    }

    private static OdfDocument CreateForPackage(OdfPackage package, string? sourcePath) {
        switch (package.Kind) {
            case OdfDocumentKind.Text: return new OdtDocument(package, sourcePath);
            case OdfDocumentKind.Spreadsheet: return new OdsDocument(package, sourcePath);
            case OdfDocumentKind.Presentation: return new OdpDocument(package, sourcePath);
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
                effective.MaxInputBytes).ConfigureAwait(false);
            return OdfPackage.LoadSnapshot(bytes, effective, cancellationToken);
        } catch (InvalidDataException ex) when (OfficeStreamReader.IsSizeLimitException(ex)) {
            throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxInputBytes), effective.MaxInputBytes, ex);
        }
    }

}
