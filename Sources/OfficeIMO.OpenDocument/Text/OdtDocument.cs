using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>Native OpenDocument Text document.</summary>
public sealed partial class OdtDocument : OdfDocument {
    internal OdtDocument(OdfPackage package, string? sourcePath) : base(package, sourcePath) {
        if (package.Kind != OdfDocumentKind.Text) throw new InvalidDataException("Package is not an OpenDocument Text document.");
    }

    /// <summary>Creates an empty ODF 1.4 text document.</summary>
    public static OdtDocument Create() => new OdtDocument(OdfPackage.Create(OdfDocumentKind.Text), null);

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    public static OdtDocument Create(System.IO.Stream stream) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create();
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty ODF 1.4 text document associated with a path, without writing the file. A flat XML extension saves flat XML.</summary>
    public static OdtDocument Create(string path) => (OdtDocument)OdfDocument.CreateAt(path, OdfDocumentKind.Text);

    /// <summary>Loads an ODT package or flat .fodt document from a path.</summary>
    public new static OdtDocument Load(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath, cancellationToken);
        return new OdtDocument(package, fullPath);
    }, LoadDiagnostics);

    /// <summary>Loads an ODT package or flat ODT XML from a stream.</summary>
    public new static OdtDocument Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => new OdtDocument(OdfPackage.Load(stream, options, cancellationToken), null), LoadDiagnostics);

    /// <summary>Asynchronously loads an ODT document from a path.</summary>
    public new static Task<OdtDocument> LoadAsync(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfDocument document = await LoadPathAsync(path, options, cancellationToken).ConfigureAwait(false);
        return document as OdtDocument ?? throw new InvalidDataException("Package is not an OpenDocument Text document.");
    }, LoadDiagnostics);

    /// <summary>Asynchronously loads an ODT document from a caller-owned stream.</summary>
    public new static Task<OdtDocument> LoadAsync(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return new OdtDocument(package, null);
    }, LoadDiagnostics);

    internal XElement TextBody => GetBody(OdfNamespaces.Office + "text");

    /// <summary>Page layout, margins, header, and footer through the first master page.</summary>
    public OdtPageLayout PageLayout => OdtPageLayout.GetOrCreate(this);
}
