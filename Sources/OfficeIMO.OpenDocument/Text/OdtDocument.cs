using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>Native OpenDocument Text document.</summary>
public sealed partial class OdtDocument : OdfDocument {
    internal OdtDocument(OdfPackage package, string? sourcePath) : base(package, sourcePath) {
        if (package.Kind != OdfDocumentKind.Text) throw new InvalidDataException("Package is not an OpenDocument Text document.");
    }

    /// <summary>Creates an empty ODF 1.4 text document.</summary>
    public static OdtDocument Create() => new OdtDocument(OdfPackage.Create(OdfDocumentKind.Text), null);

    /// <summary>Creates an empty ODF 1.4 text document associated with a path, without writing the file. A flat XML extension saves flat XML.</summary>
    public static OdtDocument Create(string path) => (OdtDocument)OdfDocument.Create(path, new OdfCreateOptions { Kind = OdfDocumentKind.Text });

    /// <summary>Loads an ODT package or flat .fodt document from a path.</summary>
    public new static OdtDocument Load(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath, cancellationToken);
        return new OdtDocument(package, fullPath);
    });

    /// <summary>Loads an ODT package or flat ODT XML from a stream.</summary>
    public new static OdtDocument Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => new OdtDocument(OdfPackage.Load(stream, options, cancellationToken), null));

    /// <summary>Asynchronously loads an ODT document from a path.</summary>
    public new static Task<OdtDocument> LoadAsync(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.OpenDocument, async () => {
        OdfDocument document = await OdfDocument.LoadAsync(path, options, cancellationToken).ConfigureAwait(false);
        return document as OdtDocument ?? throw new InvalidDataException("Package is not an OpenDocument Text document.");
    });

    /// <summary>Asynchronously loads an ODT document from a caller-owned stream.</summary>
    public new static Task<OdtDocument> LoadAsync(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.OpenDocument, async () => {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return new OdtDocument(package, null);
    });

    internal XElement TextBody => GetBody(OdfNamespaces.Office + "text");

    /// <summary>Page layout, margins, header, and footer through the first master page.</summary>
    public OdtPageLayout PageLayout => OdtPageLayout.GetOrCreate(this);
}
