using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed OpenDocument drawing with editable pages and preserved package content.</summary>
public sealed partial class OdgDocument : OdfDocument {
    internal OdgDocument(OdfPackage package, string? sourcePath) : base(package, sourcePath) {
        if (package.Kind != OdfDocumentKind.Graphics) throw new InvalidDataException("Document is not an OpenDocument drawing.");
    }

    /// <summary>Creates an empty ODF 1.4 drawing.</summary>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdgDocument Create(OdfCreateOptions? options = null) => new OdgDocument(OdfPackage.Create(OdfDocumentKind.Graphics, (options ?? new OdfCreateOptions()).Version), null);

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdgDocument Create(System.IO.Stream stream, OdfCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty ODF 1.4 drawing associated with a path, without writing the file. A flat XML extension saves flat XML.</summary>
    /// <param name="path">The file that saving writes; a flat XML extension saves flat XML.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdgDocument Create(string path, OdfCreateOptions? options = null) => (OdgDocument)OdfDocument.CreateAt(path, OdfDocumentKind.Graphics, options);
    /// <summary>Loads an ODG package or flat .fodg drawing from a path.</summary>
    public new static OdgDocument Load(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath, cancellationToken);
        return new OdgDocument(package, fullPath);
    }, LoadDiagnostics);
    /// <summary>Loads an ODG package or flat ODG XML from a caller-owned stream.</summary>
    public new static OdgDocument Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => new OdgDocument(OdfPackage.Load(stream, options, cancellationToken), null), LoadDiagnostics);
    /// <summary>Asynchronously loads an ODG package from a path.</summary>
    public new static Task<OdgDocument> LoadAsync(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => await LoadPathAsync(path, options, cancellationToken).ConfigureAwait(false) as OdgDocument ?? throw new InvalidDataException("Document is not an OpenDocument drawing."), LoadDiagnostics);
    /// <summary>Asynchronously loads an ODG package from a caller-owned stream.</summary>
    public new static Task<OdgDocument> LoadAsync(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => new OdgDocument(await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false), null), LoadDiagnostics);

    /// <summary>Document-wide layers, inherited by pages without their own or master layer set.</summary>
    public OdgLayers Layers => new OdgLayers(this, EnsureContainer(GetXml("styles.xml").Root!, OdfNamespaces.Office + "master-styles"), "styles.xml");

    internal XElement DrawingBody => GetBody(OdfNamespaces.Office + "drawing");
    /// <summary>Drawing pages in document order.</summary>
    public IReadOnlyList<OdgPage> Pages => DrawingBody.Elements(OdfNamespaces.Draw + "page").Select(element => new OdgPage(this, element)).ToList();

    /// <summary>Adds a page with its own layout and master. Dimensions default to A4 portrait.</summary>
    public OdgPage AddPage(string? name = null, OfficeLength? width = null, OfficeLength? height = null) {
        string pageName = name ?? NextName(Pages.Select(page => page.Name), "Page");
        if (string.IsNullOrWhiteSpace(pageName)) throw new ArgumentException("Page name cannot be empty.", nameof(name));
        if (Pages.Any(page => page.Name == pageName)) throw new ArgumentException("Page names must be unique.", nameof(name));
        OdfLength w = width ?? OdfLength.Centimeters(21), h = height ?? OdfLength.Centimeters(29.7);
        ValidateDimension(w); ValidateDimension(h);
        XElement styles = Package.EnsureXml("styles.xml", OdfPackageTemplates.CreateStyles(Version), "text/xml").Root!;
        XElement automatic = EnsureContainer(styles, OdfNamespaces.Office + "automatic-styles");
        XElement masters = EnsureContainer(styles, OdfNamespaces.Office + "master-styles");
        string layout = NextName(automatic.Elements().Select(e => (string?)e.Attribute(OdfNamespaces.Style + "name") ?? ""), "ofDrawLayout");
        string master = NextName(masters.Elements().Select(e => (string?)e.Attribute(OdfNamespaces.Style + "name") ?? ""), "ofDrawMaster");
        automatic.AddFirst(new XElement(OdfNamespaces.Style + "page-layout", new XAttribute(OdfNamespaces.Style + "name", layout),
            new XElement(OdfNamespaces.Style + "page-layout-properties", new XAttribute(OdfNamespaces.Fo + "page-width", w),
                new XAttribute(OdfNamespaces.Fo + "page-height", h), new XAttribute(OdfNamespaces.Fo + "margin", "0cm"),
                new XAttribute(OdfNamespaces.Style + "print-orientation", w.ToPoints() > h.ToPoints() ? "landscape" : "portrait"))));
        masters.Add(new XElement(OdfNamespaces.Style + "master-page", new XAttribute(OdfNamespaces.Style + "name", master),
            new XAttribute(OdfNamespaces.Style + "page-layout-name", layout)));
        var element = new XElement(OdfNamespaces.Draw + "page", new XAttribute(OdfNamespaces.Draw + "name", pageName),
            new XAttribute(OdfNamespaces.Draw + "master-page-name", master));
        DrawingBody.Add(element); MarkPartDirty("content.xml"); MarkPartDirty("styles.xml");
        return new OdgPage(this, element);
    }

    /// <summary>Removes a page at a zero-based position.</summary>
    public void RemovePage(int index) {
        OdgPage page = Pages.ElementAtOrDefault(index) ?? throw new ArgumentOutOfRangeException(nameof(index));
        page.Element.Remove(); MarkPartDirty("content.xml");
    }
    /// <summary>Moves a page to a zero-based position.</summary>
    public void MovePage(int index, int newIndex) {
        var pages = DrawingBody.Elements(OdfNamespaces.Draw + "page").ToList();
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, pages.Count);
        ArgumentOutOfRangeException.ThrowIfNegative(newIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(newIndex, pages.Count);
        XElement page = pages[index]; page.Remove(); pages.RemoveAt(index);
        if (newIndex == pages.Count) DrawingBody.Add(page); else pages[newIndex].AddBeforeSelf(page);
        MarkPartDirty("content.xml");
    }
    internal static string NextName(IEnumerable<string> existing, string prefix) {
        var names = new HashSet<string>(existing, StringComparer.Ordinal);
        int index = 1;
        while (names.Contains(prefix + index.ToString(CultureInfo.InvariantCulture))) index++;
        return prefix + index.ToString(CultureInfo.InvariantCulture);
    }
    internal static void ValidateDimension(OdfLength value) {
        if (!value.TryToPoints(out double points) || points <= 0) throw new ArgumentOutOfRangeException(nameof(value), "Page dimensions must be positive absolute lengths.");
    }
    private static XElement EnsureContainer(XElement root, XName name) => OdfXmlContainers.Ensure(root, name);
}
