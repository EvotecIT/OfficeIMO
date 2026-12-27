using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

/// <summary>Native OpenDocument Presentation document.</summary>
public sealed partial class OdpDocument : OdfDocument {
    internal OdpDocument(OdfPackage package, string? sourcePath) : base(package, sourcePath) {
        if (package.Kind != OdfDocumentKind.Presentation) throw new InvalidDataException("Package is not an OpenDocument Presentation document.");
    }

    /// <summary>Creates an empty ODF 1.4 presentation.</summary>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdpDocument Create(OdfCreateOptions? options = null) => new OdpDocument(OdfPackage.Create(OdfDocumentKind.Presentation, (options ?? new OdfCreateOptions()).Version), null);

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdpDocument Create(System.IO.Stream stream, OdfCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty ODF 1.4 presentation associated with a path, without writing the file. A flat XML extension saves flat XML.</summary>
    /// <param name="path">The file that saving writes; a flat XML extension saves flat XML.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdpDocument Create(string path, OdfCreateOptions? options = null) => (OdpDocument)OdfDocument.CreateAt(path, OdfDocumentKind.Presentation, options);

    /// <summary>Loads an ODP package or flat .fodp document from a path.</summary>
    public new static OdpDocument Load(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath, cancellationToken);
        return new OdpDocument(package, fullPath);
    }, LoadDiagnostics);

    /// <summary>Loads an ODP package or flat ODP XML from a stream.</summary>
    public new static OdpDocument Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => new OdpDocument(OdfPackage.Load(stream, options, cancellationToken), null), LoadDiagnostics);

    /// <summary>Asynchronously loads an ODP document from a path.</summary>
    public new static Task<OdpDocument> LoadAsync(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfDocument document = await LoadPathAsync(path, options, cancellationToken).ConfigureAwait(false);
        return document as OdpDocument ?? throw new InvalidDataException("Package is not an OpenDocument Presentation document.");
    }, LoadDiagnostics);

    /// <summary>Asynchronously loads an ODP document from a caller-owned stream.</summary>
    public new static Task<OdpDocument> LoadAsync(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return new OdpDocument(package, null);
    }, LoadDiagnostics);

    internal XElement PresentationBody => GetBody(OdfNamespaces.Office + "presentation");

    /// <summary>Slides in presentation order.</summary>
    public IReadOnlyList<OdpSlide> Slides => PresentationBody.Elements(OdfNamespaces.Draw + "page")
        .Select(element => new OdpSlide(this, element)).ToList();

    /// <summary>Master pages stored in <c>styles.xml</c>.</summary>
    public IReadOnlyList<OdpMasterPage> MasterPages => GetExistingXml("styles.xml")?.Root?
        .Element(OdfNamespaces.Office + "master-styles")?.Elements(OdfNamespaces.Style + "master-page")
        .Select(element => new OdpMasterPage(this, element)).ToArray() ?? Array.Empty<OdpMasterPage>();

    /// <summary>Presentation page layouts stored in <c>styles.xml</c>.</summary>
    public IReadOnlyList<OdpPresentationLayout> Layouts => GetStylesContainer(OdfNamespaces.Office + "styles")
        .Elements(OdfNamespaces.Style + "presentation-page-layout").Select(element => new OdpPresentationLayout(this, element)).ToList();

    internal OdfLength PageWidthValue => GetPageLayoutProperties().ReadLength(OdfNamespaces.Fo + "page-width", "33.867cm");
    internal OdfLength PageHeightValue => GetPageLayoutProperties().ReadLength(OdfNamespaces.Fo + "page-height", "19.05cm");

    /// <summary>The page size to show slides with. Viewers use 28 by 15.75 centimeters when the document has no page layout.</summary>
    internal (OdfLength Width, OdfLength Height) ReadSlideSize() =>
        GetExistingXml("styles.xml")?.Descendants(OdfNamespaces.Style + "page-layout-properties").Any(static properties => properties.Attribute(OdfNamespaces.Fo + "page-width") != null) == true
            ? (PageWidthValue, PageHeightValue) : (OdfLength.Parse("28cm"), OdfLength.Parse("15.75cm"));

    /// <summary>Width of the default presentation page.</summary>
    public OfficeLength PageWidth {
        get => OdfLength.ToOfficeLength(PageWidthValue) ?? OfficeLength.Centimeters(33.867);
        set => GetPageLayoutProperties().SetLength(OdfNamespaces.Fo + "page-width", value);
    }

    /// <summary>Height of the default presentation page.</summary>
    public OfficeLength PageHeight {
        get => OdfLength.ToOfficeLength(PageHeightValue) ?? OfficeLength.Centimeters(19.05);
        set => GetPageLayoutProperties().SetLength(OdfNamespaces.Fo + "page-height", value);
    }

    /// <summary>Adds a slide using the default master and blank layout.</summary>
    public OdpSlide AddSlide(string? name = null) {
        OdpMasterPage master = EnsureDefaultMaster();
        OdpPresentationLayout layout = EnsureBlankLayout();
        string slideName;
        if (string.IsNullOrWhiteSpace(name)) {
            slideName = NextSlideName();
        } else {
            slideName = name!;
            if (FindSlideElement(slideName) != null) {
                throw new InvalidOperationException($"A slide named '{slideName}' already exists.");
            }
        }
        var element = new XElement(OdfNamespaces.Draw + "page",
            new XAttribute(OdfNamespaces.Draw + "name", slideName),
            new XAttribute(OdfNamespaces.Draw + "master-page-name", master.Name),
            new XAttribute(OdfNamespaces.Presentation + "presentation-page-layout-name", layout.Name));
        PresentationBody.Add(element); MarkPartDirty("content.xml");
        return new OdpSlide(this, element);
    }

    /// <summary>Moves a slide to a zero-based position.</summary>
    public void MoveSlide(int index, int newIndex) {
        List<XElement> slides = PresentationBody.Elements(OdfNamespaces.Draw + "page").ToList();
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, slides.Count);
        ArgumentOutOfRangeException.ThrowIfNegative(newIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(newIndex, slides.Count);
        XElement moving = slides[index]; moving.Remove(); slides.RemoveAt(index);
        if (newIndex >= slides.Count) PresentationBody.Add(moving); else slides[newIndex].AddBeforeSelf(moving);
        MarkPartDirty("content.xml");
    }

    /// <summary>Removes a slide by zero-based index.</summary>
    public void RemoveSlide(int index) {
        OdpSlide slide = Slides.ElementAtOrDefault(index) ?? throw new ArgumentOutOfRangeException(nameof(index));
        slide.Element.Remove(); MarkPartDirty("content.xml");
    }

    /// <summary>Adds an empty master page using the default page size.</summary>
    public OdpMasterPage AddMasterPage(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (MasterPages.Any(master => string.Equals(master.Name, name, StringComparison.Ordinal))) throw new InvalidOperationException($"A master page named '{name}' already exists.");
        string pageLayoutName = EnsurePageLayout().Name;
        var element = new XElement(OdfNamespaces.Style + "master-page",
            new XAttribute(OdfNamespaces.Style + "name", name),
            new XAttribute(OdfNamespaces.Style + "page-layout-name", pageLayoutName));
        GetStylesContainer(OdfNamespaces.Office + "master-styles").Add(element); MarkPartDirty("styles.xml");
        return new OdpMasterPage(this, element);
    }

    /// <summary>Adds an empty presentation layout.</summary>
    public OdpPresentationLayout AddLayout(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (Layouts.Any(layout => string.Equals(layout.Name, name, StringComparison.Ordinal))) throw new InvalidOperationException($"A layout named '{name}' already exists.");
        var element = new XElement(OdfNamespaces.Style + "presentation-page-layout", new XAttribute(OdfNamespaces.Style + "name", name));
        GetStylesContainer(OdfNamespaces.Office + "styles").Add(element); MarkPartDirty("styles.xml");
        return new OdpPresentationLayout(this, element);
    }

    internal XElement GetStylesContainer(XName name) {
        XElement root = Package.EnsureXml("styles.xml", OdfPackageTemplates.CreateStyles(Version), "text/xml").Root
            ?? throw new InvalidDataException("OpenDocument styles have no root element.");
        XElement? element = root.Element(name);
        if (element == null) { element = new XElement(name); root.Add(element); MarkPartDirty("styles.xml"); }
        return element;
    }

    private OdpPageLayout EnsurePageLayout() {
        XElement automatic = GetStylesContainer(OdfNamespaces.Office + "automatic-styles");
        XElement? element = automatic.Elements(OdfNamespaces.Style + "page-layout").FirstOrDefault();
        if (element == null) {
            element = new XElement(OdfNamespaces.Style + "page-layout",
                new XAttribute(OdfNamespaces.Style + "name", "ofSlidePage"),
                new XElement(OdfNamespaces.Style + "page-layout-properties",
                    new XAttribute(OdfNamespaces.Fo + "page-width", "33.867cm"),
                    new XAttribute(OdfNamespaces.Fo + "page-height", "19.05cm"),
                    new XAttribute(OdfNamespaces.Style + "print-orientation", "landscape"),
                    new XAttribute(OdfNamespaces.Fo + "margin", "0cm")));
            automatic.Add(element); MarkPartDirty("styles.xml");
        }
        return new OdpPageLayout(this, element);
    }

    private OdpPageLayoutProperties GetPageLayoutProperties() {
        OdpMasterPage? master = null;
        string? referencedMaster = Slides.Select(slide => slide.MasterPageName)
            .FirstOrDefault(name => !string.IsNullOrWhiteSpace(name));
        if (referencedMaster != null) {
            master = MasterPages.FirstOrDefault(item => string.Equals(item.Name, referencedMaster, StringComparison.Ordinal));
        }
        master ??= MasterPages.FirstOrDefault();
        string? pageLayoutName = master?.PageLayoutName;
        if (!string.IsNullOrWhiteSpace(pageLayoutName)) {
            XElement? referenced = GetStylesContainer(OdfNamespaces.Office + "automatic-styles")
                .Elements(OdfNamespaces.Style + "page-layout")
                .FirstOrDefault(element => string.Equals((string?)element.Attribute(OdfNamespaces.Style + "name"),
                    pageLayoutName, StringComparison.Ordinal));
            if (referenced != null) return new OdpPageLayout(this, referenced).Properties;
        }
        return EnsurePageLayout().Properties;
    }
    private OdpMasterPage EnsureDefaultMaster() => MasterPages.FirstOrDefault() ?? AddMasterPage("Default");
    private OdpPresentationLayout EnsureBlankLayout() => Layouts.FirstOrDefault() ?? AddLayout("Blank");
    private XElement? FindSlideElement(string slideName) {
        foreach (XElement page in PresentationBody.Elements(OdfNamespaces.Draw + "page")) {
            if (string.Equals((string?)page.Attribute(OdfNamespaces.Draw + "name"), slideName, StringComparison.Ordinal)) return page;
        }
        return null;
    }

    /// <summary>Returns the lowest unused "SlideN" name in one pass over the slide elements.</summary>
    private string NextSlideName() {
        // With n slides, one of Slide1..Slide(n+1) is always free, so only those indexes are tracked.
        int slideCount = PresentationBody.Elements(OdfNamespaces.Draw + "page").Count();
        var used = new System.Collections.BitArray(slideCount + 2);
        foreach (XElement page in PresentationBody.Elements(OdfNamespaces.Draw + "page")) {
            int index = ParseGeneratedSlideIndex((string?)page.Attribute(OdfNamespaces.Draw + "name"));
            if (index > 0 && index < used.Length) used[index] = true;
        }
        int next = 1;
        while (used[next]) next++;
        return "Slide" + next.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>Returns N for a canonical "SlideN" name (no sign or leading zero), otherwise 0.</summary>
    private static int ParseGeneratedSlideIndex(string? name) {
        const string prefix = "Slide";
        if (name == null || name.Length <= prefix.Length || name.Length > prefix.Length + 9 ||
            !name.StartsWith(prefix, StringComparison.Ordinal) || name[prefix.Length] == '0') return 0;
        int value = 0;
        for (int i = prefix.Length; i < name.Length; i++) {
            char c = name[i];
            if (c < '0' || c > '9') return 0;
            value = value * 10 + (c - '0');
        }
        return value;
    }
}
