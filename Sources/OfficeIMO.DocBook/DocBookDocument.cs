using OfficeIMO.Core.Internal;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.DocBook;

/// <summary>
/// Source-preserving DocBook 4/5 document with a bounded typed common-structure API and extension access.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class DocBookDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.DocBook;

    /// <summary>Releases the document. Its in-memory model holds no open files or streams.</summary>
    public void Dispose() { }

    private string? _filePath;
    /// <summary>Gets the associated path, or null for an in-memory document.</summary>
    public string? FilePath => _filePath;

    private readonly XDocument _xml;
    private readonly byte[]? _originalBytes;
    private readonly string? _originalText;
    private readonly string _originalXmlFingerprint;
    private bool _modified;

    private DocBookDocument(XDocument xml, DocBookProfile profile, byte[]? originalBytes, string? originalText) {
        _xml = xml; Profile = profile; _originalBytes = originalBytes; _originalText = originalText;
        _originalXmlFingerprint = GetXmlFingerprint(xml);
        CaptureDeclaration();
        var weakDocument = new WeakReference<DocBookDocument>(this);
        _xml.Changed += (_, _) => {
            if (weakDocument.TryGetTarget(out DocBookDocument? document) && document != null) document._xmlChanged = true;
        };
    }

    /// <summary>Exact writer and bounded-validation profile selected for this document.</summary>
    public DocBookProfile Profile { get; }
    /// <summary>Exact official schema identifiers associated with <see cref="Profile"/>.</summary>
    public DocBookSchemaProfile SchemaProfile => DocBookSchemaProfiles.Get(Profile);
    /// <summary>Document root kind.</summary>
    public DocBookDocumentKind Kind => RootElement.Name.LocalName == "book" ? DocBookDocumentKind.Book : DocBookDocumentKind.Article;
    /// <summary>True after a typed mutation or while the backing XML differs from its loaded form.</summary>
    public bool IsModified => HasChanges;
    /// <summary>Root element as a typed common node.</summary>
    public DocBookNode Root => new DocBookNode(this, RootElement);
    /// <summary>Underlying XML for extension inspection and advanced lossless editing.</summary>
    public XDocument Xml => _xml;
    internal XNamespace Namespace => RootElement.Name.Namespace;
    private XElement RootElement => _xml.Root ?? throw new InvalidDataException("The DocBook document has no root element.");

    /// <summary>Document title from the root metadata/title.</summary>
    public string? Title {
        get {
            XElement? info = FindInfo();
            return (info?.Element(Namespace + "title") ?? RootElement.Element(Namespace + "title"))?.Value;
        }
        set {
            XElement? info = FindInfo();
            XElement? title = info?.Element(Namespace + "title") ?? RootElement.Element(Namespace + "title");
            if (value == null) title?.Remove();
            else if (title == null) EnsureInfo().AddFirst(new XElement(Namespace + "title", value));
            else title.Value = value;
            MarkModified();
        }
    }

    /// <summary>Creates an empty article or book using the exact selected writer profile.</summary>
    public static DocBookDocument Create(DocBookCreateOptions? options = null) {
        DocBookDocumentKind kind = options?.Kind ?? DocBookDocumentKind.Article;
        DocBookProfile profile = options?.Profile ?? DocBookProfile.DocBook52;
        if (kind != DocBookDocumentKind.Article && kind != DocBookDocumentKind.Book) throw new ArgumentOutOfRangeException(nameof(options), "Unknown DocBook document kind.");
        DocBookSchemaProfile schema = DocBookSchemaProfiles.Get(profile);
        string rootName = kind == DocBookDocumentKind.Article ? "article" : "book";
        XNamespace ns = schema.NamespaceUri;
        var root = new XElement(ns + rootName);
        if (profile == DocBookProfile.DocBook52) root.SetAttributeValue("version", "5.2");
        XDocumentType? type = profile == DocBookProfile.DocBook45
            ? new XDocumentType(rootName, schema.DtdPublicId, schema.DtdSystemId, null) : null;
        var xml = type == null
            ? new XDocument(new XDeclaration("1.0", "utf-8", null), root)
            : new XDocument(new XDeclaration("1.0", "utf-8", null), type, root);
        return new DocBookDocument(xml, profile, null, null) { _modified = true };
    }

    /// <summary>Parses DocBook text using secure, bounded XML settings.</summary>
    public static DocBookDocument Parse(string text, DocBookLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("DocBook", options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(text);
        options ??= new DocBookLoadOptions(); options.Validate();
        if (text.Length > options.MaxXmlCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.DocBook, "MaxXmlCharacters", options.MaxXmlCharacters, message: "DocBook input exceeds MaxXmlCharacters.");
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new StringReader(text);
        using var reader = CreateLimitingReader(XmlReader.Create(source, CreateSettings(options)), options, cancellationToken);
        XDocument xml = XDocument.Load(reader, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        cancellationToken.ThrowIfCancellationRequested();
        DocBookProfile profile = DetectAndValidateShape(xml, options, cancellationToken);
        return new DocBookDocument(xml, profile, null, text);
    });

    /// <summary>Loads a DocBook file.</summary>
    public static DocBookDocument Load(string path, DocBookLoadOptions? options = null, CancellationToken cancellationToken = default) {
        using var stream = File.OpenRead(path ?? throw new ArgumentNullException(nameof(path)));
        var document = Load(stream, options, cancellationToken);
        document._filePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Loads DocBook from a caller-owned stream while preserving seekable position.</summary>
    public static DocBookDocument Load(Stream stream, DocBookLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.DocBook, options?.OnReport, () => {
        options ??= new DocBookLoadOptions(); options.Validate();
        return ParseOwnedBytes(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes), options, cancellationToken);
    });

    /// <summary>Asynchronously loads a DocBook file and binds the document to its full path.</summary>
    public static async Task<DocBookDocument> LoadAsync(string path, DocBookLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        string fullPath = Path.GetFullPath(path);
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, useAsync: true);
        var document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document._filePath = fullPath;
        return document;
    }

    /// <summary>Loads DocBook asynchronously from a caller-owned stream.</summary>
    public static Task<DocBookDocument> LoadAsync(Stream stream, DocBookLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.DocBook, options?.OnReport, async () => {
        options ??= new DocBookLoadOptions(); options.Validate();
        byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, options.MaxInputBytes).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return ParseOwnedBytes(bytes, options, cancellationToken);
    });

    /// <summary>Adds a top-level section, creating a chapter container first for a book.</summary>
    public DocBookNode AddSection(string title) => Root.AddSection(title);
    /// <summary>Adds a top-level paragraph, creating a chapter container first for a book.</summary>
    public DocBookNode AddParagraph(string text) => Root.AddParagraph(text);

    /// <summary>
    /// Validates the bounded OfficeIMO common-structure profile. The returned result explicitly does not represent
    /// a complete external DTD, RELAX NG, Schematron, XInclude, assembly, or vocabulary-extension validation run.
    /// </summary>
    public DocBookValidationResult Validate(DocBookValidationOptions? options = null, CancellationToken cancellationToken = default) {
        options ??= new DocBookValidationOptions();
        options.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new DocBookDiagnosticCollector(options.MaxDetailedDiagnosticsPerCode);
        XElement? root = _xml.Root;
        if (root == null) {
            diagnostics.Add(new DocBookDiagnostic("DB001", OfficeDiagnosticSeverity.Error,
                "The document requires an article or book root element.", "/"));
            return new DocBookValidationResult(SchemaProfile, diagnostics.ToArray());
        }
        string rootName = root.Name.LocalName;
        if (rootName != "article" && rootName != "book") {
            diagnostics.Add(new DocBookDiagnostic("DB001", OfficeDiagnosticSeverity.Error, "The root must be article or book.", "/" + rootName));
        }
        if (Profile == DocBookProfile.DocBook52) {
            if (root.Name.NamespaceName != DocBookSchemaProfiles.DocBook52.NamespaceUri) {
                diagnostics.Add(new DocBookDiagnostic("DB002", OfficeDiagnosticSeverity.Error, "DocBook 5 requires the DocBook namespace.", "/" + rootName));
            }
            string? version = (string?)root.Attribute("version");
            if (version != "5.2") diagnostics.Add(new DocBookDiagnostic("DB003", OfficeDiagnosticSeverity.Warning,
                $"The document declares DocBook '{version ?? "unspecified"}'; OfficeIMO writes and validates the exact 5.2 common-structure profile.", "/" + rootName + "/@version"));
        } else if (root.Name.NamespaceName.Length != 0) {
            diagnostics.Add(new DocBookDiagnostic("DB004", OfficeDiagnosticSeverity.Error, "DocBook 4.5 elements must be unqualified.", "/" + rootName));
        } else if (_xml.DocumentType == null || _xml.DocumentType.Name != rootName ||
                   _xml.DocumentType.PublicId != DocBookSchemaProfiles.DocBook45.DtdPublicId ||
                   _xml.DocumentType.SystemId != DocBookSchemaProfiles.DocBook45.DtdSystemId) {
            diagnostics.Add(new DocBookDiagnostic("DB005", OfficeDiagnosticSeverity.Warning,
                "The document is read using the 4.5 common-structure profile but does not declare the exact DocBook XML 4.5 DTD identifiers.", "/" + rootName));
        }

        int position = 0;
        var siblingStates = new Dictionary<XElement, DocBookSiblingState>();
        foreach (XElement element in root.DescendantsAndSelf()) {
            cancellationToken.ThrowIfCancellationRequested();
            string path = "/" + rootName + "//* [" + (++position) + "]";
            DocBookNodeKind kind = DocBookNames.GetKind(element.Name, Namespace);
            string localName = element.Name.LocalName;
            if (element != root && kind == DocBookNodeKind.Unknown) {
                diagnostics.Add(new DocBookDiagnostic("DB010", OfficeDiagnosticSeverity.Information,
                    $"Extension element '{element.Name}' is preserved but is outside the typed common-structure API.", path));
            }
            if (element != root && element.Name.Namespace == Namespace &&
                 (Profile == DocBookProfile.DocBook52 &&
                 (localName == "ulink" || kind == DocBookNodeKind.Info && localName != "info" ||
                  localName == "sect1" || localName == "sect2" || localName == "sect3" || localName == "sect4" || localName == "sect5") ||
                 Profile == DocBookProfile.DocBook45 && localName == "info")) {
                diagnostics.Add(new DocBookDiagnostic("DB014", OfficeDiagnosticSeverity.Error,
                    $"{localName} is not a typed element in the selected {Profile} common-structure profile.", path));
            }
            XElement? parent = element.Parent;
            DocBookNodeKind parentKind = parent == null ? DocBookNodeKind.Unknown : DocBookNames.GetKind(parent.Name, Namespace);
            string? expectedInfoName = parent == null ? null : GetComponentInfoElementName(parent);
            DocBookSiblingState? siblings = null;
            if (parent != null && !siblingStates.TryGetValue(parent, out siblings)) {
                siblings = new DocBookSiblingState();
                siblingStates.Add(parent, siblings);
            }
            bool invalidInfoParent = kind == DocBookNodeKind.Info && element != root &&
                (expectedInfoName != null
                    ? !string.Equals(localName, expectedInfoName, StringComparison.Ordinal)
                    : parentKind != DocBookNodeKind.Unknown);
            bool duplicateInfo = kind == DocBookNodeKind.Info && expectedInfoName != null &&
                string.Equals(localName, expectedInfoName, StringComparison.Ordinal) &&
                siblings!.SawInfo;
            if (duplicateInfo) {
                diagnostics.Add(new DocBookDiagnostic("DB019", OfficeDiagnosticSeverity.Error,
                    $"{localName} appears more than once under the same component.", path));
            }
            bool duplicateSingleton =
                (kind != DocBookNodeKind.Info && IsSingletonTypedChild(kind) &&
                 siblings != null && siblings.HasSingleton(kind)) ||
                (parentKind == DocBookNodeKind.TableGroup && element.Name == Namespace + "tfoot" &&
                 siblings != null && siblings.SawTableFoot);
            if (duplicateSingleton) {
                diagnostics.Add(new DocBookDiagnostic("DB019", OfficeDiagnosticSeverity.Error,
                    $"{localName} appears more than once under the same parent.", path));
            }
            bool misplacedTitle = kind == DocBookNodeKind.Title && parent != null && IsTitleBearingContainer(parent) &&
                siblings!.SawNonInfo;
            if (misplacedTitle) {
                diagnostics.Add(new DocBookDiagnostic("DB020", OfficeDiagnosticSeverity.Error,
                    "title must appear in the container header before subtitle and body content.", path));
            }
            bool misplacedSubtitle = kind == DocBookNodeKind.Subtitle && parent != null && IsTitleBearingContainer(parent) &&
                siblings!.SawBody;
            if (misplacedSubtitle) {
                diagnostics.Add(new DocBookDiagnostic("DB022", OfficeDiagnosticSeverity.Error,
                    "subtitle must appear in the container header before body content.", path));
            }
            int calsOrder = GetCalsChildOrder(element);
            bool misplacedTableSection = parentKind == DocBookNodeKind.TableGroup && calsOrder >= 0 &&
                siblings != null && siblings.MaximumCalsOrder > calsOrder;
            if (misplacedTableSection) {
                diagnostics.Add(new DocBookDiagnostic("DB020", OfficeDiagnosticSeverity.Error,
                    $"{localName} appears after a later CALS table section; expected colspec, spanspec, thead, tfoot, then tbody.", path));
            }
            if (parent != null && IsSupportedComponent(parent) && IsFlowTypedChild(kind) && siblings!.SawSubdivision) {
                diagnostics.Add(new DocBookDiagnostic("DB024", OfficeDiagnosticSeverity.Error,
                    "Component body content must precede child sections and indexes.", path));
            }
            siblings?.Record(kind, kind == DocBookNodeKind.Info && localName == expectedInfoName,
                element.Name == Namespace + "tfoot", calsOrder, IsSingletonTypedChild(kind));
            if (element != root && element.Name.Namespace != Namespace &&
                IsKnownUntypedDocBookLocalName(localName) &&
                (element.Name.Namespace == XNamespace.None ||
                 element.Name.NamespaceName == DocBookSchemaProfiles.DocBook52.NamespaceUri)) {
                diagnostics.Add(new DocBookDiagnostic("DB023", OfficeDiagnosticSeverity.Error,
                    $"{localName} must use the selected DocBook profile namespace.", path));
            }
            if (kind == DocBookNodeKind.TableGroup &&
                (!int.TryParse((string?)element.Attribute("cols"), System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out int columnCount) || columnCount <= 0)) {
                diagnostics.Add(new DocBookDiagnostic("DB021", OfficeDiagnosticSeverity.Error,
                    "tgroup requires a positive cols attribute in the bounded CALS profile.", path));
            }
            if (kind == DocBookNodeKind.TableGroup && !element.Elements(Namespace + "tbody").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    "tgroup must contain exactly one tbody in the bounded CALS profile.", path));
            }
            bool invalidParent = element != root && kind != DocBookNodeKind.Unknown &&
                    (parent == null || !CanContainTypedChild(parent, kind)) ||
                invalidInfoParent ||
                Kind == DocBookDocumentKind.Article && element != root && element.Name.Namespace == Namespace &&
                    IsBookOnlyComponentName(localName) ||
                Kind == DocBookDocumentKind.Book && ReferenceEquals(parent, root) && element.Name.Namespace == Namespace &&
                    !IsAllowedBookRootChild(localName);
            if (invalidParent) {
                diagnostics.Add(new DocBookDiagnostic("DB015", OfficeDiagnosticSeverity.Error,
                    $"{localName} is not under a supported common-structure parent.", path));
            }
            XName xlinkHref = XName.Get("href", "http://www.w3.org/1999/xlink");
            if (kind == DocBookNodeKind.Link) {
                string? internalTarget = (string?)element.Attribute("linkend");
                string? externalTarget = Profile == DocBookProfile.DocBook45 && localName == "ulink"
                    ? (string?)element.Attribute("url")
                    : Profile == DocBookProfile.DocBook52 ? (string?)element.Attribute(xlinkHref) : null;
                bool targetIsMissing = Profile == DocBookProfile.DocBook45 && localName == "ulink"
                    ? string.IsNullOrWhiteSpace(externalTarget)
                    : string.IsNullOrWhiteSpace(internalTarget) && string.IsNullOrWhiteSpace(externalTarget);
                if (targetIsMissing) {
                    diagnostics.Add(new DocBookDiagnostic("DB017", OfficeDiagnosticSeverity.Error,
                        $"{localName} requires a nonblank linkend or external target in the bounded common-structure profile.", path));
                }
            }
            if (kind == DocBookNodeKind.Link &&
                (element.Attribute("href") != null ||
                 Profile == DocBookProfile.DocBook52 && element.Attribute("url") != null ||
                 Profile == DocBookProfile.DocBook45 && localName == "ulink" && element.Attribute("linkend") != null ||
                 Profile == DocBookProfile.DocBook45 && localName != "ulink" && element.Attribute("url") != null ||
                 Profile == DocBookProfile.DocBook45 && element.Attribute(xlinkHref) != null)) {
                diagnostics.Add(new DocBookDiagnostic("DB016", OfficeDiagnosticSeverity.Error,
                    $"{localName} uses a link target attribute outside the selected {Profile} common-structure profile.", path));
            }
            if (kind == DocBookNodeKind.CrossReference) {
                if (string.IsNullOrWhiteSpace((string?)element.Attribute("linkend"))) {
                    diagnostics.Add(new DocBookDiagnostic("DB017", OfficeDiagnosticSeverity.Error,
                        "xref requires a nonblank linkend target in the bounded common-structure profile.", path));
                }
                if (element.Nodes().Any()) {
                    diagnostics.Add(new DocBookDiagnostic("DB017", OfficeDiagnosticSeverity.Error,
                        "xref must be empty in the bounded common-structure profile.", path));
                }
                if (element.Attribute("href") != null || element.Attribute("url") != null || element.Attribute(xlinkHref) != null) {
                    diagnostics.Add(new DocBookDiagnostic("DB016", OfficeDiagnosticSeverity.Error,
                        $"{localName} uses a link target attribute outside the selected {Profile} common-structure profile.", path));
                }
            }
            if (kind == DocBookNodeKind.Author && element.Nodes().OfType<XText>().Any(text => !string.IsNullOrWhiteSpace(text.Value))) {
                diagnostics.Add(new DocBookDiagnostic("DB018", OfficeDiagnosticSeverity.Error,
                    "author text must be contained by a personname element in the bounded common-structure profile.", path));
            }
            if (kind == DocBookNodeKind.Info && element.Nodes().OfType<XText>().Any(text => !string.IsNullOrWhiteSpace(text.Value))) {
                diagnostics.Add(new DocBookDiagnostic("DB018", OfficeDiagnosticSeverity.Error,
                    $"{localName} cannot contain direct text in the bounded common-structure profile.", path));
            }
            if (kind != DocBookNodeKind.Author && kind != DocBookNodeKind.Info && kind != DocBookNodeKind.CrossReference &&
                (kind != DocBookNodeKind.Unknown && !AllowsDirectText(kind) ||
                 kind == DocBookNodeKind.Unknown && IsSupportedComponent(element)) &&
                element.Nodes().OfType<XText>().Any(text => !string.IsNullOrWhiteSpace(text.Value))) {
                diagnostics.Add(new DocBookDiagnostic("DB018", OfficeDiagnosticSeverity.Error,
                    $"{localName} cannot contain direct text in the bounded common-structure profile.", path));
            }
            if ((kind == DocBookNodeKind.Section || kind == DocBookNodeKind.Figure) &&
                !element.Elements(Namespace + "title").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB011", OfficeDiagnosticSeverity.Warning,
                    $"{element.Name.LocalName} has no title in the bounded common-structure profile.", path));
            }
            if (kind == DocBookNodeKind.Table && element.Name.LocalName == "table" &&
                !element.Elements(Namespace + "title").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB011", OfficeDiagnosticSeverity.Error,
                    "table requires a title in the bounded common-structure profile; use informaltable for titleless content.", path));
            }
            if (kind == DocBookNodeKind.Table && !element.Elements(Namespace + "tgroup").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    $"{element.Name.LocalName} must contain at least one tgroup.", path));
            }
            if (kind == DocBookNodeKind.ListItem && !element.Elements().Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error, "listitem must contain content.", path));
            }
            if ((kind == DocBookNodeKind.ItemizedList || kind == DocBookNodeKind.OrderedList) &&
                !element.Elements(Namespace + "listitem").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    $"{localName} must contain at least one listitem.", path));
            }
            if (kind == DocBookNodeKind.VariableList && !element.Elements(Namespace + "varlistentry").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    "variablelist must contain at least one varlistentry.", path));
            }
            if (element.Name == Namespace + "varlistentry") {
                XElement[] terms = element.Elements(Namespace + "term").ToArray();
                XElement[] listItems = element.Elements(Namespace + "listitem").ToArray();
                bool hasUnsupportedTypedChild = element.Elements().Any(child => child.Name.Namespace == Namespace &&
                    child.Name.LocalName != "term" && child.Name.LocalName != "listitem");
                bool hasMisorderedTerm = listItems.Length == 1 &&
                    listItems[0].ElementsAfterSelf(Namespace + "term").Any();
                if (terms.Length == 0 || listItems.Length != 1 || hasMisorderedTerm ||
                    hasUnsupportedTypedChild) {
                    diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                        "varlistentry must contain one or more terms followed by exactly one listitem.", path));
                }
            }
            if ((kind == DocBookNodeKind.TableHead || kind == DocBookNodeKind.TableBody || localName == "tfoot") &&
                !element.Elements(Namespace + "row").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    $"{localName} must contain at least one row.", path));
            }
            if (kind == DocBookNodeKind.Row && !element.Elements(Namespace + "entry").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    "row must contain at least one entry.", path));
            }
            if (kind == DocBookNodeKind.MediaObject && !element.Elements().Any(child =>
                    child.Name == Namespace + "imageobject" || child.Name == Namespace + "videoobject" ||
                    child.Name == Namespace + "audioobject" || child.Name == Namespace + "textobject" ||
                    child.Name == Namespace + "imageobjectco")) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    "mediaobject must contain at least one media object child.", path));
            }
            if (kind == DocBookNodeKind.ImageObject && !element.Elements(Namespace + "imagedata").Any()) {
                diagnostics.Add(new DocBookDiagnostic("DB012", OfficeDiagnosticSeverity.Error,
                    "imageobject must contain imagedata.", path));
            }
            if (kind == DocBookNodeKind.ImageData && string.IsNullOrWhiteSpace((string?)element.Attribute("fileref"))) {
                diagnostics.Add(new DocBookDiagnostic("DB013", OfficeDiagnosticSeverity.Error, "imagedata requires fileref.", path));
            }
        }
        return new DocBookValidationResult(SchemaProfile, diagnostics.ToArray());
    }

    /// <summary>Returns DocBook XML, preserving the exact unchanged source by default.</summary>
    public string ToDocBook(DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeReportDelivery.Complete(options, "DocBook", () => WriteText(DocBookSaveOptions.Snapshot(options)));
    }

    private string WriteText(DocBookSaveOptions options) {
        if (!HasChanges && options.PreserveUnchangedSource) {
            if (_originalText != null) return OfficeOutputBytes.Check(_originalText, null, options);
            if (_originalBytes != null) return OfficeXmlTextEncoding.Decode(OfficeOutputBytes.Check(_originalBytes, options), _xml.Declaration?.Encoding);
        }
        return Encoding.UTF8.GetString(OfficeOutputBytes.Check(Serialize(options), options));
    }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(_filePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = DocBookSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("DocBook", path, options, 1, saved => Encode(options), cancellationToken);
        _filePath = report.OutputPath;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = DocBookSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("DocBook", stream, options, 1, saved => Encode(options), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(_filePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = DocBookSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("DocBook", path, options, 1, saved => Encode(options), cancellationToken).ConfigureAwait(false);
        _filePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = DocBookSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("DocBook", stream, options, 1, saved => Encode(options), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(DocBookSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = DocBookSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options), options);
    }

    internal void MarkModified() => _modified = true;

    private XElement? FindInfo() {
        if (Profile == DocBookProfile.DocBook52) return RootElement.Element(Namespace + "info");
        return RootElement.Element(Namespace + (Kind == DocBookDocumentKind.Article ? "articleinfo" : "bookinfo"));
    }

    private XElement EnsureInfo() {
        XElement? info = FindInfo();
        if (info != null) return info;
        string name = Profile == DocBookProfile.DocBook52 ? "info" : Kind == DocBookDocumentKind.Article ? "articleinfo" : "bookinfo";
        info = new XElement(Namespace + name); RootElement.AddFirst(info); return info;
    }

    internal XElement ResolveTypedContentParent(XElement requestedParent, string localName) {
        if (localName == "author") {
            if (ReferenceEquals(requestedParent, RootElement)) return EnsureInfo();
            string? infoName = GetComponentInfoElementName(requestedParent);
            if (infoName != null) {
                XElement? info = requestedParent.Element(Namespace + infoName);
                if (info == null) {
                    info = new XElement(Namespace + infoName);
                    requestedParent.AddFirst(info);
                    MarkModified();
                }
                return info;
            }
        }
        if (Kind != DocBookDocumentKind.Book || !ReferenceEquals(requestedParent, RootElement) || IsAllowedBookRootChild(localName)) {
            return requestedParent;
        }
        XElement? chapter = RootElement.Elements(Namespace + "chapter").FirstOrDefault();
        if (chapter != null) return chapter;
        chapter = new XElement(Namespace + "chapter",
            new XElement(Namespace + "title", "Content"));
        RootElement.Add(chapter);
        MarkModified();
        return chapter;
    }

    internal bool CanContainInlineContent(XElement element) {
        DocBookNodeKind kind = DocBookNames.GetKind(element.Name, Namespace);
        return kind == DocBookNodeKind.Title || kind == DocBookNodeKind.Subtitle ||
            kind == DocBookNodeKind.Paragraph || kind == DocBookNodeKind.ProgramListing ||
            kind == DocBookNodeKind.Screen || kind == DocBookNodeKind.Entry;
    }

    internal bool IsInlineOnlyContainer(XElement element) {
        DocBookNodeKind kind = DocBookNames.GetKind(element.Name, Namespace);
        return kind == DocBookNodeKind.Title || kind == DocBookNodeKind.Subtitle ||
            kind == DocBookNodeKind.Paragraph || kind == DocBookNodeKind.ProgramListing ||
            kind == DocBookNodeKind.Screen;
    }

    internal static bool IsInlineChildKind(DocBookNodeKind kind) =>
        kind == DocBookNodeKind.Link || kind == DocBookNodeKind.CrossReference || kind == DocBookNodeKind.IndexTerm;

    private int GetCalsChildOrder(XElement element) {
        if (element.Name.Namespace != Namespace) return -1;
        switch (element.Name.LocalName) {
            case "colspec": return 0;
            case "spanspec": return 1;
            case "thead": return 2;
            case "tfoot": return 3;
            case "tbody": return 4;
            default: return -1;
        }
    }

    internal bool CanAddTypedChild(XElement requestedParent, DocBookNodeKind childKind) {
        if (childKind == DocBookNodeKind.Author &&
            (ReferenceEquals(requestedParent, RootElement) || GetComponentInfoElementName(requestedParent) != null)) return true;
        if (Kind == DocBookDocumentKind.Book && ReferenceEquals(requestedParent, RootElement) &&
            !IsAllowedBookRootChild(DocBookNames.GetElementName(childKind))) {
            return IsComponentTypedChild(childKind);
        }
        return CanContainTypedChild(requestedParent, childKind);
    }

    internal bool CanContainTypedChild(XElement parent, DocBookNodeKind childKind) {
        DocBookNodeKind parentKind = DocBookNames.GetKind(parent.Name, Namespace);
        if (childKind == DocBookNodeKind.Author) {
            return parentKind == DocBookNodeKind.Info || parent.Name == Namespace + "authorgroup";
        }
        if (childKind == DocBookNodeKind.ListItem) {
            return parentKind == DocBookNodeKind.ItemizedList || parentKind == DocBookNodeKind.OrderedList ||
                parent.Name == Namespace + "varlistentry" && parent.Parent is XElement variableList &&
                DocBookNames.GetKind(variableList.Name, Namespace) == DocBookNodeKind.VariableList;
        }
        if (childKind == DocBookNodeKind.TableGroup) return parentKind == DocBookNodeKind.Table;
        if (childKind == DocBookNodeKind.TableHead || childKind == DocBookNodeKind.TableBody) {
            return parentKind == DocBookNodeKind.TableGroup;
        }
        if (childKind == DocBookNodeKind.Row) {
            return parentKind == DocBookNodeKind.TableHead || parentKind == DocBookNodeKind.TableBody ||
                parent.Name == Namespace + "tfoot";
        }
        if (childKind == DocBookNodeKind.Entry) return parentKind == DocBookNodeKind.Row;
        if (childKind == DocBookNodeKind.ImageObject) return parentKind == DocBookNodeKind.MediaObject;
        if (childKind == DocBookNodeKind.ImageData) return parentKind == DocBookNodeKind.ImageObject;
        if (childKind == DocBookNodeKind.Caption) return parentKind == DocBookNodeKind.MediaObject;
        if (ReferenceEquals(parent, RootElement) && Kind == DocBookDocumentKind.Book) {
            return IsAllowedBookRootChild(DocBookNames.GetElementName(childKind));
        }
        if (IsSupportedComponent(parent)) return IsComponentTypedChild(childKind);
        switch (parentKind) {
            case DocBookNodeKind.Info:
                return childKind == DocBookNodeKind.Title || childKind == DocBookNodeKind.Subtitle;
            case DocBookNodeKind.Title:
            case DocBookNodeKind.Subtitle:
            case DocBookNodeKind.Paragraph:
            case DocBookNodeKind.ProgramListing:
            case DocBookNodeKind.Screen:
                return IsInlineChildKind(childKind);
            case DocBookNodeKind.Link:
                return childKind == DocBookNodeKind.IndexTerm;
            case DocBookNodeKind.ItemizedList:
            case DocBookNodeKind.OrderedList:
                return childKind == DocBookNodeKind.ListItem;
            case DocBookNodeKind.ListItem:
            case DocBookNodeKind.Note:
            case DocBookNodeKind.Tip:
            case DocBookNodeKind.Important:
            case DocBookNodeKind.Caution:
            case DocBookNodeKind.Warning:
            case DocBookNodeKind.Caption:
                return IsFlowTypedChild(childKind);
            case DocBookNodeKind.Table:
                return childKind == DocBookNodeKind.TableGroup ||
                    childKind == DocBookNodeKind.Title && parent.Name.LocalName == "table";
            case DocBookNodeKind.TableGroup:
                return childKind == DocBookNodeKind.TableHead || childKind == DocBookNodeKind.TableBody;
            case DocBookNodeKind.TableHead:
            case DocBookNodeKind.TableBody:
                return childKind == DocBookNodeKind.Row;
            case DocBookNodeKind.Row:
                return childKind == DocBookNodeKind.Entry;
            case DocBookNodeKind.Entry:
                return IsInlineChildKind(childKind) || IsFlowTypedChild(childKind);
            case DocBookNodeKind.Figure:
                return childKind == DocBookNodeKind.Title || childKind == DocBookNodeKind.MediaObject;
            case DocBookNodeKind.MediaObject:
                return childKind == DocBookNodeKind.ImageObject || childKind == DocBookNodeKind.Caption;
            case DocBookNodeKind.ImageObject:
                return childKind == DocBookNodeKind.ImageData;
            case DocBookNodeKind.Index:
                return childKind == DocBookNodeKind.Info || childKind == DocBookNodeKind.Title ||
                    childKind == DocBookNodeKind.Subtitle || IsFlowTypedChild(childKind);
            case DocBookNodeKind.Unknown:
                return true;
            default:
                return false;
        }
    }

    internal bool IsSingletonTypedChild(DocBookNodeKind kind) =>
        kind == DocBookNodeKind.Info || kind == DocBookNodeKind.Title || kind == DocBookNodeKind.Subtitle ||
        kind == DocBookNodeKind.TableHead || kind == DocBookNodeKind.TableBody ||
        kind == DocBookNodeKind.ImageData || kind == DocBookNodeKind.Caption;

    internal bool HasTypedChild(XElement requestedParent, DocBookNodeKind childKind) {
        XElement parent = requestedParent;
        if (Kind == DocBookDocumentKind.Book && ReferenceEquals(requestedParent, RootElement) &&
            !IsAllowedBookRootChild(DocBookNames.GetElementName(childKind))) {
            XElement? chapter = RootElement.Elements(Namespace + "chapter").FirstOrDefault();
            if (chapter == null) return false;
            parent = chapter;
        }
        return parent.Elements().Any(child => DocBookNames.GetKind(child.Name, Namespace) == childKind);
    }

    private static bool IsComponentTypedChild(DocBookNodeKind kind) =>
        kind == DocBookNodeKind.Info || kind == DocBookNodeKind.Title || kind == DocBookNodeKind.Subtitle ||
        kind == DocBookNodeKind.Section || kind == DocBookNodeKind.Index || kind == DocBookNodeKind.IndexTerm ||
        IsFlowTypedChild(kind);

    private static bool IsFlowTypedChild(DocBookNodeKind kind) =>
        kind == DocBookNodeKind.Paragraph || kind == DocBookNodeKind.ItemizedList ||
        kind == DocBookNodeKind.OrderedList || kind == DocBookNodeKind.VariableList ||
        kind == DocBookNodeKind.Table || kind == DocBookNodeKind.ProgramListing ||
        kind == DocBookNodeKind.Screen || kind == DocBookNodeKind.Note ||
        kind == DocBookNodeKind.Tip || kind == DocBookNodeKind.Important ||
        kind == DocBookNodeKind.Caution || kind == DocBookNodeKind.Warning ||
        kind == DocBookNodeKind.Figure || kind == DocBookNodeKind.MediaObject || kind == DocBookNodeKind.IndexTerm;

    internal static bool AllowsDirectText(DocBookNodeKind kind) =>
        kind == DocBookNodeKind.Title || kind == DocBookNodeKind.Subtitle ||
        kind == DocBookNodeKind.Paragraph || kind == DocBookNodeKind.Entry ||
        kind == DocBookNodeKind.ProgramListing || kind == DocBookNodeKind.Screen ||
        kind == DocBookNodeKind.Link;

    internal bool CanContainParagraphContent(XElement element) {
        if (GetComponentInfoElementName(element) != null) return true;
        DocBookNodeKind kind = DocBookNames.GetKind(element.Name, Namespace);
        return kind == DocBookNodeKind.ListItem || kind == DocBookNodeKind.Note ||
            kind == DocBookNodeKind.Tip || kind == DocBookNodeKind.Important ||
            kind == DocBookNodeKind.Caution || kind == DocBookNodeKind.Warning ||
            kind == DocBookNodeKind.Caption;
    }

    internal bool IsTitleBearingContainer(XElement element) {
        if (GetComponentInfoElementName(element) != null) return true;
        DocBookNodeKind kind = DocBookNames.GetKind(element.Name, Namespace);
        return kind == DocBookNodeKind.Info || kind == DocBookNodeKind.Table || kind == DocBookNodeKind.Figure;
    }

    internal bool IsSupportedComponent(XElement element) {
        if (element.Name.Namespace != Namespace) return false;
        string localName = element.Name.LocalName;
        return ReferenceEquals(element, RootElement) || DocBookNames.GetKind(element.Name, Namespace) == DocBookNodeKind.Section ||
            localName == "chapter" || localName == "appendix" || localName == "article" ||
            localName == "bibliography" || localName == "glossary" || localName == "index" || localName == "part" ||
            localName == "preface" || localName == "reference" || localName == "setindex";
    }

    internal static bool IsBookOnlyComponentName(string localName) =>
        localName == "chapter" || localName == "part" || localName == "appendix" ||
        localName == "preface" || localName == "reference" || localName == "article";

    internal string? GetComponentInfoElementName(XElement component) {
        string localName = component.Name.LocalName;
        if (!IsSupportedComponent(component)) return null;
        if (Profile == DocBookProfile.DocBook52) return "info";
        switch (localName) {
            case "article": return "articleinfo";
            case "book": return "bookinfo";
            case "section": return "sectioninfo";
            case "sect1": return "sect1info";
            case "sect2": return "sect2info";
            case "sect3": return "sect3info";
            case "sect4": return "sect4info";
            case "sect5": return "sect5info";
            default: return localName + "info";
        }
    }

    private static bool IsAllowedBookRootChild(string localName) {
        switch (localName) {
            case "info":
            case "bookinfo":
            case "title":
            case "subtitle":
            case "titleabbrev":
            case "dedication":
            case "toc":
            case "lot":
            case "glossary":
            case "bibliography":
            case "preface":
            case "chapter":
            case "reference":
            case "part":
            case "article":
            case "appendix":
            case "index":
            case "setindex":
            case "colophon":
                return true;
            default:
                return false;
        }
    }

    private byte[] Encode(DocBookSaveOptions options) =>
        !HasChanges && options.PreserveUnchangedSource && _originalBytes != null ? (byte[])_originalBytes.Clone() : Serialize(options);

    private byte[] Serialize(DocBookSaveOptions options) {
        using var output = new MemoryStream();
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(false),
            Indent = options.Indent,
            OmitXmlDeclaration = false,
            NewLineHandling = NewLineHandling.None
        };
        using (XmlWriter writer = XmlWriter.Create(output, settings)) _xml.Save(writer);
        return output.ToArray();
    }

    private static DocBookDocument ParseOwnedBytes(byte[] bytes, DocBookLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        using var memory = new MemoryStream(bytes, writable: false);
        using var reader = CreateLimitingReader(XmlReader.Create(memory, CreateSettings(options)), options, cancellationToken);
        XDocument xml = XDocument.Load(reader, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        cancellationToken.ThrowIfCancellationRequested();
        DocBookProfile profile = DetectAndValidateShape(xml, options, cancellationToken);
        return new DocBookDocument(xml, profile, bytes, null);
    }

    private static XmlReaderSettings CreateSettings(DocBookLoadOptions options) => new XmlReaderSettings {
        DtdProcessing = DtdProcessing.Parse,
        XmlResolver = null,
        MaxCharactersInDocument = options.MaxXmlCharacters,
        MaxCharactersFromEntities = options.MaxCharactersFromEntities,
        IgnoreComments = false,
        IgnoreProcessingInstructions = false
    };

    private static XmlReader CreateLimitingReader(XmlReader reader, DocBookLoadOptions options, CancellationToken cancellationToken) =>
        new OfficeXmlLimitingReader(reader, "DocBook", options.MaxDepth, options.MaxElements, options.MaxAttributes, cancellationToken);

    private static DocBookProfile DetectAndValidateShape(XDocument xml, DocBookLoadOptions options, CancellationToken cancellationToken) {
        XElement? root = xml.Root;
        if (root == null || (root.Name.LocalName != "article" && root.Name.LocalName != "book"))
            throw new InvalidDataException("The DocBook root must be article or book.");
        DocBookProfile profile;
        if (root.Name.NamespaceName == DocBookSchemaProfiles.DocBook52.NamespaceUri) profile = DocBookProfile.DocBook52;
        else if (root.Name.NamespaceName.Length == 0) profile = DocBookProfile.DocBook45;
        else throw new InvalidDataException($"Unsupported DocBook namespace '{root.Name.NamespaceName}'.");
        RejectUnsupportedEntityDeclarations(xml.DocumentType?.InternalSubset);

        int elements = 0, attributes = 0;
        var stack = new Stack<Tuple<XElement, int>>(); stack.Push(Tuple.Create(root, 0));
        while (stack.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            Tuple<XElement, int> entry = stack.Pop();
            if (entry.Item2 > options.MaxDepth) throw new OfficeLimitExceededException(OfficeLimitOwners.DocBook, "MaxDepth", options.MaxDepth, message: "DocBook input exceeds MaxDepth.");
            if (++elements > options.MaxElements) throw new OfficeLimitExceededException(OfficeLimitOwners.DocBook, "MaxElements", options.MaxElements, message: "DocBook input exceeds MaxElements.");
            attributes = checked(attributes + entry.Item1.Attributes().Count());
            if (attributes > options.MaxAttributes) throw new OfficeLimitExceededException(OfficeLimitOwners.DocBook, "MaxAttributes", options.MaxAttributes, message: "DocBook input exceeds MaxAttributes.");
            foreach (XElement child in entry.Item1.Elements().Reverse()) stack.Push(Tuple.Create(child, entry.Item2 + 1));
        }
        return profile;
    }

    private static void RejectUnsupportedEntityDeclarations(string? internalSubset) {
        if (string.IsNullOrEmpty(internalSubset)) return;
        for (int index = 0; index < internalSubset!.Length;) {
            if (Matches(index, "<?")) {
                int processingInstructionEnd = internalSubset.IndexOf("?>", index + 2, StringComparison.Ordinal);
                index = processingInstructionEnd < 0 ? internalSubset.Length : processingInstructionEnd + 2;
                continue;
            }
            if (Matches(index, "<!--")) {
                int commentEnd = internalSubset.IndexOf("-->", index + 4, StringComparison.Ordinal);
                index = commentEnd < 0 ? internalSubset.Length : commentEnd + 3;
                continue;
            }
            char current = internalSubset[index];
            if (current == '\'' || current == '"') {
                int literalEnd = internalSubset.IndexOf(current, index + 1);
                index = literalEnd < 0 ? internalSubset.Length : literalEnd + 1;
                continue;
            }
            if (!Matches(index, "<!ENTITY")) {
                index++;
                continue;
            }
            int cursor = index + 8;
            SkipWhitespace(ref cursor);
            if (cursor < internalSubset.Length && internalSubset[cursor] == '%') {
                throw UnsupportedEntity();
            }
            while (cursor < internalSubset.Length && !IsXmlWhitespace(internalSubset[cursor])) cursor++;
            SkipWhitespace(ref cursor);
            if (Matches(cursor, "SYSTEM") || Matches(cursor, "PUBLIC")) throw UnsupportedEntity();
            index = cursor;
        }

        void SkipWhitespace(ref int cursor) {
            while (cursor < internalSubset.Length && IsXmlWhitespace(internalSubset[cursor])) cursor++;
        }
        bool Matches(int offset, string value) => offset >= 0 && offset <= internalSubset.Length - value.Length &&
            string.CompareOrdinal(internalSubset, offset, value, 0, value.Length) == 0;
        static bool IsXmlWhitespace(char value) => value == ' ' || value == '\t' || value == '\r' || value == '\n';
        static InvalidDataException UnsupportedEntity() => new InvalidDataException(
            "DocBook internal subsets may use bounded internal general entities, but external and parameter entity declarations are not supported.");
    }

    private static string GetXmlFingerprint(XDocument xml) =>
        (xml.Declaration?.ToString() ?? string.Empty) + "\n" + xml.ToString(SaveOptions.DisableFormatting);
}
