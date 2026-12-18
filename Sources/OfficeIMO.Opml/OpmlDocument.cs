using OfficeIMO.Core.Internal;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Opml;

/// <summary>A source-preserving OPML 1.0/2.0 document with typed editing helpers.</summary>
public sealed partial class OpmlDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Opml;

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

    private OpmlDocument(XDocument xml, byte[]? originalBytes, string? originalText) {
        _xml = xml;
        _originalBytes = originalBytes;
        _originalText = originalText;
        _originalXmlFingerprint = GetXmlFingerprint(xml);
    }

    /// <summary>The declared OPML version text, including a preserved 1.1 declaration.</summary>
    public string DeclaredVersion {
        get => (string?)Root.Attribute("version") ?? string.Empty;
        set {
            Root.SetAttributeValue("version", value ?? throw new ArgumentNullException(nameof(value)));
            MarkModified();
        }
    }

    /// <summary>The effective supported OPML profile.</summary>
    public OpmlVersion Version => DeclaredVersion == "2.0" ? OpmlVersion.Opml20 : OpmlVersion.Opml10;
    /// <summary>True after a typed or extension mutation.</summary>
    public bool IsModified => HasChanges;
    /// <summary>Typed standard head values. Each read returns a view that writes through to the document.</summary>
    [PowerForge.Fluent.Fluent]
    public OpmlHead Head => new OpmlHead(this, HeadElement);
    /// <summary>Top-level outlines in document order.</summary>
    public IReadOnlyList<OpmlOutline> Outlines => BodyElement.Elements("outline").Select(e => new OpmlOutline(this, e)).ToArray();
    /// <summary>Underlying XML for advanced lossless extension inspection.</summary>
    [PowerForge.Fluent.NoFluent]
    public XDocument Xml => _xml;

    private XElement Root => _xml.Root ?? throw new InvalidDataException("The OPML document has no root element.");
    private XElement HeadElement => Root.Element("head") ?? throw new InvalidDataException("The OPML document has no head element.");
    private XElement BodyElement => Root.Element("body") ?? throw new InvalidDataException("The OPML document has no body element.");

    /// <summary>Creates an empty OPML document.</summary>
    public static OpmlDocument Create(OpmlCreateOptions? options = null) {
        OpmlVersion version = options?.Version ?? OpmlVersion.Opml20;
        string declared;
        switch (version) {
            case OpmlVersion.Opml10: declared = "1.0"; break;
            case OpmlVersion.Opml20: declared = "2.0"; break;
            default: throw new ArgumentOutOfRangeException(nameof(options), "Unknown OPML version.");
        }
        var xml = new XDocument(new XDeclaration("1.0", "utf-8", null),
            new XElement("opml", new XAttribute("version", declared), new XElement("head"), new XElement("body")));
        return new OpmlDocument(xml, null, null) { _modified = true };
    }

    /// <summary>Parses OPML text with secure, bounded XML settings.</summary>
    public static OpmlDocument Parse(string text, OpmlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Opml", options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(text);
        options ??= new OpmlLoadOptions();
        options.Validate();
        if (text.Length > options.MaxXmlCharacters) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Opml, nameof(OpmlLoadOptions.MaxXmlCharacters), options.MaxXmlCharacters,
                text.Length, "OPML input exceeds MaxXmlCharacters.");
        }
        cancellationToken.ThrowIfCancellationRequested();
        XDocument xml = ParseXml(new StringReader(text), options, cancellationToken);
        ValidateShapeAndLimits(xml, options, cancellationToken);
        return new OpmlDocument(xml, null, text);
    });

    /// <summary>Loads an OPML file.</summary>
    public static OpmlDocument Load(string path, OpmlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        string fullPath = Path.GetFullPath(path);
        using var stream = File.OpenRead(fullPath);
        var document = Load(stream, options, cancellationToken);
        document._filePath = fullPath;
        return document;
    }

    /// <summary>Loads OPML from a caller-owned stream without changing a seekable stream's position.</summary>
    public static OpmlDocument Load(Stream stream, OpmlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Opml, options?.OnReport, () => {
        options ??= new OpmlLoadOptions();
        options.Validate();
        byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        return ParseBytes(bytes, options, cancellationToken);
    });

    /// <summary>Asynchronously loads a OPML file and binds the document to its full path.</summary>
    public static async Task<OpmlDocument> LoadAsync(string path, OpmlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        string fullPath = Path.GetFullPath(path);
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, useAsync: true);
        var document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document._filePath = fullPath;
        return document;
    }

    /// <summary>Loads OPML asynchronously from a caller-owned stream.</summary>
    public static Task<OpmlDocument> LoadAsync(Stream stream, OpmlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Opml, options?.OnReport, async () => {
        options ??= new OpmlLoadOptions();
        options.Validate();
        byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, options.MaxInputBytes).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return ParseBytes(bytes, options, cancellationToken);
    });

    /// <summary>Adds a top-level outline.</summary>
    public OpmlOutline AddOutline(string text) {
        var element = new XElement("outline", new XAttribute("text", text ?? throw new ArgumentNullException(nameof(text))));
        BodyElement.Add(element);
        MarkModified();
        return new OpmlOutline(this, element);
    }

    /// <summary>Validates the supported OPML profile with a bounded diagnostic budget, without discarding extension content.</summary>
    public OpmlValidationResult Validate(OpmlValidationOptions? options = null, CancellationToken cancellationToken = default) {
        options ??= new OpmlValidationOptions();
        options.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new OpmlDiagnosticCollector(options.MaxDetailedDiagnosticsPerCode);
        bool validateWebAddressesAndFlags = options.ValidateWebAddressesAndFlags;
        void ValidateElementOnlyText(XElement element, string path) {
            foreach (XNode node in element.Nodes()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (node is not XText text || string.IsNullOrWhiteSpace(text.Value)) continue;
                diagnostics.Add(new OpmlDiagnostic("OPML014", OfficeDiagnosticSeverity.Error,
                    $"The {element.Name.LocalName} element cannot contain direct text.", path));
                break;
            }
        }
        void ValidateWebAddress(string? value, string path) {
            if (value == null || IsAbsoluteWebAddress(value)) return;
            diagnostics.Add(new OpmlDiagnostic("OPML015", OfficeDiagnosticSeverity.Error,
                "The OPML field requires an absolute HTTP or HTTPS address.", path));
        }
        void ValidateOutlineFlag(OpmlOutline outline, string name, string path) {
            string? value = outline.GetAttribute(name);
            if (value == null || value == "true" || value == "false") return;
            diagnostics.Add(new OpmlDiagnostic("OPML016", OfficeDiagnosticSeverity.Error,
                $"The OPML {name} field requires true or false.", path + "/@" + name));
        }
        XElement? root = _xml.Root;
        string declaredVersion = (string?)root?.Attribute("version") ?? string.Empty;
        OpmlVersion profile = declaredVersion == "2.0" ? OpmlVersion.Opml20 : OpmlVersion.Opml10;
        if (root == null || root.Name != "opml") {
            diagnostics.Add(new OpmlDiagnostic("OPML003", OfficeDiagnosticSeverity.Error,
                "The document root must be opml in no namespace.", "/"));
        }

        var rootChildrenList = new List<XElement>();
        if (root != null) {
            foreach (XElement child in root.Elements()) {
                cancellationToken.ThrowIfCancellationRequested();
                rootChildrenList.Add(child);
            }
        }
        XElement[] rootChildren = rootChildrenList.ToArray();
        XElement[] headElements = rootChildren.Where(element => element.Name == "head").ToArray();
        XElement[] bodyElements = rootChildren.Where(element => element.Name == "body").ToArray();
        if (root != null) ValidateElementOnlyText(root, "/opml");
        if (headElements.Length == 1) ValidateElementOnlyText(headElements[0], "/opml/head");
        if (bodyElements.Length == 1) ValidateElementOnlyText(bodyElements[0], "/opml/body");
        if (headElements.Length != 1 || bodyElements.Length != 1) {
            diagnostics.Add(new OpmlDiagnostic("OPML004", OfficeDiagnosticSeverity.Error,
                "An OPML document requires exactly one head and one body element.", "/opml"));
        } else {
            if (Array.IndexOf(rootChildren, headElements[0]) > Array.IndexOf(rootChildren, bodyElements[0])) {
                diagnostics.Add(new OpmlDiagnostic("OPML005", OfficeDiagnosticSeverity.Error,
                    "The OPML head element must precede the body element.", "/opml"));
            }
        }

        if (declaredVersion != "1.0" && declaredVersion != "1.1" && declaredVersion != "2.0") {
            diagnostics.Add(new OpmlDiagnostic("OPML001", OfficeDiagnosticSeverity.Error,
                $"Unsupported OPML version '{declaredVersion}'.", "/opml/@version"));
        } else if (declaredVersion == "1.1") {
            diagnostics.Add(new OpmlDiagnostic("OPML002", OfficeDiagnosticSeverity.Information,
                "OPML 1.1 is interpreted using the OPML 1.0 profile.", "/opml/@version"));
        }

        if (headElements.Length == 1) {
            int lastStandardOrder = -1;
            var seenStandardElements = new HashSet<string>(StringComparer.Ordinal);
            foreach (XElement child in headElements[0].Elements()) {
                cancellationToken.ThrowIfCancellationRequested();
                int standardOrder = OpmlHead.GetStandardElementOrder(child.Name);
                if (standardOrder < 0) continue;
                if (!seenStandardElements.Add(child.Name.LocalName)) {
                    diagnostics.Add(new OpmlDiagnostic("OPML007", OfficeDiagnosticSeverity.Error,
                        $"The standard head element '{child.Name.LocalName}' appears more than once.",
                        "/opml/head/" + child.Name.LocalName));
                }
                if (standardOrder < lastStandardOrder) {
                    diagnostics.Add(new OpmlDiagnostic("OPML006", OfficeDiagnosticSeverity.Error,
                        $"The standard head element '{child.Name.LocalName}' is out of OPML schema order.",
                        "/opml/head/" + child.Name.LocalName));
                } else {
                    lastStandardOrder = standardOrder;
                }
                if (validateWebAddressesAndFlags && (child.Name == "ownerId" || child.Name == "docs")) {
                    ValidateWebAddress(OpmlHead.ReadScalarText(child), "/opml/head/" + child.Name.LocalName);
                }
            }
        }

        if (bodyElements.Length == 1) {
            bool hasDirectOutline = false;
            foreach (XElement child in bodyElements[0].Elements()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.Name != "outline") continue;
                hasDirectOutline = true;
                break;
            }
            if (!hasDirectOutline) {
                diagnostics.Add(new OpmlDiagnostic("OPML013", OfficeDiagnosticSeverity.Error,
                    "The OPML body requires at least one direct outline child.", "/opml/body"));
            }
        }

        int index = 0;
        IEnumerable<OpmlOutline> outlines = bodyElements.Length == 1
            ? bodyElements[0].Descendants("outline").Select(element => new OpmlOutline(this, element))
            : Enumerable.Empty<OpmlOutline>();
        foreach (OpmlOutline outline in outlines) {
            cancellationToken.ThrowIfCancellationRequested();
            string path = $"/opml/body//outline[{++index}]";
            ValidateElementOnlyText(outline.Element, path);
            if (outline.Element.Attribute("text") == null) {
                diagnostics.Add(new OpmlDiagnostic("OPML010", OfficeDiagnosticSeverity.Error,
                    "Every outline requires a text attribute.", path));
            }
            bool isSubscription = string.Equals(outline.Type, "rss", StringComparison.OrdinalIgnoreCase);
            bool isLinkOrInclude = string.Equals(outline.Type, "link", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(outline.Type, "include", StringComparison.OrdinalIgnoreCase);
            string? xmlUrl = outline.XmlUrl;
            string? url = outline.Url;
            if (isSubscription && string.IsNullOrWhiteSpace(xmlUrl)) {
                diagnostics.Add(new OpmlDiagnostic("OPML011", OfficeDiagnosticSeverity.Error,
                    "An rss subscription outline requires xmlUrl.", path));
            }
            if (isLinkOrInclude && string.IsNullOrWhiteSpace(url)) {
                diagnostics.Add(new OpmlDiagnostic("OPML012", OfficeDiagnosticSeverity.Error,
                    "A link/include outline requires url.", path));
            }
            if (!validateWebAddressesAndFlags) continue;

            if (isSubscription) {
                if (!string.IsNullOrWhiteSpace(xmlUrl)) ValidateWebAddress(xmlUrl, path + "/@xmlUrl");
                ValidateWebAddress(outline.HtmlUrl, path + "/@htmlUrl");
            }
            if (isLinkOrInclude && !string.IsNullOrWhiteSpace(url)) ValidateWebAddress(url, path + "/@url");
            ValidateOutlineFlag(outline, "isComment", path);
            ValidateOutlineFlag(outline, "isBreakpoint", path);
        }
        return new OpmlValidationResult(profile, diagnostics.ToArray());
    }

    private static bool IsAbsoluteWebAddress(string value) =>
        Uri.TryCreate(value, UriKind.Absolute, out Uri? address) && address.IsWellFormedOriginalString() &&
        (address.Scheme == Uri.UriSchemeHttp || address.Scheme == Uri.UriSchemeHttps) && address.Host.Length > 0;

    /// <summary>Returns OPML text, preserving the exact input while unchanged by default.</summary>
    public string ToOpml(OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeReportDelivery.Complete(options, "OPML", () => WriteText(OpmlSaveOptions.Snapshot(options)));
    }

    private string WriteText(OpmlSaveOptions options) {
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
    public OfficeConversionReport Save(OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(_filePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OpmlSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("OPML", path, options, BodyElement.Descendants("outline").Count(), saved => Encode(options), cancellationToken);
        _filePath = report.OutputPath;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OpmlSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("OPML", stream, options, BodyElement.Descendants("outline").Count(), saved => Encode(options), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(_filePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OpmlSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("OPML", path, options, BodyElement.Descendants("outline").Count(), saved => Encode(options), cancellationToken).ConfigureAwait(false);
        _filePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OpmlSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("OPML", stream, options, BodyElement.Descendants("outline").Count(), saved => Encode(options), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(OpmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = OpmlSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options), options);
    }

    internal void MarkModified() => _modified = true;

    internal IEnumerable<OpmlOutline> Descendants() =>
        BodyElement.Descendants("outline").Select(e => new OpmlOutline(this, e));

    private byte[] Encode(OpmlSaveOptions options) =>
        !HasChanges && options.PreserveUnchangedSource && _originalBytes != null ? (byte[])_originalBytes.Clone() : Serialize(options);

    private byte[] Serialize(OpmlSaveOptions options) {
        using var output = new MemoryStream();
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(false),
            Indent = options.Indent,
            OmitXmlDeclaration = false,
            // XML readers normalize literal attribute whitespace. Entitize it to preserve the value on reopen.
            NewLineHandling = NewLineHandling.Entitize
        };
        using (XmlWriter writer = XmlWriter.Create(output, settings)) _xml.Save(writer);
        return output.ToArray();
    }

    private static OpmlDocument ParseBytes(byte[] bytes, OpmlLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        using var memory = new MemoryStream(bytes, writable: false);
        using var reader = CreateLimitingReader(XmlReader.Create(memory, CreateSettings(options)), options, cancellationToken);
        XDocument xml = XDocument.Load(reader, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        cancellationToken.ThrowIfCancellationRequested();
        ValidateShapeAndLimits(xml, options, cancellationToken);
        return new OpmlDocument(xml, (byte[])bytes.Clone(), null);
    }

    private static XDocument ParseXml(TextReader source, OpmlLoadOptions options, CancellationToken cancellationToken) {
        try {
            using var reader = CreateLimitingReader(XmlReader.Create(source, CreateSettings(options)), options, cancellationToken);
            XDocument result = XDocument.Load(reader, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
            cancellationToken.ThrowIfCancellationRequested();
            return result;
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Office) {
            // Parse(string) has no load wrapper, so the shared XML reader's limits are re-owned here.
            throw exception.WithOwner(OfficeLimitOwners.Opml);
        } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Opml, nameof(OpmlLoadOptions.MaxXmlCharacters), options.MaxXmlCharacters,
                message: exception.Message, innerException: exception);
        }
    }

    private static XmlReaderSettings CreateSettings(OpmlLoadOptions options) => new XmlReaderSettings {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = options.MaxXmlCharacters,
        MaxCharactersFromEntities = 0,
        IgnoreComments = false,
        IgnoreProcessingInstructions = false
    };

    private static XmlReader CreateLimitingReader(XmlReader reader, OpmlLoadOptions options, CancellationToken cancellationToken) =>
        new OfficeXmlLimitingReader(reader, "OPML", options.MaxDepth, options.MaxElements, options.MaxAttributes,
            cancellationToken, "outline", string.Empty, options.MaxOutlines, "MaxOutlines");

    private static void ValidateShapeAndLimits(XDocument xml, OpmlLoadOptions options, CancellationToken cancellationToken) {
        XElement? root = xml.Root;
        if (root == null || root.Name != "opml") throw new InvalidDataException("The document root must be opml in no namespace.");
        if (root.Elements("head").Count() != 1 || root.Elements("body").Count() != 1) {
            throw new InvalidDataException("An OPML document requires exactly one head and one body element.");
        }
        XElement[] rootChildren = root.Elements().ToArray();
        if (Array.IndexOf(rootChildren, root.Element("head")!) > Array.IndexOf(rootChildren, root.Element("body")!)) {
            throw new InvalidDataException("The OPML head element must precede the body element.");
        }
        int elements = 0;
        int outlines = 0;
        int attributes = 0;
        var stack = new Stack<Tuple<XElement, int>>();
        stack.Push(Tuple.Create(root, 0));
        while (stack.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            Tuple<XElement, int> entry = stack.Pop();
            if (entry.Item2 > options.MaxDepth) throw Limit(nameof(OpmlLoadOptions.MaxDepth), options.MaxDepth);
            if (++elements > options.MaxElements) throw Limit(nameof(OpmlLoadOptions.MaxElements), options.MaxElements);
            attributes = checked(attributes + entry.Item1.Attributes().Count());
            if (attributes > options.MaxAttributes) throw Limit(nameof(OpmlLoadOptions.MaxAttributes), options.MaxAttributes);
            if (entry.Item1.Name == "outline" && ++outlines > options.MaxOutlines) throw Limit(nameof(OpmlLoadOptions.MaxOutlines), options.MaxOutlines);
            foreach (XElement child in entry.Item1.Elements().Reverse()) stack.Push(Tuple.Create(child, entry.Item2 + 1));
        }
    }

    private static OfficeLimitExceededException Limit(string limitName, long limit) =>
        new(OfficeLimitOwners.Opml, limitName, limit, message: "OPML input exceeds " + limitName + ".");

    private bool HasChanges => _modified || !string.Equals(_originalXmlFingerprint, GetXmlFingerprint(_xml), StringComparison.Ordinal);

    private static string GetXmlFingerprint(XDocument xml) =>
        (xml.Declaration?.ToString() ?? string.Empty) + "\n" + xml.ToString(SaveOptions.DisableFormatting);
}
