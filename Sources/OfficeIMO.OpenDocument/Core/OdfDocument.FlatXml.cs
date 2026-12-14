using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
namespace OfficeIMO.OpenDocument;

public abstract partial class OdfDocument {
    /// <summary>Projects this package into a single flat OpenDocument XML tree.</summary>
    public XDocument ToFlatXml() {
        EnsureFirstPageStoriesAreSupported(OdfCompatibilityProfile.PreserveSource);
        XElement root = new XElement(OdfNamespaces.Office + "document");
        OdfXmlCodec.AddStandardNamespaces(root);
        root.SetAttributeValue(OdfNamespaces.Office + "version", Version.ToToken());
        root.SetAttributeValue(OdfNamespaces.Office + "mimetype", OdfMediaTypes.ForKind(Kind));

        XDocument content = new XDocument(GetXml("content.xml"));
        XDocument styles = Package.ContainsEntry("styles.xml") ? GetXml("styles.xml") : OdfPackageTemplates.CreateStyles(Version);
        styles = PrepareFlatStyleScopes(content, styles);
        XDocument meta = Package.ContainsEntry("meta.xml") ? GetXml("meta.xml") : OdfPackageTemplates.CreateMetadata(Version);
        XDocument settings = Package.ContainsEntry("settings.xml") ? GetXml("settings.xml") : OdfPackageTemplates.CreateSettings(Version);
        AddClone(root, meta.Root?.Element(OdfNamespaces.Office + "meta"));
        XElement? flatSettings = settings.Root?.Element(OdfNamespaces.Office + "settings");
        if (flatSettings != null && flatSettings.HasElements) AddClone(root, flatSettings);
        AddClone(root, content.Root?.Element(OdfNamespaces.Office + "scripts"));
        root.Add(MergeContainers(OdfNamespaces.Office + "font-face-decls", content.Root, styles.Root));
        AddClone(root, styles.Root?.Element(OdfNamespaces.Office + "styles"));
        root.Add(MergeFlatAutomaticStyles(content.Root, styles.Root));
        AddClone(root, styles.Root?.Element(OdfNamespaces.Office + "master-styles"));
        XElement body = new XElement(content.Root?.Element(OdfNamespaces.Office + "body")
            ?? throw new InvalidDataException("OpenDocument content has no body."));
        root.Add(body);
        EmbedFlatBinaryData(root);
        return new XDocument(new XDeclaration("1.0", "UTF-8", null), root);
    }

    /// <summary>Writes flat OpenDocument XML and reports the package entries it cannot carry.</summary>
    public OdfSaveReport SaveFlatXml(Stream destination) {
        XDocument flat = ToFlatXml();
        byte[] bytes = OdfXmlCodec.Save(flat);
        OfficeStreamWriter.WriteAllBytes(destination, bytes);
        return CreateFlatXmlSaveReport();
    }

    /// <summary>Writes flat OpenDocument XML to a path and reports the package entries it cannot carry.</summary>
    public OdfSaveReport SaveFlatXml(string path) {
        ArgumentNullException.ThrowIfNull(path);
        string fullPath = Path.GetFullPath(path);
        XDocument flat = ToFlatXml();
        byte[] bytes = OdfXmlCodec.Save(flat);
        OfficeFileCommit.WriteAllBytes(fullPath, bytes);
        return (OdfSaveReport)CreateFlatXmlSaveReport().WithOutputPath(fullPath);
    }

    /// <summary>Loads a flat ODT, ODS, ODP, or ODG XML document.</summary>
    public static OdfDocument LoadFlatXml(Stream stream, OdfLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Flat OpenDocument stream must be readable.", nameof(stream));
        OdfLoadOptions effective = (options ?? new OdfLoadOptions()).Normalize();
        byte[] bytes = OdfAdmission.ReadSnapshot(stream, effective.MaxPackageBytes);
        XDocument flat = OdfXmlCodec.Load(bytes, "flat-document.xml", effective.MaxXmlCharacters, effective.MaxXmlDepth);
        return LoadFlatXml(flat, effective);
    });

    /// <summary>Loads a flat ODT, ODS, ODP, or ODG XML document from a path.</summary>
    public static OdfDocument LoadFlatXml(string path, OdfLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => {
        ArgumentNullException.ThrowIfNull(path);
        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath)) throw new FileNotFoundException("Flat OpenDocument file does not exist.", fullPath);
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return LoadFlatXml(stream, options);
    });

    private static OdfDocument LoadFlatXml(XDocument flat, OdfLoadOptions options) {
        XElement root = flat.Root ?? throw new InvalidDataException("Flat OpenDocument XML has no root element.");
        if (root.Name != OdfNamespaces.Office + "document") throw new InvalidDataException("Flat OpenDocument root must be office:document.");
        string mediaType = (string?)root.Attribute(OdfNamespaces.Office + "mimetype") ?? string.Empty;
        if (!OdfMediaTypes.TryGetKind(mediaType, out OdfDocumentKind kind)) throw new InvalidDataException("Unsupported flat OpenDocument media type '" + mediaType + "'.");
        if (options.DeferBinaryPayloads && root.Descendants(OdfNamespaces.Office + "binary-data").Any())
            throw new NotSupportedException("Deferred OpenDocument binary payloads do not support inline flat-XML binary-data; the ordinary profile decodes those payloads eagerly.");
        string? versionToken = (string?)root.Attribute(OdfNamespaces.Office + "version");
        if (!OdfVersionExtensions.TryParse(versionToken, out OdfVersion version)) version = OdfVersion.V1_4;
        OdfPackage package = OdfPackage.Create(kind, version);
        ExtractFlatBinaryData(root, package, options);

        XDocument content = OdfPackageTemplates.CreateContent(kind, version);
        ReplaceContainer(content.Root!, OdfNamespaces.Office + "scripts", root.Element(OdfNamespaces.Office + "scripts"));
        ReplaceContainer(content.Root!, OdfNamespaces.Office + "font-face-decls", root.Element(OdfNamespaces.Office + "font-face-decls"));
        XElement body = new XElement(root.Element(OdfNamespaces.Office + "body")
            ?? throw new InvalidDataException("Flat OpenDocument XML has no office:body."));
        ReplaceContainer(content.Root!, OdfNamespaces.Office + "body", body);

        XDocument styles = OdfPackageTemplates.CreateStyles(version);
        ReplaceContainer(styles.Root!, OdfNamespaces.Office + "font-face-decls", root.Element(OdfNamespaces.Office + "font-face-decls"));
        ReplaceContainer(styles.Root!, OdfNamespaces.Office + "styles", root.Element(OdfNamespaces.Office + "styles"));
        ReplaceContainer(styles.Root!, OdfNamespaces.Office + "master-styles", root.Element(OdfNamespaces.Office + "master-styles"));
        SplitFlatAutomaticStyles(root, content.Root!, styles.Root!);

        XDocument meta = OdfPackageTemplates.CreateMetadata(version);
        ReplaceContainer(meta.Root!, OdfNamespaces.Office + "meta", root.Element(OdfNamespaces.Office + "meta"));
        XDocument settings = OdfPackageTemplates.CreateSettings(version);
        XElement? flatSettings = root.Element(OdfNamespaces.Office + "settings");
        if (flatSettings != null) ReplaceContainer(settings.Root!, OdfNamespaces.Office + "settings", flatSettings);

        package.AddOrReplaceEntry("content.xml", OdfXmlCodec.Save(content), "text/xml");
        package.AddOrReplaceEntry("styles.xml", OdfXmlCodec.Save(styles), "text/xml");
        package.AddOrReplaceEntry("meta.xml", OdfXmlCodec.Save(meta), "text/xml");
        package.AddOrReplaceEntry("settings.xml", OdfXmlCodec.Save(settings), "text/xml");
        package = OdfPackage.Load(package.Write(new OdfSaveOptions {
            CompatibilityProfile = OdfCompatibilityProfile.PreserveSource
        }), options);
        return CreateForPackage(package, null);
    }

    private void EmbedFlatBinaryData(XElement flatRoot) {
        foreach (XElement image in FlatImages(flatRoot)) {
            string? href = (string?)image.Attribute(OdfNamespaces.XLink + "href");
            if (string.IsNullOrWhiteSpace(href) || href!.Contains("://")) continue;
            string normalized = OdfPackagePath.NormalizeHref(href);
            if (!Package.ContainsEntry(normalized)) continue;
            OdfPackageEntry entry = Package.GetRequiredEntry(normalized);
            image.SetAttributeValue(OdfNamespaces.XLink + "href", null);
            image.SetAttributeValue(OdfNamespaces.XLink + "type", null);
            image.SetAttributeValue(OdfNamespaces.XLink + "show", null);
            image.SetAttributeValue(OdfNamespaces.XLink + "actuate", null);
            // Fill-image permits binary data but has no draw:mime-type attribute.
            if (image.Name == OdfNamespaces.Draw + "image") image.SetAttributeValue(OdfNamespaces.Draw + "mime-type", entry.MediaType);
            image.Elements(OdfNamespaces.Office + "binary-data").Remove();
            // The image payload precedes draw-text content in the ODF child sequence.
            image.AddFirst(new XElement(OdfNamespaces.Office + "binary-data", Convert.ToBase64String(entry.GetOriginalBytes())));
        }
    }

    private static void ExtractFlatBinaryData(XElement flatRoot, OdfPackage package, OdfLoadOptions options) {
        int index = 1;
        foreach (XElement image in FlatImages(flatRoot).ToList()) {
            XElement? binary = image.Element(OdfNamespaces.Office + "binary-data");
            if (binary == null) continue;
            bool fillImage = image.Name == OdfNamespaces.Draw + "fill-image";
            byte[] data;
            try { data = OfficeBase64.FromBase64String(new string(binary.Value.Where(character => !char.IsWhiteSpace(character)).ToArray())); }
            catch (FormatException ex) { throw new InvalidDataException("Flat OpenDocument image contains invalid base64 data.", ex); }
            if (data.LongLength > options.MaxEntryUncompressedBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxEntryUncompressedBytes", options.MaxEntryUncompressedBytes, message: "Flat OpenDocument image exceeds MaxEntryUncompressedBytes.");
            string? mediaType = (string?)image.Attribute(OdfNamespaces.Draw + "mime-type");
            string extension;
            if (OfficeImageReader.TryValidateContent(data, fileName: null, out OfficeImageInfo imageInfo)) {
                if (!OdfImageFormats.TryGetExtension(imageInfo.Format, out string detectedExtension)) {
                    if (!fillImage) throw new InvalidDataException("Flat OpenDocument image content uses unsupported detected format '" + imageInfo.Format + "'.");
                    // Common fills retain recognized resources even when their paint is not projected.
                    detectedExtension = OfficeImageInfo.GetDefaultExtension(imageInfo.Format);
                    if (detectedExtension == ".bin") throw new InvalidDataException("Flat OpenDocument fill image has an unknown resource format.");
                }
                extension = detectedExtension;
            } else if (OfficeImageReader.TryIdentifyByContent(data, fileName: null, out OfficeImageInfo identifiedInfo)) {
                throw new InvalidDataException(
                    "Flat OpenDocument image contains malformed or incomplete '" + identifiedInfo.Format + "' content.");
            } else if (OdfImageFormats.TryGetFormat(mediaType, out OfficeImageFormat declaredFormat) &&
                       OdfImageFormats.TryGetExtension(declaredFormat, out string declaredExtension)) {
                extension = declaredExtension;
            } else if (data.Length >= 6 && Encoding.ASCII.GetString(data, 0, 6) == "VCLMTF") {
                // LibreOffice stores drawing previews as StarView metafiles. Preserve bounded opaque bytes;
                // this is a container mapping, not validation or rendering support for SVM.
                extension = ".svm";
            } else {
                throw new InvalidDataException("Flat OpenDocument image has neither a supported media type nor identifiable image content.");
            }
            if (extension == ".svg") {
                // Ordinary image projection retains its established SVG safety normalization.
                // Unprojected fill resources remain bounded source data, including producer metadata.
                if (fillImage) {
                    if (!OfficeSvgDrawingReader.IsWithinSafetyLimits(data))
                        throw new InvalidDataException("Flat OpenDocument SVG fill image exceeds the bounded resource profile.");
                } else {
                    if (!OfficeSvgDrawingReader.TryRead(data, out OfficeDrawing? drawing) || drawing == null)
                        throw new InvalidDataException("Flat OpenDocument SVG image is not a supported bounded vector image.");
                    data = Encoding.UTF8.GetBytes(OfficeDrawingSvgExporter.ToSvg(drawing));
                }
            }
            string path = "Pictures/flat-image" + index++.ToString(CultureInfo.InvariantCulture) + extension;
            OdfImageFormats.TryGetMediaType(extension, out string resolvedMediaType);
            if (fillImage && resolvedMediaType.Length == 0) resolvedMediaType = OfficeImageInfo.GetMimeTypeFromExtension(extension);
            if (extension == ".svm") resolvedMediaType = "application/x-openoffice-gdimetafile";
            package.AddOrReplaceEntry(path, data, resolvedMediaType);
            image.SetAttributeValue(OdfNamespaces.XLink + "href", path);
            image.SetAttributeValue(OdfNamespaces.XLink + "type", "simple");
            image.SetAttributeValue(OdfNamespaces.XLink + "show", "embed");
            image.SetAttributeValue(OdfNamespaces.XLink + "actuate", "onLoad");
            binary.Remove();
        }
    }

    private static XElement MergeContainers(XName name, params XElement?[] roots) {
        var result = new XElement(name);
        foreach (XElement? root in roots) {
            XElement? source = root?.Element(name);
            if (source != null) result.Add(source.Nodes().Select(CloneNode));
        }
        return result;
    }

    private static void SplitFlatAutomaticStyles(XElement flatRoot, XElement contentRoot, XElement? stylesRoot) {
        XElement? source = flatRoot.Element(OdfNamespaces.Office + "automatic-styles");
        if (source == null) {
            ReplaceContainer(contentRoot, OdfNamespaces.Office + "automatic-styles", null);
            if (stylesRoot != null) ReplaceContainer(stylesRoot, OdfNamespaces.Office + "automatic-styles", null);
            return;
        }

        XElement[] automaticStyles = source.Elements().ToArray();
        var stylesByName = new Dictionary<string, List<XElement>>(StringComparer.Ordinal);
        foreach (XElement element in automaticStyles) {
            string? name = (string?)element.Attribute(OdfNamespaces.Style + "name");
            if (string.IsNullOrEmpty(name)) continue;
            string key = DefinitionKey(element, false);
            if (!stylesByName.TryGetValue(key, out List<XElement>? namedStyles)) {
                namedStyles = new List<XElement>();
                stylesByName.Add(key, namedStyles);
            }
            namedStyles.Add(element);
        }

        HashSet<XElement> Reachable(XElement? references, bool includeLayouts) {
            var found = new HashSet<XElement>();
            var pending = new Queue<string>();
            var queued = new HashSet<string>(StringComparer.Ordinal);
            void Queue(XElement element) {
                foreach (XAttribute attribute in element.DescendantsAndSelf().Attributes()) {
                    string? kind = ReferenceKind(attribute);
                    if (kind == null) continue;
                    string[] names = attribute.Name.LocalName == "class-names" ? attribute.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries) : new[] { attribute.Value };
                    foreach (string name in names) {
                        string key = kind + "\0" + name;
                        if (queued.Add(key)) pending.Enqueue(key);
                    }
                }
            }
            if (references != null) Queue(references);
            // Include data/list bindings in common definitions owned by styles.xml.
            if (includeLayouts && flatRoot.Element(OdfNamespaces.Office + "styles") is XElement common) Queue(common);
            if (includeLayouts) foreach (XElement element in automaticStyles) {
                if (element.Name == OdfNamespaces.Style + "page-layout" || element.Name == OdfNamespaces.Style + "presentation-page-layout") {
                    found.Add(element); Queue(element);
                }
            }
            while (pending.Count > 0) {
                if (!stylesByName.TryGetValue(pending.Dequeue(), out List<XElement>? namedStyles)) continue;
                foreach (XElement element in namedStyles) if (found.Add(element)) Queue(element);
            }
            return found;
        }
        HashSet<XElement> styleScopedElements = Reachable(flatRoot.Element(OdfNamespaces.Office + "master-styles"), true);
        HashSet<XElement> contentScopedElements = Reachable(flatRoot.Element(OdfNamespaces.Office + "body"), false);
        var styleScoped = new List<XElement>();
        var contentScoped = new List<XElement>();
        foreach (XElement element in automaticStyles) {
            if (styleScopedElements.Contains(element)) styleScoped.Add(new XElement(element));
            if (contentScopedElements.Contains(element) || !styleScopedElements.Contains(element)) contentScoped.Add(new XElement(element));
        }

        ReplaceContainer(contentRoot, OdfNamespaces.Office + "automatic-styles",
            new XElement(OdfNamespaces.Office + "automatic-styles", contentScoped));
        if (stylesRoot != null) ReplaceContainer(stylesRoot, OdfNamespaces.Office + "automatic-styles",
            new XElement(OdfNamespaces.Office + "automatic-styles", styleScoped));
    }

    private static void ReplaceContainer(XElement root, XName name, XElement? source) {
        XElement? current = root.Element(name);
        XElement replacement = source == null ? new XElement(name) : new XElement(source);
        if (current == null) root.Add(replacement); else current.ReplaceWith(replacement);
    }

    private static void AddClone(XElement target, XElement? source) { if (source != null) target.Add(new XElement(source)); }
    private static XNode CloneNode(XNode node) => node is XElement element ? new XElement(element) :
        node is XText text ? new XText(text.Value) : node is XComment comment ? new XComment(comment.Value) : new XText(node.ToString());

    private OdfSaveReport CreateFlatXmlSaveReport() {
        var represented = new HashSet<string>(StringComparer.Ordinal) {
            "mimetype", "content.xml", "styles.xml", "meta.xml", "settings.xml", "META-INF/manifest.xml"
        };
        XDocument content = GetXml("content.xml");
        XDocument styles = Package.ContainsEntry("styles.xml") ? GetXml("styles.xml") : OdfPackageTemplates.CreateStyles(Version);
        AddRepresentedImages(content, represented);
        AddRepresentedImages(styles, represented);

        var lossy = Package.Entries.Where(entry => !represented.Contains(entry.Name)).Select(entry => entry.Name).ToList();
        AddUnprojectedPart(lossy, "content.xml", content.Root,
            OdfNamespaces.Office + "scripts", OdfNamespaces.Office + "font-face-decls",
            OdfNamespaces.Office + "automatic-styles", OdfNamespaces.Office + "body");
        AddUnprojectedPart(lossy, "styles.xml", styles.Root,
            OdfNamespaces.Office + "font-face-decls", OdfNamespaces.Office + "styles",
            OdfNamespaces.Office + "automatic-styles", OdfNamespaces.Office + "master-styles");
        if (Package.ContainsEntry("meta.xml")) AddUnprojectedPart(lossy, "meta.xml", GetXml("meta.xml").Root, OdfNamespaces.Office + "meta");
        if (Package.ContainsEntry("settings.xml")) AddUnprojectedPart(lossy, "settings.xml", GetXml("settings.xml").Root, OdfNamespaces.Office + "settings");

        string[] rewritten = represented.Where(path => Package.ContainsEntry(path) && path != "mimetype" && path != "META-INF/manifest.xml")
            .OrderBy(path => path, StringComparer.Ordinal).ToArray();
        return new OdfSaveReport(rewritten, Array.Empty<string>(), Array.Empty<string>(),
            lossy.Distinct(StringComparer.Ordinal).OrderBy(path => path, StringComparer.Ordinal).ToArray());
    }

    private void AddRepresentedImages(XDocument document, HashSet<string> represented) {
        foreach (XElement image in FlatImages(document)) {
            string? href = (string?)image.Attribute(OdfNamespaces.XLink + "href");
            if (string.IsNullOrWhiteSpace(href) || href!.Contains("://")) continue;
            string normalized = OdfPackagePath.NormalizeHref(href);
            if (Package.ContainsEntry(normalized)) represented.Add(normalized);
        }
    }

    private static IEnumerable<XElement> FlatImages(XContainer root) => root.Descendants().Where(element =>
        element.Name == OdfNamespaces.Draw + "image" || element.Name == OdfNamespaces.Draw + "fill-image");

    private static void AddUnprojectedPart(List<string> lossy, string partPath, XElement? root, params XName[] projectedChildren) {
        if (root == null) return;
        var projected = new HashSet<XName>(projectedChildren);
        if (root.Elements().Any(element => !projected.Contains(element.Name))) lossy.Add(partPath);
    }

}

public sealed partial class OdtDocument {
    /// <summary>Loads a flat OpenDocument Text XML stream.</summary>
    public new static OdtDocument LoadFlatXml(Stream stream, OdfLoadOptions? options = null) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => OdfDocument.LoadFlatXml(stream, options) as OdtDocument ?? throw new InvalidDataException("Flat document is not an OpenDocument Text document."));
    /// <summary>Loads a flat OpenDocument Text XML path.</summary>
    public new static OdtDocument LoadFlatXml(string path, OdfLoadOptions? options = null) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => OdfDocument.LoadFlatXml(path, options) as OdtDocument ?? throw new InvalidDataException("Flat document is not an OpenDocument Text document."));
}

public sealed partial class OdsDocument {
    /// <summary>Loads a flat OpenDocument Spreadsheet XML stream.</summary>
    public new static OdsDocument LoadFlatXml(Stream stream, OdfLoadOptions? options = null) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => OdfDocument.LoadFlatXml(stream, options) as OdsDocument ?? throw new InvalidDataException("Flat document is not an OpenDocument Spreadsheet document."));
    /// <summary>Loads a flat OpenDocument Spreadsheet XML path.</summary>
    public new static OdsDocument LoadFlatXml(string path, OdfLoadOptions? options = null) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => OdfDocument.LoadFlatXml(path, options) as OdsDocument ?? throw new InvalidDataException("Flat document is not an OpenDocument Spreadsheet document."));
}

public sealed partial class OdpPresentation {
    /// <summary>Loads a flat OpenDocument Presentation XML stream.</summary>
    public new static OdpPresentation LoadFlatXml(Stream stream, OdfLoadOptions? options = null) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => OdfDocument.LoadFlatXml(stream, options) as OdpPresentation ?? throw new InvalidDataException("Flat document is not an OpenDocument Presentation document."));
    /// <summary>Loads a flat OpenDocument Presentation XML path.</summary>
    public new static OdpPresentation LoadFlatXml(string path, OdfLoadOptions? options = null) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.OpenDocument, () => OdfDocument.LoadFlatXml(path, options) as OdpPresentation ?? throw new InvalidDataException("Flat document is not an OpenDocument Presentation document."));
}
