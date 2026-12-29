using OfficeIMO.Core.Internal.OpenXml;
using System.Net.Http.Headers;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private string? _xmlSourcePath;
    private string? _flatOpcMainContentType;
    private WeakReference<Stream>? _xmlSourceStream;
    private IReadOnlyList<OfficeDiagnostic> _xmlSourceDiagnostics = Array.Empty<OfficeDiagnostic>();

    private WordDocument RememberXmlStream(Stream source) {
        _xmlSourceStream = new WeakReference<Stream>(source);
        if (source is FileStream file) _xmlSourcePath = file.Name;
        return this;
    }

    private void EnsureSeparateXmlDestination(string path) {
        if (_xmlSourcePath != null && OfficePathIdentity.AreEquivalent(_xmlSourcePath, path)) {
            throw new InvalidOperationException("Save Word XML imports to a destination separate from the source.");
        }
    }

    private void EnsureSeparateXmlDestination(Stream destination) {
        if (_xmlSourceStream?.TryGetTarget(out Stream? source) == true && ReferenceEquals(source, destination)) {
            throw new InvalidOperationException("Save Word XML imports to a destination separate from the source.");
        }
        if (_xmlSourcePath != null && destination is FileStream file) EnsureSeparateXmlDestination(file.Name);
    }

    /// <summary>Exports a Word Open XML package as a standalone Flat OPC XML document.</summary>
    /// <remarks>Does not change the associated destination. Signed packages are blocked by default.
    /// To export a password-protected source as clear XML, explicitly set the save password to null.
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the returned XML.</remarks>
    public byte[] ExportFlatOpc(WordSaveOptions? options = null) {
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            WordSaveOptions effective = WordSaveOptions.CreateEffective(options);
            if (ResolveSavePassword(effective) != null) {
                throw new NotSupportedException("Flat OPC cannot carry password protection.");
            }
            byte[] bytes = ToWordBytes(WordFileFormat.Docx, effective);
            OfficePackageSecurityInspector.Validate(bytes, new OfficePackageSecurityOptions {
                MaxPackageBytes = int.MaxValue,
                MaxTotalUncompressedBytes = int.MaxValue,
                MaxPartUncompressedBytes = int.MaxValue
            });
            using var package = new MemoryStream(bytes, writable: false);
            using var xml = new OfficeBoundedMemoryStream(int.MaxValue);
            using (var limited = new OfficeLimitedWriteStream(xml, effective.MaxOutputBytes, leaveOpen: true))
            using (XmlWriter writer = XmlWriter.Create(limited, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) {
                WordFlatOpc.Export(package).Save(writer);
            }
            byte[] output = xml.ToArray();
            signatures.Complete();
            report = _saveReport.ToStream("Flat OPC", Sections.Count);
            return output;
        });
    }

    private OfficeFormatDescriptor GetXmlSourceFormatDescriptor() {
        if (SourceFormat == WordFileFormat.WordMl2003) {
            return new OfficeFormatDescriptor("Word.WordMl2003", ".xml", OfficeDocumentFamily.Word,
                OfficeDocumentKind.Document, OfficeFormatGeneration.Legacy, OfficeFormatEncoding.StandaloneXml, macroEnabled: true);
        }
        OfficeFormatDescriptor package = WordFormatCatalog.GetOpenXmlDescriptor(_flatOpcMainContentType)!;
        string id = package.Extension switch {
            ".docm" => "Word.FlatOpcMacroEnabled",
            ".dotx" => "Word.FlatOpcTemplate",
            ".dotm" => "Word.FlatOpcMacroEnabledTemplate",
            _ => "Word.FlatOpc"
        };
        return new OfficeFormatDescriptor(id, ".xml", package.Family, package.DocumentKind, package.Generation, OfficeFormatEncoding.StandaloneXml, package.IsMacroEnabled);
    }

    private static WordDocument? TryLoadWordXml(byte[] bytes, string? sourcePath, WordLoadOptions options, CancellationToken cancellationToken = default) {
        XDocument? xml = WordXmlInterchange.TryRead(bytes, options, cancellationToken);
        if (xml == null) return null;
        if (options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
            throw new NotSupportedException("Word XML input is detached. Save explicitly to a Word package or export Flat OPC.");
        }

        OfficePackageSecurityOptions policy = options.PackageSecurity?.Snapshot() ?? OfficePackageSecurityOptions.SecureDefaults;
        // The package may be larger than a small source, and no larger than the source may be otherwise.
        long maximumPackageBytes = Math.Min(int.MaxValue, Math.Max(WordXmlInterchange.MinimumPackageBytes, WordXmlInterchange.MaxInputBytes(options)));
        policy.MaxPackageBytes = maximumPackageBytes;
        using var package = new OfficeBoundedContentStream(maximumPackageBytes);
        bool isFlatOpc = xml.Root!.Name == WordXmlInterchange.FlatOpcPackage;
        IReadOnlyList<OfficeDiagnostic> diagnostics = Array.Empty<OfficeDiagnostic>();
        string? mainContentType = null;
        if (isFlatOpc) {
            mainContentType = WordXmlInterchange.ValidateFlatOpc(xml.Root!, policy, cancellationToken);
            WordFlatOpc.ImportValidated(xml.Root!, package, cancellationToken);
        } else {
            diagnostics = WordMl2003Projection.WritePackage(xml.Root!, package, policy, cancellationToken, WordXmlInterchange.InputLimitName(options));
        }
        cancellationToken.ThrowIfCancellationRequested();

        package.Position = 0;
        WordLoadOptions packageOptions = options.Snapshot();
        packageOptions.PackageSecurity = policy;
        packageOptions.MaxInputBytes = maximumPackageBytes;
        WordDocument document = LoadFromStream(package, packageOptions, captureSourcePackageSecurity: true);
        document.OriginalStream = null!;
        document.SourceFormat = isFlatOpc ? WordFileFormat.FlatOpc : WordFileFormat.WordMl2003;
        document._xmlSourcePath = sourcePath;
        document._flatOpcMainContentType = mainContentType;
        document._xmlSourceDiagnostics = diagnostics;
        if (document.SourcePackageSecurityReport != null) document.SourcePackageSecurityScope = "reconstructed-open-xml-package";
        if (options.LossPolicy == OfficeLossPolicy.Fail && diagnostics.Count > 0) {
            var report = document.CreateLoadReport(sourcePath ?? "Word XML stream", TimeSpan.Zero);
            document.Dispose();
            report.ThrowIfLoss();
        }
        return document;
    }
}

internal static class WordXmlInterchange {
    internal const long MinimumPackageBytes = 64L * 1024 * 1024;
    /// <summary>The elements any source may have, and may be given. A larger source may have more, up to one for every eight bytes.</summary>
    internal const int BaseXmlElements = 250_000;
    private static readonly XNamespace FlatOpc = "http://schemas.microsoft.com/office/2006/xmlPackage";
    internal static readonly XNamespace WordMl = "http://schemas.microsoft.com/office/word/2003/wordml";
    internal static readonly XName FlatOpcPackage = FlatOpc + "package";
    private static readonly XName WordMlDocument = WordMl + "wordDocument";

    internal static long MaxInputBytes(WordLoadOptions options) => Math.Min(options.MaxInputBytes, options.MaxLegacyInputBytes);

    /// <summary>The option that sets <see cref="MaxInputBytes"/>.</summary>
    internal static string InputLimitName(WordLoadOptions options) =>
        options.MaxLegacyInputBytes < options.MaxInputBytes ? nameof(WordLoadOptions.MaxLegacyInputBytes) : nameof(WordLoadOptions.MaxInputBytes);

    internal static XDocument? TryRead(byte[] bytes, WordLoadOptions options, CancellationToken token) {
        if (WordDocumentLoadRouting.HasZipSignature(bytes) || WordDocumentLoadRouting.HasOleCompoundSignature(bytes)) {
            return null;
        }
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = Math.Max(1, bytes.LongLength)
        };
        using var source = new MemoryStream(bytes, writable: false);
        using var reader = new OfficeXmlLimitingReader(XmlReader.Create(source, settings), "Word XML",
            maxDepth: 128, maxElements: BaseXmlElements + bytes.Length / 8, maxAttributes: 1_000_000 + bytes.Length / 8, cancellationToken: token);
        try {
            if (reader.MoveToContent() != XmlNodeType.Element) return null;
        } catch (XmlException) {
            return null;
        }
        XName name = XName.Get(reader.LocalName, reader.NamespaceURI);
        if (name != FlatOpcPackage && name != WordMlDocument) return null;
        long limit = MaxInputBytes(options);
        if (bytes.LongLength > limit) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Word, InputLimitName(options),
                limit, bytes.LongLength, "Word XML exceeds the configured input size.");
        }
        try {
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        } catch (XmlException error) {
            throw new InvalidDataException("Word XML contains invalid XML.", error);
        }
    }

    internal static string ValidateFlatOpc(XElement root, OfficePackageSecurityOptions policy, CancellationToken token) {
        var parts = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        long aggregateLimit = Math.Min(policy.MaxPackageBytes, policy.MaxTotalUncompressedBytes);
        long aggregate = 0;
        foreach (XElement part in root.Elements()) {
            token.ThrowIfCancellationRequested();
            if (part.Name != FlatOpc + "part") throw new InvalidDataException("Unexpected element in a Flat OPC package.");
            if (parts.Count >= policy.MaxPartCount) {
                throw FlatOpcLimit(OfficePackageSecurityRule.PartCount,
                    "Flat OPC exceeds the package part limit.", parts.Count + 1, policy.MaxPartCount);
            }
            string name = (string?)part.Attribute(FlatOpc + "name") ?? string.Empty;
            string contentType = (string?)part.Attribute(FlatOpc + "contentType") ?? string.Empty;
            if (!MediaTypeHeaderValue.TryParse(contentType, out _) || !Uri.TryCreate(name, UriKind.Relative, out _) ||
                !name.StartsWith("/", StringComparison.Ordinal) || name.IndexOfAny(new[] { '\\', '#', '?' }) >= 0) {
                throw new InvalidDataException("Flat OPC contains an invalid part name or content type.");
            }
            if (!OfficeOpcPartNames.IsCanonicalPartPath(name) || name.EndsWith(".", StringComparison.Ordinal) ||
                parts.ContainsKey(name)) {
                throw new InvalidDataException("Flat OPC contains an invalid or duplicate package part name.");
            }
            if (name.StartsWith("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase) ||
                contentType.IndexOf("digital-signature", StringComparison.OrdinalIgnoreCase) >= 0) {
                throw new NotSupportedException("Flat OPC import does not preserve package-level digital signatures.");
            }
            XElement? data = part.Elements().FirstOrDefault();
            if (data == null || data.ElementsAfterSelf().Any()) throw new InvalidDataException("Flat OPC part must have one payload.");
            long length;
            if (data.Name == FlatOpc + "xmlData") {
                XElement? payload = data.Elements().FirstOrDefault();
                if (payload == null || payload.ElementsAfterSelf().Any()) {
                    throw new InvalidDataException("Flat OPC XML part must have one document element.");
                }
                AddInheritedNamespaces(payload, aggregate, aggregateLimit);
                string text = payload.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
                if (text.Length > policy.MaxXmlCharactersInPart) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Word, "MaxXmlCharactersInPart", policy.MaxXmlCharactersInPart, message: "Flat OPC part exceeds the package XML character limit.");
                }
                length = Encoding.UTF8.GetByteCount(text);
            } else if (data.Name == FlatOpc + "binaryData" && !data.HasElements) {
                length = EstimateBinaryBytes(data.Value);
            } else {
                throw new InvalidDataException("Flat OPC contains an unsupported part payload.");
            }
            if (length > policy.MaxPartUncompressedBytes) {
                throw FlatOpcLimit(OfficePackageSecurityRule.PartSize,
                    "Flat OPC part exceeds the decoded size limit.", length, policy.MaxPartUncompressedBytes);
            }
            if (length > aggregateLimit - aggregate) {
                throw FlatOpcLimit(OfficePackageSecurityRule.TotalUncompressedSize,
                    "Flat OPC exceeds the aggregate decoded size limit.", aggregate + length, aggregateLimit);
            }
            aggregate += length;
            parts.Add(name, part);
        }
        return GetWordMainPartContentType(parts);
    }

    private static OfficeLimitExceededException FlatOpcLimit(OfficePackageSecurityRule rule, string message, long observed, long limit) =>
        OfficePackageSecurityInspector.LimitExceeded(rule, message, observed, limit, owner: OfficeLimitOwners.Word);

    private static void AddInheritedNamespaces(XElement payload, long aggregate, long aggregateLimit) {
        var prefixes = new HashSet<XName>();
        long addedBytes = 0;
        foreach (XElement scope in payload.AncestorsAndSelf()) {
            foreach (XAttribute declaration in scope.Attributes()) {
                if (!declaration.IsNamespaceDeclaration || !prefixes.Add(declaration.Name) || scope == payload) continue;
                addedBytes += Encoding.UTF8.GetByteCount(declaration.Value) + declaration.Name.LocalName.Length + 10L;
                if (addedBytes > aggregateLimit - aggregate) {
                    throw FlatOpcLimit(OfficePackageSecurityRule.TotalUncompressedSize,
                        "Inherited Flat OPC namespaces exceed the decoded package size limit.", aggregate + addedBytes, aggregateLimit);
                }
                payload.Add(new XAttribute(declaration));
            }
        }
    }

    private static string GetWordMainPartContentType(Dictionary<string, XElement> parts) {
        XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        XElement? rootRelationships = parts.TryGetValue("/_rels/.rels", out XElement? part)
            ? part.Element(FlatOpc + "xmlData")?.Element(relationships + "Relationships")
            : null;
        XElement[] rootTargets = rootRelationships?.Elements(relationships + "Relationship")
            .Where(element => (string?)element.Attribute("Type") is
                OfficeOpcRelationshipTypes.OfficeDocument or
                "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument").ToArray()
            ?? Array.Empty<XElement>();
        if (rootTargets.Length != 1 || (string?)rootTargets[0].Attribute("TargetMode") is not (null or "Internal")) {
            throw new InvalidDataException("Flat OPC must identify one internal Word main document part.");
        }

        string target = (string?)rootTargets[0].Attribute("Target") ?? string.Empty;
        if (!Uri.TryCreate(target, UriKind.Relative, out _) ||
            target.StartsWith("//", StringComparison.Ordinal) || target.IndexOfAny(new[] { '\\', '#', '?' }) >= 0) {
            throw new InvalidDataException("Flat OPC contains an invalid Word main part target.");
        }
        string targetPart = OfficeOpcPartNames.ResolveRelationshipTargetFrom("/", target)
            ?? throw new InvalidDataException("Flat OPC contains an invalid Word main part target.");
        string? contentType = parts.TryGetValue(targetPart, out XElement? main)
            ? (string?)main.Attribute(FlatOpc + "contentType")
            : null;
        if (contentType is not (WordPackageModel.DocumentMainContentType or WordFormatCatalog.TemplateContentType or
            WordFormatCatalog.MacroDocumentContentType or WordFormatCatalog.MacroTemplateContentType)) {
            throw new InvalidDataException("The Flat OPC source does not have a Word main document part.");
        }
        return contentType;
    }

    private static long EstimateBinaryBytes(string value) {
        long symbols = 0;
        int padding = 0;
        foreach (char c in value) {
            if (c is ' ' or '\t' or '\r' or '\n') continue;
            symbols++;
            if (c == '=') padding++;
        }
        if (symbols % 4 != 0 || padding > 2 || padding > symbols) {
            throw new InvalidDataException("Flat OPC contains an invalid base64 payload.");
        }
        return (symbols / 4 * 3) - padding;
    }
}
