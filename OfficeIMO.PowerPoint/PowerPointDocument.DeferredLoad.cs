using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// A plain, unsigned Open XML presentation, template, slideshow or add-in loads without opening the Open XML SDK.
    /// The owned package reader checks the input. A later SDK operation opens the same stream and binds objects
    /// that were read from the owned package.
    /// </summary>
    public sealed partial class PowerPointDocument {
        private const string PresentationMainContentType = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
        private const string DigitalSignatureOriginRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
        private const string SlideContentType = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
        // The byte limit the signature check reads docProps/app.xml under when the SDK opens at load.
        private const long MaximumApplicationPropertiesBytes = 64L * 1024 * 1024;
        private const string ExtendedPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "extended-properties";

        // Settings captured at load, including the compatibility view used in package snapshots.
        private OfficeOpenXmlLoadSettings? _deferredOpenSettings;
        private bool _sdkDeferred;
        // The number of slide list entries the load checked; the slides the SDK would build from them.
        private int _deferredSlideCount;


        /// <summary>
        /// A new presentation over the default package bytes that works without the SDK: its creation and modification
        /// dates are set in the package, as the SDK sets them; null when the package doesn't have them to set.
        /// </summary>
        private static PowerPointDocument? TryCreateWithoutSdk(byte[] packageBytes, string? filePath, Stream? sourceStream,
            PowerPointCreateOptions options, OfficeTheme? theme) {
            var packageStream = new MemoryStream(packageBytes.Length + StreamBufferSize);
            packageStream.Write(packageBytes, 0, packageBytes.Length);
            packageStream.Position = 0;
            var presentation = new PowerPointDocument(filePath ?? string.Empty, DocumentAccessMode.ReadWrite) {
                _packageStream = packageStream,
                _sourceStream = sourceStream,
                _persistenceMode = options.PersistenceMode,
                _maximumSlideXmlCharacters = PowerPointXmlReader.MaximumPackageXmlCharacters
            };
            try {
                if (presentation.GetPackage(edit: true) is not { } package || PackageSlideList.Read(package) is not { } slides) {
                    presentation.Dispose();
                    return null;
                }
                string? core = FirstRelated(package, null, CorePropertiesRelationshipType, out _);
                OfficeXmlTree? properties = core == null ? null : package.GetXml(core);
                int createdDate = properties?.FindChild(properties.Root, OfficeXmlNamespaces.DublinCoreTerms, "created") ?? OfficeXmlTree.NoNode;
                int modifiedDate = properties?.FindChild(properties.Root, OfficeXmlNamespaces.DublinCoreTerms, "modified") ?? OfficeXmlTree.NoNode;
                if (createdDate == OfficeXmlTree.NoNode || modifiedDate == OfficeXmlTree.NoNode) {
                    presentation.Dispose();
                    return null;
                }
                string timestamp = FormatPackageDate(DateTime.UtcNow);
                properties!.SetInnerText(createdDate, timestamp);
                properties.SetInnerText(modifiedDate, timestamp);
                presentation._pendingEdits = true;
                presentation._deferredSlideCount = slides.Entries.Count;
                if (theme != null) {
                    presentation._baseTheme = theme;
                    presentation._layoutTheme = PowerPointLayoutTheme.From(theme);
                }
                return presentation;
            } catch {
                presentation.Dispose();
                throw;
            }
        }

        // The read-only package over the bytes as loaded, which the load checked; null once the document's bytes change.
        private OfficeOpcPackage? _loadedPackage;

        /// <summary>The read-only package over the document's current bytes, when it is still the one the load opened.</summary>
        private OfficeOpcPackage? LoadedPackageForCurrentBytes =>
            _loadedPackage != null && !_pendingEdits && !ProcessesMarkupCompatibility ? _loadedPackage : null;

        private bool ProcessesMarkupCompatibility =>
            _deferredOpenSettings is { MarkupCompatibilityMode: not OfficeOpenXmlMarkupCompatibilityMode.NoProcess };

        private void ReleaseLoadedPackage() {
            _loadedPackage?.Dispose();
            _loadedPackage = null;
        }

        /// <summary>How many times the SDK package was opened after a deferred load; zero while it was not needed.</summary>
        internal int DeferredSdkOpenCount { get; private set; }


        private static bool AreKnownOpenSettings(OfficeOpenXmlLoadSettings? settings) =>
            settings == null
            || Enum.IsDefined(typeof(OfficeOpenXmlCompatibilityLevel), settings.CompatibilityLevel)
            && Enum.IsDefined(typeof(OfficeOpenXmlMarkupCompatibilityMode), settings.MarkupCompatibilityMode)
            && Enum.IsDefined(typeof(OfficeOpenXmlFileFormatVersion), settings.MarkupCompatibilityTargetVersion);

        /// <summary>
        /// Checks the presentation subtype, records its signature carriers, and resolves slide entries to their parts.
        /// </summary>
        private static bool CanDeferSdk(Stream packageStream, PowerPointLoadOptions options, out int slideCount,
            out OfficeOpcPackage? loaded, out string? sourceExtension, out bool hasSignatureCarrier, out bool strict,
            out bool useCloneRelationships) {
            slideCount = 0;
            loaded = null;
            sourceExtension = null;
            hasSignatureCarrier = false;
            strict = false;
            useCloneRelationships = false;
            long maximumCharactersInPart = options.OpenSettings?.MaxCharactersInPart ?? 0;
            ArgumentOutOfRangeException.ThrowIfNegative(maximumCharactersInPart, nameof(OfficeOpenXmlLoadSettings.MaxCharactersInPart));
            if (!AreKnownOpenSettings(options.OpenSettings) || !packageStream.CanSeek) return false;
            long position = packageStream.Position;
            OfficeOpcPackage? package = null;
            try {
                packageStream.Position = 0;
                package = OfficeOpcPackage.Open(packageStream, leaveOpen: true, reportInvalidTargetModeAsXml: true);
                sourceExtension = GetPresentationExtensionForLoad(package, maximumCharactersInPart,
                    out slideCount, out hasSignatureCarrier, out strict, out bool extendedRoot);
                if (sourceExtension == null || hasSignatureCarrier && package.HasXmlPartLongerThan(MaximumApplicationPropertiesBytes)) {
                    package.Dispose();
                    return false;
                }
                // The document keeps the package it checked, so reads and saves of the bytes as loaded don't open it again.
                loaded = package;
                useCloneRelationships = extendedRoot || sourceExtension != ".pptx" && package.HasInterleavedParts ||
                    options.OpenSettings is { } settings &&
                    (settings.CompatibilityLevel != OfficeOpenXmlCompatibilityLevel.Version30 ||
                     settings.MarkupCompatibilityTargetVersion != OfficeOpenXmlFileFormatVersion.Office2007);
                return true;
            } catch {
                package?.Dispose();
                throw;
            } finally {
                packageStream.Position = position;
            }
        }

        private static string? GetPresentationExtensionForLoad(OfficeOpcPackage package, long maximumCharactersInPart,
            out int slideCount, out bool hasSignatureCarrier, out bool strict, out bool extendedRoot) {
            slideCount = 0;
            strict = false;
            extendedRoot = false;
            IReadOnlyList<OfficeOpcRelationship> relationships = package.GetRelationships(null);
            // An unreferenced signature part still counts as metadata.
            hasSignatureCarrier = package.DeclaresContentType(SignatureContentType)
                || package.DeclaresContentType(SignatureOriginContentType);
            int signatureOrigins = 0;
            foreach (OfficeOpcRelationship relationship in relationships) {
                if (relationship.Type != DigitalSignatureOriginRelationshipType) continue;
                hasSignatureCarrier = true;
                if (++signatureOrigins > 1 || relationship.IsExternal ||
                    relationship.TargetPartName is not { } target || !package.PartExists(target) ||
                    package.GetContentType(target) != SignatureOriginContentType)
                    throw new InvalidDataException("The presentation has an invalid digital signature origin relationship.");
            }
            string? main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
            if (main == null || !package.PartExists(main)) throw new InvalidDataException("The package has no presentation part.");

            string? contentType = package.GetContentType(main);
            string? extension = PresentationExtension(contentType, acceptNoncanonical: true);
            if (extension == null) throw new InvalidDataException("The package's office document part is not a PowerPoint presentation.");
            bool validateRoot = extension != ".pptx";
            if (validateRoot && !CanDeferSubtypeRelationships(package, relationships, out extendedRoot))
                throw new InvalidDataException("The presentation has invalid package relationships.");
            EnforceLoadPartCharacterLimit(package, main, maximumCharactersInPart);
            string? application = package.GetRelatedPartName(null, ExtendedPropertiesRelationshipType);
            // The signature check reads the conventional properties part even when nothing relates to it.
            bool validateApplicationRoot = validateRoot && application != null;
            if (application == null && package.PartExists("/docProps/app.xml") &&
                package.GetContentType("/docProps/app.xml") == PowerPointPackageModel.ExtendedPropertiesContentType)
                application = "/docProps/app.xml";
            if (application != null && package.PartExists(application)) {
                // The signature check at an SDK load reads this part under the part size limit too.
                long length = package.GetPartLength(application);
                if (length > MaximumApplicationPropertiesBytes)
                    throw new PowerPointPackageFingerprint.FingerprintLimitExceededException(
                        "A presentation XML part exceeds the fingerprint normalization limit.");
                EnforceLoadPartCharacterLimit(package, application, maximumCharactersInPart);
                hasSignatureCarrier |= HasDigitalSignatureFlag(package, application, validateApplicationRoot);
            }
            return SlideListResolves(package, main, out slideCount, out strict) ? extension : null;
        }

        // These subtypes previously validated their typed root parts during the SDK load.
        private static bool CanDeferSubtypeRelationships(OfficeOpcPackage package, IReadOnlyList<OfficeOpcRelationship> relationships,
            out bool extendedRoot) {
            int mainParts = 0;
            extendedRoot = false;
            foreach (OfficeOpcRelationship relationship in relationships) {
                if (relationship.IsExternal) continue;
                if (relationship.TargetPartName is not { } part || !package.PartExists(part))
                    throw new InvalidOperationException($"The package relationship '{relationship.Id}' does not target an existing part.");
                string? expectedType;
                switch (relationship.Type) {
                    case OfficeOpcPackage.OfficeDocumentRelationshipType:
                        mainParts++;
                        continue;
                    case OfficeOpcPackage.CorePropertiesRelationshipType:
                        expectedType = PowerPointPackageModel.CorePropertiesContentType;
                        break;
                    case ExtendedPropertiesRelationshipType:
                        expectedType = PowerPointPackageModel.ExtendedPropertiesContentType;
                        break;
                    case OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties":
                        expectedType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
                        break;
                    case "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail":
                        if (package.GetContentType(part) == null) return false;
                        continue;
                    default:
                        // Extended parts have their own content types and are copied opaquely.
                        if (!Uri.TryCreate(relationship.Type, UriKind.Absolute, out _) || package.GetContentType(part) == null) return false;
                        extendedRoot = true;
                        continue;
                }
                if (!string.Equals(expectedType, package.GetContentType(part), StringComparison.Ordinal)) return false;
            }
            return mainParts == 1;
        }

        private static void EnforceLoadPartCharacterLimit(OfficeOpcPackage package, string part, long limit) {
            if (limit <= 0 || package.GetPartLength(part) <= limit) return;
            // Part lengths are bytes. Read through the character limit when a multibyte part may still fit.
            using Stream source = package.OpenPartContentStream(part, default);
            using XmlReader reader = XmlReader.Create(source, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = limit
            });
            while (reader.Read()) { }
        }

        // These reads leave markup compatibility as written, as the SDK's default NoProcess mode reads it.
        private static bool HasDigitalSignatureFlag(OfficeOpcPackage package, string application, bool validateRoot) {
            OfficeXmlPullReader reader = package.OpenXml(application, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                while (reader.Read()) {
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    if (validateRoot && reader.Depth == 1 && !reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "Properties")) {
                        throw new InvalidDataException("The application properties part has no Properties root element.");
                    }
                    if (reader.Depth == 2 && reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "DigSig")) {
                        return true;
                    }
                }
            }
            return false;
        }

        // The SDK reads the slide list at load and fails on an entry it cannot resolve or whose part is not a slide; such
        // a package keeps doing so.
        private static bool SlideListResolves(OfficeOpcPackage package, string main, out int slideCount, out bool strict) {
            slideCount = 0;
            strict = false;
            OfficeXmlPullReader reader = package.OpenXml(main, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                bool root = false;
                // The SDK reads the first slide list under the root; entries anywhere else are not slides to it.
                bool inSlideList = false, slideListSeen = false;
                while (reader.Read()) {
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    if (reader.Depth == 2) {
                        inSlideList = !slideListSeen && reader.IsElement(OfficeXmlNamespaces.PresentationML, "sldIdLst");
                        slideListSeen |= inSlideList;
                    }
                    if (reader.Depth == 1) {
                        if (!reader.IsElement(OfficeXmlNamespaces.PresentationML, "presentation"))
                            throw new InvalidDataException("The presentation part has no presentation root.");
                        strict = OfficeXmlNamespaces.IsStrictUriId(reader.ElementUriId);
                        root = true;
                        continue;
                    }
                    if (reader.Depth != 3 || !inSlideList || !reader.IsElement(OfficeXmlNamespaces.PresentationML, "sldId")) continue;
                    // Existing presentations can have blank entries, which the compatibility model skips.
                    if (!reader.TryGetAttribute(OfficeXmlNamespaces.Relationships, "id", out string id) || id.Length == 0) return false;
                    OfficeOpcRelationship? slide = package.FindRelationship(main, id);
                    if (slide == null || slide.IsExternal
                        || !string.Equals(slide.Type, OfficeOpcPackage.SlideRelationshipType, StringComparison.Ordinal)
                        || slide.TargetPartName is not { } target || !package.PartExists(target)
                        || !string.Equals(package.GetContentType(target), SlideContentType, StringComparison.OrdinalIgnoreCase)) {
                        throw new InvalidDataException("The presentation slide list contains an invalid slide reference.");
                    }
                    slideCount++;
                }
                if (!root) throw new InvalidDataException("The presentation part has no presentation root.");
                return true;
            }
        }

        /// <summary>
        /// Extracts chunks with the streamed slide reader while the SDK package is not open, or returns null for the
        /// model to extract them. The chunks are read in full first, so a package the reader declines partway through
        /// goes to the model with nothing returned.
        /// </summary>
        internal List<PowerPointExtractChunk>? TryExtractChunksWithoutSdk(PowerPointExtractionExtensions.PowerPointExtractOptions extract,
            int maxChars, string? sourcePath, CancellationToken cancellationToken) {
            if (_disposed || !_sdkDeferred || IsSdkLoaded || ProcessesMarkupCompatibility) return null;
            // The package the load opened still reads the bytes as they are, so the reader shares it.
            if (LoadedPackageForCurrentBytes is { } loadedPackage) {
                try {
                    using PowerPointSlideReader reader = PowerPointSlideReader.OpenLoaded(loadedPackage, _maximumSlideXmlCharacters, cancellationToken);
                    var chunking = new PowerPointExtractChunkingOptions { MaxChars = maxChars };
                    return PowerPointExtractionExtensions.ExtractMarkdownChunks(reader, extract, chunking, sourcePath, cancellationToken).ToList();
                } catch (OperationCanceledException) {
                    throw;
                } catch (Exception exception) when (exception is not OutOfMemoryException) {
                    return null;
                }
            }
            if (!TryGetLoadedPackage(out MemoryStream? loaded) || loaded is not { } package) return null;
            try {
                using (package) {
                    var options = new PowerPointLoadOptions { MaxInputBytes = null, OpenSettings = _deferredOpenSettings };
                    using PowerPointSlideReader reader = PowerPointSlideReader.Open(package, options, cancellationToken);
                    var chunking = new PowerPointExtractChunkingOptions { MaxChars = maxChars };
                    return PowerPointExtractionExtensions.ExtractMarkdownChunks(reader, extract, chunking, sourcePath, cancellationToken).ToList();
                }
            } catch (OperationCanceledException) {
                throw;
            } catch (Exception exception) when (exception is not OutOfMemoryException) {
                return null;
            }
        }

        // A read-only view over the loaded bytes, without copying them; null when the package stream holds none.
        private bool TryGetLoadedPackage(out MemoryStream? package) {
            CommitPendingEdits(keepPackage: true);
            package = null;
            ArraySegment<byte> buffer = default;
            bool found = _packageStream switch {
                OfficeIMO.Core.Internal.OfficeCopyOnWriteStream copyOnWrite => copyOnWrite.TryGetBuffer(out buffer),
                MemoryStream memory => memory.TryGetBuffer(out buffer),
                _ => false
            };
            if (!found || buffer.Array == null) return false;
            package = new MemoryStream(buffer.Array, buffer.Offset, buffer.Count, writable: false);
            return true;
        }
    }
}
