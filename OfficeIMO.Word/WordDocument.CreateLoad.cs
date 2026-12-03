using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IDisposable {
        private static readonly Lazy<byte[]> DefaultDocumentPackage = new(() => CreateDefaultPackageBytes(WordprocessingDocumentType.Document));
        private static readonly Lazy<byte[]> DefaultTemplatePackage = new(() => CreateDefaultPackageBytes(WordprocessingDocumentType.Template));
        private static readonly Lazy<byte[]> DefaultMacroDocumentPackage = new(() => CreateDefaultPackageBytes(WordprocessingDocumentType.MacroEnabledDocument));
        private static readonly Lazy<byte[]> DefaultMacroTemplatePackage = new(() => CreateDefaultPackageBytes(WordprocessingDocumentType.MacroEnabledTemplate));
        // Packages with the default creation theme already applied. Valid only while no runtime style registrations exist.
        private static readonly Lazy<byte[]> DefaultThemedDocumentPackage = new(() => CreateDefaultThemedPackageBytes(WordprocessingDocumentType.Document));
        private static readonly Lazy<byte[]> DefaultThemedTemplatePackage = new(() => CreateDefaultThemedPackageBytes(WordprocessingDocumentType.Template));
        private static readonly Lazy<byte[]> DefaultThemedMacroDocumentPackage = new(() => CreateDefaultThemedPackageBytes(WordprocessingDocumentType.MacroEnabledDocument));
        private static readonly Lazy<byte[]> DefaultThemedMacroTemplatePackage = new(() => CreateDefaultThemedPackageBytes(WordprocessingDocumentType.MacroEnabledTemplate));

        private static string GetUniqueFilePath(string filePath) {
            if (File.Exists(filePath)) {
                string folderPath = Path.GetDirectoryName(filePath)!;
                string fileName = Path.GetFileNameWithoutExtension(filePath);
                string fileExtension = Path.GetExtension(filePath);
                int number = 1;

                Match regex = Regex.Match(fileName, @"^(.+) \((\d+)\)$");

                if (regex.Success) {
                    fileName = regex.Groups[1].Value;
                    number = int.Parse(regex.Groups[2].Value);
                }

                do {
                    number++;
                    string newFileName = $"{fileName} ({number}){fileExtension}";
                    filePath = Path.Combine(folderPath, newFileName);
                } while (File.Exists(filePath));
            }

            return filePath;
        }

        private static OpenSettings CreateOpenSettings(OfficeOpenXmlLoadSettings? openSettings) =>
            openSettings.ToOpenXml();

        private static byte[] ReadSourceBytes(Stream stream, WordLoadOptions options, CancellationToken cancellationToken = default) {
            ValidateMaxInputBytes(options);
            if (options.PackageSecurity != null &&
                options.PackageSecurity.MaxPackageBytes <= options.MaxInputBytes) {
                return OfficePackageSecurityInspector.ReadBounded(stream, options.PackageSecurity, cancellationToken);
            }

            return OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        }

        private static async Task<byte[]> ReadSourceBytesAsync(Stream stream,
            WordLoadOptions options, CancellationToken cancellationToken) {
            ValidateMaxInputBytes(options);
            if (options.PackageSecurity != null &&
                options.PackageSecurity.MaxPackageBytes <= options.MaxInputBytes) {
                return await OfficePackageSecurityInspector.ReadBoundedAsync(
                    stream,
                    options.PackageSecurity,
                    cancellationToken).ConfigureAwait(false);
            }

            return await OfficeStreamReader.ReadAllBytesAsync(
                stream,
                cancellationToken,
                options.MaxInputBytes).ConfigureAwait(false);
        }

        private static void ValidateMaxInputBytes(WordLoadOptions options) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxInputBytes, nameof(options.MaxInputBytes));
        }

        private static void ValidateSourcePackage(byte[] sourceBytes,
            OfficePackageSecurityOptions? securityOptions) {
            if (securityOptions != null) {
                OfficePackageSecurityInspector.Validate(sourceBytes, securityOptions);
            }
        }

        /// <summary>
        /// Create a new WordDocument
        /// </summary>
        /// <param name="options">Creation options. SaveOnDispose is invalid without an associated destination.</param>
        public static WordDocument Create(WordCreateOptions? options = null) {
            WordCreateOptions resolved = options ?? new WordCreateOptions();
            if (resolved.PersistenceMode == DocumentPersistenceMode.SaveOnDispose) {
                throw new ArgumentException("SaveOnDispose requires an associated file path or writable stream.", nameof(options));
            }
            if (resolved.Template != null) {
                WordDocument copied = CreateFromTemplate(resolved.Template);
                copied._persistenceMode = resolved.PersistenceMode;
                return ApplyTemplateCreationTheme(copied, resolved.Theme);
            }
            return CreateInternal(filePath: null, stream: null, resolved.DocumentType.ToOpenXml(), resolved.PersistenceMode, resolved.Theme);
        }

        /// <summary>Creates a Word document associated with a path that is written on explicit save.</summary>
        /// <param name="filePath">Destination associated with the document.</param>
        /// <param name="options">Creation and persistence options.</param>
        public static WordDocument Create(string filePath, WordCreateOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            WordCreateOptions resolved = options ?? new WordCreateOptions();
            if (resolved.Template != null) {
                WordDocument copied = CreateFromTemplate(resolved.Template);
                copied.FilePath = filePath;
                copied._persistenceMode = resolved.PersistenceMode;
                return ApplyTemplateCreationTheme(copied, resolved.Theme);
            }
            var documentType = GetDocumentType(filePath);
            var word = CreateInternal(filePath, null, documentType, resolved.PersistenceMode, resolved.Theme);
            return word;
        }

        /// <summary>Creates an editable detached document from a template without writing or associating the source.</summary>
        /// <param name="templatePath">Existing Word package to copy into memory.</param>
        /// <returns>A document that requires an explicit destination when saved.</returns>
        internal static WordDocument CreateFromTemplate(string templatePath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
            using var source = File.OpenRead(templatePath);
            return Load(source, new WordLoadOptions {
                AccessMode = DocumentAccessMode.ReadWrite,
                PersistenceMode = DocumentPersistenceMode.Explicit
            });
        }

        private static WordprocessingDocumentType GetDocumentType(string? filePath) {
            if (string.IsNullOrEmpty(filePath)) {
                return WordprocessingDocumentType.Document;
            }

            var extension = Path.GetExtension(filePath);
            return extension.ToLowerInvariant() switch {
                ".docm" => WordprocessingDocumentType.MacroEnabledDocument,
                ".dotx" => WordprocessingDocumentType.Template,
                ".dotm" => WordprocessingDocumentType.MacroEnabledTemplate,
                _ => WordprocessingDocumentType.Document
            };
        }

        private static void AlignDocumentTypeWithFilePath(WordprocessingDocument document, string filePath) {
            var documentType = GetDocumentType(filePath);
            if (document.DocumentType != documentType) {
                document.ChangeDocumentType(documentType);
            }

            if (!IsMacroEnabledDocumentType(documentType)) {
                RemoveVbaProjectPart(document);
            }
        }

        private static bool IsMacroEnabledDocumentType(WordprocessingDocumentType documentType) {
            return documentType == WordprocessingDocumentType.MacroEnabledDocument ||
                   documentType == WordprocessingDocumentType.MacroEnabledTemplate;
        }

        private static void RemoveVbaProjectPart(WordprocessingDocument document) {
            var mainPart = document.MainDocumentPart;
            if (mainPart?.VbaProjectPart != null) {
                mainPart.DeletePart(mainPart.VbaProjectPart);
            }
        }

        private static WordDocument CreateInternal(string? filePath, Stream? stream, WordprocessingDocumentType documentType, DocumentPersistenceMode persistenceMode, OfficeTheme? theme) {
            bool themeApplied = theme == null;
            byte[] package = themeApplied ? GetDefaultThemedPackageBytes(documentType) : GetDefaultPackageBytes(documentType);
            if (TryCreateWithoutSdk(filePath, stream, persistenceMode, package) is { } owned) {
                return ApplyTemplateCreationTheme(owned, theme);
            }
            return CreateInternal(filePath, stream, documentType, persistenceMode, theme,
                package, themeApplied);
        }

        private static WordDocument CreateInternal(string? filePath, Stream? stream, WordprocessingDocumentType documentType, DocumentPersistenceMode persistenceMode, OfficeTheme? theme,
            byte[] templateBytes, bool themeApplied) {
            var packageStream = new MemoryStream(templateBytes.Length + 4096);
            packageStream.Write(templateBytes, 0, templateBytes.Length);
            packageStream.Position = 0;
            WordprocessingDocument wordDocument;
            WordZipPackage? zipPackage;
            try {
                wordDocument = OpenOwnedEditablePackage(packageStream, new OpenSettings { AutoSave = false }, out zipPackage);
            } catch {
                packageStream.Dispose();
                throw;
            }

            var word = new WordDocument {
                FilePath = filePath,
                OriginalStream = stream,
                _ownedPackageStream = packageStream,
                _ownedZipPackage = zipPackage,
                _packageContentTypesAdvertiseXmlSignatures = false,
                _wordprocessingDocument = wordDocument,
                _document = wordDocument.MainDocumentPart?.Document
                    ?? throw new InvalidOperationException("Default Word package is missing its main document."),
                _normalizeOpenOfficeRelationshipsOnSave = false,
                _persistenceMode = persistenceMode,
                _tableNormalizationRequired = false
            };
            word.InitializeSdtIdState();
            InitializeNewDocumentFacade(word);
            try {
                if (themeApplied) {
                    word._creationTheme = OfficeTheme.Default;
                    word._defaultPackageThemePart = wordDocument.MainDocumentPart?.ThemePart;
                    word._defaultPackageStylesPart = wordDocument.MainDocumentPart?.StyleDefinitionsPart;
                    word._defaultPackageType = documentType;
                }
                else if (theme != null) word.ApplyCreationTheme(theme);
                return word;
            } catch {
                word.Dispose();
                throw;
            }
        }

        private static byte[] GetDefaultPackageBytes(WordprocessingDocumentType documentType) => documentType switch {
            WordprocessingDocumentType.Document => DefaultDocumentPackage.Value,
            WordprocessingDocumentType.Template => DefaultTemplatePackage.Value,
            WordprocessingDocumentType.MacroEnabledDocument => DefaultMacroDocumentPackage.Value,
            WordprocessingDocumentType.MacroEnabledTemplate => DefaultMacroTemplatePackage.Value,
            _ => throw new ArgumentOutOfRangeException(nameof(documentType), documentType, "Unsupported Word document type.")
        };

        private static byte[] GetDefaultThemedPackageBytes(WordprocessingDocumentType documentType) => documentType switch {
            WordprocessingDocumentType.Document => DefaultThemedDocumentPackage.Value,
            WordprocessingDocumentType.Template => DefaultThemedTemplatePackage.Value,
            WordprocessingDocumentType.MacroEnabledDocument => DefaultThemedMacroDocumentPackage.Value,
            WordprocessingDocumentType.MacroEnabledTemplate => DefaultThemedMacroTemplatePackage.Value,
            _ => throw new ArgumentOutOfRangeException(nameof(documentType), documentType, "Unsupported Word document type.")
        };

        private static byte[] CreateDefaultThemedPackageBytes(WordprocessingDocumentType type) =>
            WordDefaultPackage.Create(GetMainContentType(type), themed: true);

        private static byte[] CreateDefaultPackageBytes(WordprocessingDocumentType type) =>
            WordDefaultPackage.Create(GetMainContentType(type), themed: false);

        private static string GetMainContentType(WordprocessingDocumentType type) => type switch {
            WordprocessingDocumentType.Document => WordPackageModel.DocumentMainContentType,
            WordprocessingDocumentType.Template => WordFormatCatalog.TemplateContentType,
            WordprocessingDocumentType.MacroEnabledDocument => WordFormatCatalog.MacroDocumentContentType,
            WordprocessingDocumentType.MacroEnabledTemplate => WordFormatCatalog.MacroTemplateContentType,
            _ => throw new ArgumentOutOfRangeException(nameof(type))
        };

        private static void InitializeNewDocumentFacade(WordDocument word) {
            // Settings are created on first use; the default package already has a settings part, so parsing it
            // here only made every new document load and rewrite settings.xml.
            new WordBuiltinDocumentProperties(word);
            if (word._ownedSections != null) word.LoadSections();
            else new WordSection(word, null!);
        }

        /// <summary>
        /// Create a new <see cref="WordDocument"/> writing directly to the provided stream.
        /// </summary>
        /// <param name="stream">Destination stream.</param>
        /// <param name="options">Creation and persistence options.</param>
        /// <returns>Instance of <see cref="WordDocument"/>.</returns>
        /// <exception cref="ArgumentNullException">Thrown when <paramref name="stream"/> is null.</exception>
        public static WordDocument Create(Stream stream, WordCreateOptions? options = null) {
            OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
            WordCreateOptions resolved = options ?? new WordCreateOptions();
            if (resolved.Template != null) {
                WordDocument copied = CreateFromTemplate(resolved.Template);
                copied.OriginalStream = stream;
                copied._persistenceMode = resolved.PersistenceMode;
                return ApplyTemplateCreationTheme(copied, resolved.Theme);
            }
            var word = CreateInternal(null, stream, resolved.DocumentType.ToOpenXml(), resolved.PersistenceMode, resolved.Theme);
            return word;
        }

        /// <summary>
        /// PreSaving function to be called before saving the document
        /// </summary>
        private void LoadDocument() {
            Sections.Clear();
            InitializeSdtIdState();
            // add settings if not existing
            new WordBuiltinDocumentProperties(this);
            _ = CustomProperties;
            _ = DocumentVariables;
            //CustomProperties customDocumentProperties = new CustomProperties(this);
            LoadSections();
        }

        /// <summary>
        /// Builds the section model from the section properties in the document body.
        /// </summary>
        private void LoadSections() {
            Sections.Clear();
            // add a section that's assigned to top of the document
            var wordSection = new WordSection(this, null!, null!);

            var list = BodyRoot.ChildElements.ToList(); //.OfType<Paragraph>().ToList();
            foreach (var element in list) {
                if (element is Paragraph) {
                    Paragraph paragraph = (Paragraph)element;
                    // A plain child scan; the schema-driven ParagraphProperties lookup costs more per body paragraph.
                    if (WordElementWalk.FirstChild<ParagraphProperties>(paragraph)?.SectionProperties is { } sectionProperties) {
                        wordSection = new WordSection(this, sectionProperties, paragraph);
                    }
                } else if (element is Table) {
                    // WordTable wordTable = new WordTable(this, wordSection, (Table)element);
                } else if (element is SectionProperties) {
                    // we don't do anything as we already created it above - i think
                } else if (element is SdtBlock) {
                    // we don't do anything as we load stuff with get on demand
                } else if (element is OpenXmlUnknownElement) {
                    // this happens when adding dirty element - mainly during TOC Update() function
                } else if (element is BookmarkEnd) {

                } else {
                    //throw new NotImplementedException("This isn't implemented yet");
                }
            }

            RearrangeSectionsAfterLoad();
        }

        /// <summary>
        /// Rearrange sections after loading the document
        /// </summary>
        private void RearrangeSectionsAfterLoad() {
            if (Sections.Count > 0) {
                //var firstElement = Sections[0];
                var firstElementHeader = Sections[0].Headers;
                var firstElementFooter = Sections[0].Footers;
                var firstElementSection = Sections[0]._sectionProperties;

                for (int i = 0; i < Sections.Count; i++) {
                    var element = Sections[i];
                    //var tempFooter = element.Footer;
                    //var tempHeader = element.Header;
                    //var tempSectionProp = element._sectionProperties;

                    if (i + 1 < Sections.Count) {
                        Sections[i].Footers = Sections[i + 1].Footers;
                        Sections[i].Headers = Sections[i + 1].Headers;
                        Sections[i]._sectionProperties = Sections[i + 1]._sectionProperties;

                        Sections[i + 1].Footers = element.Footers;
                        Sections[i + 1].Headers = element.Headers;
                        Sections[i + 1]._sectionProperties = element._sectionProperties;
                    } else {
                        Sections[i].Footers = firstElementFooter;
                        Sections[i].Headers = firstElementHeader;
                        Sections[i]._sectionProperties = firstElementSection;
                    }
                }
            }
        }

        /// <summary>
        /// Load WordDocument from filePath
        /// </summary>
        /// <param name="filePath"></param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <returns></returns>
        /// <exception cref="FileNotFoundException"></exception>
        public static WordDocument Load(string filePath, WordLoadOptions? options = null) {
            if (options?.Password is string password)
                return AssociateEncryptedDocument(LoadEncrypted(filePath, password, options), filePath, password, options: options);
            ArgumentNullException.ThrowIfNull(filePath);
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            bool readOnly = resolved.AccessMode == DocumentAccessMode.ReadOnly;
            bool saveOnDispose = resolved.PersistenceMode == DocumentPersistenceMode.SaveOnDispose;
            var word = new WordDocument { _persistenceMode = resolved.PersistenceMode };

            var effectiveOpenSettings = CreateOpenSettings(resolved.OpenSettings);

            // Read the source file into memory with a shared read handle to avoid test collisions.
            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) {
                byte[] sourceBytes = ReadSourceBytes(fileStream, resolved);
                if (TryLoadWordXml(sourceBytes, filePath, resolved) is { } xmlDocument) return xmlDocument;
                ValidateSourcePackage(sourceBytes, resolved.PackageSecurity);

                if (WordDocumentLoadRouting.IsLegacyDoc(sourceBytes, filePath)) {
                    if (!resolved.AllowLegacyProjection) throw new NotSupportedException("This load profile accepts Open XML documents only; binary DOC projection is disabled.");
                    return WithSourcePackageInspection(LoadLegacyDocFromNormalFlow(sourceBytes, filePath, saveOnDispose, readOnly, resolved.CreateLegacyDocOptions()), sourceBytes, resolved);
                }

                if (TryLoadWithoutSdk(sourceBytes, resolved, filePath, originalStream: null) is { } ownedDocument) {
                    return WithSourcePackageInspection(ownedDocument, sourceBytes, resolved);
                }

                Stream memoryStream = CreateLegacyValidationPackageStream(
                    sourceBytes,
                    readOnly,
                    resolved.PackageSecurity?.MaxPackageBytes ?? int.MaxValue);

                WordZipPackage? zipPackage = null;
                var wordDocument = readOnly
                    ? OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage.OpenWordprocessing(memoryStream, effectiveOpenSettings)
                    : OpenOwnedEditablePackage(memoryStream, effectiveOpenSettings, out zipPackage);

                bool applyOverrideStyles = resolved.OverrideStyles && !readOnly;
                if (applyOverrideStyles) {
                    InitialiseStyleDefinitions(wordDocument, readOnly);
                }

                word.FilePath = filePath;
                word._ownedPackageStream = memoryStream;
                word._ownedZipPackage = zipPackage;
                word._legacyValidationEncodedPackageBytes = CaptureLegacyValidationEncodedPackage(
                    sourceBytes,
                    readOnly);
                word._wordprocessingDocument = wordDocument;
                word._document = wordDocument.MainDocumentPart?.Document ?? throw new InvalidOperationException("Document is missing.");
                word._openXmlOriginalPackageBytes = OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(sourceBytes)
                    ? sourceBytes
                    : null;
                word.LoadDocument();
                if (applyOverrideStyles) {
                    // Ensure overrides are applied after any document initialization that may touch styles
                    InitialiseStyleDefinitions(wordDocument, readOnly);
                }
                WordChart.InitializeAxisIdSeed(wordDocument);

                return WithSourcePackageInspection(word, sourceBytes, resolved);
            }
        }

        /// <summary>
        /// Loads a password-encrypted Office Open XML Word document.
        /// </summary>
        /// <param name="filePath">Path to the encrypted document.</param>
        /// <param name="password">Password used to decrypt the document package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <returns>Loaded <see cref="WordDocument"/> instance.</returns>
        internal static WordDocument LoadEncrypted(string filePath, string password, WordLoadOptions? options = null) {
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentNullException.ThrowIfNull(password);
            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = DocumentPersistenceMode.Explicit;
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            byte[] encryptedBytes;
            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) {
                encryptedBytes = ReadSourceBytes(fileStream, resolved);
            }
            ValidateSourcePackage(encryptedBytes, resolved.PackageSecurity);
            byte[] packageBytes = OfficeEncryption.DecryptPackage(encryptedBytes, password);
            using var decryptedSource = new MemoryStream(packageBytes, writable: false);
            return WithSourcePackageInspection(LoadFromStream(decryptedSource, resolved, captureSourcePackageSecurity: false), encryptedBytes, resolved, "encrypted-source-container");
        }

        /// <summary>
        /// Loads a password-encrypted Office Open XML Word document from a stream.
        /// </summary>
        /// <param name="stream">Readable stream containing the encrypted document.</param>
        /// <param name="password">Password used to decrypt the document package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <param name="cancellationToken">Cancellation for source admission and package loading.</param>
        /// <returns>Loaded <see cref="WordDocument"/> instance.</returns>
        internal static WordDocument LoadEncrypted(Stream stream, string password, WordLoadOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(stream);
            ArgumentNullException.ThrowIfNull(password);
            cancellationToken.ThrowIfCancellationRequested();
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = DocumentPersistenceMode.Explicit;

            byte[] encryptedBytes = ReadSourceBytes(stream, resolved, cancellationToken);
            ValidateSourcePackage(encryptedBytes, resolved.PackageSecurity);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] packageBytes = OfficeEncryption.DecryptPackage(encryptedBytes, password);
            using var decryptedSource = new MemoryStream(packageBytes, writable: false);
            return WithSourcePackageInspection(LoadFromStream(decryptedSource, resolved, captureSourcePackageSecurity: false,
                cancellationToken: cancellationToken), encryptedBytes, resolved, "encrypted-source-container");
        }


        /// <summary>
        /// Asynchronously loads a <see cref="WordDocument"/> from the given file.
        /// </summary>
        /// <param name="filePath">Path to the file.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="WordDocument"/> instance.</returns>
        /// <exception cref="FileNotFoundException">Thrown when the file does not exist.</exception>
        public static async Task<WordDocument> LoadAsync(string filePath, WordLoadOptions? options = null, CancellationToken cancellationToken = default) {
            if (options?.Password is string password) {
                return await Task.Run(() => {
                    cancellationToken.ThrowIfCancellationRequested();
                    WordDocument loaded = AssociateEncryptedDocument(LoadEncrypted(filePath, password, options), filePath, password, options: options);
                    if (cancellationToken.IsCancellationRequested) { loaded.Dispose(); cancellationToken.ThrowIfCancellationRequested(); }
                    return loaded;
                }, cancellationToken).ConfigureAwait(false);
            }
            ArgumentNullException.ThrowIfNull(filePath);
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            using var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete, 4096, FileOptions.Asynchronous);
            byte[] sourceBytes = await ReadSourceBytesAsync(fileStream, resolved,
                cancellationToken).ConfigureAwait(false);
            if (TryLoadWordXml(sourceBytes, filePath, resolved, cancellationToken) is { } xmlDocument) return xmlDocument;
            ValidateSourcePackage(sourceBytes, resolved.PackageSecurity);
            bool readOnly = resolved.AccessMode == DocumentAccessMode.ReadOnly;
            bool saveOnDispose = resolved.PersistenceMode == DocumentPersistenceMode.SaveOnDispose;
            var effectiveOpenSettings = CreateOpenSettings(resolved.OpenSettings);

            if (WordDocumentLoadRouting.IsLegacyDoc(sourceBytes, filePath)) {
                    if (!resolved.AllowLegacyProjection) throw new NotSupportedException("This load profile accepts Open XML documents only; binary DOC projection is disabled.");
                WordDocument document = WithSourcePackageInspection(LoadLegacyDocFromNormalFlow(sourceBytes, filePath, saveOnDispose, readOnly, resolved.CreateLegacyDocOptions(), cancellationToken), sourceBytes, resolved);
                if (cancellationToken.IsCancellationRequested) {
                    document.Dispose();
                    cancellationToken.ThrowIfCancellationRequested();
                }
                return document;
            }

            if (TryLoadWithoutSdk(sourceBytes, resolved, filePath, originalStream: null) is { } ownedDocument) {
                return WithSourcePackageInspection(ownedDocument, sourceBytes, resolved);
            }

            Stream memoryStream = CreateLegacyValidationPackageStream(
                sourceBytes,
                readOnly,
                resolved.PackageSecurity?.MaxPackageBytes ?? int.MaxValue);

            WordZipPackage? zipPackage = null;
            var wordDocument = readOnly
                ? OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage.OpenWordprocessing(memoryStream, effectiveOpenSettings)
                : OpenOwnedEditablePackage(memoryStream, effectiveOpenSettings, out zipPackage);

            var word = new WordDocument {
                FilePath = filePath,
                _ownedPackageStream = memoryStream,
                _ownedZipPackage = zipPackage,
                _legacyValidationEncodedPackageBytes = CaptureLegacyValidationEncodedPackage(
                    sourceBytes,
                    readOnly),
                _wordprocessingDocument = wordDocument,
                _document = wordDocument.MainDocumentPart?.Document ?? throw new InvalidOperationException("Document is missing."),
                _openXmlOriginalPackageBytes = OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(sourceBytes)
                    ? sourceBytes
                    : null,
                _persistenceMode = resolved.PersistenceMode
            };

            bool applyOverrideStyles = resolved.OverrideStyles && !readOnly;
            if (applyOverrideStyles) {
                InitialiseStyleDefinitions(wordDocument, readOnly);
            }
            word.LoadDocument();
            if (applyOverrideStyles) {
                InitialiseStyleDefinitions(wordDocument, readOnly);
            }
            WordChart.InitializeAxisIdSeed(wordDocument);
            return WithSourcePackageInspection(word, sourceBytes, resolved);
        }

        /// <summary>Asynchronously loads a Word document from a readable stream.</summary>
        /// <param name="stream">Stream containing binary DOC, Word Open XML, or standalone Word XML content.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>The loaded document. The caller retains ownership of <paramref name="stream"/>.</returns>
        /// <remarks>Stream lifetime follows <see cref="Load(Stream, WordLoadOptions?)"/>. The async
        /// in-place path applies to standard <see cref="MemoryStream"/> and <see cref="FileStream"/> sources.
        /// Custom streams are buffered.</remarks>
        public static async Task<WordDocument> LoadAsync(
            Stream stream,
            WordLoadOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            bool readOnly = resolved.AccessMode == DocumentAccessMode.ReadOnly;
            bool copyBackToSource = resolved.PersistenceMode == DocumentPersistenceMode.SaveOnDispose && !readOnly;
            OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, resolved.PersistenceMode, nameof(stream));
            if (resolved.Password == null && await CanLoadInPlaceAsync(stream, resolved, cancellationToken).ConfigureAwait(false)) {
                return await OfficePackageLoadSource.LoadInPlaceAsync(stream,
                    () => LoadPackageInPlace(stream, resolved, cancellationToken), cancellationToken).ConfigureAwait(false);
            }

            byte[] sourceBytes = await ReadSourceBytesAsync(stream, resolved,
                cancellationToken).ConfigureAwait(false);
            if (resolved.Password == null && TryLoadWordXml(sourceBytes, null, resolved, cancellationToken) is { } xmlDocument)
                return xmlDocument.RememberXmlStream(stream);
            // The bytes were read under the same limits the synchronous load applies, so they are
            // loaded as they are instead of being copied into a buffer and read again.
            using var bufferedStream = new MemoryStream(sourceBytes, 0, sourceBytes.Length, writable: true, publiclyVisible: true);
            WordDocument document = resolved.Password == null
                ? LoadFromStream(bufferedStream, resolved, captureSourcePackageSecurity: true, detectXml: false, cancellationToken: cancellationToken, sourceBytes: sourceBytes)
                : Load(bufferedStream, resolved);
            if (document.SourceFormat == WordFileFormat.Docx) {
                document.OriginalStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, resolved.AccessMode)!;
            }

            return document;
        }

        /// <summary>
        /// Load WordDocument from stream
        /// </summary>
        /// <param name="stream">Readable source. Editable writable seekable package sources become the associated destination; Word XML sources remain detached. The caller keeps ownership and disposes it.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <returns>The loaded document.</returns>
        /// <remarks>
        /// <para>An editable load reads the stream into memory, and the stream can be disposed or changed afterwards.
        /// Saving writes back to a writable, seekable stream.</para>
        /// <para>A read-only load of a seekable Word Open XML stream inspects and opens the package directly.
        /// Keep <paramref name="stream"/> open and unchanged until the document is disposed, and give the
        /// document exclusive use of the stream during reads. Each package read preserves the caller's stream
        /// position. The document never writes to or disposes the stream, and cannot be saved. Non-seekable
        /// streams, encrypted packages, binary DOC and Word XML are buffered and detached from their source.
        /// Compatibility data may require retaining an original package snapshot.</para>
        /// </remarks>
        public static WordDocument Load(Stream stream, WordLoadOptions? options = null) =>
            Load(stream, options, CancellationToken.None);

        /// <summary>Preserves the Reader cancellation scope through synchronous package admission.</summary>
        internal static WordDocument Load(Stream stream, WordLoadOptions? options, CancellationToken cancellationToken) =>
            options?.Password is string password
                ? AssociateEncryptedDocument(LoadEncrypted(stream, password, options, cancellationToken), null, password, options.AccessMode == DocumentAccessMode.ReadOnly ? null : stream, options)
                : LoadFromStream(stream, options, captureSourcePackageSecurity: true, cancellationToken: cancellationToken, allowInPlace: true);

        private static bool CanLoadInPlace(Stream stream, WordLoadOptions options) {
            ValidateMaxInputBytes(options);
            return OfficePackageLoadSource.CanReadInPlace(stream, options.AccessMode, options.MaxInputBytes);
        }

        private static Task<bool> CanLoadInPlaceAsync(Stream stream, WordLoadOptions options,
            CancellationToken cancellationToken) {
            ValidateMaxInputBytes(options);
            return OfficePackageLoadSource.CanReadInPlaceAsync(stream, options.AccessMode, options.MaxInputBytes, cancellationToken);
        }

        /// <summary>Opens a read-only Word Open XML package over the caller's seekable stream without copying it.</summary>
        private static WordDocument LoadPackageInPlace(Stream stream, WordLoadOptions resolved,
            CancellationToken cancellationToken) {
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            cancellationToken.ThrowIfCancellationRequested();
            long originalPosition = stream.Position;
            OfficePackageSourceView packageStream = OfficePackageLoadSource.OpenInPlace(stream);
            try {
                OfficePackageSecurityReport? packageReport = OfficePackageLoadSource.InspectInPlace(packageStream,
                    resolved.PackageSecurity, resolved.CaptureSourcePackageSecurity, cancellationToken);
                // OfficeIMO's own package reads a copy of the stream; the caller's stream is never written or disposed.
                packageStream.Position = 0;
                byte[] sourceBytes = OfficeStreamReader.ReadAllBytes(packageStream, cancellationToken);
                if (TryLoadWithoutSdk(sourceBytes, resolved, filePath: null, originalStream: null) is { } ownedDocument) {
                    packageStream.Dispose();
                    if (cancellationToken.IsCancellationRequested) {
                        ownedDocument.Dispose();
                        cancellationToken.ThrowIfCancellationRequested();
                    }
                    return WithSourcePackageInspection(ownedDocument, sourceBytes: null, resolved, report: packageReport);
                }
                var document = new WordDocument {
                    _ownedPackageStream = packageStream,
                    _openXmlOriginalPackageBytes = OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(packageStream)
                        ? OfficeStreamReader.ReadAllBytes(packageStream, cancellationToken)
                        : null,
                    _persistenceMode = resolved.PersistenceMode
                };
                WordprocessingDocument wordDocument = OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage
                    .OpenWordprocessing(packageStream, CreateOpenSettings(resolved.OpenSettings));
                document._wordprocessingDocument = wordDocument;
                document._document = wordDocument.MainDocumentPart?.Document ?? throw new InvalidOperationException("Document is missing.");
                document.LoadDocument();
                WordChart.InitializeAxisIdSeed(wordDocument);
                cancellationToken.ThrowIfCancellationRequested();
                return WithSourcePackageInspection(document, sourceBytes: null, resolved, report: packageReport);
            } catch {
                packageStream.Dispose();
                throw;
            } finally {
                stream.Position = originalPosition;
            }
        }

        private static WordDocument LoadFromStream(Stream stream, WordLoadOptions? options,
            bool captureSourcePackageSecurity, bool detectXml = true, CancellationToken cancellationToken = default,
            OpenSettings? packageSettings = null, byte[]? sourceBytes = null, bool allowInPlace = false) {
            ArgumentNullException.ThrowIfNull(stream);
            cancellationToken.ThrowIfCancellationRequested();
            if (!stream.CanRead) {
                throw new ArgumentException("Stream must be readable.", nameof(stream));
            }

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            bool readOnly = resolved.AccessMode == DocumentAccessMode.ReadOnly;
            bool saveOnDispose = resolved.PersistenceMode == DocumentPersistenceMode.SaveOnDispose;
            OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, resolved.PersistenceMode, nameof(stream));
            if (allowInPlace && sourceBytes == null && packageSettings == null && CanLoadInPlace(stream, resolved)) {
                return LoadPackageInPlace(stream, resolved, cancellationToken);
            }
            var effectiveOpenSettings = packageSettings ?? CreateOpenSettings(resolved.OpenSettings);
            sourceBytes ??= ReadSourceBytes(stream, resolved, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (detectXml && TryLoadWordXml(sourceBytes, null, resolved) is { } xmlDocument)
                return xmlDocument.RememberXmlStream(stream);
            ValidateSourcePackage(sourceBytes, resolved.PackageSecurity);

            if (WordDocumentLoadRouting.IsLegacyDoc(sourceBytes, filePath: null)) {
                    if (!resolved.AllowLegacyProjection) throw new NotSupportedException("This load profile accepts Open XML documents only; binary DOC projection is disabled.");
                WordDocument document = LoadLegacyDocFromNormalFlow(sourceBytes, sourcePath: null, saveOnDispose, readOnly, resolved.CreateLegacyDocOptions(), cancellationToken);
                if (captureSourcePackageSecurity) {
                    document = WithSourcePackageInspection(document, sourceBytes, resolved);
                }
                if (cancellationToken.IsCancellationRequested) {
                    document.Dispose();
                    cancellationToken.ThrowIfCancellationRequested();
                }
                return document;
            }

            if (packageSettings == null && TryLoadWithoutSdk(sourceBytes, resolved, filePath: null,
                    OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, resolved.AccessMode)) is { } ownedDocument) {
                return captureSourcePackageSecurity ? WithSourcePackageInspection(ownedDocument, sourceBytes, resolved) : ownedDocument;
            }

            Stream packageStream = CreateLegacyValidationPackageStream(
                sourceBytes,
                readOnly,
                resolved.PackageSecurity?.MaxPackageBytes ?? int.MaxValue);
            try {
                var document = new WordDocument() {
                    OriginalStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, resolved.AccessMode)!,
                    _ownedPackageStream = packageStream,
                    _legacyValidationEncodedPackageBytes = CaptureLegacyValidationEncodedPackage(
                        sourceBytes,
                        readOnly),
                    _openXmlOriginalPackageBytes = OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(sourceBytes)
                        ? sourceBytes
                        : null,
                    _persistenceMode = resolved.PersistenceMode
                };

                var wordDocument = readOnly
                    ? OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage.OpenWordprocessing(packageStream, effectiveOpenSettings)
                    : OpenOwnedEditablePackage(packageStream, effectiveOpenSettings, out document._ownedZipPackage);
                bool applyOverrideStyles = resolved.OverrideStyles && !readOnly;

                document._wordprocessingDocument = wordDocument;
                document._document = wordDocument.MainDocumentPart?.Document ?? throw new InvalidOperationException("Document is missing.");
                if (applyOverrideStyles) {
                    InitialiseStyleDefinitions(wordDocument, readOnly);
                }
                document.LoadDocument();
                if (applyOverrideStyles) {
                    InitialiseStyleDefinitions(wordDocument, readOnly);
                }

                WordChart.InitializeAxisIdSeed(wordDocument);
                return captureSourcePackageSecurity ? WithSourcePackageInspection(document, sourceBytes, resolved) : document;
            } catch {
                packageStream.Dispose();
                throw;
            }
        }

    }
}
