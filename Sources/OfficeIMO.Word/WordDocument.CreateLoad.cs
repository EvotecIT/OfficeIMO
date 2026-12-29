#pragma warning disable RS0026 // The required first parameter keeps the overloads unambiguous.
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IOfficeDocument {
        OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Word;

        private static readonly Lazy<WordPackageSeed> DefaultDocumentPackage = new(() => CreateDefaultPackage(WordDocumentType.Document));
        private static readonly Lazy<WordPackageSeed> DefaultTemplatePackage = new(() => CreateDefaultPackage(WordDocumentType.Template));
        private static readonly Lazy<WordPackageSeed> DefaultMacroDocumentPackage = new(() => CreateDefaultPackage(WordDocumentType.MacroEnabledDocument));
        private static readonly Lazy<WordPackageSeed> DefaultMacroTemplatePackage = new(() => CreateDefaultPackage(WordDocumentType.MacroEnabledTemplate));
        // Packages with the default creation theme already applied. Valid only while no runtime style registrations exist.
        private static readonly Lazy<WordPackageSeed> DefaultThemedDocumentPackage = new(() => CreateDefaultThemedPackage(WordDocumentType.Document));
        private static readonly Lazy<WordPackageSeed> DefaultThemedTemplatePackage = new(() => CreateDefaultThemedPackage(WordDocumentType.Template));
        private static readonly Lazy<WordPackageSeed> DefaultThemedMacroDocumentPackage = new(() => CreateDefaultThemedPackage(WordDocumentType.MacroEnabledDocument));
        private static readonly Lazy<WordPackageSeed> DefaultThemedMacroTemplatePackage = new(() => CreateDefaultThemedPackage(WordDocumentType.MacroEnabledTemplate));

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
            } else {
                OfficePackageSecurityInspector.ValidateDefaultExpandedSize(sourceBytes);
            }
        }

        /// <summary>
        /// Create a new WordDocument
        /// </summary>
        /// <param name="options">Creation options. SaveOnDispose is invalid without an associated destination.</param>
        public static WordDocument Create(WordCreateOptions? options = null) {
            WordCreateOptions resolved = options ?? new WordCreateOptions();
            if (resolved.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
                throw new ArgumentException("SaveOnDispose requires an associated file path or writable stream.", nameof(options));
            }
            if (resolved.Template != null) {
                WordDocument copied = CreateFromTemplate(resolved.Template);
                copied._persistenceMode = resolved.PersistenceMode;
                return ApplyTemplateCreationTheme(copied, resolved.Theme);
            }
            return CreateInternal(filePath: null, stream: null, resolved.DocumentType, resolved.PersistenceMode, resolved.Theme);
        }

        /// <summary>Creates a Word document associated with a path that is written on explicit save.</summary>
        /// <param name="path">Destination associated with the document.</param>
        /// <param name="options">Creation and persistence options.</param>
        public static WordDocument Create(string path, WordCreateOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            OfficeDestinationFormat.RequireOwn(path, "Word", WordFormatCatalog.All);
            WordCreateOptions resolved = options ?? new WordCreateOptions();
            if (resolved.Template != null) {
                WordDocument copied = CreateFromTemplate(resolved.Template);
                copied.FilePath = path;
                copied._persistenceMode = resolved.PersistenceMode;
                return ApplyTemplateCreationTheme(copied, resolved.Theme);
            }
            var documentType = GetDocumentType(path);
            var word = CreateInternal(path, null, documentType, resolved.PersistenceMode, resolved.Theme);
            return word;
        }

        /// <summary>Creates an editable detached document from a template without writing or associating the source.</summary>
        /// <param name="templatePath">Existing Word package to copy into memory.</param>
        /// <returns>A document that requires an explicit destination when saved.</returns>
        internal static WordDocument CreateFromTemplate(string templatePath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
            using var source = File.OpenRead(templatePath);
            return Load(source, new WordLoadOptions {
                AccessMode = OfficeDocumentAccessMode.ReadWrite,
                PersistenceMode = OfficeDocumentPersistenceMode.Explicit
            });
        }

        private static WordDocumentType GetDocumentType(string? filePath) {
            if (string.IsNullOrEmpty(filePath)) {
                return WordDocumentType.Document;
            }

            var extension = Path.GetExtension(filePath);
            return extension.ToLowerInvariant() switch {
                ".docm" => WordDocumentType.MacroEnabledDocument,
                ".dotx" => WordDocumentType.Template,
                ".dotm" => WordDocumentType.MacroEnabledTemplate,
                _ => WordDocumentType.Document
            };
        }

        private static WordDocument CreateInternal(string? filePath, Stream? stream, WordDocumentType documentType, OfficeDocumentPersistenceMode persistenceMode, OfficeTheme? theme) {
            WordPackageSeed package = theme == null ? GetDefaultThemedPackage(documentType) : GetDefaultPackage(documentType);
            return ApplyTemplateCreationTheme(CreateOwned(filePath, stream, persistenceMode, package), theme);
        }

        private static WordPackageSeed GetDefaultPackage(WordDocumentType documentType) => documentType switch {
            WordDocumentType.Document => DefaultDocumentPackage.Value,
            WordDocumentType.Template => DefaultTemplatePackage.Value,
            WordDocumentType.MacroEnabledDocument => DefaultMacroDocumentPackage.Value,
            WordDocumentType.MacroEnabledTemplate => DefaultMacroTemplatePackage.Value,
            _ => throw new ArgumentOutOfRangeException(nameof(documentType), documentType, "Unsupported Word document type.")
        };

        private static WordPackageSeed GetDefaultThemedPackage(WordDocumentType documentType) => documentType switch {
            WordDocumentType.Document => DefaultThemedDocumentPackage.Value,
            WordDocumentType.Template => DefaultThemedTemplatePackage.Value,
            WordDocumentType.MacroEnabledDocument => DefaultThemedMacroDocumentPackage.Value,
            WordDocumentType.MacroEnabledTemplate => DefaultThemedMacroTemplatePackage.Value,
            _ => throw new ArgumentOutOfRangeException(nameof(documentType), documentType, "Unsupported Word document type.")
        };

        private static WordPackageSeed CreateDefaultThemedPackage(WordDocumentType type) =>
            new(WordDefaultPackage.Create(GetMainContentType(type), themed: true));

        private static WordPackageSeed CreateDefaultPackage(WordDocumentType type) =>
            new(WordDefaultPackage.Create(GetMainContentType(type), themed: false));

        private static string GetMainContentType(WordDocumentType type) => type switch {
            WordDocumentType.Document => WordPackageModel.DocumentMainContentType,
            WordDocumentType.Template => WordFormatCatalog.TemplateContentType,
            WordDocumentType.MacroEnabledDocument => WordFormatCatalog.MacroDocumentContentType,
            WordDocumentType.MacroEnabledTemplate => WordFormatCatalog.MacroTemplateContentType,
            _ => throw new ArgumentOutOfRangeException(nameof(type))
        };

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
            var word = CreateInternal(null, stream, resolved.DocumentType, resolved.PersistenceMode, resolved.Theme);
            return word;
        }

        /// <summary>Loads a Word document from a file.</summary>
        /// <param name="path">Path to a DOCX, DOCM, DOTX, DOTM, DOC, DOT or Word XML file.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <param name="cancellationToken">Cancels the load.</param>
        /// <returns>The loaded document, associated with the file.</returns>
        /// <exception cref="FileNotFoundException">The file does not exist.</exception>
        public static WordDocument Load(string path, WordLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Word, () => LoadCore(path, options, cancellationToken)),
                (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

        private static WordDocument LoadCore(string filePath, WordLoadOptions? options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (options?.Password is string password)
                return AssociateEncryptedDocument(LoadEncrypted(filePath, password, options, cancellationToken), filePath, password, options: options);
            ArgumentNullException.ThrowIfNull(filePath);
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            bool readOnly = resolved.AccessMode == OfficeDocumentAccessMode.ReadOnly;
            bool saveOnDispose = resolved.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose;

            // Read the source file into memory with a shared read handle to avoid test collisions.
            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) {
                byte[] sourceBytes = ReadSourceBytes(fileStream, resolved, cancellationToken);
                if (TryLoadWordXml(sourceBytes, filePath, resolved, cancellationToken) is { } xmlDocument) return xmlDocument;
                if (TryLoadWordProcessor(sourceBytes, filePath, resolved, cancellationToken) is { } imported) return imported;
                ValidateSourcePackage(sourceBytes, resolved.PackageSecurity);

                if (WordDocumentLoadRouting.IsLegacyDoc(sourceBytes, filePath)) {
                    if (!resolved.AllowLegacyProjection) throw new NotSupportedException("This load profile accepts Open XML documents only; binary DOC projection is disabled.");
                    return WithSourcePackageInspection(LoadLegacyDocFromNormalFlow(sourceBytes, filePath, saveOnDispose, readOnly, resolved.CreateLegacyDocOptions(), cancellationToken), sourceBytes, resolved);
                }

                return WithSourcePackageInspection(LoadOwned(sourceBytes, resolved, filePath, originalStream: null), sourceBytes, resolved);
            }
        }

        /// <summary>
        /// Loads a password-encrypted Office Open XML Word document.
        /// </summary>
        /// <param name="filePath">Path to the encrypted document.</param>
        /// <param name="password">Password used to decrypt the document package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <param name="cancellationToken">Cancels reading.</param>
        /// <returns>Loaded <see cref="WordDocument"/> instance.</returns>
        internal static WordDocument LoadEncrypted(string filePath, string password, WordLoadOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentNullException.ThrowIfNull(password);
            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            byte[] encryptedBytes;
            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) {
                encryptedBytes = ReadSourceBytes(fileStream, resolved, cancellationToken);
            }
            ValidateSourcePackage(encryptedBytes, resolved.PackageSecurity);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] packageBytes = OfficeEncryption.DecryptPackage(encryptedBytes, password, CancellationToken.None,
                maximumDecryptedPackageBytes: null, OfficeLimitOwners.Word);
            using var decryptedSource = new MemoryStream(packageBytes, writable: false);
            return WithSourcePackageInspection(LoadFromStream(decryptedSource, resolved, captureSourcePackageSecurity: false,
                cancellationToken: cancellationToken), encryptedBytes, resolved, "encrypted-source-container");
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
            resolved.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;

            byte[] encryptedBytes = ReadSourceBytes(stream, resolved, cancellationToken);
            ValidateSourcePackage(encryptedBytes, resolved.PackageSecurity);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] packageBytes = OfficeEncryption.DecryptPackage(encryptedBytes, password, CancellationToken.None,
                maximumDecryptedPackageBytes: null, OfficeLimitOwners.Word);
            using var decryptedSource = new MemoryStream(packageBytes, writable: false);
            return WithSourcePackageInspection(LoadFromStream(decryptedSource, resolved, captureSourcePackageSecurity: false,
                cancellationToken: cancellationToken), encryptedBytes, resolved, "encrypted-source-container");
        }


        /// <summary>
        /// Asynchronously loads a <see cref="WordDocument"/> from the given file.
        /// </summary>
        /// <param name="path">Path to the file.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="WordDocument"/> instance.</returns>
        /// <exception cref="FileNotFoundException">Thrown when the file does not exist.</exception>
        public static Task<WordDocument> LoadAsync(string path, WordLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Word, () => LoadCoreAsync(path, options, cancellationToken)),
                (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

        private static async Task<WordDocument> LoadCoreAsync(string filePath, WordLoadOptions? options, CancellationToken cancellationToken) {
            if (options?.Password is string password) {
                return await Task.Run(() => {
                    cancellationToken.ThrowIfCancellationRequested();
                    WordDocument loaded = AssociateEncryptedDocument(LoadEncrypted(filePath, password, options, cancellationToken), filePath, password, options: options);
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
            if (TryLoadWordProcessor(sourceBytes, filePath, resolved, cancellationToken) is { } imported) return imported;
            ValidateSourcePackage(sourceBytes, resolved.PackageSecurity);
            bool readOnly = resolved.AccessMode == OfficeDocumentAccessMode.ReadOnly;
            bool saveOnDispose = resolved.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose;

            if (WordDocumentLoadRouting.IsLegacyDoc(sourceBytes, filePath)) {
                    if (!resolved.AllowLegacyProjection) throw new NotSupportedException("This load profile accepts Open XML documents only; binary DOC projection is disabled.");
                WordDocument document = WithSourcePackageInspection(LoadLegacyDocFromNormalFlow(sourceBytes, filePath, saveOnDispose, readOnly, resolved.CreateLegacyDocOptions(), cancellationToken), sourceBytes, resolved);
                if (cancellationToken.IsCancellationRequested) {
                    document.Dispose();
                    cancellationToken.ThrowIfCancellationRequested();
                }
                return document;
            }

            return WithSourcePackageInspection(LoadOwned(sourceBytes, resolved, filePath, originalStream: null), sourceBytes, resolved);
        }

        /// <summary>Asynchronously loads a Word document from a readable stream.</summary>
        /// <param name="stream">Stream containing binary DOC, Word Open XML, or standalone Word XML content.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>The loaded document. The caller retains ownership of <paramref name="stream"/>.</returns>
        /// <remarks>Stream lifetime follows <see cref="Load(Stream, WordLoadOptions?, CancellationToken)"/>. The async
        /// in-place path applies to standard <see cref="MemoryStream"/> and <see cref="FileStream"/> sources.
        /// Custom streams are buffered.</remarks>
        public static Task<WordDocument> LoadAsync(
            Stream stream,
            WordLoadOptions? options = null,
            CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Word, () => LoadCoreAsync(stream, options, cancellationToken)),
                (document, elapsed) => document.CreateLoadReport("Word stream", elapsed), DiscardLoaded);

        private static async Task<WordDocument> LoadCoreAsync(Stream stream, WordLoadOptions? options, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            bool readOnly = resolved.AccessMode == OfficeDocumentAccessMode.ReadOnly;
            bool copyBackToSource = resolved.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose && !readOnly;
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
                : LoadCore(bufferedStream, resolved, cancellationToken);
            if (document.SourceFormat == WordFileFormat.Docx) {
                document.OriginalStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, resolved.AccessMode)!;
            }

            return document;
        }

        /// <summary>
        /// Loads a Word document from a stream.
        /// </summary>
        /// <param name="stream">Readable source. Editable writable seekable package sources become the associated destination; Word XML sources remain detached. The caller keeps ownership and disposes it.</param>
        /// <param name="options">Access, persistence, style, and low-level package options.</param>
        /// <param name="cancellationToken">Cancels the load.</param>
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
        public static WordDocument Load(Stream stream, WordLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Word, () => LoadCore(stream, options, cancellationToken)),
                (document, elapsed) => document.CreateLoadReport("Word stream", elapsed), DiscardLoaded);

        private static void DiscardLoaded(WordDocument document) {
            document._persistenceMode = OfficeDocumentPersistenceMode.Explicit;
            document.Dispose();
        }

        private static WordDocument LoadCore(Stream stream, WordLoadOptions? options, CancellationToken cancellationToken) =>
            options?.Password is string password
                ? AssociateEncryptedDocument(LoadEncrypted(stream, password, options, cancellationToken), null, password, options.AccessMode == OfficeDocumentAccessMode.ReadOnly ? null : stream, options)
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
                packageStream.Position = 0;
                WordDocument ownedDocument;
                if (OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(packageStream)) {
                    // A package that carries its original source keeps both readable, so it is read as a whole.
                    byte[] sourceBytes = OfficeStreamReader.ReadAllBytes(packageStream, cancellationToken);
                    packageStream.Dispose();
                    ownedDocument = LoadOwned(sourceBytes, resolved, filePath: null, originalStream: null);
                } else {
                    // The document reads parts from the view as it needs them and disposes the view, never the caller's stream.
                    ownedDocument = LoadOwned(packageStream, resolved);
                }
                if (cancellationToken.IsCancellationRequested) {
                    ownedDocument.Dispose();
                    cancellationToken.ThrowIfCancellationRequested();
                }
                return WithSourcePackageInspection(ownedDocument, sourceBytes: null, resolved, report: packageReport);
            } catch {
                packageStream.Dispose();
                throw;
            } finally {
                stream.Position = originalPosition;
            }
        }

        private static WordDocument LoadFromStream(Stream stream, WordLoadOptions? options,
            bool captureSourcePackageSecurity, bool detectXml = true, CancellationToken cancellationToken = default,
            byte[]? sourceBytes = null, bool allowInPlace = false) {
            ArgumentNullException.ThrowIfNull(stream);
            cancellationToken.ThrowIfCancellationRequested();
            if (!stream.CanRead) {
                throw new ArgumentException("Stream must be readable.", nameof(stream));
            }

            WordLoadOptions resolved = options ?? new WordLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            bool readOnly = resolved.AccessMode == OfficeDocumentAccessMode.ReadOnly;
            bool saveOnDispose = resolved.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose;
            OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, resolved.PersistenceMode, nameof(stream));
            if (allowInPlace && sourceBytes == null && CanLoadInPlace(stream, resolved)) {
                return LoadPackageInPlace(stream, resolved, cancellationToken);
            }
            sourceBytes ??= ReadSourceBytes(stream, resolved, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (detectXml && TryLoadWordXml(sourceBytes, null, resolved, cancellationToken) is { } xmlDocument)
                return xmlDocument.RememberXmlStream(stream);
            if (TryLoadWordProcessor(sourceBytes, null, resolved, cancellationToken) is { } imported) return imported;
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

            WordDocument ownedDocument = LoadOwned(sourceBytes, resolved, filePath: null,
                OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, resolved.AccessMode));
            return captureSourcePackageSecurity ? WithSourcePackageInspection(ownedDocument, sourceBytes, resolved) : ownedDocument;
        }

    }
}
