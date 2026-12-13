using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Write;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Opens the associated presentation in the operating system's registered application.</summary>
        public void OpenInApplication(string? filePath = null) {
            string target = string.IsNullOrEmpty(filePath) ? _filePath : filePath!;
            if (string.IsNullOrEmpty(target)) {
                throw new InvalidOperationException("The presentation has no associated file path.");
            }
            OfficeFileLauncher.Open(target);
        }

        /// <summary>
        ///     Saves all pending changes to the associated file or stream.
        /// </summary>
        public void Save() {
            if (!string.IsNullOrEmpty(_filePath)) {
                Save(_filePath);
                return;
            }
            if (_sourceStream != null) {
                if (IsLegacyBinaryFormat(SourceFormat)) {
                    Save(_sourceStream, new PowerPointSaveOptions { Format = SourceFormat });
                } else {
                    Save(_sourceStream);
                }
                return;
            }
            throw new InvalidOperationException(
                "The presentation has no associated destination. Use Save(string) or Save(Stream).");
        }

        /// <summary>Saves the presentation to a file and associates that path with subsequent <see cref="Save()"/> calls.</summary>
        public void Save(string filePath) => Save(filePath, options: null);

        /// <summary>Saves to a file with an explicit conversion-loss policy.</summary>
        public void Save(string filePath, PowerPointSaveOptions? options) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            options = CopyForSave(options);
            SaveConflictPolicy(options, filePath);
            EnsureDestinationFileWritable(filePath);
            byte[] packageBytes = CreateUnifiedBytesForPath(filePath, options);
            CommitSavedBytes(filePath, packageBytes, options);
            _filePath = filePath;
            RecordSavedSecurity(options, IsLegacyBinaryFormat(PowerPointDocumentLoadRouting.GetFormat(filePath)));
            _discardChangesOnDispose = false;
            signatures.Complete();
        }



        /// <summary>Saves an independent copy without changing the presentation's associated destination.</summary>
        public void SaveCopy(string filePath) => SaveCopy(filePath, options: null);

        /// <summary>Saves an independent copy with an explicit conversion-loss policy.</summary>
        public void SaveCopy(string filePath, PowerPointSaveOptions? options) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            options = CopyForSave(options);
            SaveConflictPolicy(options, filePath);
            EnsureDestinationFileWritable(filePath);
            CommitSavedBytes(filePath, CreateUnifiedBytesForPath(filePath, options), options);
            _discardChangesOnDispose = false;
            signatures.Complete();
        }

        /// <summary>Asynchronously saves an independent copy without changing the presentation's associated destination.</summary>
        public Task SaveCopyAsync(string filePath, CancellationToken cancellationToken = default) =>
            SaveCopyAsync(filePath, options: null, cancellationToken);

        /// <summary>Asynchronously saves an independent copy with an explicit conversion-loss policy.</summary>
        public async Task SaveCopyAsync(string filePath, PowerPointSaveOptions? options,
            CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            options = CopyForSave(options);
            SaveConflictPolicy(options, filePath);
            EnsureDestinationFileWritable(filePath);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] packageBytes = CreateUnifiedBytesForPath(filePath, options);
            await CommitSavedBytesAsync(filePath, packageBytes, options, cancellationToken).ConfigureAwait(false);
            _discardChangesOnDispose = false;
            signatures.Complete();
        }

        /// <summary>
        ///     Encodes the presentation as a macro-free PPTX package. Use
        ///     <see cref="EncodeBytes(PowerPointFileFormat, PowerPointSaveOptions?)"/>
        ///     with <see cref="PowerPointFileFormat.Pptm"/> to retain VBA.
        /// </summary>
        internal byte[] EncodeBytes() => CreatePackageBytesForSave(options: null);

        /// <summary>Encodes the presentation in the requested PowerPoint format.</summary>
        internal byte[] EncodeBytes(PowerPointFileFormat format, PowerPointSaveOptions? options = null) {
            if (IsLegacyBinaryFormat(format)) {
                return CreateLegacyPptBytesForSave(options);
            }
            PowerPointPackageType destinationType = format
                == PowerPointFileFormat.Pptm
                    ? PowerPointPackageType.MacroEnabledPresentation
                    : PowerPointPackageType.Presentation;
            return CreatePackageBytesForSave(
                options,
                preserveVbaProject: IsMacroEnabledDocumentType(
                    destinationType),
                destinationType: destinationType);
        }





        /// <summary>Saves to a stream using an explicit physical PowerPoint format.</summary>
        internal void Save(Stream destination, PowerPointFileFormat format, PowerPointSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(destination);
            OfficeStreamWriter.WriteAllBytes(destination, CheckOutputLimit(EncodeBytes(format, options), options));
            _discardChangesOnDispose = false;
            signatures.Complete();
        }

        /// <summary>Asynchronously saves to the associated file or stream.</summary>
        public Task SaveAsync(CancellationToken cancellationToken = default) {
            if (!string.IsNullOrEmpty(_filePath)) {
                return SaveAsync(_filePath, cancellationToken);
            }
            if (_sourceStream != null) {
                return IsLegacyBinaryFormat(SourceFormat)
                    ? SaveAsync(_sourceStream, new PowerPointSaveOptions { Format = SourceFormat }, cancellationToken)
                    : SaveAsync(_sourceStream, cancellationToken);
            }
            throw new InvalidOperationException(
                "The presentation has no associated destination. Use SaveAsync(string) or SaveAsync(Stream).");
        }

        /// <summary>Asynchronously saves to a file and associates it with subsequent saves.</summary>
        public Task SaveAsync(
            string filePath,
            CancellationToken cancellationToken = default) => SaveAsync(filePath, options: null, cancellationToken);

        /// <summary>Asynchronously saves to a file with an explicit conversion-loss policy.</summary>
        public async Task SaveAsync(
            string filePath,
            PowerPointSaveOptions? options,
            CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            options = CopyForSave(options);
            SaveConflictPolicy(options, filePath);
            EnsureDestinationFileWritable(filePath);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] packageBytes = CreateUnifiedBytesForPath(filePath, options);
            await CommitSavedBytesAsync(filePath, packageBytes, options, cancellationToken).ConfigureAwait(false);
            _filePath = filePath;
            RecordSavedSecurity(options, IsLegacyBinaryFormat(PowerPointDocumentLoadRouting.GetFormat(filePath)));
            _discardChangesOnDispose = false;
            signatures.Complete();
        }



        /// <summary>Asynchronously saves once to a stream using an explicit physical PowerPoint format.</summary>
        internal async Task SaveAsync(Stream destination, PowerPointFileFormat format,
            PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(destination);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] bytes = CheckOutputLimit(EncodeBytes(format, options), options);
            await OfficeStreamWriter.WriteAllBytesAsync(destination, bytes, cancellationToken).ConfigureAwait(false);
            _discardChangesOnDispose = false;
            signatures.Complete();
        }

        private byte[] CreatePackageBytesForSave(
            PowerPointSaveOptions? options,
            bool preserveVbaProject = false,
            PowerPointPackageType? destinationType = null) {
            EnsureWritableForSave();
            ApplySignatureMutationPolicy(options);
            bool keepsSubtype = destinationType is { } type
                ? _loadedDocumentType == type
                : IsLoadedStandardPresentation;
            // With no requested type a projection can infer a macro subtype from a VBA project.
            string? destinationContentType = destinationType.HasValue || !preserveVbaProject
                ? PresentationContentTypeForSave(destinationType ?? PowerPointPackageType.Presentation) : null;
            if (TryCreateOwnedPackageBytes(keepsSubtype, destinationContentType, preserveVbaProject, out byte[] unchangedPackageBytes,
                    maxOutputBytes: (options ?? DefaultSaveOptions).MaxOutputBytes)) {
                return unchangedPackageBytes;
            }
            throw new InvalidDataException("The presentation could not be saved safely.");
        }

        private byte[] CreateBytesForPath(string filePath, PowerPointSaveOptions? options) {
            PowerPointFileFormat format = PowerPointDocumentLoadRouting.GetFormat(filePath);
            if (IsLegacyBinaryFormat(format)) {
                if (string.Equals(Path.GetExtension(filePath), ".ppa", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(SourceFormatDescriptor.Extension, ".ppa", StringComparison.Ordinal)) {
                    throw new NotSupportedException("Native .ppa add-in authoring requires an imported binary PowerPoint add-in carrier. Save a new presentation as .ppt, .pot, or .pps instead.");
                }
                return CreateLegacyPptBytesForSave(options);
            }
            PowerPointPackageType destinationType =
                GetPresentationDocumentType(filePath);
            return CreatePackageBytesForSave(
                options,
                preserveVbaProject:
                    IsMacroEnabledDocumentType(destinationType),
                destinationType: destinationType);
        }

        private static PowerPointPackageType
            GetPresentationDocumentType(string filePath) {
            string extension = Path.GetExtension(filePath);
            if (string.Equals(extension, ".potx",
                    StringComparison.OrdinalIgnoreCase)) {
                return PowerPointPackageType.Template;
            }
            if (string.Equals(extension, ".ppsx",
                    StringComparison.OrdinalIgnoreCase)) {
                return PowerPointPackageType.Slideshow;
            }
            if (string.Equals(extension, ".pptm",
                    StringComparison.OrdinalIgnoreCase)) {
                return PowerPointPackageType
                    .MacroEnabledPresentation;
            }
            if (string.Equals(extension, ".potm",
                    StringComparison.OrdinalIgnoreCase)) {
                return PowerPointPackageType.MacroEnabledTemplate;
            }
            if (string.Equals(extension, ".ppsm",
                    StringComparison.OrdinalIgnoreCase)) {
                return PowerPointPackageType.MacroEnabledSlideshow;
            }
            if (string.Equals(extension, ".ppam",
                    StringComparison.OrdinalIgnoreCase)) {
                return PowerPointPackageType.AddIn;
            }
            return PowerPointPackageType.Presentation;
        }

        private static string PresentationContentTypeForSave(PowerPointPackageType type) {
            if (type == PowerPointPackageType.Presentation) return PresentationMainContentType;
            string extension = type switch {
                PowerPointPackageType.Template => ".potx",
                PowerPointPackageType.Slideshow => ".ppsx",
                PowerPointPackageType.MacroEnabledPresentation => ".pptm",
                PowerPointPackageType.MacroEnabledTemplate => ".potm",
                PowerPointPackageType.MacroEnabledSlideshow => ".ppsm",
                PowerPointPackageType.AddIn => ".ppam",
                _ => ".pptx"
            };
            foreach ((string contentType, string candidate) in PresentationSubtypes.ContentTypes) {
                if (candidate == extension) return contentType;
            }
            throw new InvalidOperationException("The presentation subtype has no main part content type.");
        }

        private static bool IsMacroEnabledDocumentType(
            PowerPointPackageType documentType) =>
            documentType == PowerPointPackageType
                .MacroEnabledPresentation
            || documentType == PowerPointPackageType
                .MacroEnabledTemplate
            || documentType == PowerPointPackageType
                .MacroEnabledSlideshow
            || documentType == PowerPointPackageType.AddIn;

        private byte[] CreateLegacyPptBytesForSave(
            PowerPointSaveOptions? options) {
            if (_legacyPptPackage?.WasEncryptedSource != true) {
                return CreatePlainLegacyPptBytesForSave(options);
            }
            if ((options == null || (!options.HasPasswordOverride && !options.HasLegacyEncryptionOverride))
                && TryCopyOriginalEncryptedLegacyPackage(
                    out byte[] originalEncryptedBytes)) {
                LegacyPptWritePreflight.ThrowIfBlocked(
                    AnalyzeLegacyPptWrite(), options);
                return originalEncryptedBytes;
            }
            ApplySignatureMutationPolicy(options);
            byte[] plainBytes = CreatePlainLegacyPptBytesForSave(options);
            string password = _legacyPptPackage.EncryptionPassword
                ?? throw new InvalidOperationException(
                    "The encrypted binary source password is unavailable. Use SaveEncrypted to persist the presentation.");
            int keySizeBits = options?.ResolveLegacyKeySize(_legacyPptPackage.EncryptionKeySizeBits)
                ?? _legacyPptPackage.EncryptionKeySizeBits ?? 128;
            bool encryptDocumentProperties = options?.ResolveLegacyProperties(_legacyPptPackage.EncryptedDocumentProperties)
                ?? _legacyPptPackage.EncryptedDocumentProperties ?? true;
            return LegacyPptRc4CryptoApi.EncryptPackage(plainBytes,
                password, keySizeBits, encryptDocumentProperties,
                options?.LegacyPptAllowUnencryptedCompoundStreams == true);
        }

        private byte[] CreatePlainLegacyPptBytesForSave(
            PowerPointSaveOptions? options) {
            EnsureWritableForSave();
            if (LastSignatureReport?.Action
                    != PowerPointSignatureMutationAction.Removed
                && TryCopyOriginalLegacyPackage(out byte[] originalBytes)) {
                LegacyPptWritePreflight.ThrowIfBlocked(
                    AnalyzeLegacyPptWrite(), options);
                return originalBytes;
            }
            ApplySignatureMutationPolicy(options);
            // One copy of the package serves the preservation checks and the writer.
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(this);
            if (LegacyPptPreservingWriter.TryWriteDocument(this, out byte[] preservedBytes)) {
                LegacyPptWritePreflight.ThrowIfBlocked(
                    AnalyzeLegacyPptWrite(), options);
                return preservedBytes;
            }
            if (LastSignatureReport?.Action == PowerPointSignatureMutationAction.Preserved
                && LastSignatureReport.HasSignatureMetadata) {
                throw new NotSupportedException(
                    "The requested binary rewrite cannot preserve the presentation's digital-signature carrier. " +
                    "Choose RemoveInvalidatedSignatures or make only preservation-aware edits.");
            }
            return LegacyPptWriter.WriteDocument(this, options);
        }

        /// <summary>
        ///     Exports a single slide as a standalone one-slide PowerPoint presentation.
        /// </summary>
        /// <param name="slideIndex">Zero-based index of the slide to export.</param>
        /// <param name="filePath">Destination .pptx path.</param>
        public void ExportSlide(int slideIndex, string filePath) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);

            ValidateSlideIndex(slideIndex);
            using var stream = new MemoryStream();
            ExportSlide(slideIndex, stream);
            OfficeFileCommit.WriteAllBytes(filePath, stream.ToArray());
        }

        /// <summary>
        ///     Exports a single slide as a standalone one-slide PowerPoint presentation.
        /// </summary>
        /// <param name="slideIndex">Zero-based index of the slide to export.</param>
        /// <param name="destination">Writable destination stream.</param>
        public void ExportSlide(int slideIndex, Stream destination) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));

            ValidateSlideIndex(slideIndex);
            using PowerPointDocument exported = Create();
            exported.ImportSlideForExport(this, slideIndex);
            exported.Save(destination);
        }

        /// <summary>
        /// Saves the presentation with password-to-open encryption. PPT/POT/PPS paths use
        /// legacy RC4 CryptoAPI for compatibility; Open XML paths use modern package encryption.
        /// </summary>
        /// <param name="filePath">Destination path for the encrypted presentation.</param>
        /// <param name="password">Password used to encrypt the presentation package.</param>
        internal void SaveEncrypted(string filePath, string password) =>
            SaveEncrypted(filePath, password, options: null);

        /// <summary>
        /// Saves the presentation with password-to-open encryption and explicit
        /// binary conversion or RC4 settings.
        /// </summary>
        /// <param name="filePath">Destination path for the encrypted presentation.</param>
        /// <param name="password">Password used to encrypt the presentation package.</param>
        /// <param name="options">Binary conversion and RC4 key-size options.</param>
        internal void SaveEncrypted(string filePath, string password,
            PowerPointSaveOptions? options) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentNullException.ThrowIfNull(password);
            if (filePath.Length == 0) throw new ArgumentException("File path cannot be empty.", nameof(filePath));
            EnsureDestinationFileWritable(filePath);

            PowerPointFileFormat format = PowerPointDocumentLoadRouting
                .GetFormat(filePath);
            byte[] encryptedBytes = IsLegacyBinaryFormat(format)
                ? CreateEncryptedLegacyPptBytes(password, options)
                : OfficeEncryption.EncryptPackage(CreateBytesForPath(
                    filePath, options), password);
            CommitSavedBytes(filePath, encryptedBytes, options);
            signatures.Complete();
        }

        /// <summary>
        /// Saves the presentation with password-to-open encryption to a stream. A presentation
        /// loaded from PPT/POT/PPS retains its binary physical format; other presentations use a
        /// macro-free PPTX package. Use the overload accepting <see cref="PowerPointFileFormat"/>
        /// with <see cref="PowerPointFileFormat.Pptm"/> to retain VBA.
        /// </summary>
        /// <param name="destination">Writable stream receiving the encrypted presentation.</param>
        /// <param name="password">Password used to encrypt the presentation package.</param>
        internal void SaveEncrypted(Stream destination, string password) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(password);

            byte[] encryptedBytes = IsLegacyBinaryFormat(SourceFormat)
                ? CreateEncryptedLegacyPptBytes(password, options: null)
                : OfficeEncryption.EncryptPackage(
                    CreatePackageBytesForSave(options: null), password);
            OfficeStreamWriter.WriteAllBytes(destination, encryptedBytes);
            signatures.Complete();
        }

        /// <summary>Saves a password-encrypted presentation using an explicit physical format.</summary>
        /// <param name="destination">Writable destination stream.</param>
        /// <param name="password">Password used to encrypt the presentation.</param>
        /// <param name="format">Physical PowerPoint format to write.</param>
        /// <param name="options">Binary conversion and RC4 key-size options.</param>
        internal void SaveEncrypted(Stream destination, string password,
            PowerPointFileFormat format, PowerPointSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(password);
            byte[] encryptedBytes = IsLegacyBinaryFormat(format)
                ? CreateEncryptedLegacyPptBytes(password, options)
                : OfficeEncryption.EncryptPackage(EncodeBytes(format, options),
                    password);
            OfficeStreamWriter.WriteAllBytes(destination, encryptedBytes);
            signatures.Complete();
        }

        /// <summary>Encodes a password-encrypted presentation in the requested physical format.</summary>
        /// <param name="password">Password used to encrypt the presentation.</param>
        /// <param name="format">Physical PowerPoint format to encode.</param>
        /// <param name="options">Binary conversion and RC4 key-size options.</param>
        /// <returns>The complete encrypted package bytes.</returns>
        internal byte[] ToEncryptedBytes(string password,
            PowerPointFileFormat format = PowerPointFileFormat.Pptx,
            PowerPointSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(password);
            byte[] output = IsLegacyBinaryFormat(format)
                ? CreateEncryptedLegacyPptBytes(password, options)
                : OfficeEncryption.EncryptPackage(EncodeBytes(format, options),
                    password);
            signatures.Complete();
            return output;
        }

        private byte[] CreateEncryptedLegacyPptBytes(string password,
            PowerPointSaveOptions? options) {
            ApplySignatureMutationPolicy(options);
            byte[] plainBytes = CreatePlainLegacyPptBytesForSave(options);
            return LegacyPptRc4CryptoApi.EncryptPackage(plainBytes, password,
                options?.ResolveLegacyKeySize(_legacyPptPackage?.EncryptionKeySizeBits) ?? _legacyPptPackage?.EncryptionKeySizeBits ?? 128,
                options?.ResolveLegacyProperties(_legacyPptPackage?.EncryptedDocumentProperties) ?? _legacyPptPackage?.EncryptedDocumentProperties ?? true,
                options?.LegacyPptAllowUnencryptedCompoundStreams == true);
        }

        private static void EnsureDestinationFileWritable(string filePath) {
            if (File.Exists(filePath) && new FileInfo(filePath).IsReadOnly) {
                throw new IOException($"Failed to save to '{filePath}'. The file is read-only.");
            }
        }

    }
}
