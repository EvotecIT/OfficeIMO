using OfficeIMO.Core.Internal;
using DocumentFormat.OpenXml.Experimental;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.LegacyDoc.Write;
using OfficeIMO.Core.Internal.OpenXml;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IDisposable {
        private bool? _packageContentTypesAdvertiseXmlSignatures;

        /// <summary>Opens the associated document in the operating system's registered application.</summary>
        public void OpenInApplication(string? filePath = null) {
            string? target = string.IsNullOrEmpty(filePath) ? FilePath : filePath;
            if (string.IsNullOrEmpty(target)) {
                throw new InvalidOperationException("The document has no associated file path.");
            }
            OfficeFileLauncher.Open(target!);
        }

        private void SaveFileCore(string? filePath, WordSaveOptions? options) {
            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }
            string target = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This document is not associated with a file path. Provide a file path or save to a writable stream.");
            if (_ownedModel != null) {
                if (TryCreateOwnedPathBytes(target, options, "Save", out byte[] ownedBytes, out string? ownedPassword)) {
                    OfficeFileCommit.WriteAllBytes(target, ownedBytes);
                    FilePath = target;
                    _loadedPassword = ownedPassword;
                    return;
                }
                if (TryCreateLegacyDocFileBytesWithoutSdk(target, options, out byte[] legacyDocBytes)) {
                    OfficeFileCommit.WriteAllBytes(target, legacyDocBytes);
                    FilePath = target;
                    _loadedPassword = null;
                    return;
                }
            }
            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "Save");
            PreSaving();

            if (this._wordprocessingDocument == null) {
                throw new InvalidOperationException("Document couldn't be saved as WordDocument wasn't provided.");
            }

            if (ResolveSavePassword(options) is string password) {
                if (IsLegacyDocPath(target)) throw new NotSupportedException("Password-protected DOC output is not supported.");
                SaveEncrypted(target, password, options);
                _loadedPassword = password;
                return;
            }
            if (IsLegacyDocPath(target)) {
                SaveLegacyDocFile(target, options: options);
                _loadedPassword = null;
                return;
            }
            SaveOpenXmlFile(target, updateFilePath: true, options);
            _loadedPassword = null;
        }

        /// <summary>
        /// Saves the document as a password-encrypted Office Open XML package.
        /// </summary>
        /// <param name="filePath">Destination path.</param>
        /// <param name="password">Password used to encrypt the document package.</param>
        /// <param name="saveOptions">Optional save policy settings.</param>
        internal void SaveEncrypted(string filePath, string password, WordSaveOptions? saveOptions = null) {
            ArgumentNullException.ThrowIfNull(password);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            string target = filePath;
            EnsureDestinationFileWritable(target);

            byte[] packageBytes = ToWordBytes(WordFileFormat.Docx, saveOptions);
            byte[] encryptedBytes = OfficeEncryption.EncryptPackage(packageBytes, password);
            OfficeFileCommit.WriteAllBytes(target, encryptedBytes);
            FilePath = target;
        }

        /// <summary>
        /// Saves the document as a password-encrypted Office Open XML package to a stream.
        /// </summary>
        /// <param name="destination">Writable stream receiving the encrypted document.</param>
        /// <param name="password">Password used to encrypt the document package.</param>
        internal void SaveEncrypted(Stream destination, string password) {
            SaveEncrypted(destination, password, saveOptions: null);
        }

        /// <summary>
        /// Saves the document as a password-encrypted Office Open XML package to a stream.
        /// </summary>
        /// <param name="destination">Writable stream receiving the encrypted document.</param>
        /// <param name="password">Password used to encrypt the document package.</param>
        /// <param name="saveOptions">Optional save policy settings.</param>
        internal void SaveEncrypted(Stream destination, string password, WordSaveOptions? saveOptions) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(password);
            EnsureSeparateXmlDestination(destination);
            byte[] packageBytes = ToWordBytes(WordFileFormat.Docx, saveOptions);
            OfficeEncryption.EncryptPackageToStream(packageBytes, password, destination);
        }

        /// <summary>
        /// Save WordDocument to where it was open from
        /// </summary>
        public void Save() {
            Save(options: null);
        }

        /// <summary>Saves to the associated destination with optional save settings.</summary>
        public void Save(WordSaveOptions? options) {
            if (string.IsNullOrEmpty(FilePath) && OriginalStream != null) {
                Save(OriginalStream, options);
            } else {
                SaveFileCore(FilePath, options);
            }
        }

        /// <summary>
        /// Save WordDocument to given filePath
        /// </summary>
        /// <param name="filePath"></param>
        public void Save(string filePath) {
            EnsureExplicitFilePath(filePath);
            SaveFileCore(filePath, options: null);
        }

        /// <summary>
        /// Save WordDocument to the given file path with optional save policy settings.
        /// </summary>
        /// <param name="filePath">Destination path.</param>
        /// <param name="options">Optional save policy settings.</param>
        public void Save(string filePath, WordSaveOptions? options) {
            EnsureExplicitFilePath(filePath);
            SaveFileCore(filePath, options);
        }

        // Note: Save() already normalizes table grids for consistent viewing across
        // Word Online/Google Docs without changing authoring semantics. No extra
        // save variants are needed.

        private void SaveCopyCore(string filePath, WordSaveOptions? options) {
            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }
            ArgumentException.ThrowIfNullOrEmpty(filePath);
            if (TryCreateOwnedPathBytes(filePath, options, "SaveCopy", out byte[] bytes, out _)) {
                OfficeFileCommit.WriteAllBytes(filePath, bytes);
                return;
            }
            if (TryCreateLegacyDocFileBytesWithoutSdk(filePath, options, out byte[] legacyDocBytes)) {
                OfficeFileCommit.WriteAllBytes(filePath, legacyDocBytes);
                return;
            }

            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "SaveCopy");
            PreSaving();

            if (_wordprocessingDocument == null) {
                throw new InvalidOperationException("Document couldn't be saved as WordDocument wasn't provided.");
            }

            if (ResolveSavePassword(options) is string password) {
                if (IsLegacyDocPath(filePath)) throw new NotSupportedException("Password-protected DOC output is not supported.");
                EnsureDestinationFileWritable(filePath);
                OfficeFileCommit.WriteAllBytes(filePath, OfficeEncryption.EncryptPackage(ToWordBytes(WordFileFormat.Docx, options), password));
                return;
            }
            if (IsLegacyDocPath(filePath)) {
                SaveLegacyDocFile(filePath, updateFilePath: false, options);
                return;
            }

            SaveOpenXmlFile(filePath, updateFilePath: false, options);
        }

        /// <summary>Saves an independent copy without changing this document's associated destination.</summary>
        /// <param name="filePath">Destination path.</param>
        /// <param name="options">Optional save policy settings.</param>
        public void SaveCopy(string filePath, WordSaveOptions? options = null) {
            SaveCopyCore(filePath, options);
        }

        /// <summary>Asynchronously saves an independent copy without changing this document's associated destination.</summary>
        public async Task SaveCopyAsync(
            string filePath,
            WordSaveOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);

            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (TryCreateOwnedPathBytes(filePath, options, "SaveCopyAsync", out byte[] ownedBytes, out _, alignEncryptedType: true)) {
                await OfficeFileCommit.WriteAllBytesAsync(filePath, ownedBytes, cancellationToken: cancellationToken).ConfigureAwait(false);
                return;
            }
            if (TryCreateLegacyDocFileBytesWithoutSdk(filePath, options, out byte[] legacyDocBytes)) {
                await OfficeFileCommit.WriteAllBytesAsync(filePath, legacyDocBytes, cancellationToken: cancellationToken).ConfigureAwait(false);
                return;
            }

            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "SaveCopyAsync");
            PreSaving();
            if (_wordprocessingDocument == null) {
                throw new InvalidOperationException("Document couldn't be saved as WordDocument wasn't provided.");
            }

            cancellationToken.ThrowIfCancellationRequested();
            byte[] bytes = CreatePathBytesAfterPreflight(filePath, options);
            if (ResolveSavePassword(options) is string password) {
                if (IsLegacyDocPath(filePath)) throw new NotSupportedException("Password-protected DOC output is not supported.");
                bytes = OfficeEncryption.EncryptPackage(bytes, password);
            }
            await OfficeFileCommit.WriteAllBytesAsync(filePath, bytes, cancellationToken: cancellationToken)
                .ConfigureAwait(false);
        }

        /// <summary>Encodes the document in the selected physical format.</summary>
        /// <param name="format">DOCX or legacy DOC output.</param>
        /// <param name="options">Optional save policy settings.</param>
        internal byte[] ToBytes(WordFileFormat format, WordSaveOptions? options = null) =>
            ToWordBytes(format, options);



        private byte[] ToWordBytes(WordFileFormat format, WordSaveOptions? options) {
            EnsureSupportedWordSaveFormat(format);
            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }

            if (format == WordFileFormat.Docx && TryCreateBytesWithoutSdk(null, options, "ToBytes", out byte[] ownedBytes)) {
                // Callers can change the returned bytes. Keep the owned package buffer private.
                return (byte[])ownedBytes.Clone();
            }
            if (format == WordFileFormat.Doc && TryCreateLegacyDocBytesWithoutSdk(options, isTemplate: false, out byte[] legacyDocBytes)) {
                return legacyDocBytes;
            }

            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "ToBytes");
            PreSaving();

            if (_wordprocessingDocument == null) {
                throw new InvalidOperationException("Document couldn't be saved as WordDocument wasn't provided.");
            }

            if (format == WordFileFormat.Doc) {
                return LegacyDocWriter.WriteDocument(this, options);
            }

            EnsureLegacyDocSaveDoesNotDropImportedContent(options);

            return CreateOpenXmlBytesAfterSave();
        }

        /// <summary>
        /// Asynchronously saves the document.
        /// </summary>
        /// <param name="filePath">Optional path to save to.</param>
        /// <param name="options">Optional save policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        private async Task SaveFileAsyncCore(string? filePath, WordSaveOptions? options, CancellationToken cancellationToken) {
            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }

            if (string.IsNullOrEmpty(filePath) && string.IsNullOrEmpty(FilePath) && OriginalStream != null) {
                await SaveAsync(OriginalStream, WordFileFormat.Docx, options, cancellationToken).ConfigureAwait(false);
                return;
            }

            string target = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This document is not associated with a file path. Provide a file path or save to a writable stream.");
            cancellationToken.ThrowIfCancellationRequested();
            if (_ownedModel != null) {
                if (TryCreateOwnedPathBytes(target, options, "SaveAsync", out byte[] ownedBytes, out string? ownedPassword, alignEncryptedType: true)) {
                    await OfficeFileCommit.WriteAllBytesAsync(target, ownedBytes, cancellationToken: cancellationToken).ConfigureAwait(false);
                    FilePath = target;
                    _loadedPassword = ownedPassword;
                    return;
                }
                if (TryCreateLegacyDocFileBytesWithoutSdk(target, options, out byte[] legacyDocBytes)) {
                    await OfficeFileCommit.WriteAllBytesAsync(target, legacyDocBytes, cancellationToken: cancellationToken).ConfigureAwait(false);
                    FilePath = target;
                    _loadedPassword = null;
                    return;
                }
            }
            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "SaveAsync");
            PreSaving();

            if (this._wordprocessingDocument == null) {
                throw new InvalidOperationException("Document couldn't be saved as WordDocument wasn't provided.");
            }

            byte[] bytes = CreatePathBytesAfterPreflight(target, options);
            string? outputPassword = ResolveSavePassword(options);
            if (outputPassword != null) {
                if (IsLegacyDocPath(target)) throw new NotSupportedException("Password-protected DOC output is not supported.");
                bytes = OfficeEncryption.EncryptPackage(bytes, outputPassword);
            }
            await OfficeFileCommit.WriteAllBytesAsync(target, bytes, cancellationToken: cancellationToken).ConfigureAwait(false);
            FilePath = target;
            _loadedPassword = outputPassword;
        }

        /// <summary>
        /// Asynchronously saves the document to where it was open from.
        /// </summary>
        /// <param name="cancellationToken">Cancellation token.</param>
        public Task SaveAsync(CancellationToken cancellationToken = default) {
            return SaveAsync(options: null, cancellationToken);
        }

        /// <summary>Asynchronously saves to the associated destination with optional save settings.</summary>
        public Task SaveAsync(WordSaveOptions? options, CancellationToken cancellationToken = default) {
            if (string.IsNullOrEmpty(FilePath) && OriginalStream != null) {
                return SaveAsync(OriginalStream, options, cancellationToken);
            }
            return SaveFileAsyncCore(FilePath, options, cancellationToken);
        }

        /// <summary>
        /// Asynchronously saves the document to the specified file.
        /// </summary>
        /// <param name="filePath">The path to save the document to.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        public Task SaveAsync(string filePath, CancellationToken cancellationToken = default) {
            EnsureExplicitFilePath(filePath);
            return SaveFileAsyncCore(filePath, options: null, cancellationToken);
        }

        /// <summary>
        /// Asynchronously saves the document to the specified file with optional save policy settings.
        /// </summary>
        /// <param name="filePath">The path to save the document to.</param>
        /// <param name="options">Optional save policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        public Task SaveAsync(string filePath, WordSaveOptions? options, CancellationToken cancellationToken = default) {
            EnsureExplicitFilePath(filePath);
            return SaveFileAsyncCore(filePath, options, cancellationToken);
        }

        private static void EnsureExplicitFilePath(string filePath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        }

        /// <summary>
        /// Save the WordDocument to Stream
        /// </summary>
        /// <param name="outputStream"></param>
        /// <exception cref="InvalidOperationException"></exception>
        public void Save(Stream outputStream) {
            Save(outputStream, WordFileFormat.Docx, options: null);
        }

        /// <summary>
        /// Save the WordDocument to Stream with optional save behavior.
        /// </summary>
        /// <param name="outputStream">Writable stream that receives the document content. This one-time save does not change the associated destination.</param>
        /// <param name="options">Optional save behaviors, including stream physical format selection and signed-document policy.</param>
        /// <exception cref="InvalidOperationException"></exception>
        public void Save(Stream outputStream, WordSaveOptions? options) {
            Save(outputStream, options?.Format ?? WordFileFormat.Docx, options);
        }

        /// <summary>Saves the document to a stream in the explicitly selected physical format.</summary>
        /// <param name="outputStream">Writable stream that receives the document content.</param>
        /// <param name="format">Physical DOCX or DOC format.</param>
        /// <param name="options">Optional save policy settings.</param>
        internal void Save(Stream outputStream, WordFileFormat format, WordSaveOptions? options = null) {
            EnsureSupportedWordSaveFormat(format);
            ArgumentNullException.ThrowIfNull(outputStream);
            EnsureSeparateXmlDestination(outputStream);

            if (!outputStream.CanWrite) {
                throw new ArgumentException("Destination stream must be writable.", nameof(outputStream));
            }

            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }
            if (ResolveSavePassword(options) is string password) {
                if (format != WordFileFormat.Docx) throw new NotSupportedException("Password-protected DOC output is not supported.");
                SaveEncrypted(outputStream, password, options);
                return;
            }
            if (format == WordFileFormat.Docx && TryCreateBytesWithoutSdk(null, options, "Save", out byte[] ownedBytes)) {
                OfficeStreamWriter.WriteAllBytes(outputStream, ownedBytes);
                return;
            }
            if (format == WordFileFormat.Doc && TryCreateLegacyDocBytesWithoutSdk(options, isTemplate: false, out byte[] legacyDocBytes)) {
                OfficeStreamWriter.WriteAllBytes(outputStream, legacyDocBytes);
                return;
            }
            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "Save");
            PreSaving();

            if (TrySaveNativeLegacyDocToStream(outputStream, format, options)) {
                return;
            }

            EnsureLegacyDocSaveDoesNotDropImportedContent(options);
            byte[] packageBytes = CreateOpenXmlBytesAfterSave();
            OfficeStreamWriter.WriteAllBytes(outputStream, packageBytes);
        }

        /// <summary>Asynchronously saves the document to a stream as DOCX.</summary>
        /// <param name="outputStream">Writable destination stream.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        public Task SaveAsync(Stream outputStream, CancellationToken cancellationToken = default) {
            return SaveAsync(outputStream, WordFileFormat.Docx, options: null, cancellationToken);
        }

        /// <summary>Asynchronously saves the document to a stream as DOCX.</summary>
        /// <param name="outputStream">Writable destination stream.</param>
        /// <param name="options">Optional save policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        public Task SaveAsync(Stream outputStream, WordSaveOptions? options, CancellationToken cancellationToken = default) {
            return SaveAsync(outputStream, options?.Format ?? WordFileFormat.Docx, options, cancellationToken);
        }

        /// <summary>Asynchronously saves the document to a stream in the selected physical format.</summary>
        /// <param name="outputStream">Writable destination stream.</param>
        /// <param name="format">Physical DOCX or DOC format.</param>
        /// <param name="options">Optional save policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        internal async Task SaveAsync(
            Stream outputStream,
            WordFileFormat format,
            WordSaveOptions? options = null,
            CancellationToken cancellationToken = default) {
            EnsureSupportedWordSaveFormat(format);
            ArgumentNullException.ThrowIfNull(outputStream);
            EnsureSeparateXmlDestination(outputStream);
            if (!outputStream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(outputStream));
            if (FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("Document is read only, and cannot be saved.");
            cancellationToken.ThrowIfCancellationRequested();
            if (format == WordFileFormat.Docx && TryCreateBytesWithoutSdk(null, options, "SaveAsync", out byte[] ownedBytes)) {
                if (ResolveSavePassword(options) is string ownedPassword)
                    ownedBytes = OfficeEncryption.EncryptPackage(ownedBytes, ownedPassword);
                await OfficeStreamWriter.WriteAllBytesAsync(outputStream, ownedBytes, cancellationToken).ConfigureAwait(false);
                return;
            }
            if (format == WordFileFormat.Doc && TryCreateLegacyDocBytesWithoutSdk(options, isTemplate: false, out byte[] legacyDocBytes)) {
                await OfficeStreamWriter.WriteAllBytesAsync(outputStream, legacyDocBytes, cancellationToken).ConfigureAwait(false);
                return;
            }

            ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, "SaveAsync");
            PreSaving();
            cancellationToken.ThrowIfCancellationRequested();
            byte[] bytes;
            if (format == WordFileFormat.Doc) {
                bytes = LegacyDocWriter.WriteDocument(this, options);
            } else {
                EnsureLegacyDocSaveDoesNotDropImportedContent(options);
                bytes = CreateOpenXmlBytesAfterSave();
            }

            if (ResolveSavePassword(options) is string password) {
                if (format != WordFileFormat.Docx) throw new NotSupportedException("Password-protected DOC output is not supported.");
                bytes = OfficeEncryption.EncryptPackage(bytes, password);
            }
            await OfficeStreamWriter.WriteAllBytesAsync(outputStream, bytes, cancellationToken).ConfigureAwait(false);
        }

        private static void EnsureSupportedWordSaveFormat(WordFileFormat format) {
            if (format is not (WordFileFormat.Doc or WordFileFormat.Docx)) {
                throw new NotSupportedException("Save supports Word package or binary DOC output. Use ExportFlatOpc for Flat OPC XML.");
            }
        }

        private static bool IsLegacyDocPath(string? filePath) {
            string? extension = Path.GetExtension(filePath);
            return string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".dot", StringComparison.OrdinalIgnoreCase);
        }

        private void SaveLegacyDocFile(string filePath, bool updateFilePath = true, WordSaveOptions? options = null) {
            byte[] legacyDocBytes = CreateLegacyDocBytesAfterPreflight(filePath, options);
            OfficeFileCommit.WriteAllBytes(filePath, legacyDocBytes);

            if (updateFilePath) {
                FilePath = filePath;
            }
        }

        private void SaveOpenXmlFile(string filePath, bool updateFilePath, WordSaveOptions? options) {
            EnsureDestinationFileWritable(filePath);

            EnsureLegacyDocSaveDoesNotDropImportedContent(options);
            if (_legacyValidationLivePackageStream != null || _ownedZipPackage != null) {
                OfficeFileCommit.WriteAllBytes(filePath, CreateOpenXmlBytesAfterSave(filePath));
                if (updateFilePath) {
                    FilePath = filePath;
                }
                return;
            }
            OfficeFileCommit.Write(filePath, stream => WritePackageCopy(stream, filePath));

            if (updateFilePath) {
                FilePath = filePath;
            }
        }

        private byte[] CreateOpenXmlBytesAfterSave(string? filePath = null) {
            if (_legacyValidationLivePackageStream != null) {
                return CreateLegacyRuntimeOpenXmlBytesAfterSave(filePath);
            }
            if (_ownedPackageStream != null) {
                // System.IO.Packaging on .NET Framework cannot be flushed reliably in place, so its packages are copied.
                return OfficeRuntime.IsNetFramework && _ownedZipPackage == null
                    ? CreateClonedPackageSnapshot(filePath)
                    : CreateOwnedPackageSnapshot(filePath);
            }
            return CreateClonedPackageSnapshot(filePath);
        }

        private byte[] CreateClonedPackageSnapshot(string? filePath) {
            using var memoryStream = new MemoryStream();
            WritePackageCopy(memoryStream, filePath);
            return memoryStream.ToArray();
        }

        /// <summary>
        /// Writes a copy of the package to <paramref name="destination"/>. The copy is reopened through the SDK only
        /// when its document type must follow <paramref name="filePath"/> or a Strict main relationship needs
        /// translating, and relationships are normalized only when a target would change.
        /// </summary>
        private void WritePackageCopy(Stream destination, string? filePath) {
            bool align = !string.IsNullOrEmpty(filePath) && NeedsDocumentTypeAlignment(filePath!);
            if (!align && WordPackageSnapshot.TryWriteFinalCopy(_wordprocessingDocument, destination, out bool needsNormalization)) {
                if (needsNormalization) {
                    destination.Seek(0, SeekOrigin.Begin);
                    WordPackageCompatibility.NormalizeOpenOfficeRelationships(destination);
                }
                return;
            }
            using (var clone = WordPackageSnapshot.Clone(_wordprocessingDocument, destination)) {
                if (!string.IsNullOrEmpty(filePath)) {
                    AlignDocumentTypeWithFilePath(clone, filePath!);
                }
            }

            destination.Seek(0, SeekOrigin.Begin);
            WordPackageCompatibility.NormalizeOpenOfficeRelationships(destination);
        }

#pragma warning disable OOXML0001
        private byte[] CreateOwnedPackageSnapshot(string? filePath) {
            _wordprocessingDocument.Save();
            // Writes the parts that changed into the owned stream; nothing is written when the save already did.
            _ownedZipPackage?.Flush();
            _ownedPackageStream!.Flush();
            byte[] packageBytes = OfficePackageLoadSource.ReadPackageBytes(_ownedPackageStream);
            // Aligning and normalizing reopen and rewrite the package, so each runs only when it changes something.
            // Changing the document type rewrites the main relationship, so normalization follows it. Saves to a path,
            // and saves on .NET Framework, where the SDK writes absolute targets, always normalized, so they still do.
            bool align = !string.IsNullOrEmpty(filePath) && NeedsDocumentTypeAlignment(filePath!);
            bool normalize = align ||
                (_normalizeOpenOfficeRelationshipsOnSave || OfficeRuntime.IsNetFramework || !string.IsNullOrEmpty(filePath)) &&
                WordPackageSnapshot.NeedsOpenOfficeNormalization(_wordprocessingDocument);
            if (!normalize && !align) {
                return packageBytes;
            }
            using var output = new MemoryStream(packageBytes.Length + 4096);
            output.Write(packageBytes, 0, packageBytes.Length);
            output.Position = 0;
            if (align) {
                using WordprocessingDocument savedDocument = WordprocessingDocument.Open(output, true);
                AlignDocumentTypeWithFilePath(savedDocument, filePath!);
            }
            if (normalize) {
                output.Position = 0;
                WordPackageCompatibility.NormalizeOpenOfficeRelationships(output);
            }
            return output.ToArray();
        }
#pragma warning restore OOXML0001

#pragma warning disable OOXML0001
        private byte[] CreateLegacyRuntimeOpenXmlBytesAfterSave(string? filePath) {
            _wordprocessingDocument.Save();
            _wordprocessingDocument.GetPackage().Save();
            _legacyValidationLivePackageStream!.Flush();
            byte[] packageBytes = _legacyValidationLivePackageStream.ToArray();
            using var memoryStream = new MemoryStream();
            memoryStream.Write(packageBytes, 0, packageBytes.Length);
            memoryStream.Position = 0;
            if (!string.IsNullOrEmpty(filePath)) {
                using WordprocessingDocument savedDocument = WordprocessingDocument.Open(memoryStream, true);
                AlignDocumentTypeWithFilePath(savedDocument, filePath!);
            }
            memoryStream.Position = 0;
            WordPackageCompatibility.NormalizeOpenOfficeRelationships(memoryStream);
            return memoryStream.ToArray();
        }
#pragma warning restore OOXML0001

        private bool TrySaveNativeLegacyDocToStream(Stream destination, WordFileFormat format, WordSaveOptions? options) {
            if (format != WordFileFormat.Doc) {
                return false;
            }

            byte[] legacyDocBytes = LegacyDocWriter.WriteDocument(this, options);
            OfficeStreamWriter.WriteAllBytes(destination, legacyDocBytes);

            return true;
        }

        private void EnsureDestinationFileWritable(string filePath) {
            EnsureSeparateXmlDestination(filePath);
            if (SourceFormat is WordFileFormat.FlatOpc or WordFileFormat.WordMl2003 &&
                string.Equals(Path.GetExtension(filePath), ".xml", StringComparison.OrdinalIgnoreCase)) {
                throw new NotSupportedException("Word package save requires a non-XML destination. Use ExportFlatOpc for Flat OPC XML.");
            }
            if (IsWord69Source && _legacyDocSourcePath != null
                && OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(_legacyDocSourcePath, filePath)) {
                throw new NotSupportedException("Saving would replace the Word 6/95 source. Choose a separate DOCX destination.");
            }

            if (File.Exists(filePath) && new FileInfo(filePath).IsReadOnly) {
                throw new IOException($"Failed to save to '{filePath}'. The file is read-only.");
            }
        }

        private byte[] CreateLegacyDocBytesAfterPreflight(string filePath, WordSaveOptions? options) {
            EnsureDestinationFileWritable(filePath);

            return LegacyDocWriter.WriteDocument(
                this,
                options,
                isTemplate: string.Equals(Path.GetExtension(filePath), ".dot", StringComparison.OrdinalIgnoreCase));
        }

        private byte[] CreatePathBytesAfterPreflight(string filePath, WordSaveOptions? options) {
            if (IsLegacyDocPath(filePath)) {
                return CreateLegacyDocBytesAfterPreflight(filePath, options);
            }

            EnsureDestinationFileWritable(filePath);
            EnsureLegacyDocSaveDoesNotDropImportedContent(options);
            return CreateOpenXmlBytesAfterSave(filePath);
        }

        private void ApplySignatureMutationPolicy(OfficeSignatureMutationPolicy? requestedPolicy, string operation) {
            if (EnsureSignatureMutationAllowed(requestedPolicy, operation)
                == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) {
                RemovePackageSignatures();
            }
        }

        /// <summary>Blocks a signed-package mutation under <see cref="OfficeSignatureMutationPolicy.BlockSave"/> and returns the effective policy.</summary>
        private OfficeSignatureMutationPolicy? EnsureSignatureMutationAllowed(OfficeSignatureMutationPolicy? requestedPolicy, string operation) {
            if (_ownedModel is { } model) {
                if (!model.HasSignatureMarkup) return null;
                OfficeSignatureMutationPolicy ownedPolicy = requestedPolicy ?? OfficeSignatureMutationPolicy.BlockSave;
                if (ownedPolicy == OfficeSignatureMutationPolicy.BlockSave) {
                    throw new WordSignatureSavePolicyException(operation, InspectSignatures());
                }
                return ownedPolicy;
            }

            bool hasLiveSignatureSignal = _wordprocessingDocument.DigitalSignatureOriginPart != null ||
                _wordprocessingDocument.ExtendedFilePropertiesPart?.Properties?.DigitalSignature != null;
            bool hasPackageSignatureContentType = false;
            if (!hasLiveSignatureSignal) {
                hasPackageSignatureContentType = PackageContentTypesAdvertiseXmlSignatures();
                if (!hasPackageSignatureContentType) {
                    return null;
                }
            }

            WordSignatureInfo signatureInfo = InspectSignatures();
            if (!signatureInfo.HasSignatures && !hasPackageSignatureContentType) {
                return null;
            }

            OfficeSignatureMutationPolicy policy = requestedPolicy ?? OfficeSignatureMutationPolicy.BlockSave;
            if (policy == OfficeSignatureMutationPolicy.BlockSave) {
                throw new WordSignatureSavePolicyException(operation, signatureInfo);
            }

            return policy;
        }

        private void RemovePackageSignatures() {
            if (_ownedModel is { } model) {
                using OfficeOpcEditablePackage.Edit edit = model.Package.BeginEdit();
                WordPackageSignatureMarkup.Remove(model.Package, firstOriginOnly: true);
                if (model.HasApplicationSignatureMetadata) ApplicationProperties.HasDigitalSignatureMetadata = false;
                edit.Commit();
                model.HasPackageSignatureMarkup = false;
                // As on the SDK path, the rewritten package stops counting declared signature content types.
                model.AdvertisesXmlSignatures = false;
                model.MarkChanged();
                return;
            }

            DigitalSignatureOriginPart? originPart = _wordprocessingDocument.DigitalSignatureOriginPart;
            if (originPart != null) {
                _wordprocessingDocument.DeletePart(originPart);
            }

            if (_wordprocessingDocument.ExtendedFilePropertiesPart?.Properties?.DigitalSignature != null) {
                _wordprocessingDocument.ExtendedFilePropertiesPart.Properties.DigitalSignature = null;
                _wordprocessingDocument.ExtendedFilePropertiesPart.Properties.Save();
            }

            // The rewritten package no longer carries signature parts, so its content types stop advertising them.
            _packageContentTypesAdvertiseXmlSignatures = false;
        }

        private bool PackageContentTypesAdvertiseXmlSignatures() {
            const string signatureContentType =
                "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
            if (_packageContentTypesAdvertiseXmlSignatures.HasValue) {
                return _packageContentTypesAdvertiseXmlSignatures.Value;
            }
            if (_ownedPackageStream == null) {
                return true;
            }

            long originalPosition = _ownedPackageStream.Position;
            try {
                _ownedPackageStream.Flush();
                _ownedPackageStream.Position = 0;
                using var archive = new System.IO.Compression.ZipArchive(
                    _ownedPackageStream,
                    System.IO.Compression.ZipArchiveMode.Read,
                    leaveOpen: true);
                System.IO.Compression.ZipArchiveEntry? contentTypes = archive.GetEntry("[Content_Types].xml");
                if (contentTypes == null) {
                    return true;
                }

                using Stream contentTypesStream = contentTypes.Open();
                using var reader = new StreamReader(contentTypesStream, Encoding.UTF8, true, 4096, leaveOpen: false);
                bool advertisesSignature = reader.ReadToEnd()
                    .IndexOf(signatureContentType, StringComparison.OrdinalIgnoreCase) >= 0;
                _packageContentTypesAdvertiseXmlSignatures = advertisesSignature;
                return advertisesSignature;
            } catch (InvalidDataException) {
                return true;
            } catch (IOException) {
                return true;
            } finally {
                _ownedPackageStream.Position = originalPosition;
            }
        }

    }
}
