#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;
using OfficeIMO.Word.LegacyDoc.Write;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IDisposable {
        /// <summary>Opens the associated document in the operating system's registered application.</summary>
        public void OpenInApplication(string? path = null) {
            string? target = string.IsNullOrEmpty(path) ? FilePath : path;
            if (string.IsNullOrEmpty(target)) {
                throw new InvalidOperationException("The document has no associated file path.");
            }
            OfficeFileLauncher.Open(target!);
        }

        private OfficeConversionReport SaveFileCore(string? filePath, WordSaveOptions? options, CancellationToken cancellationToken) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            string target = ResolveSaveTarget(filePath, options, out WordSaveOptions effective, out OfficeFileCommit.ConflictPolicy conflict, cancellationToken);
            OfficeSaveReport saved = BeginSaveReport();
            byte[] bytes = CreatePathBytes(target, effective, "Save", out string? password);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.WriteAllBytes(target, bytes, conflict);
            FilePath = target;
            _loadedPassword = password;
            signatures.Complete();
            return saved.ToPath(target, Sections.Count);
        }

        private string ResolveSaveTarget(string? filePath, WordSaveOptions? options, out WordSaveOptions effective,
            out OfficeFileCommit.ConflictPolicy conflict, CancellationToken cancellationToken) {
            EnsureWritableForSave();
            string target = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This document is not associated with a file path. Provide a file path or save to a writable stream.");
            cancellationToken.ThrowIfCancellationRequested();
            effective = WordSaveOptions.CreateEffective(options);
            conflict = ResolvePathConflict(target, effective);
            return target;
        }

        private void EnsureWritableForSave() {
            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("Document is read only, and cannot be saved.");
            }
        }

        // What the save in progress can't carry. The encoders add to it, and the save returns it.
        private OfficeSaveReport _saveReport = new("Word");

        private OfficeSaveReport BeginSaveReport() => _saveReport = new OfficeSaveReport("Word");

        /// <summary>
        /// Saves the document as a password-encrypted Office Open XML package.
        /// </summary>
        /// <param name="filePath">Destination path.</param>
        /// <param name="password">Password used to encrypt the document package.</param>
        /// <param name="saveOptions">Optional save policy settings.</param>
        internal void SaveEncrypted(string filePath, string password, WordSaveOptions? saveOptions = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(password);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            string target = filePath;
            EnsureDestinationFileWritable(target);

            byte[] packageBytes = ToWordBytes(WordFileFormat.Docx, saveOptions);
            byte[] encryptedBytes = OfficeEncryption.EncryptPackage(packageBytes, password);
            OfficeFileCommit.WriteAllBytes(target, encryptedBytes);
            FilePath = target;
            signatures.Complete();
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
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(password);
            EnsureSeparateXmlDestination(destination);
            byte[] packageBytes = ToWordBytes(WordFileFormat.Docx, saveOptions);
            OfficeEncryption.EncryptPackageToStream(packageBytes, password, destination);
            signatures.Complete();
        }

        /// <summary>Saves the document back to the file or stream it was opened from.</summary>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public OfficeConversionReport Save(WordSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            string.IsNullOrEmpty(FilePath) && OriginalStream != null
                ? Save(OriginalStream, options, cancellationToken)
                : SaveFileCore(FilePath, options, cancellationToken);

        /// <summary>Saves the document to a Word file and makes it the associated file.</summary>
        /// <param name="path">Destination path. Its extension selects the Word file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        /// <exception cref="OfficeConversionException">The Word file type can't carry content the document holds and <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>, or, under either policy, the document has a setting a DOC file can't express; the exception's report lists every such item, and the destination is not changed.</exception>
        public OfficeConversionReport Save(string path, WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            return SaveFileCore(path, options, cancellationToken);
        }

        // Save() normalizes every eligible table grid of a changed document once this instance created, merged or handed
        // out a table for editing (document.Tables and similar writable access count, even without a table edit), or a
        // table reached through an element view was edited. It keeps viewing consistent across Word Online and Google
        // Docs. NormalizeTablesForOnline() applies it on request.

        /// <summary>Saves an independent copy without changing this document's associated destination.</summary>
        /// <param name="path">Destination path. Its extension selects the Word file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public OfficeConversionReport SaveCopy(string path, WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            ResolveSaveTarget(path, options, out WordSaveOptions effective, out OfficeFileCommit.ConflictPolicy conflict, cancellationToken);
            OfficeSaveReport saved = BeginSaveReport();
            byte[] bytes = CreatePathBytes(path, effective, "SaveCopy", out _);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.WriteAllBytes(path, bytes, conflict);
            signatures.Complete();
            return saved.ToPath(path, Sections.Count);
        }

        /// <summary>Asynchronously saves an independent copy without changing this document's associated destination.</summary>
        /// <param name="path">Destination path. Its extension selects the Word file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public async Task<OfficeConversionReport> SaveCopyAsync(string path, WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            ResolveSaveTarget(path, options, out WordSaveOptions effective, out OfficeFileCommit.ConflictPolicy conflict, cancellationToken);
            OfficeSaveReport saved = BeginSaveReport();
            byte[] bytes = CreatePathBytes(path, effective, "SaveCopyAsync", out _, alignEncryptedType: true);
            await OfficeFileCommit.WriteAllBytesAsync(path, bytes, conflict, cancellationToken).ConfigureAwait(false);
            signatures.Complete();
            return saved.ToPath(path, Sections.Count);
        }

        /// <summary>Encodes the document in the selected physical format.</summary>
        /// <param name="format">DOCX or legacy DOC output.</param>
        /// <param name="options">Optional save policy settings.</param>
        internal byte[] ToBytes(WordFileFormat format, WordSaveOptions? options = null) =>
            ToWordBytes(format, options);



        private byte[] ToWordBytes(WordFileFormat format, WordSaveOptions? options) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            EnsureSupportedWordSaveFormat(format);
            EnsureWritableForSave();
            BeginSaveReport();

            // Callers can change the returned bytes. Keep the package buffer private.
            byte[] output = format == WordFileFormat.Doc
                ? CreateLegacyDocBytes(options, isTemplate: false, "ToBytes")
                : (byte[])CreateOwnedBytes(null, options, "ToBytes").Clone();
            signatures.Complete();
            return output;
        }

        /// <summary>
        /// Asynchronously saves the document.
        /// </summary>
        /// <param name="filePath">Optional path to save to.</param>
        /// <param name="options">Optional save policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        private async Task<OfficeConversionReport> SaveFileAsyncCore(string? filePath, WordSaveOptions? options, CancellationToken cancellationToken) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            string target = ResolveSaveTarget(filePath, options, out WordSaveOptions effective, out OfficeFileCommit.ConflictPolicy conflict, cancellationToken);
            OfficeSaveReport saved = BeginSaveReport();
            byte[] bytes = CreatePathBytes(target, effective, "SaveAsync", out string? password, alignEncryptedType: true);
            await OfficeFileCommit.WriteAllBytesAsync(target, bytes, conflict, cancellationToken).ConfigureAwait(false);
            FilePath = target;
            _loadedPassword = password;
            signatures.Complete();
            return saved.ToPath(target, Sections.Count);
        }

        /// <summary>Asynchronously saves the document back to the file or stream it was opened from.</summary>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public Task<OfficeConversionReport> SaveAsync(WordSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            string.IsNullOrEmpty(FilePath) && OriginalStream != null
                ? SaveAsync(OriginalStream, options, cancellationToken)
                : SaveFileAsyncCore(FilePath, options, cancellationToken);

        /// <summary>Asynchronously saves the document to a Word file and makes it the associated file.</summary>
        /// <param name="path">Destination path. Its extension selects the Word file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public Task<OfficeConversionReport> SaveAsync(string path, WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            return SaveFileAsyncCore(path, options, cancellationToken);
        }

        /// <summary>Saves the document to a stream, which stays open. The associated destination does not change.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        /// <exception cref="OfficeConversionException">The Word file type can't carry content the document holds and <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>, or, under either policy, the document has a setting a DOC file can't express; the exception's report lists every such item, and the destination is not changed.</exception>
        public OfficeConversionReport Save(Stream stream, WordSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            Save(stream, options?.Format ?? WordFileFormat.Docx, options, cancellationToken);

        internal OfficeConversionReport Save(Stream stream, WordFileFormat format, WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            byte[] bytes = CreateStreamBytes(stream, format, options, "Save", out OfficeSaveReport saved, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken);
            signatures.Complete();
            return saved.ToStream(format.ToString().ToUpperInvariant(), Sections.Count);
        }

        /// <summary>Asynchronously saves the document to a stream, which stays open. The associated destination does not change.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public async Task<OfficeConversionReport> SaveAsync(Stream stream, WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            WordFileFormat format = options?.Format ?? WordFileFormat.Docx;
            byte[] bytes = CreateStreamBytes(stream, format, options, "SaveAsync", out OfficeSaveReport saved, cancellationToken);
            await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
            signatures.Complete();
            return saved.ToStream(format.ToString().ToUpperInvariant(), Sections.Count);
        }

        private byte[] CreateStreamBytes(Stream stream, WordFileFormat format, WordSaveOptions? options, string operation,
            out OfficeSaveReport saved, CancellationToken cancellationToken) {
            EnsureSupportedWordSaveFormat(format);
            ArgumentNullException.ThrowIfNull(stream);
            EnsureSeparateXmlDestination(stream);
            if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
            EnsureWritableForSave();
            cancellationToken.ThrowIfCancellationRequested();
            WordSaveOptions effective = WordSaveOptions.CreateEffective(options);
            string? password = ResolveSavePassword(effective);
            saved = BeginSaveReport();
            byte[] bytes;
            if (format == WordFileFormat.Doc) {
                if (password != null) throw new NotSupportedException("Password-protected DOC output is not supported.");
                bytes = CreateLegacyDocBytes(effective, isTemplate: false, operation);
            } else {
                bytes = CreateOwnedBytes(null, effective, operation);
                if (password != null) bytes = OfficeEncryption.EncryptPackage(bytes, password);
            }
            OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.Length, effective);
            return bytes;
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

        /// <summary>
        /// The bytes a save to <paramref name="path"/> writes: binary DOC for a .doc or .dot path, otherwise the package with
        /// the content type the extension names, encrypted when the options carry a password.
        /// </summary>
        private byte[] CreatePathBytes(string path, WordSaveOptions? options, string operation, out string? password,
            bool alignEncryptedType = false) {
            EnsureDestinationFileWritable(path);
            return EncodePathBytes(path, options, operation, out password, alignEncryptedType);
        }

        private byte[] EncodePathBytes(string path, WordSaveOptions? options, string operation, out string? password, bool alignEncryptedType) {
            password = ResolveSavePassword(options);
            byte[] bytes;
            if (IsLegacyDocPath(path)) {
                if (password != null) throw new NotSupportedException("Password-protected DOC output is not supported.");
                bytes = CreateLegacyDocBytes(options, IsLegacyDocTemplatePath(path), operation);
            } else {
                bytes = CreateOwnedBytes(password == null || alignEncryptedType ? path : null, options, operation);
                if (password != null) bytes = OfficeEncryption.EncryptPackage(bytes, password);
            }
            if (options != null) OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.Length, options);
            return bytes;
        }

        /// <summary>Refuses a conversion destination whose extension Word output does not cover.</summary>
        internal static void RequireDestination(string path) => OfficeDestinationFormat.Require(path, "Word", WordFormatCatalog.All);

        /// <summary>The bytes <see cref="Save(string, WordSaveOptions?, CancellationToken)"/> would write to <paramref name="path"/>, for a conversion that commits them itself.</summary>
        internal byte[] EncodeForPath(string path, WordSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            OfficeSaveReport saved = BeginSaveReport();
            byte[] bytes = EncodePathBytes(path, WordSaveOptions.CreateEffective(options), "Save", out _, alignEncryptedType: true);
            signatures.Complete();
            options?.OnReport?.Invoke(saved.ToPath(path, Sections.Count));
            return bytes;
        }

        private static OfficeFileCommit.ConflictPolicy ResolvePathConflict(string path, WordSaveOptions options) =>
            OfficeFileCommit.ForSave(options.FileConflict, nameof(WordSaveOptions.FileConflict), path);

        /// <summary>Writes the document as binary DOC, after applying the signature policy to a signed package.</summary>
        private byte[] CreateLegacyDocBytes(WordSaveOptions? options, bool isTemplate, string operation) =>
            OfficeInvalidFile.Save(OfficeLimitOwners.Word, () => CreateLegacyDocBytesCore(options, isTemplate, operation));

        private byte[] CreateLegacyDocBytesCore(WordSaveOptions? options, bool isTemplate, string operation) {
            SettleFormattingRevisions();
            if (Model.HasSignatureMarkup) ApplySignatureMutationPolicy(options?.SignatureMutationPolicy, operation);
            if (RefusesLegacyDocImportLoss(options)) {
                // The refusal lists what the DOC writer would leave out as well, not only the import's losses.
                int writerLosses = 0;
                try {
                    LegacyDocWriter.WriteDocument(this, out OfficeConversionReport collected,
                        WordSaveOptions.CreateEffective(options).WithLossPolicy(OfficeConversionLossPolicy.Allow), isTemplate, omitUnsupported: true);
                    writerLosses = collected.Diagnostics.Count(static finding => finding.LossKind != OfficeConversionLossKind.None);
                    _saveReport.Add(collected.Diagnostics);
                } catch (OfficeConversionException writerRefusal) {
                    throw RefuseLegacyDocWriteWithImportLoss(writerRefusal);
                } catch (NotSupportedException) {
                    // A document no DOC file can hold is refused for its import losses alone.
                }
                RefuseLegacyDocImportLoss(writerLosses);
            }
            byte[] bytes;
            try {
                bytes = LegacyDocWriter.WriteDocument(this, out OfficeConversionReport written, options, isTemplate, omitUnsupported: true);
                ReportLegacyDocLoss();
                _saveReport.Add(written.Diagnostics);
            } catch (OfficeConversionException writerRefusal) when (SourceFormat == WordFileFormat.Doc && HasLossyLegacyDocImportState()) {
                // A setting the format can't express refuses under Report too; the refusal still lists the import's losses.
                throw RefuseLegacyDocWriteWithImportLoss(writerRefusal);
            }
            return bytes;
        }


        private void EnsureDestinationFileWritable(string filePath) {
            EnsureSeparateXmlDestination(filePath);
            if (SourceFormat is WordFileFormat.FlatOpc or WordFileFormat.WordMl2003 &&
                string.Equals(Path.GetExtension(filePath), ".xml", StringComparison.OrdinalIgnoreCase)) {
                throw new NotSupportedException("Word package save requires a non-XML destination. Use ExportFlatOpc for Flat OPC XML.");
            }
            OfficeDestinationFormat.RequireOwn(filePath, "Word", WordFormatCatalog.All, FilePath);
            if (IsWord69Source && _legacyDocSourcePath != null
                && OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(_legacyDocSourcePath, filePath)) {
                throw new NotSupportedException("Saving would replace the Word 6/95 source. Choose a separate DOCX destination.");
            }

            if (File.Exists(filePath) && new FileInfo(filePath).IsReadOnly) {
                throw new IOException($"Failed to save to '{filePath}'. The file is read-only.");
            }
        }

        private void ApplySignatureMutationPolicy(OfficeSignatureMutationPolicy? requestedPolicy, string operation) {
            if (EnsureSignatureMutationAllowed(requestedPolicy, operation)
                == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) {
                RemovePackageSignatures();
            }
        }

        /// <summary>Blocks a signed-package mutation under <see cref="OfficeSignatureMutationPolicy.BlockSave"/> and returns the effective policy.</summary>
        private OfficeSignatureMutationPolicy? EnsureSignatureMutationAllowed(OfficeSignatureMutationPolicy? requestedPolicy, string operation) {
            if (!Model.HasSignatureMarkup) return null;
            OfficeSignatureMutationPolicy policy = requestedPolicy ?? OfficeSignatureMutationPolicy.BlockSave;
            if (policy == OfficeSignatureMutationPolicy.BlockSave) {
                throw new WordSignatureSavePolicyException(operation, InspectSignatures());
            }
            return policy;
        }

        private void RemovePackageSignatures() {
            WordPackageModel model = Model;
            SignatureGuard.Capture(model.Package);
            using OfficeOpcEditablePackage.Edit edit = model.Package.BeginEdit();
            WordPackageSignatureMarkup.Remove(model.Package, firstOriginOnly: true);
            if (model.HasApplicationSignatureMetadata) ApplicationProperties.HasDigitalSignatureMetadata = false;
            edit.Commit();
            // Only the first chain goes; the flags follow what the package still holds, so a remaining chain keeps the save policy.
            RefreshSignatureFlags(model);
        }

        private OfficeSignatureSaveGuard? _signatureGuard;

        /// <summary>Puts back the signatures a save removed when that save fails or is cancelled.</summary>
        private OfficeSignatureSaveGuard SignatureGuard => _signatureGuard ??= new OfficeSignatureSaveGuard(backup => {
            WordPackageModel model = Model;
            backup.Restore(model.Package);
            model.HasApplicationSignatureMetadata = ApplicationProperties.HasDigitalSignatureMetadata;
            RefreshSignatureFlags(model);
        });

        private static void RefreshSignatureFlags(WordPackageModel model) {
            model.HasPackageSignatureMarkup = WordPackageSignatureMarkup.HasOrigin(model.Package);
            model.AdvertisesXmlSignatures = model.Package.DeclaresContentType(OfficeOpcContentTypes.DigitalSignatureXmlSignature);
            model.MarkChanged();
        }
    }
}
