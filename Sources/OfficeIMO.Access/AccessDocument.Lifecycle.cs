using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
#pragma warning disable RS0026 // Keep the established in-memory, path and stream signatures with matching save and load options.
        /// <summary>Creates an in-memory model without writing a file.</summary>
        public static AccessDocument Create(AccessCreateOptions? options = null) {
            options ??= new AccessCreateOptions(); options.Validate();
            AccessDocument document = new AccessDocument(options.Format, OfficeDocumentAccessMode.ReadWrite, null);
            if (options.CreatedAt.HasValue) document.CreatedAt = options.CreatedAt.Value;
            Dictionary<string, object?> properties = new Dictionary<string, object?>();
            if (options.DatabaseTitle != null) properties.Add("AppTitle", options.DatabaseTitle);
            document.Properties = new System.Collections.ObjectModel.ReadOnlyDictionary<string, object?>(properties);
            document.CodePage = 1252; document.SortOrder = 1033;
            document.IncludeSharedResources = options.IncludeSharedResources;
            document._applicationRecoveryLimit = options.MaxRecoveryBytes;
            return document;
        }
#pragma warning restore RS0026
#pragma warning disable RS0026 // Keep the established in-memory, path and stream signatures with matching save and load options.
        /// <summary>Creates a model associated with a validated path; no directory or file is created.</summary>
        public static AccessDocument Create(string path, AccessCreateOptions? options = null) {
            AccessDocument document = Create(options);
            try { document.ResolveTarget(path, new AccessSaveOptions { Format = document.Format }); document._path = Path.GetFullPath(path); return document; }
            catch { document.Dispose(); throw; }
        }
        /// <summary>Creates a model associated with a writable, seekable caller-owned stream. No bytes are written.</summary>
        public static AccessDocument Create(Stream stream, AccessCreateOptions? options = null) {
            OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
            AccessDocument document = Create(options); document._destination = stream; return document;
        }
        /// <summary>Inspects a bounded native file without opening Access or executing active content.</summary>
        public static AccessInspection Inspect(string path, AccessLoadOptions? options = null, CancellationToken cancellationToken = default) => Inspect(path, options, open: null, cancellationToken);
        private static AccessInspection Inspect(string path, AccessLoadOptions? options, Func<string, FileStream>? open, CancellationToken cancellationToken) {
            options ??= new AccessLoadOptions(); options.Validate(); cancellationToken.ThrowIfCancellationRequested();
            using Stream stream = OpenSourceInput(path, open, cancellationToken);
            AccessInspection inspection = InspectBytes(ReadInspectionInput(stream, options, cancellationToken), options, cancellationToken);
            ValidateSourcePath(path, inspection); return inspection;
        }
        /// <summary>Inspects caller-owned input. Seekable input starts at zero and its position is restored.</summary>
        public static AccessInspection Inspect(Stream stream, AccessLoadOptions? options = null, CancellationToken cancellationToken = default) {
            options ??= new AccessLoadOptions(); options.Validate();
            return InspectBytes(ReadInspectionInput(stream, options, cancellationToken), options, cancellationToken);
        }
#pragma warning restore RS0026
        private static byte[] ReadInspectionInput(Stream stream, AccessLoadOptions options, CancellationToken cancellationToken) =>
            OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Access, () => OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes));
        private static AccessInspection InspectBytes(byte[] bytes, AccessLoadOptions options, CancellationToken cancellationToken) => AccessInspection.Read(bytes, options, cancellationToken);
        private static void ValidateSourcePath(string path, AccessInspection inspection) {
            string extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension != ".mdb" && extension != ".accdb") throw new NotSupportedException("Native Access source paths require .mdb or .accdb. Use stream inspection for an independently identified payload.");
            if ((extension == ".mdb") != (inspection.Format == AccessFileFormat.Mdb)) throw new InvalidDataException("The Access source extension and detected file family disagree.");
        }
        private static AccessDocument FromBytes(byte[] bytes, AccessLoadOptions options, CancellationToken cancellationToken, string? path = null) {
            AccessInspection inspection = InspectBytes(bytes, options, cancellationToken);
            if (path != null) ValidateSourcePath(path, inspection);
            AccessDocument document = new AccessDocument(inspection.Format, options.AccessMode, inspection);
            document._applicationRecoveryLimit = options.MaxRecoveryBytes;
            document._inputLimit = options.MaxInputBytes; document._pageLimit = options.MaxPages;
            try {
                AccessNativeDatabase native = new AccessNativeDatabase(document, bytes, options);
                document.NativeDatabase = native;
                if (options.DecodeCatalog) {
                    if (native.CanDecode(out string reason)) native.LoadCatalog(cancellationToken);
                    else document.Diagnostics = Array.AsReadOnly(new[] { AccessDiagnostics.Create("access.catalog.unavailable", reason) });
                }
                return document;
            } catch { document.Dispose(); throw; }
        }
#pragma warning disable RS0026 // Keep the established in-memory, path and stream signatures with matching save and load options.
        /// <summary>Loads a bounded native catalog and selected schemas. User rows and large field values are decoded on demand.</summary>
        public static AccessDocument Load(string path, AccessLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Access, () => {
            options ??= new AccessLoadOptions(); options.Validate();
            using Stream stream = OpenRegularInput(path, cancellationToken);
            AccessDocument document = FromBytes(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes), options, cancellationToken, path); document._path = Path.GetFullPath(path); return document;
        }), (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);
        /// <summary>Loads caller-owned input into a bounded immutable snapshot without retaining or closing the stream.</summary>
        public static AccessDocument Load(Stream stream, AccessLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Access, () => {
            options ??= new AccessLoadOptions(); options.Validate(); return FromBytes(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes), options, cancellationToken);
        }), (document, elapsed) => document.CreateLoadReport("Access stream", elapsed), DiscardLoaded);
        /// <summary>Asynchronously snapshots a bounded file and inspects its native header.</summary>
        public static Task<AccessDocument> LoadAsync(string path, AccessLoadOptions? options = null, CancellationToken cancellationToken = default) => LoadAsync(path, options, open: null, cancellationToken);
        /// <summary>Loads a file. A host that limits which folders may be read supplies <paramref name="open"/>, which also opens the file for later identity checks.</summary>
        internal static Task<AccessDocument> LoadAsync(string path, AccessLoadOptions? options, Func<string, FileStream>? open, CancellationToken cancellationToken) => OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Access, async () => {
            options ??= new AccessLoadOptions(); options.Validate(); cancellationToken.ThrowIfCancellationRequested();
            using Stream stream = OpenSourceInput(path, open, cancellationToken);
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, options.MaxInputBytes).ConfigureAwait(false);
            AccessDocument document = FromBytes(bytes, options, cancellationToken, path); document._path = Path.GetFullPath(path); document._openSource = open; return document;
        }), (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);
        /// <summary>Asynchronously snapshots caller-owned input, retaining its seekable position and leaving it open.</summary>
        public static Task<AccessDocument> LoadAsync(Stream stream, AccessLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Access, async () => {
            options ??= new AccessLoadOptions(); options.Validate();
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, options.MaxInputBytes).ConfigureAwait(false);
            return FromBytes(bytes, options, cancellationToken);
        }), (document, elapsed) => document.CreateLoadReport("Access stream", elapsed), DiscardLoaded);
#pragma warning restore RS0026
        private OfficeConversionReport CreateLoadReport(string source, TimeSpan elapsed) =>
            new OfficeConversionReport(source, "Access " + Profile, elapsed: elapsed, diagnostics: Diagnostics);

        private static void DiscardLoaded(AccessDocument document) => document.Dispose();

        /// <summary>Checks a loaded path against its full snapshot identity. Stream snapshots have no retained external source.</summary>
        public void ValidateSourceIdentity(CancellationToken cancellationToken = default) {
            EnsureNotDisposed(); cancellationToken.ThrowIfCancellationRequested();
            if (Inspection == null || _path == null) return;
            AccessInspection current = Inspect(_path, new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly, MaxInputBytes = _inputLimit, MaxPages = _pageLimit }, _openSource, cancellationToken);
            if (current.Sha256 != (_savedSourceIdentity ?? Inspection.Sha256)) throw new IOException("The Access source changed after loading. Reload before assessing native edits.");
        }
        private AccessFileFormat ResolveTarget(string? path, AccessSaveOptions options) {
            if (path == null) return options.Format ?? Format;
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            string extension = Path.GetExtension(path);
            AccessFileFormat target = extension.ToLowerInvariant() switch {
                ".mdb" => AccessFileFormat.Mdb, ".accdb" => AccessFileFormat.Accdb,
                _ => throw new NotSupportedException("Access native destinations require .mdb or .accdb; compiled, add-in and packaged application formats are not qualified.")
            };
            if (options.Format.HasValue && target != options.Format.Value) throw new ArgumentException("The Access destination extension and explicit format disagree.", nameof(path));
            return target;
        }
#pragma warning disable RS0026 // Keep the established in-memory, path and stream signatures with matching save and load options.
        /// <summary>Assesses a native save without writing output or accepting unsupported codecs.</summary>
        /// <remarks>A database larger than <see cref="OfficeOutputOptions.MaxOutputBytes"/> is a blocking finding here; the save throws <see cref="OfficeLimitExceededException"/>.</remarks>
        public AccessOperationReport AssessSave(AccessSaveOptions? options = null, CancellationToken cancellationToken = default) => Assess(null, AccessSaveOptions.Prepare(options), cancellationToken, out _, out _);
        /// <summary>Assesses native output for a path, including explicit format/extension agreement.</summary>
        /// <remarks>A database larger than <see cref="OfficeOutputOptions.MaxOutputBytes"/> is a blocking finding here; the save throws <see cref="OfficeLimitExceededException"/>.</remarks>
        public AccessOperationReport AssessSave(string path, AccessSaveOptions? options = null, CancellationToken cancellationToken = default) => Assess(path ?? throw new ArgumentNullException(nameof(path)), AccessSaveOptions.Prepare(options), cancellationToken, out _, out _);
#pragma warning restore RS0026
        private AccessOperationReport Assess(string? path, AccessSaveOptions options, CancellationToken cancellationToken,
            out AccessNativeWriter? conversion, out OfficeLimitExceededException? outputLimit) {
            conversion = null; outputLimit = null;
            EnsureNotDisposed(); cancellationToken.ThrowIfCancellationRequested();
            if (HasActiveUpdate) throw new InvalidOperationException("Commit or roll back the Access update before assessing output.");
            AccessFileFormat target = ResolveTarget(path, options);
            AccessFormatProfile profile = options.Profile ?? (target == Format ? Profile : target == AccessFileFormat.Mdb ? AccessFormatProfile.Jet4 : AccessFormatProfile.Ace12);
            bool jet = profile == AccessFormatProfile.Jet3 || profile == AccessFormatProfile.Jet4;
            if (jet != (target == AccessFileFormat.Mdb)) throw new ArgumentException("The Access target profile and file family disagree.", nameof(options));
            bool sameProfile = target == Format && profile == Profile;
            AccessOperationReport OverOutputLimit(long length, out OfficeLimitExceededException limit) {
                limit = OfficeOutputLimit.Create("Native Access output exceeds MaxOutputBytes.", options.MaxOutputBytes, length);
                return new AccessOperationReport(Id, Revision, target, profile, Array.AsReadOnly(new[] { OutputLimitBlocker(limit) }));
            }
            OfficeDiagnostic? readOnlyDiagnostic = AccessMode == OfficeDocumentAccessMode.ReadOnly
                ? AccessDiagnostics.Blocker("access.save.read-only", "This Access document is read-only and cannot be saved.", Id)
                : null;
            if (sameProfile && readOnlyDiagnostic != null) {
                return new AccessOperationReport(Id, Revision, target, profile, Array.AsReadOnly(new[] { readOnlyDiagnostic }));
            }
            var eventIssues = options.RequireResolvedDesignerEvents
                ? ValidateDesignerEvents(cancellationToken) : Array.Empty<OfficeDiagnostic>();
            if (sameProfile && eventIssues.Count != 0)
                return new AccessOperationReport(Id, Revision, target, profile, eventIssues);
            if (Inspection != null && NativeDatabase != null && !IsModified && sameProfile) {
                if (Inspection.Length > options.MaxOutputBytes) return OverOutputLimit(Inspection.Length, out outputLimit);
                return new AccessOperationReport(Id, Revision, target, profile, Array.AsReadOnly(new[] {
                    AccessDiagnostics.Create("access.preservation.whole-file", "The immutable native snapshot is copied byte-for-byte, including unknown, compiled, signed and protected payloads. No native editing or signature validation is performed.", Id)
                }), AccessOperationStatus.Supported);
            }
            if (NativeDatabase != null && sameProfile && (_mutation != null || Inspection == null)) {
                long length = _mutation?.Plan.Length ?? NativeDatabase.Snapshot().Length;
                if (length > options.MaxOutputBytes) return OverOutputLimit(length, out outputLimit);
                return new AccessOperationReport(Id, Revision, target, profile, Array.AsReadOnly(new[] {
                    Inspection == null ? AccessDiagnostics.Create("access.creation.native", "The new database is created from the table model and its application objects.", Id)
                        : AccessDiagnostics.Create("access.edit.native", "The native changes are staged in the source profile. Unreachable pages require separate compaction.", Id)
                }), AccessOperationStatus.Supported);
            }
            if (NativeDatabase == null && sameProfile) {
                try {
                    if (_creationPlan == null || _creationPlanLimit != options.MaxOutputBytes) {
                        _creationPlan = AccessNativeWriter.Build(this, options.MaxOutputBytes, cancellationToken, application: IncludeSharedResources);
                        _creationPlanLimit = options.MaxOutputBytes;
                    }
                    return new AccessOperationReport(Id, Revision, target, profile, Array.AsReadOnly(new[] {
                        AccessDiagnostics.Create("access.creation.native", "Native Jet4/ACE12 pages are created from the bounded table model, including qualified scalar values, indexes and enforced single-field relationships.", Id)
                    }), AccessOperationStatus.Supported);
                } catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) {
                    _creationPlan = null;
                    outputLimit = exception;
                    return new AccessOperationReport(Id, Revision, target, profile, Array.AsReadOnly(new[] { OutputLimitBlocker(exception) }));
                } catch (Exception exception) when (exception is NotSupportedException || exception is InvalidDataException || exception is OverflowException || exception is ArgumentException) {
                    _creationPlan = null;
                    List<OfficeDiagnostic> failures = new List<OfficeDiagnostic> { AccessDiagnostics.Blocker("access.creation.unsupported", exception.Message, Id) };
                    AddTargetFeatureDiagnostics(failures, target, profile);
                    return new AccessOperationReport(Id, Revision, target, profile, failures.AsReadOnly());
                }
            }
            List<OfficeDiagnostic> diagnostics = new List<OfficeDiagnostic>();
            if (readOnlyDiagnostic != null) diagnostics.Add(readOnlyDiagnostic);
            diagnostics.AddRange(eventIssues);
            if (!sameProfile) {
                AddConversionBlockers(diagnostics, profile, cancellationToken);
                if (Diagnostics.Any(x => x.Code.StartsWith("access.properties.", StringComparison.Ordinal)) || Properties.Values.Any(value => value is AccessOpaqueValue))
                    diagnostics.Add(AccessDiagnostics.Create("access.conversion.loss.opaque-properties", "The target has no qualified mapping for this database's opaque property metadata; preservation cannot be assumed.", Id, OfficeConversionLossKind.Unassessed));
                foreach (AccessTable table in Tables) if (table.Diagnostics.Any(x => x.Code.StartsWith("access.properties.", StringComparison.Ordinal)) || table.Properties.Values.Any(value => value is AccessOpaqueValue) || table.Columns.Any(x => x.Properties.Values.Any(value => value is AccessOpaqueValue)))
                    diagnostics.Add(AccessDiagnostics.Create("access.conversion.loss.opaque-properties", "The target has no qualified mapping for this table's opaque property metadata; preservation cannot be assumed.", table.Id, OfficeConversionLossKind.Unassessed));
            }
            AddTargetFeatureDiagnostics(diagnostics, target, profile);
            if (CatalogStatus == AccessCatalogStatus.NotDecoded) diagnostics.Add(AccessDiagnostics.Blocker("access.catalog.not-decoded", "The source catalog is not decoded and cannot be rebuilt for this target."));
            if (target != Format) return AssessConversion(target, profile, options, diagnostics, cancellationToken, out conversion, out outputLimit);
            diagnostics.Add(AccessDiagnostics.Blocker("access.native-write.unsupported", "The requested existing-file edit or target-profile codec is not qualified. No output is produced."));
            return new AccessOperationReport(Id, Revision, target, profile, diagnostics.AsReadOnly());
        }
        private OfficeDiagnostic OutputLimitBlocker(OfficeLimitExceededException limit) =>
            AccessDiagnostics.Blocker("access.save.output-limit", limit.Message, Id);
        private void AddTargetFeatureDiagnostics(ICollection<OfficeDiagnostic> diagnostics, AccessFileFormat target, AccessFormatProfile profile) {
            bool jet = target == AccessFileFormat.Mdb;
            foreach (AccessTable table in Tables) foreach (AccessColumn column in table.Columns) {
                string? feature = target == AccessFileFormat.Mdb && column.DataType == AccessDataType.Complex ? "complex." + (column.ComplexDefinition?.Kind.ToString().ToLowerInvariant() ?? "unknown")
                    : column.DataType == AccessDataType.Int64 && (jet || profile == AccessFormatProfile.Ace12 || profile == AccessFormatProfile.Ace14) ? "large-number"
                    : column.DataType == AccessDataType.ExtendedDateTime && profile != AccessFormatProfile.Ace17 ? "extended-date"
                    : target == AccessFileFormat.Mdb && column.IsRichText ? "rich-text" : null;
                if (column.IsCalculated && (jet || profile == AccessFormatProfile.Ace12)) feature = "calculated";
                if (feature != null) diagnostics.Add(AccessDiagnostics.Create("access.conversion.loss." + feature, "The requested target lacks this field's native feature. No implicit flattening, narrowing or precision loss is accepted.", column.Id, OfficeConversionLossKind.Unassessed));
            }
        }
        private void EnsureSaveAllowed() {
            EnsureNotDisposed();
            if (AccessMode == OfficeDocumentAccessMode.ReadOnly) throw new InvalidOperationException("This Access document is read-only and cannot be saved.");
        }
#pragma warning disable RS0026 // Keep the established in-memory, path and stream signatures with matching save and load options.
        /// <summary>Saves to the path or stream this document was created with or loaded from. Nothing is written when the target is unsupported.</summary>
        public OfficeConversionReport Save(AccessSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            SaveAssociated(options, cancellationToken, asynchronous: false).GetAwaiter().GetResult();
        /// <summary>Saves a database file. Nothing is created or replaced when the target is unsupported.</summary>
        public OfficeConversionReport Save(string path, AccessSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            SaveToPath(path, options, cancellationToken, replaceAssociatedFile: false, asynchronous: false).GetAwaiter().GetResult();
        /// <summary>Writes a database to a caller-owned stream, which stays open. An unsupported target leaves the stream unchanged.</summary>
        public OfficeConversionReport Save(Stream stream, AccessSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            SaveToStream(stream, options, cancellationToken, asynchronous: false).GetAwaiter().GetResult();
        /// <summary>Saves to the associated path or stream with asynchronous output. The database is encoded before the first write.</summary>
        public Task<OfficeConversionReport> SaveAsync(AccessSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            SaveAssociated(options, cancellationToken, asynchronous: true);
        /// <summary>Saves a database file with asynchronous output. The database is encoded before the first write.</summary>
        public Task<OfficeConversionReport> SaveAsync(string path, AccessSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            SaveToPath(path, options, cancellationToken, replaceAssociatedFile: false, asynchronous: true);
        /// <summary>Writes a database to a caller-owned stream with asynchronous output. The stream stays open.</summary>
        public Task<OfficeConversionReport> SaveAsync(Stream stream, AccessSaveOptions? options = null, CancellationToken cancellationToken = default) =>
            SaveToStream(stream, options, cancellationToken, asynchronous: true);
        /// <summary>Returns the complete database file as bytes, with the same checks as Save.</summary>
        public byte[] ToBytes(AccessSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
            var prepared = AccessSaveOptions.Prepare(options);
            using var output = new OfficeBoundedMemoryStream(prepared.MaxOutputBytes);
            Save(output, prepared, cancellationToken);
            return output.ToArray();
        }
#pragma warning restore RS0026

        private Task<OfficeConversionReport> SaveAssociated(AccessSaveOptions? options, CancellationToken cancellationToken, bool asynchronous) {
            EnsureSaveAllowed();
            if (_path != null) return SaveToPath(_path, options, cancellationToken, replaceAssociatedFile: true, asynchronous);
            if (_destination != null) return SaveToStream(_destination, options, cancellationToken, asynchronous);
            throw new InvalidOperationException("Specify an Access destination path or stream.");
        }

        private async Task<OfficeConversionReport> SaveToPath(string path, AccessSaveOptions? requested, CancellationToken cancellationToken,
            bool replaceAssociatedFile, bool asynchronous) {
            EnsureSaveAllowed();
            var timer = System.Diagnostics.Stopwatch.StartNew();
            var options = AccessSaveOptions.Prepare(requested);
            var report = Assess(path, options, cancellationToken, out var conversion, out var outputLimit);
            if (outputLimit != null) throw outputLimit;
            if (report.Status != AccessOperationStatus.Supported) throw new AccessOperationNotSupportedException(report);
            ValidateSourceIdentity(cancellationToken);
            OfficeFileCommit.ConflictPolicy conflict = replaceAssociatedFile ? OfficeFileCommit.ConflictPolicy.Replace : OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict));
            if (conversion != null) {
                using var input = LockOfflineSource(cancellationToken, converting: true);
                await WriteOffline(path, output => {
                    conversion.Write(output, cancellationToken);
                    if (input != null) ValidateOfflineSource(_path!, input, cancellationToken);
                }, cancellationToken, conflict, asynchronous: asynchronous).ConfigureAwait(false);
                return CompletedSave(report, path, timer.Elapsed);
            }
            if (Inspection == null) {
                await SaveCreated(path, options, cancellationToken, replaceAssociatedFile, asynchronous).ConfigureAwait(false);
                return CompletedSave(report, path, timer.Elapsed);
            }
            bool replacingSource = _path != null && SameSourcePath(path, _path) && conflict == OfficeFileCommit.ConflictPolicy.Replace;
            if (replacingSource && _mutation == null) return CompletedSave(report, path, timer.Elapsed, itemsWritten: 0);
            using AccessLockedInput? source = replacingSource ? null : LockOfflineSource(cancellationToken);
            string writtenIdentity = string.Empty;
            long writtenLength = 0;
            await WriteOffline(path, stream => {
                WriteNative(stream, cancellationToken);
                // The document can be edited again before an asynchronous save completes.
                writtenIdentity = _mutation?.Sha256 ?? Inspection.Sha256;
                writtenLength = _mutation?.Plan.Length ?? Inspection.Length;
                if (source != null) ValidateOfflineSource(_path!, source, cancellationToken);
            }, cancellationToken, conflict, replacingSource ? _savedSourceIdentity ?? Inspection.Sha256 : null, asynchronous).ConfigureAwait(false);
            if (_path != null && SameSourcePath(path, _path)) {
                _savedSourceIdentity = writtenIdentity;
                _inputLimit = Math.Max(_inputLimit, writtenLength);
                _pageLimit = Math.Max(_pageLimit, checked((int)(writtenLength / 4096)));
            }
            return CompletedSave(report, path, timer.Elapsed);
        }
        private OfficeConversionReport CompletedSave(AccessOperationReport report, string? path, TimeSpan elapsed, int itemsWritten = 1) =>
            new OfficeConversionReport(Profile.ToString(), report.TargetProfile.ToString(), path, itemsWritten, elapsed, report.Diagnostics);

        private async Task<OfficeConversionReport> SaveToStream(Stream stream, AccessSaveOptions? options, CancellationToken cancellationToken, bool asynchronous) {
            EnsureSaveAllowed();
            ArgumentNullException.ThrowIfNull(stream);
            var timer = System.Diagnostics.Stopwatch.StartNew();
            var report = Assess(null, AccessSaveOptions.Prepare(options), cancellationToken, out var conversion, out var outputLimit);
            if (outputLimit != null) throw outputLimit;
            if (report.Status != AccessOperationStatus.Supported) throw new AccessOperationNotSupportedException(report);
            ValidateSourceIdentity(cancellationToken); cancellationToken.ThrowIfCancellationRequested();
            using AccessLockedInput? source = LockOfflineSource(cancellationToken, converting: conversion != null);
            void Write(Stream destination) {
                if (conversion != null) conversion.Write(destination, cancellationToken);
                else WriteNative(destination, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
            }
            if (asynchronous) {
                using var buffer = new MemoryStream();
                Write(buffer);
                await OfficeStreamWriter.WriteAllBytesAsync(stream, buffer.ToArray(), cancellationToken).ConfigureAwait(false);
            } else OfficeStreamWriter.Write(stream, Write, cancellationToken);
            if (source != null) ValidateOfflineSource(_path!, source, cancellationToken);
            return CompletedSave(report, null, timer.Elapsed);
        }
        private void WriteNative(Stream stream, CancellationToken cancellation) {
            cancellation.ThrowIfCancellationRequested();
            if (_mutation != null) _mutation.Plan.Write(stream, cancellation);
            else if (NativeDatabase == null) _creationPlan!.Write(stream, cancellation);
            else { byte[] bytes = NativeDatabase!.Snapshot(); stream.Write(bytes, 0, bytes.Length); }
        }
        // A created document replaces its associated file only once it wrote that file, and only while the file is
        // still what it wrote. FileConflict governs the first write and every other destination.
        private string? _createdCommitSha256;
        private async Task SaveCreated(string path, AccessSaveOptions options, CancellationToken cancellationToken, bool replaceAssociatedFile, bool asynchronous) {
            // The hash covers exactly the bytes written, without buffering another copy of the database.
            string? written = null;
            void Write(Stream target) {
                using var hashing = new Sha256WriteStream(target);
                WriteNative(hashing, cancellationToken);
                written = hashing.Complete();
            }
            bool associated = _path != null && SameSourcePath(path, _path);
            string? committed = associated ? _createdCommitSha256 : null;
            var conflict = replaceAssociatedFile && committed != null
                ? OfficeFileCommit.ConflictPolicy.Replace : OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict));
            await WriteOffline(path, Write, cancellationToken, conflict, replaceAssociatedFile ? committed : null, asynchronous).ConfigureAwait(false);
            if (associated) _createdCommitSha256 = written;
        }
        private sealed class Sha256WriteStream : Stream {
            private readonly Stream _inner;
            private readonly System.Security.Cryptography.IncrementalHash _hash = System.Security.Cryptography.IncrementalHash.CreateHash(System.Security.Cryptography.HashAlgorithmName.SHA256);
            internal Sha256WriteStream(Stream inner) => _inner = inner;
            internal string Complete() => BitConverter.ToString(_hash.GetHashAndReset()).Replace("-", string.Empty);
            public override bool CanRead => false;
            public override bool CanSeek => false;
            public override bool CanWrite => true;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
            public override void Flush() => _inner.Flush();
            public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) {
                _hash.AppendData(buffer, offset, count);
                _inner.Write(buffer, offset, count);
            }
            protected override void Dispose(bool disposing) {
                if (disposing) _hash.Dispose();
                base.Dispose(disposing);
            }
        }
        private static bool SameSourcePath(string left, string right) =>
            OfficePathIdentity.NormalizeDirectoryEntry(left) == OfficePathIdentity.NormalizeDirectoryEntry(right);
    }
}
