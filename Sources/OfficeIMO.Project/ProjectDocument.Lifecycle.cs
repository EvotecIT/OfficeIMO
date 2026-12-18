using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

#pragma warning disable RS0026, RS0027 // Create takes a path, a stream or neither, so no call is ambiguous.

public sealed partial class ProjectDocument {
    /// <summary>Creates an empty project in memory with 8-hour days, 40-hour weeks and USD. Set the start date and calendar yourself.</summary>
    /// <param name="options">Lifecycle settings. SaveOnDispose needs a path or stream to save to.</param>
    public static ProjectDocument Create(ProjectCreateOptions? options = null) {
        if (options?.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose)
            throw new ArgumentException("SaveOnDispose requires a path or stream.", nameof(options));
        var document = new ProjectDocument { _savedRevision = -1 };
        document.SetCreateOptions(options);
        document.Settings.CurrencyCode = "USD";
        return document;
    }

    /// <summary>Creates a document associated with an XML, MPP, or MPT path; creation does not write a file.</summary>
    public static ProjectDocument Create(string path, ProjectCreateOptions? options = null) {
        var format = FormatFromPath(path);
        var document = Create();
        document._path = Path.GetFullPath(path);
        document._associatedFormat = format;
        document.SetCreateOptions(options);
        return document;
    }

    /// <summary>Creates a document associated with a caller-owned writable seekable stream.</summary>
    public static ProjectDocument Create(Stream stream, ProjectCreateOptions? options = null) {
        RejectGlobalTemplate(stream);
        OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(); document._associatedStream = stream; document.SetCreateOptions(options); return document;
    }

    private void SetCreateOptions(ProjectCreateOptions? options) {
        _persistenceMode = options?.PersistenceMode ?? OfficeDocumentPersistenceMode.Explicit;
        if (!Enum.IsDefined(typeof(OfficeDocumentPersistenceMode), _persistenceMode)) throw new ArgumentOutOfRangeException(nameof(options));
    }

    /// <summary>Parses a Project XML string with bounded, DTD-disabled parsing.</summary>
    public static ProjectDocument Parse(string text, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => ParseCore(text, options, cancellationToken),
            (document, elapsed) => document.CreateLoadReport("Project XML text", elapsed), DiscardLoaded);

    private static ProjectDocument ParseCore(string text, ProjectLoadOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(text);
        options ??= new ProjectLoadOptions(); options.ValidateLimits();
        if (options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) throw new ArgumentException("Text input has no associated destination for SaveOnDispose.", nameof(options));
        if (text.Length > options.MaxXmlCharacters)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxXmlCharacters), options.MaxXmlCharacters, text.Length, "Project text exceeds the input limits.");
        if (Encoding.UTF8.GetByteCount(text) > options.MaxInputBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxInputBytes), options.MaxInputBytes, message: "Project text exceeds the input limits.");
        // A .NET string has already been decoded. Remove any encoding declaration by reading
        // through TextReader rather than treating a UTF-16 declaration as UTF-8 byte input.
        using var input = new StringReader(text);
        var settings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = options.MaxXmlCharacters };
        using var raw = System.Xml.XmlReader.Create(input, settings);
        using var reader = new OfficeXmlLimitingReader(raw, "MSPDI", options.MaxDepth, options.MaxElements, options.MaxAttributes, cancellationToken);
        var parsed = System.Xml.Linq.XDocument.Load(reader, System.Xml.Linq.LoadOptions.PreserveWhitespace);
        parsed.Declaration = new System.Xml.Linq.XDeclaration("1.0", "utf-8", parsed.Declaration?.Standalone);
        byte[] bytes;
        using (var buffer = new OfficeBoundedContentStream(options.MaxInputBytes)) {
            using (var writer = System.Xml.XmlWriter.Create(buffer, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, NewLineHandling = System.Xml.NewLineHandling.Entitize })) parsed.Save(writer);
            bytes = buffer.ToArray();
        }
        return ProjectXmlCodec.Read(bytes, options, cancellationToken);
    }

    /// <summary>Loads bounded XML or a qualified MPP14 document without calculating its schedule.</summary>
    public static ProjectDocument Load(string path, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Project, () => {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RejectGlobalTemplate(path);
        options ??= new ProjectLoadOptions(); options.ValidateLimits();
        using var stream = File.OpenRead(path);
        byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        var document = ReadBytes(bytes, options, cancellationToken);
        document._path = Path.GetFullPath(path);
        return document;
    }), (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

    /// <summary>Loads a caller-owned stream. Seekable input is read from the start and its position is restored.</summary>
    public static ProjectDocument Load(Stream stream, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Project, () => {
        RejectGlobalTemplate(stream);
        options ??= new ProjectLoadOptions(); options.ValidateLimits();
        OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, options.PersistenceMode, nameof(stream));
        byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        var document = ReadBytes(bytes, options, cancellationToken);
        document._associatedStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, options.AccessMode);
        return document;
    }), (document, elapsed) => document.CreateLoadReport("Project stream", elapsed), DiscardLoaded);

    private OfficeConversionReport CreateLoadReport(string source, TimeSpan elapsed) =>
        new OfficeConversionReport(source, "Project", itemsWritten: AllTasks.Count(), elapsed: elapsed, diagnostics: ReadDiagnostics);

    private static void DiscardLoaded(ProjectDocument document) {
        document._persistenceMode = OfficeDocumentPersistenceMode.Explicit;
        document.Dispose();
    }

    /// <summary>Asynchronously reads a file, then parses XML or qualified native input with cancellation and structural limits.</summary>
    public static Task<ProjectDocument> LoadAsync(string path, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Project, async () => {
        RejectGlobalTemplate(path);
        options ??= new ProjectLoadOptions(); options.ValidateLimits();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, FileOptions.Asynchronous);
        byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, options.MaxInputBytes).ConfigureAwait(false);
        var document = ReadBytes(bytes, options, cancellationToken); document._path = Path.GetFullPath(path); return document;
    }), (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

    /// <summary>Asynchronously reads caller-owned input while preserving seekable stream position.</summary>
    public static Task<ProjectDocument> LoadAsync(Stream stream, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Project, async () => {
        RejectGlobalTemplate(stream);
        options ??= new ProjectLoadOptions(); options.ValidateLimits();
        OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, options.PersistenceMode, nameof(stream));
        byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, options.MaxInputBytes).ConfigureAwait(false);
        var document = ReadBytes(bytes, options, cancellationToken);
        document._associatedStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, options.AccessMode); return document;
    }), (document, elapsed) => document.CreateLoadReport("Project stream", elapsed), DiscardLoaded);

    /// <summary>Assesses the current model for the selected format without committing output or calculating a schedule.</summary>
    public ProjectReport AssessSave(ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        cancellationToken.ThrowIfCancellationRequested();
        return AssessFormat(PrepareSave(options, options == null || options.Format == ProjectFileFormat.Auto ? _path : null), cancellationToken);
    }

    /// <summary>Assesses a destination's format, including conversion loss, against the current model revision.</summary>
    public ProjectReport AssessSave(string path, ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        return AssessFormat(PrepareSave(options, path), cancellationToken);
    }

    /// <summary>Serializes to XML text; no destination is rebound and the document remains modified.</summary>
    public string ToXml(ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        var textOptions = options?.Clone() ?? new ProjectSaveOptions();
        textOptions.Validate();
        textOptions.Format = ProjectFileFormat.Xml;
        textOptions.PreserveUnchangedBytes = false;
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            ProjectSerialization saved = Serialize(textOptions, cancellationToken);
            report = SaveReport(saved, null, timer.Elapsed);
            return Encoding.UTF8.GetString(saved.Bytes);
        });
    }

    /// <summary>Returns the saved file content without changing the document's destination or modified state.</summary>
    /// <remarks>Uses the source format unless <see cref="ProjectSaveOptions.Format"/> selects another; new documents produce XML.</remarks>
    public byte[] ToBytes(ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            ProjectSerialization saved = Serialize(PrepareSave(options), cancellationToken);
            report = SaveReport(saved, null, timer.Elapsed);
            return (byte[])saved.Bytes.Clone();
        });
    }

    /// <summary>Saves to the associated file or seekable stream.</summary>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The tasks written and what the format could not represent.</returns>
    public OfficeConversionReport Save(ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureMutable();
        if (_path != null) return Save(_path, options, cancellationToken);
        if (_associatedStream != null) return Save(_associatedStream, options, cancellationToken);
        throw new InvalidOperationException("No associated destination. Specify a Project path or stream.");
    }

    /// <summary>Saves atomically to the format selected by the extension and associates the document with that path after success.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The tasks written and what the format could not represent.</returns>
    public OfficeConversionReport Save(string path, ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureMutable(); options = PrepareSave(options, path);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        var prepared = Serialize(options, cancellationToken); byte[] bytes = prepared.Bytes;
        OfficeFileCommit.Write(path, output => {
            cancellationToken.ThrowIfCancellationRequested(); output.Write(bytes, 0, bytes.Length); cancellationToken.ThrowIfCancellationRequested();
        }, OfficeFileCommit.ForSave(options.FileConflict, nameof(options)));
        _path = Path.GetFullPath(path); _associatedStream = null; AcceptSaved(prepared);
        return SaveReport(prepared, _path, timer.Elapsed);
    }

    /// <summary>Saves to a caller-owned stream. Seekable streams are replaced; non-seekable streams receive bytes at their current position.</summary>
    /// <remarks>Stream writes cannot promise atomic rollback on I/O failure. File saves use atomic replacement. An explicit stream does not replace an existing destination association.</remarks>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The tasks written and what the format could not represent.</returns>
    public OfficeConversionReport Save(Stream stream, ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RejectGlobalTemplate(stream);
        EnsureMutable(); options = PrepareSave(options);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        var prepared = Serialize(options, cancellationToken); byte[] bytes = prepared.Bytes;
        cancellationToken.ThrowIfCancellationRequested(); OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken);
        if (ReferenceEquals(stream, _associatedStream)) AcceptSaved(prepared);
        return SaveReport(prepared, null, timer.Elapsed);
    }

    /// <summary>Asynchronously saves to the associated file or seekable stream.</summary>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The tasks written and what the format could not represent.</returns>
    public Task<OfficeConversionReport> SaveAsync(ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureMutable();
        if (_path != null) return SaveAsync(_path, options, cancellationToken);
        if (_associatedStream != null) return SaveAsync(_associatedStream, options, cancellationToken);
        throw new InvalidOperationException("No associated destination. Specify a Project path or stream.");
    }

    /// <summary>Asynchronously saves atomically to the format selected by the extension and associates the document with that path after success.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The tasks written and what the format could not represent.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureMutable(); options = PrepareSave(options, path);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        var prepared = Serialize(options, cancellationToken); byte[] bytes = prepared.Bytes;
        await OfficeFileCommit.WriteAllBytesAsync(path, bytes,
            OfficeFileCommit.ForSave(options.FileConflict, nameof(options)), cancellationToken).ConfigureAwait(false);
        _path = Path.GetFullPath(path); _associatedStream = null; AcceptSaved(prepared);
        return SaveReport(prepared, _path, timer.Elapsed);
    }

    /// <summary>Asynchronously saves to a caller-owned stream. Seekable streams are replaced; non-seekable streams receive bytes at their current position.</summary>
    /// <remarks>Stream writes cannot promise atomic rollback on I/O failure. File saves use atomic replacement. An explicit stream does not replace an existing destination association.</remarks>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The tasks written and what the format could not represent.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, ProjectSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RejectGlobalTemplate(stream);
        EnsureMutable(); options = PrepareSave(options);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        var prepared = Serialize(options, cancellationToken); byte[] bytes = prepared.Bytes;
        await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        if (ReferenceEquals(stream, _associatedStream)) AcceptSaved(prepared);
        return SaveReport(prepared, null, timer.Elapsed);
    }

    private OfficeConversionReport SaveReport(ProjectSerialization saved, string? path, TimeSpan elapsed) =>
        new OfficeConversionReport("Project", saved.Format.ToString(), path, Tasks.Count, elapsed, saved.Diagnostics);

    private ProjectSerialization Serialize(ProjectSaveOptions options, CancellationToken token) {
        EnsureNotDisposed();
        if (_batchDepth != 0) throw new InvalidOperationException("Complete the update scope before saving.");
        long revision = Revision; var format = options.Format;
        var assessment = AssessFormat(options, token, includeWriterPlan: false); assessment.ThrowIfErrors();
        if (options.LossPolicy == OfficeLossPolicy.Fail) assessment.ThrowIfLoss();
        IReadOnlyList<OfficeDiagnostic> findings = assessment.Diagnostics;
        ProjectNativeSaveState? nativeState = null;
        byte[] bytes; ProjectNativeSource? native = null; ProjectMpxSource? mpx = null;
        if (format == ProjectFileFormat.Mpx4) {
            var plan = ProjectMpxWriter.Plan(this, options, true, token);
            plan.Report.ThrowIfErrors(); if (options.LossPolicy == OfficeLossPolicy.Fail) plan.Report.ThrowIfLoss();
            bytes = plan.Bytes!; findings = Distinct(assessment, plan.Report);
            if (ProjectMpxWriter.CanRetain(this, options)) mpx = MpxSource;
            else {
                mpx = new ProjectMpxSource { Bytes = bytes, ModelRevision = revision,
                    CodePage = (int?)options.MpxEncoding ?? MpxSource?.CodePage ?? 1252, Separator = options.MpxSeparator ?? MpxSource?.Separator ?? ',',
                    CurrencyPosition = MpxSource?.CurrencyPosition ?? "1", DateFormat = MpxSource?.DateFormat ?? "0", BarDateFormat = MpxSource?.BarDateFormat ?? "0", Comments = MpxSource?.Comments ?? Array.Empty<string[]>(),
                    Unrepresented = RetainedLosses(assessment, plan.Report)
                };
            }
        } else if (IsNativeFormat(format)) {
            token.ThrowIfCancellationRequested();
            if (CanRetainNative(options, format)) {
                if (NativeSource!.Bytes.Length > options.MaxOutputBytes) throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("Native output exceeds the configured byte limit.", options.MaxOutputBytes);
                bytes = NativeSource.Bytes; native = NativeSource;
            } else {
                nativeState = new ProjectNativeSaveState();
                var plan = ProjectNativeWriter.Plan(this, options, true, token, nativeState);
                plan.Report.ThrowIfErrors(); if (options.LossPolicy == OfficeLossPolicy.Fail) plan.Report.ThrowIfLoss();
                bytes = plan.Bytes!; findings = Distinct(assessment, plan.Report);
                if (!OfficeCompoundFileReader.TryRead(bytes, new OfficeCompoundReadOptions(int.MaxValue, int.MaxValue, bytes.Length, bytes.Length), token, out var file, out var error) || file == null)
                    throw new InvalidDataException("Prepared native output could not be read: " + error);
                var preparedProfile = ProjectNativeProfile.Detect(file);
                var preparedHeader = ProjectNativeProperties.Read(file.Streams[preparedProfile.Header], token);
                var snapshot = ProjectModelSnapshot.Capture(this, token, native: true);
                native = new ProjectNativeSource(bytes, new ProjectNativeInfo(preparedHeader.TryGetValue(0x35400010, out var producer) ? producer.Unicode() : null, file, token: token)) {
                    Snapshot = snapshot, ModelRevision = revision,
                    CanRebuildFromModel = preparedProfile.HasExtendedRecords && HasAuthoredModel &&
                        !assessment.HasLoss && !plan.Report.HasLoss,
                    ReproducedFromDisk = NativeSource?.ReproducedFromDisk == true && preparedProfile == NativeSource.Info.Profile &&
                        !assessment.HasLoss && !plan.Report.HasLoss,
                    WeeklyAssignmentProfileQualified = NativeSource?.WeeklyAssignmentProfileQualified == true && preparedProfile == NativeSource.Info.Profile &&
                        QualifiedNativeLagUpdate is { } lag && lag.Revision == revision && lag.Source == NativeSource && !assessment.HasLoss && !plan.Report.HasLoss,
                    ExternalPredecessorUid = preparedProfile == NativeSource?.Info.Profile ? NativeSource.ExternalPredecessorUid : null,
                    HasOpaqueSubprojects = NativeSource?.HasOpaqueSubprojects == true && preparedProfile == NativeSource.Info.Profile,
                    UnrepresentedValues = RetainedLosses(assessment, plan.Report)
                };
                native.LookupFields.UnionWith(nativeState.LookupFields);
                if (NativeSource != null && NativeSource.Info.Profile == preparedProfile)
                    native.LookupFields.UnionWith(NativeSource.LookupFields);
            }
        } else {
            try { bytes = ProjectXmlCodec.Write(this, options, token); }
            catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) {
                new ProjectReport(revision, new[] { XmlOutputLimitDiagnostic() }).ThrowIfErrors(); throw;
            }
        }
        token.ThrowIfCancellationRequested();
        if (Revision != revision) throw new InvalidOperationException("The project changed while serialization was in progress.");
        return new ProjectSerialization(bytes, format, revision, native, mpx, nativeState, findings);
    }
    private static IReadOnlyList<OfficeDiagnostic> RetainedLosses(params ProjectReport[] reports) =>
        Distinct(reports).Where(d => d.LossKind != OfficeConversionLossKind.None).ToArray();
    private static IReadOnlyList<OfficeDiagnostic> Distinct(params ProjectReport[] reports) =>
        reports.SelectMany(report => report.Diagnostics)
            .GroupBy(d => new { d.Code, d.Severity, d.Message, d.Location, d.LossKind }).Select(group => group.First()).ToArray();
    private static OfficeDiagnostic XmlOutputLimitDiagnostic() => ProjectDiagnostics.Create("PROJECT_OUTPUT_LIMIT", OfficeDiagnosticSeverity.Error,
        "Project XML output exceeds MaxOutputBytes.", "/");
    private void AcceptSaved(ProjectSerialization prepared) {
        LastSavedBytes = prepared.Format == ProjectFileFormat.Xml ? prepared.Bytes : null;
        _savedRevision = prepared.Revision; _associatedFormat = prepared.Format;
        if (prepared.Native != null) NativeSource = prepared.Native;
        if (prepared.NativeState != null) {
            foreach (var note in prepared.NativeState.Notes)
                if (note.Key.Note.Revision == note.Value.Revision) note.Key.Note.Native = note.Value.Note;
            foreach (var pair in prepared.NativeState.ExceptionIds) pair.Key.NativeExceptionId = pair.Value;
        }
        if (prepared.Mpx != null) MpxSource = prepared.Mpx;
    }
    private sealed class ProjectSerialization {
        internal readonly byte[] Bytes;
        internal readonly ProjectFileFormat Format;
        internal readonly long Revision;
        internal readonly ProjectNativeSource? Native;
        internal readonly ProjectMpxSource? Mpx;
        internal readonly ProjectNativeSaveState? NativeState;
        internal readonly IReadOnlyList<OfficeDiagnostic> Diagnostics;
        internal ProjectSerialization(byte[] bytes, ProjectFileFormat format, long revision, ProjectNativeSource? native, ProjectMpxSource? mpx,
            ProjectNativeSaveState? nativeState, IReadOnlyList<OfficeDiagnostic> diagnostics) {
            NativeState = nativeState; Diagnostics = diagnostics;
            Bytes = bytes; Format = format; Revision = revision; Native = native; Mpx = mpx;
        }
    }
    private static ProjectDocument ReadBytes(byte[] bytes, ProjectLoadOptions options, CancellationToken token) =>
        ProjectNativeCodec.IsCompound(bytes) ? ProjectNativeCodec.Read(bytes, options, token) :
        ProjectMpxRecords.IsMpx(bytes) ? ProjectMpxCodec.Read(bytes, options, token) : ProjectXmlCodec.Read(bytes, options, token);
    internal static ProjectDocument CreateForRead() => new ProjectDocument { Loading = true };
    internal void FinishRead(ProjectLoadOptions options) {
        OfficeDocumentLifecycle.Validate(options.AccessMode, options.PersistenceMode, "Project document");
        _accessMode = options.AccessMode; _persistenceMode = options.PersistenceMode; Loading = false; _savedRevision = Revision;
    }
    internal void DisposeFailedRead() { Loading = false; _persistenceMode = OfficeDocumentPersistenceMode.Explicit; _disposed = true; }

    /// <summary>Disposes the document. Caller-owned streams remain open. Explicit persistence is the default.</summary>
    public void Dispose() {
        if (_disposed) return;
        if (_persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose && IsModified) Save();
        ReleaseSources();
    }

    /// <summary>Disposes the document, saving asynchronously first when it was opened with save-on-dispose and has changes. Caller-owned streams remain open.</summary>
    public async ValueTask DisposeAsync() {
        if (_disposed) return;
        if (_persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose && IsModified) await SaveAsync().ConfigureAwait(false);
        ReleaseSources();
    }

    private void ReleaseSources() {
        Source = null; NativeSource = null; MpxSource = null; LastSavedBytes = null;
        _disposed = true;
    }
}
