using OfficeIMO.Core.Internal;
namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>
    /// Analyzes this generated document against its configured compliance profile using the same layout path as PDF output.
    /// </summary>
    public PdfComplianceReadinessReport AssessCompliance() => AssessCompliance(_options.ComplianceProfile);

    /// <summary>
    /// Analyzes this document against a formal compliance profile.
    /// Generated documents use layout evidence; opened documents use artifact readback evidence.
    /// </summary>
    /// <param name="profile">Compliance profile to assess without enabling formal profile generation.</param>
    public PdfComplianceReadinessReport AssessCompliance(PdfComplianceProfile profile) =>
        AssessCompliance(profile, default);

    /// <summary>Analyzes a compliance profile while observing cancellation during opened-PDF readback.</summary>
    public PdfComplianceReadinessReport AssessCompliance(
        PdfComplianceProfile profile, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_source is not null) {
            var snapshot = GetReadSnapshot(cancellationToken: cancellationToken);
            PdfDocumentInfo info = PdfInspector.Inspect(snapshot.InspectionBytes, snapshot.Document, cancellationToken);
            return PdfComplianceAnalyzer.AssessReadback(profile, snapshot.Document, info, cancellationToken);
        }

        PdfGeneratedDocumentComplianceEvidence evidence = PdfWriter.CollectGeneratedComplianceEvidence(this, _blocks, _options);
        cancellationToken.ThrowIfCancellationRequested();
        return PdfComplianceAnalyzer.AssessDocument(profile, _options, evidence, _title);
    }

    /// <summary>
    /// Combines generated-document compliance readiness for the configured profile with external validator evidence.
    /// </summary>
    public PdfComplianceProofReport AssessComplianceProof(IEnumerable<PdfExternalValidationResult>? externalValidations = null) =>
        AssessComplianceProof(_options.ComplianceProfile, externalValidations);

    /// <summary>
    /// Atomically renders or snapshots this document with readiness evidence for its configured compliance profile.
    /// </summary>
    public PdfComplianceArtifact CreateComplianceArtifact() =>
        CreateComplianceArtifact(_options.ComplianceProfile);

    /// <summary>
    /// Atomically renders or snapshots this document with readiness evidence for <paramref name="profile"/>.
    /// Use the returned artifact's bytes for external validation, then call its
    /// <see cref="PdfComplianceArtifact.AssessProof"/> method with those validator results.
    /// </summary>
    public PdfComplianceArtifact CreateComplianceArtifact(PdfComplianceProfile profile) {
        Guard.ComplianceProfile(profile, nameof(profile));
        if (_source is not null) {
            PdfComplianceReadinessReport openedReadiness = AssessCompliance(profile);
            return new PdfComplianceArtifact(_source.CopyBytes(), openedReadiness, ReadOptions);
        }

        ThrowIfTextEncodingPreflightFails();
        (byte[] bytes, PdfGeneratedDocumentComplianceEvidence evidence) = PdfWriter.WriteComplianceArtifact(
            this,
            _blocks,
            _options,
            _title,
            _author,
            _subject,
            _keywords);
        PdfStandardEncryptionOptions? encryption = _options.EncryptionSnapshot;
        PdfLoadOptions? readOptions = encryption == null
            ? null
            : new PdfLoadOptions {
                Password = encryption.UserPassword,
                AesCryptographyProvider = encryption.AesCryptographyProvider
            };
        bool isPdfX = profile == PdfComplianceProfile.PdfX1A2003 || profile == PdfComplianceProfile.PdfX4;
        PdfComplianceReadinessReport artifactReadiness = isPdfX
            ? PdfComplianceAnalyzer.AssessReadback(profile, bytes, readOptions)
            : PdfComplianceAnalyzer.AssessDocument(profile, _options, evidence, _title);
        return new PdfComplianceArtifact(bytes, artifactReadiness, readOptions);
    }

    /// <summary>
    /// Combines generated-document compliance readiness for a formal profile with external validator evidence.
    /// </summary>
    /// <param name="profile">Compliance profile to assess without enabling formal profile generation.</param>
    /// <param name="externalValidations">Optional external validator results to combine with OfficeIMO.Pdf readiness evidence.</param>
    public PdfComplianceProofReport AssessComplianceProof(PdfComplianceProfile profile, IEnumerable<PdfExternalValidationResult>? externalValidations = null) {
        PdfComplianceReadinessReport readiness = AssessCompliance(profile);
        return _source is null
            ? PdfComplianceAnalyzer.AssessProof(readiness, externalValidations)
            : PdfComplianceAnalyzer.AssessProof(readiness, _source.Bytes, externalValidations, ReadOptions);
    }



    /// <summary>Renders the PDF while observing cancellation.</summary>
    internal byte[] SerializeBytes(System.Threading.CancellationToken cancellationToken) =>
        SerializeBytes(cancellationToken, out _);

    /// <summary>Serializes and reports the writer's page count, or null for passthrough bytes without page evidence.</summary>
    internal byte[] SerializeBytes(System.Threading.CancellationToken cancellationToken, out int? pageCount) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_source is not null) {
            pageCount = OpenedPageCount;
            return _source.CopyBytes(cancellationToken);
        }

        ThrowIfTextEncodingPreflightFails(cancellationToken);
        byte[] bytes = PdfWriter.Write(this, _blocks, _options, _title, _author, _subject, _keywords, cancellationToken, out int written);
        pageCount = written;
        return bytes;
    }



    /// <summary>
    /// Attempts to render the document into a PDF byte array and returns diagnostics instead of throwing.
    /// </summary>
    internal PdfBytesResult SerializeWithEvidence() => SerializeWithEvidence(default);

    /// <summary>Renders the PDF while observing cancellation.</summary>
    internal PdfBytesResult SerializeWithEvidence(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = System.Diagnostics.Stopwatch.StartNew();
        try {
            if (TryCreateTextEncodingPreflightException(out PdfTextEncodingPreflightException? preflightException, cancellationToken)) {
                timer.Stop();
                PdfPipelineReport failedPipeline = AppendOutputStep("ToBytes", output: null, timer.Elapsed, preflightException);
                return PdfBytesResult.Failed(preflightException!, failedPipeline);
            }

            byte[] bytes = RenderBytesCore(cancellationToken);
            timer.Stop();
            PdfArtifactInfo output = PdfArtifactInfo.Capture(bytes, ReadOptions, cancellationToken);
            PdfPipelineReport pipeline = AppendOutputStep("ToBytes", output, timer.Elapsed);
            return PdfBytesResult.Success(bytes, pipeline);
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) {
            timer.Stop();
            PdfPipelineReport pipeline = AppendOutputStep("ToBytes", output: null, timer.Elapsed, ex);
            return PdfBytesResult.Failed(ex, pipeline);
        }
    }

    /// <summary>
    /// Writes the complete document to <paramref name="stream"/>. Seekable streams are overwritten and rewound.
    /// </summary>
    /// <param name="stream">Writable destination stream.</param>
    internal PdfSaveResult SaveWithEvidence(Stream stream) => SaveWithEvidence(stream, default);

    /// <summary>Writes the PDF while observing cancellation.</summary>
    internal PdfSaveResult SaveWithEvidence(Stream stream, System.Threading.CancellationToken cancellationToken) {
        ValidateSaveDestination(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var timer = System.Diagnostics.Stopwatch.StartNew();
        ThrowIfTextEncodingPreflightFails(cancellationToken);
        (long bytesWritten, PdfArtifactInfo output, PdfSerializationReport serialization) = RenderToStreamWithEvidence(stream, cancellationToken);
        timer.Stop();
        PdfPipelineReport pipeline = AppendOutputStep("Save", output, timer.Elapsed,
            sourcePassthrough: serialization?.SourcePassthrough == true);
        return PdfSaveResult.Success(outputPath: null, bytesWritten, pipeline, serialization);
    }

    /// <summary>
    /// Attempts to write the document to <paramref name="stream"/> and returns output diagnostics instead of throwing.
    /// </summary>
    internal PdfSaveResult TrySaveWithEvidence(Stream stream) => TrySaveWithEvidence(stream, default);

    /// <summary>Writes the PDF while observing cancellation.</summary>
    internal PdfSaveResult TrySaveWithEvidence(Stream stream, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = System.Diagnostics.Stopwatch.StartNew();
        try {
            return SaveWithEvidence(stream, cancellationToken);
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) {
            timer.Stop();
            PdfPipelineReport pipeline = AppendOutputStep("Save", output: null, timer.Elapsed, ex);
            return PdfSaveResult.Failed(outputPath: null, ex, pipeline);
        }
    }

    /// <summary>
    /// Saves the document to <paramref name="path"/>. Creates the directory if needed.
    /// </summary>
    /// <param name="path">Destination file path, e.g. "C:\\Docs\\Report.pdf".</param>
    internal PdfSaveResult SaveWithEvidence(string path) => SaveWithEvidence(path, default);

    /// <summary>Writes the PDF while observing cancellation.</summary>
    internal PdfSaveResult SaveWithEvidence(string path, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = System.Diagnostics.Stopwatch.StartNew();
        string fullPath = ValidateOutputPath(path);
        EnsureOutputDirectory(fullPath);

        ThrowIfTextEncodingPreflightFails(cancellationToken);
        PdfArtifactInfo? output = null;
        long bytesWritten = 0L;
        PdfSerializationReport? serialization = null;
        OfficeFileCommit.Write(fullPath, stream => {
            using var hashingStream = new PdfPipelineHashingStream(stream);
            (bytesWritten, int? pageCount, serialization) = WritePdfCore(hashingStream, cancellationToken);
            output = hashingStream.Complete(pageCount);
        }, cancellationToken);
        timer.Stop();
        PdfPipelineReport pipeline = AppendOutputStep("Save", output, timer.Elapsed,
            sourcePassthrough: serialization?.SourcePassthrough == true);
        return PdfSaveResult.Success(fullPath, bytesWritten, pipeline, serialization);
    }

    /// <summary>
    /// Attempts to save the document to <paramref name="path"/> and returns output diagnostics instead of throwing.
    /// </summary>
    internal PdfSaveResult TrySaveWithEvidence(string path) => TrySaveWithEvidence(path, default);

    /// <summary>Writes the PDF while observing cancellation.</summary>
    internal PdfSaveResult TrySaveWithEvidence(string path, System.Threading.CancellationToken cancellationToken) {
        string? fullPath = null;
        cancellationToken.ThrowIfCancellationRequested();
        var timer = System.Diagnostics.Stopwatch.StartNew();
        try {
            fullPath = ValidateOutputPath(path);
            return SaveWithEvidence(fullPath, cancellationToken);
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) {
            timer.Stop();
            PdfPipelineReport pipeline = AppendOutputStep("Save", output: null, timer.Elapsed, ex);
            return PdfSaveResult.Failed(fullPath ?? path, ex, pipeline);
        }
    }

    /// <summary>
    /// Asynchronously writes the complete document to <paramref name="stream"/>. Seekable streams are overwritten and rewound.
    /// </summary>
    internal async System.Threading.Tasks.Task<PdfSaveResult> SaveWithEvidenceAsync(Stream stream, System.Threading.CancellationToken cancellationToken = default) {
        ValidateSaveDestination(stream);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfTextEncodingPreflightFails(cancellationToken);
        (long bytesWritten, PdfArtifactInfo output, PdfSerializationReport serialization) = await RenderToStreamWithEvidenceAsync(stream, cancellationToken).ConfigureAwait(false);
        timer.Stop();
        PdfPipelineReport pipeline = AppendOutputStep("Save", output, timer.Elapsed,
            sourcePassthrough: serialization?.SourcePassthrough == true);
        return PdfSaveResult.Success(outputPath: null, bytesWritten, pipeline, serialization);
    }

    /// <summary>
    /// Attempts to asynchronously write the document to <paramref name="stream"/> and returns output diagnostics instead of throwing.
    /// </summary>
    internal async System.Threading.Tasks.Task<PdfSaveResult> TrySaveWithEvidenceAsync(Stream stream, System.Threading.CancellationToken cancellationToken = default) {
        var timer = System.Diagnostics.Stopwatch.StartNew();
        try {
            return await SaveWithEvidenceAsync(stream, cancellationToken).ConfigureAwait(false);
        } catch (System.OperationCanceledException) {
            throw;
        } catch (Exception ex) {
            timer.Stop();
            PdfPipelineReport pipeline = AppendOutputStep("Save", output: null, timer.Elapsed, ex);
            return PdfSaveResult.Failed(outputPath: null, ex, pipeline);
        }
    }

    /// <summary>
    /// Asynchronously saves the document to <paramref name="path"/>.
    /// </summary>
    internal System.Threading.Tasks.Task<PdfSaveResult> SaveWithEvidenceAsync(string path, System.Threading.CancellationToken cancellationToken = default) =>
        SaveWithEvidenceAsync(path, OfficeFileConflictPolicy.Replace, cancellationToken);

    /// <summary>
    /// Asynchronously saves the document to <paramref name="path"/> using the requested destination conflict policy.
    /// </summary>
    internal async System.Threading.Tasks.Task<PdfSaveResult> SaveWithEvidenceAsync(
        string path,
        OfficeFileConflictPolicy conflictPolicy,
        System.Threading.CancellationToken cancellationToken) {
        var timer = System.Diagnostics.Stopwatch.StartNew();
        string fullPath = ValidateOutputPath(path);
        cancellationToken.ThrowIfCancellationRequested();
        EnsureOutputDirectory(fullPath);

        ThrowIfTextEncodingPreflightFails(cancellationToken);
        PdfArtifactInfo? output = null;
        long bytesWritten = 0L;
        PdfSerializationReport? serialization = null;
        OfficeFileCommit.ConflictPolicy commitPolicy = conflictPolicy switch {
            OfficeFileConflictPolicy.Fail => OfficeFileCommit.ConflictPolicy.FailIfExists,
            OfficeFileConflictPolicy.Replace => OfficeFileCommit.ConflictPolicy.Replace,
            _ => throw new System.ArgumentOutOfRangeException(nameof(conflictPolicy))
        };
        await OfficeFileCommit.WriteAsync(
            fullPath,
            stream => {
                using var hashingStream = new PdfPipelineHashingStream(stream);
                (bytesWritten, int? pageCount, serialization) = WritePdfCore(hashingStream, cancellationToken);
                output = hashingStream.Complete(pageCount);
            },
            commitPolicy,
            cancellationToken: cancellationToken).ConfigureAwait(false);
        timer.Stop();
        PdfPipelineReport pipeline = AppendOutputStep("Save", output, timer.Elapsed,
            sourcePassthrough: serialization?.SourcePassthrough == true);
        return PdfSaveResult.Success(fullPath, bytesWritten, pipeline, serialization);
    }

    /// <summary>
    /// Attempts to asynchronously save the document to <paramref name="path"/> and returns output diagnostics instead of throwing.
    /// </summary>
    internal async System.Threading.Tasks.Task<PdfSaveResult> TrySaveWithEvidenceAsync(string path, System.Threading.CancellationToken cancellationToken = default) {
        string? fullPath = null;
        var timer = System.Diagnostics.Stopwatch.StartNew();
        try {
            fullPath = ValidateOutputPath(path);
            return await SaveWithEvidenceAsync(fullPath, cancellationToken).ConfigureAwait(false);
        } catch (System.OperationCanceledException) {
            throw;
        } catch (Exception ex) {
            timer.Stop();
            PdfPipelineReport pipeline = AppendOutputStep("Save", output: null, timer.Elapsed, ex);
            return PdfSaveResult.Failed(fullPath ?? path, ex, pipeline);
        }
    }

    private byte[] RenderBytesCore(System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_source is not null) {
            return _source.CopyBytes(cancellationToken);
        }

        return PdfWriter.Write(this, _blocks, _options, _title, _author, _subject, _keywords, cancellationToken);
    }

    private (long BytesWritten, int? PageCount, PdfSerializationReport Serialization) RenderToStreamCore(Stream stream, System.Threading.CancellationToken cancellationToken) {
        (long BytesWritten, int? PageCount, PdfSerializationReport Serialization) output = default;
        OfficeStreamWriter.Write(stream, destination => output = WritePdfCore(destination, cancellationToken), cancellationToken);
        return output;
    }

    private async System.Threading.Tasks.Task<(long BytesWritten, int? PageCount, PdfSerializationReport Serialization)> RenderToStreamCoreAsync(
        Stream stream,
        System.Threading.CancellationToken cancellationToken) {
        (long BytesWritten, int? PageCount, PdfSerializationReport Serialization) output = default;
        bool stagedExactArtifact = PdfComplianceValidator.RequiresExactArtifactValidation(_options);
        await OfficeStreamWriter.WriteAsync(
            stream,
            destination => output = WritePdfCore(destination, cancellationToken),
            cancellationToken,
            commitIsNonCancellable: stagedExactArtifact).ConfigureAwait(false);
        return output;
    }

    private (long BytesWritten, PdfArtifactInfo Output, PdfSerializationReport Serialization) RenderToStreamWithEvidence(Stream stream, System.Threading.CancellationToken cancellationToken) {
        using var hashingStream = new PdfPipelineHashingStream(stream);
        (long bytesWritten, int? pageCount, PdfSerializationReport serialization) = RenderToStreamCore(hashingStream, cancellationToken);
        PdfArtifactInfo output = hashingStream.Complete(pageCount);
        return (bytesWritten, output, serialization);
    }

    private async System.Threading.Tasks.Task<(long BytesWritten, PdfArtifactInfo Output, PdfSerializationReport Serialization)> RenderToStreamWithEvidenceAsync(
        Stream stream,
        System.Threading.CancellationToken cancellationToken) {
        using var hashingStream = new PdfPipelineHashingStream(stream);
        (long bytesWritten, int? pageCount, PdfSerializationReport serialization) = await RenderToStreamCoreAsync(hashingStream, cancellationToken).ConfigureAwait(false);
        PdfArtifactInfo output = hashingStream.Complete(pageCount);
        return (bytesWritten, output, serialization);
    }

    private (long BytesWritten, int? PageCount, PdfSerializationReport Serialization) WritePdfCore(
        Stream stream,
        System.Threading.CancellationToken cancellationToken = default) {
        if (_source is not null) {
            _source.CopyTo(stream, cancellationToken);
            int? sourcePageCount = OpenedPageCount;
            return (
                _source.Length,
                sourcePageCount,
                new PdfSerializationReport(
                    sourcePageCount,
                    _source.Length,
                    0L,
                    0L,
                    0L,
                    0L,
                    pageContentSpilled: false,
                    objectBufferSpilled: false,
                    finalArtifactBuffered: false,
                    sourcePassthrough: true));
        }

        long bytesWritten = PdfWriter.Write(
            stream,
            this,
            _blocks,
            _options,
            _title,
            _author,
            _subject,
            _keywords,
            cancellationToken,
            out int pageCount,
            out PdfSerializationReport serializationReport);
        return (bytesWritten, pageCount, serializationReport);
    }

    // The source adapter prepares and validates one fixed-canvas page group at a time.
    internal int WritePreparedPages(Stream destination, IEnumerable<PageBlock> pages,
        Action<int, string> missingDestination, Func<string, string?> resolveMissingDestination, CancellationToken cancellationToken) {
        EnsureGeneratedDocument();
        PdfWriter.Write(destination, this, _blocks, _options, _title, _author, _subject, _keywords, cancellationToken,
            out int pageCount, out _, pages, missingDestination, resolveMissingDestination);
        return pageCount;
    }

    private void ThrowIfTextEncodingPreflightFails(
        System.Threading.CancellationToken cancellationToken = default) {
        if (TryCreateTextEncodingPreflightException(out PdfTextEncodingPreflightException? preflightException, cancellationToken)) {
            throw preflightException!;
        }
    }

    private static readonly string[] PdfExtensions = { ".pdf" };

    internal static string ValidateOutputPath(string path) {
        Guard.NotNull(path, nameof(path));
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        string fullPath;
        try { fullPath = System.IO.Path.GetFullPath(path); } catch (Exception ex) { throw new ArgumentException("Path is invalid.", nameof(path), ex); }

        if (Directory.Exists(fullPath) && (File.GetAttributes(fullPath) & FileAttributes.Directory) == FileAttributes.Directory)
            throw new ArgumentException("Path refers to a directory; a file path is required.", nameof(path));

        var fileName = System.IO.Path.GetFileName(fullPath);
        if (string.IsNullOrEmpty(fileName)) throw new ArgumentException("Path must include a file name.", nameof(path));
        if (fileName.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0)
            throw new ArgumentException("Path contains invalid file name characters.", nameof(path));
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(fullPath, "PDF", PdfExtensions);

        return fullPath;
    }

    private static void EnsureOutputDirectory(string fullPath) {
        var dir = System.IO.Path.GetDirectoryName(fullPath);
        if (string.IsNullOrWhiteSpace(dir)) dir = ".";
        Directory.CreateDirectory(dir);
    }
}
