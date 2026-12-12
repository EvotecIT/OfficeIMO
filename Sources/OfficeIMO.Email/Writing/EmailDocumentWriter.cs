using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

/// <summary>Serializes <see cref="EmailDocument"/> instances into deterministic email artifacts.</summary>
public sealed class EmailDocumentWriter {
    private readonly EmailWriterOptions _options;
    private readonly bool _preservesAppleMailMetadata;

    /// <summary>Creates a writer with the default deterministic policy.</summary>
    public EmailDocumentWriter() : this(new EmailWriterOptions()) { }

    /// <summary>Creates a writer that works on its own validated copy of the options.</summary>
    public EmailDocumentWriter(EmailWriterOptions options) : this(options, preservesAppleMailMetadata: false) { }

    // Only the EMLX envelope writer can account for its out-of-band Apple Mail metadata.
    internal EmailDocumentWriter(EmailWriterOptions options, bool preservesAppleMailMetadata) {
        ArgumentNullException.ThrowIfNull(options);
        _options = EmailWriterOptions.Snapshot(options);
        _preservesAppleMailMetadata = preservesAppleMailMetadata;
    }

    /// <summary>A copy of the settings this writer uses.</summary>
    public EmailWriterOptions Options => _options.Clone();

    /// <summary>Writes an artifact to a file.</summary>
    public EmailWriteResult Write(EmailDocument document, string filePath, EmailFileFormat format = EmailFileFormat.Eml) {
        ArgumentNullException.ThrowIfNull(filePath);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, nameof(_options.FileConflict), filePath);
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        EmailWriteResult? result = null;
        OfficeFileCommit.Write(filePath, stream => result = WritePrepared(preparation, stream), conflict);
        return Completed(result!, Path.GetFullPath(filePath));
    }

    /// <summary>Writes an artifact to a stream without closing it.</summary>
    public EmailWriteResult Write(EmailDocument document, Stream stream, EmailFileFormat format = EmailFileFormat.Eml) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        EmailWriteResult? result = null;
        OfficeStreamWriter.Write(stream, output => result = WritePrepared(preparation, output));
        return Completed(result!);
    }

    /// <summary>Writes an artifact to memory.</summary>
    public byte[] ToBytes(EmailDocument document, EmailFileFormat format = EmailFileFormat.Eml) {
        byte[] data = ToBytes(document, format, out EmailWriteResult result);
        ThrowIfBlocked(result);
        return data;
    }

    /// <summary>Asynchronously writes an artifact to a file.</summary>
    public async Task<EmailWriteResult> WriteAsync(EmailDocument document, string filePath,
        EmailFileFormat format = EmailFileFormat.Eml, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, nameof(_options.FileConflict), filePath);
        cancellationToken.ThrowIfCancellationRequested();
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        using (EmailAttachmentStaging staging = preparation.UsesSourceBytes
                   ? EmailAttachmentStaging.CreateEmpty()
                   : await EmailAttachmentStaging.CreateAsync(
                       document, _options.MaxOutputBytes, cancellationToken, maxDepth: _options.MaxNestedMessageDepth,
                       includeTaskPayload: format != EmailFileFormat.Eml).ConfigureAwait(false))
        using (staging.EnterScope()) {
            EmailWriteResult? result = null;
            await OfficeFileCommit.WriteAsync(filePath,
                async (output, token) => result = await WritePreparedAsync(preparation, output, token)
                    .ConfigureAwait(false),
                conflictPolicy: conflict, cancellationToken: cancellationToken).ConfigureAwait(false);
            return Completed(result!, Path.GetFullPath(filePath));
        }
    }

    /// <summary>Asynchronously writes an artifact to a stream without closing it.</summary>
    public async Task<EmailWriteResult> WriteAsync(EmailDocument document, Stream stream,
        EmailFileFormat format = EmailFileFormat.Eml, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        using (EmailAttachmentStaging staging = preparation.UsesSourceBytes
                   ? EmailAttachmentStaging.CreateEmpty()
                   : await EmailAttachmentStaging.CreateAsync(
                       document, _options.MaxOutputBytes, cancellationToken, maxDepth: _options.MaxNestedMessageDepth,
                       includeTaskPayload: format != EmailFileFormat.Eml).ConfigureAwait(false))
        using (staging.EnterScope()) {
            EmailWriteResult? result = null;
            await OfficeStreamWriter.WriteAsync(stream,
                async (output, token) => result = await WritePreparedAsync(preparation, output, token)
                    .ConfigureAwait(false), cancellationToken).ConfigureAwait(false);
            return Completed(result!);
        }
    }

    /// <summary>
    /// Writes an artifact to memory and returns the same preservation, lifetime, diagnostic, and loss evidence used
    /// by file and stream writes. Attachment sources are fully consumed within this call and are not retained.
    /// </summary>
    public byte[] ToBytes(EmailDocument document, EmailFileFormat format, out EmailWriteResult result) {
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) {
            result = preparation.CreateBlockedResult();
            return Array.Empty<byte>();
        }
#if NET8_0_OR_GREATER
        if (format == EmailFileFormat.Eml && preparation.PreservedSource == null) {
            using var output = new OfficePooledWriteStream();
            result = Completed(WritePrepared(preparation, output));
            return output.ToArray();
        }
#endif
        using (var output = new MemoryStream()) {
            result = Completed(WritePrepared(preparation, output));
            return output.ToArray();
        }
    }

    private EmailWriteResult Completed(EmailWriteResult result, string? path = null) {
        _options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: path,
            completedBytes: result.BytesWritten));
        return result;
    }

    private WritePreparation Prepare(EmailDocument document, EmailFileFormat format) {
        ArgumentNullException.ThrowIfNull(document);
        if (format != EmailFileFormat.Eml && format != EmailFileFormat.OutlookMsg &&
            format != EmailFileFormat.OutlookTemplate && format != EmailFileFormat.Tnef) {
            throw new NotSupportedException("The requested email artifact format cannot be serialized.");
        }

        List<EmailDiagnostic> diagnostics = new List<EmailDiagnostic>();
        bool protectedPassThrough = EmailConversionAnalyzer.CanPassThroughProtectedSource(document, format);
        if ((_options.PreserveRawSource || protectedPassThrough) && document.Format == format && document.RawSource != null) {
            byte[]? baseline = document.RawSourceModelFingerprint;
            if (baseline != null && EmailDocumentStateFingerprint.Matches(document, baseline)) {
                EnsureOutputLimit(document.RawSource.LongLength);
                return new WritePreparation(document, format, diagnostics, document.RawSource);
            }
            MimeSubjectEditSource? subjectSource = MimeSubjectEditSource.FindEligible(document, format, _options);
            if (subjectSource != null) {
                MimeSubjectEdit subjectEdit = subjectSource.CreateEdit(document);
                EnsureOutputLimit(subjectEdit.Length);
                return new WritePreparation(document, format, diagnostics, preservedSource: null, subjectEdit: subjectEdit);
            }
            diagnostics.Add(new EmailDiagnostic(EmailArtifactDiagnosticCodes.PreservedSourceModelChanged,
                "The preserved source was not reused because the email model changed after reading or could not be verified as unchanged.",
                EmailDiagnosticSeverity.Warning));
        }

        EmailConversionReport conversion = EmailConversionAnalyzer.Analyze(document, format, _options, _preservesAppleMailMetadata);
        diagnostics.AddRange(conversion.NativeDiagnostics);
        if (!conversion.CanWrite) {
            return new WritePreparation(document, format, diagnostics, preservedSource: null,
                hasPotentialDataLoss: conversion.HasPotentialDataLoss, canWrite: false);
        }

        EmailOutputPreflight.EnsurePayloadsFit(document, format, _options.MaxOutputBytes);
        return new WritePreparation(document, format, diagnostics, preservedSource: null,
            hasPotentialDataLoss: conversion.HasPotentialDataLoss);
    }

    private EmailWriteResult WritePrepared(WritePreparation preparation, Stream output) {
        using (var bounded = new EmailBoundedWriteStream(output, _options.MaxOutputBytes)) {
            if (preparation.PreservedSource != null) {
                bounded.Write(preparation.PreservedSource, 0, preparation.PreservedSource.Length);
            } else {
                SerializeGenerated(preparation, bounded);
            }
            return preparation.CreateCompletedResult(bounded.BytesWritten);
        }
    }

    private async Task<EmailWriteResult> WritePreparedAsync(WritePreparation preparation, Stream output,
        CancellationToken cancellationToken) {
        if (preparation.PreservedSource != null) {
            using (var bounded = new EmailBoundedWriteStream(output, _options.MaxOutputBytes)) {
                await bounded.WriteAsync(preparation.PreservedSource, 0, preparation.PreservedSource.Length,
                    cancellationToken).ConfigureAwait(false);
                return preparation.CreateCompletedResult(bounded.BytesWritten);
            }
        }

        long bytesWritten = await EmailAsyncWritePipeline.RunAsync(output, _options.MaxOutputBytes,
            producer => SerializeGenerated(preparation, producer), cancellationToken).ConfigureAwait(false);
        return preparation.CreateCompletedResult(bytesWritten);
    }

    private void SerializeGenerated(WritePreparation preparation, Stream output) {
        if (preparation.SubjectEdit != null) {
            preparation.SubjectEdit.WriteTo(output);
            return;
        }
        if (preparation.Format == EmailFileFormat.Eml) {
            MimeWriter.Write(output, preparation.Document, _options, preparation.Diagnostics);
            return;
        }
        if (preparation.Format == EmailFileFormat.Tnef) {
            TnefWriter.Write(output, preparation.Document, _options, preparation.Diagnostics);
            return;
        }
        if (preparation.Format == EmailFileFormat.OutlookMsg ||
            preparation.Format == EmailFileFormat.OutlookTemplate) {
            MsgWriter.Write(output, preparation.Document, _options, preparation.Diagnostics,
                preparation.Format == EmailFileFormat.OutlookTemplate);
            return;
        }
        throw new NotSupportedException();
    }

    private void EnsureOutputLimit(long length) {
        if (length > _options.MaxOutputBytes) {
            throw new EmailLimitExceededException(nameof(EmailWriterOptions.MaxOutputBytes), length, _options.MaxOutputBytes);
        }
    }

    /// <summary>Analyzes known fidelity implications without producing output.</summary>
    public EmailConversionReport AnalyzeConversion(EmailDocument document,
        EmailFileFormat format = EmailFileFormat.Eml) {
        if (format != EmailFileFormat.Eml && format != EmailFileFormat.OutlookMsg &&
            format != EmailFileFormat.OutlookTemplate && format != EmailFileFormat.Tnef) {
            throw new NotSupportedException("The requested email artifact format cannot be serialized.");
        }
        return EmailConversionAnalyzer.Analyze(document, format, _options, _preservesAppleMailMetadata);
    }

    private static void ThrowIfBlocked(EmailWriteResult result) {
        if (!result.HasErrors) return;
        EmailDiagnostic diagnostic = result.Diagnostics.First(item => item.Severity == EmailDiagnosticSeverity.Error);
        throw new InvalidDataException(string.Concat("The email artifact could not be serialized: ",
            diagnostic.Code, ": ", diagnostic.Message));
    }

    private sealed class WritePreparation {
        internal WritePreparation(EmailDocument document, EmailFileFormat format,
            List<EmailDiagnostic> diagnostics, byte[]? preservedSource,
            bool hasPotentialDataLoss = false, bool canWrite = true, MimeSubjectEdit? subjectEdit = null) {
            Document = document;
            Format = format;
            Diagnostics = diagnostics;
            PreservedSource = preservedSource;
            SubjectEdit = subjectEdit;
            HasPotentialDataLoss = hasPotentialDataLoss;
            CanWrite = canWrite;
        }

        internal EmailDocument Document { get; }
        internal EmailFileFormat Format { get; }
        internal List<EmailDiagnostic> Diagnostics { get; }
        internal byte[]? PreservedSource { get; }
        internal MimeSubjectEdit? SubjectEdit { get; }
        internal bool UsesSourceBytes => PreservedSource != null || SubjectEdit != null;
        internal bool HasPotentialDataLoss { get; }
        internal bool CanWrite { get; }

        internal EmailWriteResult CreateBlockedResult() => new EmailWriteResult(
            0, Document.Format, Format, Diagnostics.AsReadOnly(), EmailArtifactSourceSelection.None,
            HasPotentialDataLoss ? EmailConversionLossDisposition.Blocked : EmailConversionLossDisposition.None,
            EmailAttachmentContentLifetime.NotAccessed);

        internal EmailWriteResult CreateCompletedResult(long bytesWritten) {
            bool hasCompletedDataLoss = HasPotentialDataLoss || Diagnostics.Any(item =>
                item.DataLossRisk != EmailDataLossRisk.None ||
                item.Severity == EmailDiagnosticSeverity.Error);
            EmailArtifactSourceSelection sourceSelection = EmailArtifactSourceSelection.Regenerated;
            if (PreservedSource != null) sourceSelection = EmailArtifactSourceSelection.PreservedSource;
            else if (SubjectEdit != null) sourceSelection = EmailArtifactSourceSelection.PreservedSourceWithSubjectEdit;
            return new EmailWriteResult(
                bytesWritten, Document.Format, Format, Diagnostics.AsReadOnly(),
                sourceSelection,
                hasCompletedDataLoss
                    ? EmailConversionLossDisposition.Accepted
                    : EmailConversionLossDisposition.None,
                UsesSourceBytes
                    ? EmailAttachmentContentLifetime.NotAccessed
                    : EmailAttachmentContentLifetime.OperationScoped);
        }
    }
}
