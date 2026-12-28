using OfficeIMO.Core.Internal;
using OfficeIMO.Email.Store;
namespace OfficeIMO.Email;

/// <summary>Serializes <see cref="EmailDocument"/> instances into deterministic email artifacts.</summary>
internal sealed class EmailDocumentWriter {
    private readonly EmailSaveOptions _options;
    private readonly bool _preservesAppleMailMetadata;

    /// <summary>Creates a writer with the default deterministic policy.</summary>
    public EmailDocumentWriter() : this(new EmailSaveOptions()) { }

    /// <summary>Creates a writer that works on its own validated copy of the options.</summary>
    public EmailDocumentWriter(EmailSaveOptions options) : this(options, preservesAppleMailMetadata: false) { }

    // Only the EMLX envelope writer can account for its out-of-band Apple Mail metadata.
    internal EmailDocumentWriter(EmailSaveOptions options, bool preservesAppleMailMetadata) {
        ArgumentNullException.ThrowIfNull(options);
        _options = EmailSaveOptions.Snapshot(options);
        _preservesAppleMailMetadata = preservesAppleMailMetadata;
    }

    /// <summary>A copy of the settings this writer uses.</summary>
    public EmailSaveOptions Options => _options.Clone();

    /// <summary>Writes an artifact to a file.</summary>
    public EmailSaveReport Write(EmailDocument document, string path, EmailFileFormat format = EmailFileFormat.Eml) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, nameof(_options.FileConflict), path);
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        EmailSaveReport? result = null;
        OfficeFileCommit.Write(path, stream => result = WritePrepared(preparation, stream), conflict);
        return Completed(result!, Path.GetFullPath(path));
    }

    /// <summary>Writes an artifact to a stream without closing it.</summary>
    public EmailSaveReport Write(EmailDocument document, Stream stream, EmailFileFormat format = EmailFileFormat.Eml) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        EmailSaveReport? result = null;
        OfficeStreamWriter.Write(stream, output => result = WritePrepared(preparation, output));
        return Completed(result!);
    }

    /// <summary>Writes an artifact to memory.</summary>
    public byte[] ToBytes(EmailDocument document, EmailFileFormat format = EmailFileFormat.Eml) {
        return OfficeReportDelivery.Run(_options, (out OfficeConversionReport report) => {
            byte[] data = ToBytes(document, format, out EmailSaveReport result);
            result.ThrowIfFailed("The email artifact could not be serialized");
            report = result;
            return data;
        });
    }

    /// <summary>Asynchronously writes an artifact to a file.</summary>
    public async Task<EmailSaveReport> WriteAsync(EmailDocument document, string path,
        EmailFileFormat format = EmailFileFormat.Eml, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, nameof(_options.FileConflict), path);
        cancellationToken.ThrowIfCancellationRequested();
        WritePreparation preparation = Prepare(document, format);
        if (!preparation.CanWrite) return preparation.CreateBlockedResult();
        using (EmailAttachmentStaging staging = preparation.UsesSourceBytes
                   ? EmailAttachmentStaging.CreateEmpty()
                   : await EmailAttachmentStaging.CreateAsync(
                       document, _options.MaxOutputBytes, cancellationToken, maxDepth: _options.MaxNestedMessageDepth,
                       includeTaskPayload: format != EmailFileFormat.Eml).ConfigureAwait(false))
        using (staging.EnterScope()) {
            EmailSaveReport? result = null;
            await OfficeFileCommit.WriteAsync(path,
                async (output, token) => result = await WritePreparedAsync(preparation, output, token)
                    .ConfigureAwait(false),
                conflictPolicy: conflict, cancellationToken: cancellationToken).ConfigureAwait(false);
            return Completed(result!, Path.GetFullPath(path));
        }
    }

    /// <summary>Asynchronously writes an artifact to a stream without closing it.</summary>
    public async Task<EmailSaveReport> WriteAsync(EmailDocument document, Stream stream,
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
            EmailSaveReport? result = null;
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
    internal byte[] ToBytes(EmailDocument document, EmailFileFormat format, out EmailSaveReport result) {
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
        using (var output = new EmailBoundedMemoryStream(_options.MaxOutputBytes)) {
            result = Completed(WritePrepared(preparation, output));
            return output.ToOwnedArray();
        }
    }

    private EmailSaveReport Completed(EmailSaveReport result, string? path = null) {
        if (result.HasErrors) return result.At(path);
        _options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: path,
            completedBytes: result.BytesWritten));
        return result.At(path);
    }

    private WritePreparation Prepare(EmailDocument document, EmailFileFormat format) {
        ArgumentNullException.ThrowIfNull(document);
        if (format != EmailFileFormat.Eml && format != EmailFileFormat.OutlookMsg &&
            format != EmailFileFormat.OutlookTemplate && format != EmailFileFormat.Tnef) {
            throw new NotSupportedException("The requested email artifact format cannot be serialized.");
        }

        List<EmailDiagnostic> diagnostics = new List<EmailDiagnostic>();
        byte[]? storedSource = format == EmailFileFormat.Eml && !_options.IgnoresSource ? document.StoredSource : null;
        byte[]? reusableSource = storedSource == null ? EmailConversionAnalyzer.FindReusableSource(document, format, _options) : null;
        if (reusableSource != null) {
            EnsureOutputLimit(reusableSource.LongLength);
            return PrepareCopy(reusableSource, null);
        }
        if (storedSource == null && !_options.IgnoresSource && _options.PreserveRawSource && document.Format == format && document.RawSource != null) {
            MimeSubjectEditSource? subjectSource = MimeSubjectEditSource.FindEligible(document, format, _options);
            if (subjectSource != null) {
                MimeSubjectEdit subjectEdit = subjectSource.CreateEdit(document);
                EnsureOutputLimit(subjectEdit.Length);
                return PrepareCopy(null, subjectEdit);
            }
            diagnostics.Add(new EmailDiagnostic(EmailDiagnosticCodes.PreservedSourceModelChanged,
                "The preserved source was not reused because the email model changed after reading or could not be verified as unchanged.",
                OfficeDiagnosticSeverity.Warning));
        }

        EmailConversionReport conversion = EmailConversionAnalyzer.Analyze(document, format, _options, _preservesAppleMailMetadata);
        diagnostics.AddRange(conversion.NativeDiagnostics);
        if (!conversion.CanWrite) {
            return new WritePreparation(document, format, diagnostics, preservedSource: null,
                hasPotentialDataLoss: conversion.HasLoss, canWrite: false);
        }

        if (storedSource != null) EnsureOutputLimit(storedSource.LongLength);
        else EmailOutputPreflight.EnsurePayloadsFit(document, format, _options.MaxOutputBytes);
        return new WritePreparation(document, format, diagnostics, storedSource,
            hasPotentialDataLoss: conversion.HasLoss);

        WritePreparation PrepareCopy(byte[]? source, MimeSubjectEdit? subjectEdit) {
            EmailDiagnostic? flags = EmailConversionAnalyzer.AnalyzeCopiedFlags(document, format, _options, _preservesAppleMailMetadata);
            if (flags != null) diagnostics.Add(flags);
            return new WritePreparation(document, format, diagnostics, source, hasPotentialDataLoss: flags != null,
                canWrite: flags?.Severity != OfficeDiagnosticSeverity.Error, subjectEdit: subjectEdit);
        }
    }

    private EmailSaveReport WritePrepared(WritePreparation preparation, Stream output) {
        using (var bounded = new EmailBoundedWriteStream(output, _options.MaxOutputBytes)) {
            if (preparation.PreservedSource != null) {
                bounded.Write(preparation.PreservedSource, 0, preparation.PreservedSource.Length);
            } else {
                SerializeGenerated(preparation, bounded);
            }
            return preparation.CreateCompletedResult(bounded.BytesWritten);
        }
    }

    private async Task<EmailSaveReport> WritePreparedAsync(WritePreparation preparation, Stream output,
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
            // A store export wrote the state it keeps already, and Apple Mail has it in the trailer.
            EmailDocument document = preparation.Document;
            MimeWriter.Write(output, document, _options, preparation.Diagnostics, _preservesAppleMailMetadata ||
                document.MailboxStateHeldByTarget != null ? null : MboxStatusFlags.GetHeadersWithState(document));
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
            throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes), length, _options.MaxOutputBytes);
        }
    }

    /// <summary>Analyzes known fidelity implications without producing output.</summary>
    public EmailConversionReport AnalyzeConversion(EmailDocument document,
        EmailFileFormat format = EmailFileFormat.Eml) {
        // The EMLX envelope wraps an EML message, so the message decides what is kept.
        if (format == EmailFileFormat.Emlx) {
            return EmailConversionAnalyzer.Analyze(document, EmailFileFormat.Eml, _options, preservesAppleMailMetadata: true);
        }
        if (format != EmailFileFormat.Eml && format != EmailFileFormat.OutlookMsg &&
            format != EmailFileFormat.OutlookTemplate && format != EmailFileFormat.Tnef) {
            throw new NotSupportedException("The requested email artifact format cannot be serialized.");
        }
        return EmailConversionAnalyzer.Analyze(document, format, _options, _preservesAppleMailMetadata);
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

        internal EmailSaveReport CreateBlockedResult() => new EmailSaveReport(
            0, Document.Format, Format, Diagnostics.AsReadOnly(), EmailArtifactSourceSelection.None,
            HasPotentialDataLoss ? EmailConversionLossDisposition.Blocked : EmailConversionLossDisposition.None,
            EmailAttachmentContentLifetime.NotAccessed);

        internal EmailSaveReport CreateCompletedResult(long bytesWritten) {
            bool hasCompletedDataLoss = HasPotentialDataLoss || Diagnostics.Any(item =>
                item.HasEstablishedLoss ||
                item.Severity == OfficeDiagnosticSeverity.Error);
            EmailArtifactSourceSelection sourceSelection = EmailArtifactSourceSelection.Regenerated;
            if (PreservedSource != null) sourceSelection = EmailArtifactSourceSelection.PreservedSource;
            else if (SubjectEdit != null) sourceSelection = EmailArtifactSourceSelection.PreservedSourceWithSubjectEdit;
            return new EmailSaveReport(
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
