using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Saves selected messages as one mbox file through the OfficeIMO.Email mbox writer into a same-directory temporary file,
    /// then commits the completed mailbox. The source store is never modified.
    /// </summary>
    /// <exception cref="OfficeConversionException">No selected message could be written, or one lost content while
    /// <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>. The destination is unchanged.</exception>
    /// <exception cref="OfficeLimitExceededException">The mailbox exceeds <see cref="OfficeOutputOptions.MaxOutputBytes"/>. The destination is unchanged.</exception>
    /// <exception cref="IOException">The destination exists and <see cref="OfficeOutputOptions.FileConflict"/> is Fail, or it cannot be written.</exception>
    public EmailStoreMboxExportReport SaveAsMbox(string destinationPath,
        EmailStoreMboxExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationPath);
        ThrowIfDisposed();
        EmailStoreMboxExportOptions effective = EmailStoreMboxExportOptions.Snapshot(options);
        return SaveAsMbox(destinationPath, effective, new EmailStoreExportBudget(effective.MaxOutputBytes),
            throwOnFailure: true, cancellationToken);
    }

    // throwOnFailure is false for one folder of a mailbox conversion, which decides about loss and failure once, over all folders.

    private EmailStoreMboxExportReport SaveAsMbox(string destinationPath, EmailStoreMboxExportOptions effective,
        EmailStoreExportBudget budget, bool throwOnFailure, CancellationToken cancellationToken, Action<int>? reportItem = null) {
        string destination = Path.GetFullPath(destinationPath);
        ThrowIfStoreSourceDestination(destination, "Mbox export");
        if (throwOnFailure) OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), destination);
        string directory = Path.GetDirectoryName(destination) ?? Path.GetFullPath(".");
        Directory.CreateDirectory(directory);
        var reportDiagnostics = new List<EmailStoreDiagnostic>();
        if (File.Exists(destination) && effective.FileConflict == OfficeFileConflictPolicy.Fail) {
            reportDiagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_DESTINATION_EXISTS",
                "The destination mailbox already exists and FileConflict is Fail.",
                OfficeDiagnosticSeverity.Error,
                destination));
            return new EmailStoreMboxExportReport(
                null, false, Array.Empty<EmailStoreMboxExportEntry>(),
                Diagnostics.Concat(reportDiagnostics).ToArray());
        }

        string temporary = OfficeFileCommit.CreateTemporaryPath(destination);
        var entries = new List<EmailStoreMboxExportEntry>();
        bool truncated = false;
        bool commit = false;
        string? refusal = null;
        using IDisposable? bulkRead = BeginBulkRead(cancellationToken);
        try {
            using (var output = new FileStream(
                temporary, FileMode.CreateNew, FileAccess.Write, FileShare.Read, 64 * 1024)) {
                var writer = new EmailMailboxWriter(new EmailMailboxSaveOptions {
                    LossPolicy = effective.LossPolicy,
                    MaxOutputBytes = long.MaxValue,
                    MessageOptions = effective.MessageOptions,
                    Variant = effective.Variant
                });
                int attempted = 0;
                foreach (EmailStoreItemReference reference in EnumerateItems(effective.Selection.ToEnumeration(), cancellationToken)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (attempted >= effective.Selection.MaxItems) {
                        truncated = true;
                        break;
                    }
                    attempted++;
                    EmailStoreMboxExportEntry entry = AppendMboxEntry(
                        reference, writer, output, budget, cancellationToken);
                    entries.Add(entry);
                    if (reportItem == null) budget.ReportItem(effective, entries.Count, destination);
                    else reportItem(entries.Count);
                    if (budget.Exceeded) {
                        truncated = true;
                        break;
                    }
                    if (!entry.Succeeded && !effective.ContinueOnError) break;
                }
                output.Flush();
            }
            // A source that changed during the export throws here, before anything is published.
            bulkRead?.Dispose();
            if (throwOnFailure) budget.ThrowIfExceeded();

            IReadOnlyList<EmailStoreDiagnostic> candidateDiagnostics =
                Diagnostics.Concat(reportDiagnostics).ToArray();
            var candidateReport = new EmailStoreMboxExportReport(
                destination, truncated, entries, candidateDiagnostics);
            if (throwOnFailure && effective.LossPolicy == OfficeLossPolicy.Fail && candidateReport.HasLoss) {
                refusal = EmailStoreFidelityProjection.BlockedMessage("Mbox export",
                    candidateDiagnostics.Concat(entries.SelectMany(static entry => entry.Diagnostics)));
                reportDiagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_MBOX_STRICT_REJECTED",
                    "The staged mailbox reported fidelity loss and was not committed because LossPolicy is Fail.",
                    OfficeDiagnosticSeverity.Error,
                    destination));
            } else if (entries.Count == 0 || entries.Any(item => item.Succeeded)) {
                OfficeFileCommit.CommitTemporaryFile(temporary, destination,
                    OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict)));
                commit = true;
                budget.ReportCompleted(effective, entries.Count, destination);
            } else {
                refusal = EmailStoreFidelityProjection.NothingWrittenMessage(entries.SelectMany(static entry => entry.Diagnostics));
                reportDiagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_EXPORT_NO_ITEMS_WRITTEN",
                    "Every selected item failed, so no mailbox was committed.",
                    OfficeDiagnosticSeverity.Error,
                    destination));
            }
        } catch (Exception exception) when (
            !throwOnFailure && (exception is IOException || exception is UnauthorizedAccessException)) {
            reportDiagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_COMMIT_FAILED",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                destination));
        } finally {
            if (!commit && File.Exists(temporary)) {
                try {
                    File.Delete(temporary);
                } catch (Exception exception) when (
                    exception is IOException || exception is UnauthorizedAccessException) {
                    reportDiagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_EXPORT_TEMP_CLEANUP_FAILED",
                        exception.Message,
                        OfficeDiagnosticSeverity.Warning,
                        temporary));
                }
            }
        }

        var report = new EmailStoreMboxExportReport(
            commit ? destination : null,
            truncated,
            entries,
            Diagnostics.Concat(reportDiagnostics).ToArray());
        if (throwOnFailure && refusal != null) throw new OfficeConversionException(refusal, report);
        return report;
    }

    /// <summary>
    /// Saves selected items one file per item through OfficeIMO.Email writers and records preservation diagnostics.
    /// The source store is never modified. Use <see cref="SaveAsMailDirectory(string, EmailStoreNativeDirectoryExportOptions, CancellationToken)"/> for a Maildir or EMLX tree.
    /// </summary>
    /// <remarks>A message that cannot be read or written stays in the report as a failed entry, and the export goes on when
    /// <see cref="EmailStoreOutput.ContinueOnError"/> is set. The source is compared with the opened one before the first and after
    /// the last message. When it changed in between, the report has the error <c>EMAIL_STORE_EXPORT_SOURCE_CHANGED</c> and
    /// <see cref="EmailStoreExportReport.HasErrors"/> is set. The files in the report are then written, but can hold changed
    /// content. Of a PST, OST or NSF only the length and the last write time are compared, after the last message.</remarks>
    /// <exception cref="InvalidDataException">An mbox, OLM or DBX file changed after the session was opened and before the
    /// export started. No message is written.</exception>
    /// <exception cref="OfficeConversionException">A message lost content while <see cref="OfficeOutputOptions.LossPolicy"/> is
    /// <see cref="OfficeLossPolicy.Fail"/>. The messages without loss are written, and the exception carries the report.</exception>
    /// <exception cref="OfficeLimitExceededException">The messages exceed <see cref="OfficeOutputOptions.MaxOutputBytes"/>. The
    /// messages before the limit are written.</exception>
    public EmailStoreExportReport SaveAsMessages(string destinationDirectory,
        EmailStoreExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        ThrowIfDisposed();
        EmailStoreExportOptions effective = EmailStoreExportOptions.Snapshot(options);
        string root = Path.GetFullPath(destinationDirectory);
        ThrowIfStoreSourceDestination(root, "Directory export");
        Directory.CreateDirectory(root);
        var writer = new EmailDocumentWriter(effective.MessageOptions);
        var budget = new EmailStoreExportBudget(effective.MaxOutputBytes);
        var entries = new List<EmailStoreExportEntry>();
        var exportDiagnostics = new List<EmailStoreDiagnostic>();
        var paths = new EmailStoreExportPathBuilder(root, Folders, effective.Output.PreserveFolderHierarchy);
        bool truncated = false;
        int attempted = 0;
        bool keepsManifest = CanWriteManifest(effective.Output.WriteManifest, root,
            MailboxDirectoryStoreSessionBackend.ExportManifestName, effective.FileConflict);
        using IDisposable? bulkRead = BeginBulkRead(cancellationToken);
        foreach (EmailStoreItemReference reference in EnumerateItems(effective.Selection.ToEnumeration(), cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (attempted >= effective.Selection.MaxItems) {
                truncated = true;
                break;
            }
            attempted++;
            EmailStoreExportEntry entry = ExportItem(reference, effective.Format, keepsManifest,
                OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict)), effective.LossPolicy, writer, budget, paths, cancellationToken);
            entries.Add(entry);
            budget.ReportItem(effective, entries.Count, root);
            if (budget.Exceeded) {
                truncated = true;
                break;
            }
            if (!entry.Succeeded && !effective.Output.ContinueOnError) break;
        }
        EndDirectoryExport(bulkRead, root, exportDiagnostics);

        string? manifestPath = null;
        if (effective.Output.WriteManifest) {
            string candidate = Path.Combine(root, MailboxDirectoryStoreSessionBackend.ExportManifestName);
            if (File.Exists(candidate) && effective.FileConflict == OfficeFileConflictPolicy.Fail) {
                exportDiagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_EXPORT_MANIFEST_EXISTS",
                    "The export manifest already exists and FileConflict is Fail.",
                    OfficeDiagnosticSeverity.Warning,
                    candidate));
            } else {
                try {
                    WriteExportManifest(candidate, root, entries, effective.FileConflict == OfficeFileConflictPolicy.Replace);
                    manifestPath = candidate;
                    WriteFolderManifest(root, paths, includeSearchFolders: true, effective.FileConflict, exportDiagnostics);
                } catch (Exception exception) when (
                    exception is IOException || exception is UnauthorizedAccessException) {
                    exportDiagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_EXPORT_MANIFEST_FAILED",
                        exception.Message,
                        OfficeDiagnosticSeverity.Error,
                        candidate));
                }
            }
        }

        AddRenamedFolderDiagnostics(paths, exportDiagnostics);
        budget.ThrowIfExceeded();
        budget.ReportCompleted(effective, entries.Count, root);
        return AcceptDirectoryExport(new EmailStoreExportReport(
            root,
            truncated,
            manifestPath,
            entries,
            Diagnostics.Concat(exportDiagnostics).ToArray()), effective.LossPolicy);
    }

    /// <summary>
    /// Compares the source again after the last message. The files are already in place then, so a change is an error of the
    /// report, which lists them, and not an exception that would hide them.
    /// </summary>
    private void EndDirectoryExport(IDisposable? bulkRead, string root, List<EmailStoreDiagnostic> diagnostics) {
        try {
            bulkRead?.Dispose();
            ValidateSourceReadInPlace();
        } catch (Exception exception) when (exception is InvalidDataException || exception is IOException ||
                                             exception is UnauthorizedAccessException) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_SOURCE_CHANGED",
                "The source changed during the export, so the written files can hold content that was not in it when it was opened. " +
                "Open it again and repeat the export. " + exception.Message,
                OfficeDiagnosticSeverity.Error, root));
        }
    }

    /// <summary>Returns the report, or throws it when the caller asked for a loss to be an error.</summary>
    private static EmailStoreExportReport AcceptDirectoryExport(EmailStoreExportReport report, OfficeLossPolicy lossPolicy) {
        if (lossPolicy != OfficeLossPolicy.Fail || !report.HasLoss) return report;
        throw new OfficeConversionException(EmailStoreFidelityProjection.IncompleteMessage(report.SucceededCount, report.Entries.Count,
            report.Entries.SelectMany(static entry => entry.Diagnostics).Concat(report.NativeDiagnostics)), report);
    }

    private void ThrowIfStoreSourceDestination(string destinationPath, string operation) {
        if (_backend is MailboxDirectoryStoreSessionBackend sourceDirectory &&
            EmailStorePathIdentity.IsSameOrDescendant(destinationPath, sourceDirectory.RootPath)) {
            throw new InvalidOperationException(string.Concat(
                operation, " cannot write into its mailbox-directory source tree."));
        }
        if (_stream is FileStream sourceFile &&
            EmailStorePathIdentity.IsSameOrDescendant(destinationPath, sourceFile.Name)) {
            throw new InvalidOperationException(string.Concat(
                operation, " cannot replace its read-only source store."));
        }
    }

    private EmailStoreExportEntry ExportItem(EmailStoreItemReference reference,
        EmailFileFormat format, bool writesManifest, OfficeFileCommit.ConflictPolicy conflict, OfficeLossPolicy lossPolicy, EmailDocumentWriter writer,
        EmailStoreExportBudget budget, EmailStoreExportPathBuilder paths, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailStoreDiagnostic>();
        string? destinationPath = null;
        long bytesWritten = 0;
        string? temporaryPath = null;
        DateTimeOffset? receivedAt = null;
        try {
            EmailStoreItem item = ReadItem(reference, cancellationToken);
            AddContentAvailabilityDiagnostic(item, "export-messages", diagnostics);
            receivedAt = item.Document.ReceivedDate;
            AddReceivedDateExportDiagnostic(item.Document, format, writesManifest,
                reference.Id.Value, diagnostics);
            string path = paths.GetItemPath(reference, item.Document.Subject, format);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            if (File.Exists(path) && conflict == OfficeFileCommit.ConflictPolicy.FailIfExists) {
                diagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_EXPORT_DESTINATION_EXISTS",
                    "The destination artifact already exists and FileConflict is Fail.",
                    OfficeDiagnosticSeverity.Error,
                    path));
                return new EmailStoreExportEntry(reference, null, 0, diagnostics);
            }

            temporaryPath = OfficeFileCommit.CreateStagingPath(path);
            EmailSaveReport result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = writer.Write(item.Document, stream, format);
                stream.Flush();
            }
            foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics) {
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id.Value));
            }
            if (!result.HasErrors && !RefusesLoss(lossPolicy, reference.Id.Value, diagnostics)) {
                budget.EnsureFits(result.BytesWritten);
                OfficeFileCommit.CommitTemporaryFile(temporaryPath, path, conflict);
                temporaryPath = null;
                destinationPath = path;
                bytesWritten = result.BytesWritten;
                budget.Add(bytesWritten);
            }
        } catch (Exception exception) when (
            exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } ||
            exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_LIMIT",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id.Value)));
        } catch (Exception exception) when (
            exception is InvalidDataException ||
            exception is NotSupportedException ||
            exception is IOException ||
            exception is UnauthorizedAccessException) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_FAILED",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id.Value)));
        } finally {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
        return new EmailStoreExportEntry(reference, destinationPath, bytesWritten, diagnostics, receivedAt: receivedAt);
    }

    private EmailStoreMboxExportEntry AppendMboxEntry(EmailStoreItemReference reference,
        EmailMailboxWriter writer, Stream output, EmailStoreExportBudget budget, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailStoreDiagnostic>();
        long bytesWritten = 0;
        long initialLength = output.Length;
        try {
            EmailStoreItem item = ReadItem(reference, cancellationToken);
            AddContentAvailabilityDiagnostic(item, "export-mbox", diagnostics);
            // mbox has no preservation manifest; a received time the Received header does not carry
            // travels in its own header instead.
            MboxReceivedTime.WriteToHeaders(item.Document);
            MboxStatusFlags.WriteToHeaders(item.Document);
            EmailMailboxEntry mailboxEntry = CreateMboxEntry(item.Document);
            EmailSaveReport result = writer.AppendEntries(
                new[] { mailboxEntry }, output, cancellationToken);
            foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics) {
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id.Value));
            }
            if (!result.HasErrors) {
                budget.EnsureFits(result.BytesWritten);
                bytesWritten = result.BytesWritten;
                budget.Add(bytesWritten);
            } else {
                RollBackMboxEntry(output, initialLength);
            }
        } catch (Exception exception) when (
            exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } ||
            exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            RollBackMboxEntry(output, initialLength);
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_LIMIT",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id.Value)));
        } catch (Exception exception) when (
            exception is InvalidDataException ||
            exception is NotSupportedException ||
            exception is IOException ||
            exception is UnauthorizedAccessException) {
            RollBackMboxEntry(output, initialLength);
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_FAILED",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id.Value)));
        }
        return new EmailStoreMboxExportEntry(reference, bytesWritten, diagnostics);
    }

    internal static EmailMailboxEntry CreateMboxEntry(EmailDocument document) => new EmailMailboxEntry(document) {
        EnvelopeSender = GetMboxEnvelopeSender(document),
        EnvelopeDate = GetMboxEnvelopeDate(document),
        RawFromLine = GetMboxRawFromLine(document)
    };

    private static string? GetMboxEnvelopeSender(EmailDocument document) {
        if (document.Properties.TryGetValue("Mbox:EnvelopeSender", out object? value) &&
            value is string sender && !string.IsNullOrWhiteSpace(sender)) {
            return sender;
        }
        return document.From?.Address;
    }

    private static DateTimeOffset? GetMboxEnvelopeDate(EmailDocument document) {
        if (document.Properties.TryGetValue("Mbox:EnvelopeDate", out object? value) &&
            value is DateTimeOffset date) {
            return date;
        }
        return document.Date;
    }

    private static string? GetMboxRawFromLine(EmailDocument document) {
        if (document.Properties.TryGetValue("Mbox:RawFromLine", out object? value) &&
            value is string rawFromLine) {
            return rawFromLine;
        }
        return null;
    }

    private static void RollBackMboxEntry(Stream output, long initialLength) {
        if (!output.CanSeek) return;
        output.SetLength(initialLength);
        output.Position = initialLength;
    }

    internal static EmailStoreDiagnostic ConvertDiagnostic(EmailDiagnostic diagnostic, string itemId) =>
        new EmailStoreDiagnostic(
            diagnostic.Code,
            diagnostic.Message,
            diagnostic.Severity == OfficeDiagnosticSeverity.Error
                ? OfficeDiagnosticSeverity.Error
                : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                    ? OfficeDiagnosticSeverity.Information
                    : OfficeDiagnosticSeverity.Warning,
            diagnostic.Location == null
                ? string.Concat("item/", itemId)
                : string.Concat("item/", itemId, "/", diagnostic.Location),
            diagnostic.Operation, diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue,
            diagnostic.MaximumValue, diagnostic.Disposition, ResolveDataLossRisk(diagnostic),
            diagnostic.SuggestedAction, diagnostic.IsRetryable);

    private static EmailDataLossRisk ResolveDataLossRisk(EmailDiagnostic diagnostic) {
        if (diagnostic.DataLossRisk != EmailDataLossRisk.None) return diagnostic.DataLossRisk;
        return diagnostic.LossKind switch {
            OfficeConversionLossKind.None => EmailDataLossRisk.None,
            OfficeConversionLossKind.Approximation => EmailDataLossRisk.Possible,
            OfficeConversionLossKind.Unassessed => EmailDataLossRisk.Unknown,
            _ => EmailDataLossRisk.Confirmed
        };
    }

    /// <summary>
    /// Whether the export can leave its manifest beside the messages. Asked before the first message is written, so one
    /// whose state only the manifest can hold is treated as a loss when an existing manifest has to stay.
    /// </summary>
    private static bool CanWriteManifest(bool requested, string root, string name, OfficeFileConflictPolicy conflict) =>
        requested && (conflict != OfficeFileConflictPolicy.Fail || !File.Exists(Path.Combine(root, name)));

    private static void WriteExportManifest(string path, string root,
        IEnumerable<EmailStoreExportEntry> entries, bool overwriteExisting) {
        string temporaryPath = OfficeFileCommit.CreateStagingPath(path);
        try {
            OfficeFileCommit.EnsureTargetDirectory(path);
            using (var stream = new FileStream(
                temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
            using (var writer = new StreamWriter(stream,
                new UTF8Encoding(encoderShouldEmitUTF8Identifier: false))) {
                writer.WriteLine("ItemId\tFolderId\tAssociated\tRecovered\tSucceeded\tBytes\tRelativePath\tMaildirFlags\tDiagnosticCount\tReceivedAtUtc");
                foreach (EmailStoreExportEntry entry in entries) {
                    string relativePath = entry.DestinationPath == null
                        ? string.Empty
                        : GetRelativePath(root, entry.DestinationPath);
                    writer.Write(EscapeManifest(entry.Reference.Id.Value));
                    writer.Write('\t');
                    writer.Write(EscapeManifest(entry.Reference.FolderId.Value));
                    writer.Write('\t');
                    writer.Write(entry.Reference.IsAssociated ? "true" : "false");
                    writer.Write('\t');
                    writer.Write(entry.Reference.IsOrphaned ? "true" : "false");
                    writer.Write('\t');
                    writer.Write(entry.Succeeded ? "true" : "false");
                    writer.Write('\t');
                    writer.Write(entry.BytesWritten.ToString(CultureInfo.InvariantCulture));
                    writer.Write('\t');
                    writer.Write(EscapeManifest(relativePath));
                    writer.Write('\t');
                    writer.Write(EscapeManifest(entry.MaildirFlags ?? string.Empty));
                    writer.Write('\t');
                    writer.Write(entry.Diagnostics.Count.ToString(CultureInfo.InvariantCulture));
                    writer.Write('\t');
                    writer.Write(entry.ReceivedAt?.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture) ?? string.Empty);
                    writer.WriteLine();
                }
            }
            OfficeFileCommit.CommitTemporaryFile(temporaryPath, path,
                overwriteExisting ? OfficeFileCommit.ConflictPolicy.Replace :
                    OfficeFileCommit.ConflictPolicy.FailIfExists);
            temporaryPath = string.Empty;
        } finally {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    /// <summary>
    /// Writes the name and the role of every folder beside the messages, because a directory name can hold neither.
    /// </summary>
    private void WriteFolderManifest(string root, EmailStoreExportPathBuilder paths, bool includeSearchFolders,
        OfficeFileConflictPolicy conflict, List<EmailStoreDiagnostic> diagnostics) {
        if (!paths.PreservesHierarchy) return;
        string path = Path.Combine(root, MailboxDirectoryStoreSessionBackend.FolderManifestName);
        if (File.Exists(path) && conflict == OfficeFileConflictPolicy.Fail) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_MANIFEST_EXISTS",
                "The folder manifest already exists and FileConflict is Fail.", OfficeDiagnosticSeverity.Warning, path));
            return;
        }
        string temporaryPath = OfficeFileCommit.CreateStagingPath(path);
        try {
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
            using (var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false))) {
                writer.WriteLine("FolderId\tParentId\tName\tRole\tRoleSource\tRelativePath");
                foreach (EmailStoreFolderInfo folder in Folders) {
                    if (folder.IsSearchFolder && !includeSearchFolders) continue;
                    string folderPath = paths.GetFolderPath(folder.Id.Value);
                    string row = string.Join("\t",
                        MailboxDirectoryStoreSessionBackend.EscapeManifestText(folder.Id.Value),
                        MailboxDirectoryStoreSessionBackend.EscapeManifestText(folder.ParentId?.Value ?? string.Empty),
                        MailboxDirectoryStoreSessionBackend.EscapeManifestText(folder.Name),
                        folder.SpecialFolderKind.ToString(), folder.ClassificationSource.ToString(),
                        GetRelativePath(root, folderPath));
                    // The line break can take one character of the limit.
                    if (row.Length < MailboxDirectoryStoreSessionBackend.MaxManifestRowLength) writer.WriteLine(row);
                    else diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_FOLDER_NOT_IN_MANIFEST",
                        "The name of this folder is too long for the folder manifest, so its original name and role are not kept.",
                        OfficeDiagnosticSeverity.Warning, folderPath, "export-manifest", byteOffset: null, limitName: null,
                        actualValue: null, maximumValue: null, EmailDiagnosticDisposition.Skipped, EmailDataLossRisk.Confirmed,
                        suggestedAction: "Give the folder a shorter name."));
                }
            }
            OfficeFileCommit.CommitTemporaryFile(temporaryPath, path, conflict == OfficeFileConflictPolicy.Replace
                ? OfficeFileCommit.ConflictPolicy.Replace : OfficeFileCommit.ConflictPolicy.FailIfExists);
        } finally {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    /// <param name="paths">Directories of the export.</param>
    /// <param name="diagnostics">Receives one entry for each folder that got another name.</param>
    /// <param name="createsEmptyFolders">Whether folders without messages become directories too.</param>
    private void AddRenamedFolderDiagnostics(EmailStoreExportPathBuilder paths, List<EmailStoreDiagnostic> diagnostics,
        bool createsEmptyFolders = false) {
        if (!paths.PreservesHierarchy) return;
        foreach (EmailStoreFolderInfo folder in Folders) {
            string path = paths.GetFolderPath(folder.Id.Value);
            string segment = Path.GetFileName(path);
            int unique = segment.LastIndexOf("__", StringComparison.Ordinal);
            EmailStoreDiagnostic? rename = EmailStoreExportPathBuilder.DescribeRenamedFolder(
                folder.Name, unique < 0 ? segment : segment.Substring(0, unique), path);
            if (rename != null && (createsEmptyFolders && !folder.IsSearchFolder || Directory.Exists(path))) diagnostics.Add(rename);
        }
    }

    private static string GetRelativePath(string root, string path) =>
        path.Substring(AppendDirectorySeparator(root).Length);

    private static string AppendDirectorySeparator(string path) =>
        path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? path
            : string.Concat(path, Path.DirectorySeparatorChar.ToString());

    private static string EscapeManifest(string value) =>
        value.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');

    // The message writer sees only the content that was read, so what the source lacks has to be added for each message.
    private void AddContentAvailabilityDiagnostic(EmailStoreItem item, string operation,
        List<EmailStoreDiagnostic> diagnostics) {
        if (Format == EmailStoreFormat.Nsf && item.ContentAvailability.IsPotentiallyPartial) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_NSF_ITEM_INCOMPLETE",
                "Some content of this message could not be read from the database, so the result does not have it.",
                OfficeDiagnosticSeverity.Warning, item.Id.Value, operation,
                byteOffset: null, limitName: null, actualValue: null, maximumValue: null,
                EmailDiagnosticDisposition.Observed, EmailDataLossRisk.Confirmed,
                "The other diagnostics of this message say what is missing."));
        }
        if (Format != EmailStoreFormat.Ost) return;

        EmailStoreItemContentAvailability availability = item.ContentAvailability;
        if (availability.IsHeaderOnly == true) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_OST_HEADER_ONLY",
                "Outlook marked this item as header-only. The conversion can include only the contents cached in the OST.",
                OfficeDiagnosticSeverity.Warning, item.Id.Value, operation,
                byteOffset: null, limitName: null, actualValue: null, maximumValue: null,
                EmailDiagnosticDisposition.Observed, EmailDataLossRisk.Confirmed,
                "Download the full item in Outlook and retry with an updated copy of the OST."));
        } else if (availability.IsMarkedForDownload && availability.IndeterminateParts != EmailStoreItemReadParts.None) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_OST_DOWNLOAD_PENDING",
                "Outlook marked this item for download. Completeness of the cached content could not be established.",
                OfficeDiagnosticSeverity.Information, item.Id.Value, operation,
                byteOffset: null, limitName: null, actualValue: null, maximumValue: null,
                EmailDiagnosticDisposition.Observed, EmailDataLossRisk.None,
                "If completeness matters, finish downloading the item in Outlook and retry with an updated copy of the OST."));
        }
    }

    /// <summary>Whether a message stays out of the export because it would lose something the message writer does not see.</summary>
    private static bool RefusesLoss(OfficeLossPolicy lossPolicy, string itemId, List<EmailStoreDiagnostic> diagnostics) {
        if (lossPolicy != OfficeLossPolicy.Fail || !diagnostics.Any(EmailStoreFidelityProjection.HasLoss)) return false;
        diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_LOSS_REFUSED",
            "The message was not written because it would lose content and LossPolicy is Fail. Set LossPolicy to Report to write it and keep the loss in the report.",
            OfficeDiagnosticSeverity.Error, "item/" + itemId));
        return true;
    }

    private static void AddReceivedDateExportDiagnostic(EmailDocument document, EmailFileFormat format,
        bool writeManifest, string itemId, ICollection<EmailStoreDiagnostic> diagnostics,
        bool includeEmlxMetadata = false) {
        if (writeManifest || !document.ReceivedDate.HasValue) return;
        bool hasEmlxMetadata = format == EmailFileFormat.Emlx && includeEmlxMetadata;
        if (hasEmlxMetadata && document.ReceivedDate.Value.UtcDateTime.Ticks % TimeSpan.TicksPerSecond == 0) return;
        if (!hasEmlxMetadata && (format is not (EmailFileFormat.Eml or EmailFileFormat.Emlx) ||
            MimeParser.ReadReceivedDate(document.Headers, new List<EmailDiagnostic>(), "export") != null)) return;
        string code = hasEmlxMetadata
            ? "EMAIL_STORE_EXPORT_RECEIVED_TIME_PRECISION"
            : "EMAIL_STORE_EXPORT_RECEIVED_TIME_OMITTED";
        string message = hasEmlxMetadata
            ? "EMLX metadata stores whole-second received times and the preservation manifest is disabled."
            : "The received time has no MIME Received timestamp and the preservation manifest is disabled.";
        diagnostics.Add(new EmailStoreDiagnostic(code, message,
            OfficeDiagnosticSeverity.Warning, string.Concat("item/", itemId),
            format == EmailFileFormat.Emlx ? "export-emlx" : "export-eml", null,
            null, null, null, hasEmlxMetadata ? EmailDiagnosticDisposition.Observed : EmailDiagnosticDisposition.Skipped,
            EmailDataLossRisk.Possible,
            "Enable the preservation manifest to retain the received time beside the exported artifact."));
    }
}
