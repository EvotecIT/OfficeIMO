using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Streams selected messages through the OfficeIMO.Email mbox writer into a same-directory temporary file,
    /// then commits the completed mailbox. The source store is never modified.
    /// </summary>
    public EmailStoreMboxExportReport ExportToMbox(string destinationPath,
        EmailStoreMboxExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationPath);
        ThrowIfDisposed();
        EmailStoreMboxExportOptions effective = options ?? new EmailStoreMboxExportOptions();
        string destination = Path.GetFullPath(destinationPath);
        ThrowIfStoreSourceDestination(destination, "Mbox export");
        string directory = Path.GetDirectoryName(destination) ?? Path.GetFullPath(".");
        Directory.CreateDirectory(directory);
        var reportDiagnostics = new List<EmailStoreDiagnostic>();
        if (File.Exists(destination) && !effective.OverwriteExisting) {
            reportDiagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_DESTINATION_EXISTS",
                "The destination mailbox already exists and overwriteExisting is false.",
                EmailStoreDiagnosticSeverity.Error,
                destination));
            return new EmailStoreMboxExportReport(
                null, false, Array.Empty<EmailStoreMboxExportEntry>(),
                Diagnostics.Concat(reportDiagnostics).ToArray());
        }

        string temporary = OfficeFileCommit.CreateTemporaryPath(destination);
        var entries = new List<EmailStoreMboxExportEntry>();
        bool truncated = false;
        bool commit = false;
        try {
            using (var output = new FileStream(
                temporary, FileMode.CreateNew, FileAccess.Write, FileShare.Read, 64 * 1024)) {
                var writer = new EmailMailboxWriter(effective.WriterOptions);
                int enumerationLimit = effective.MaxItems == int.MaxValue
                    ? int.MaxValue
                    : effective.MaxItems + 1;
                var enumeration = new EmailStoreEnumerationOptions(
                    effective.FolderId,
                    effective.IncludeDescendants,
                    effective.IncludeAssociatedItems,
                    effective.IncludeOrphanedItems,
                    enumerationLimit);
                int attempted = 0;
                foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (attempted >= effective.MaxItems) {
                        truncated = true;
                        break;
                    }
                    attempted++;
                    EmailStoreMboxExportEntry entry = AppendMboxEntry(
                        reference, writer, output, cancellationToken);
                    entries.Add(entry);
                    if (!entry.Succeeded && !effective.ContinueOnError) break;
                }
                output.Flush();
            }

            IReadOnlyList<EmailStoreDiagnostic> candidateDiagnostics =
                Diagnostics.Concat(reportDiagnostics).ToArray();
            var candidateReport = new EmailStoreMboxExportReport(
                destination, truncated, entries, candidateDiagnostics);
            if (effective.FidelityPolicy == EmailStoreMboxExportFidelityPolicy.FailOnLoss &&
                candidateReport.HasLoss) {
                reportDiagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_MBOX_STRICT_REJECTED",
                    "The staged mailbox reported fidelity loss and was not committed under the selected strict policy.",
                    EmailStoreDiagnosticSeverity.Error,
                    destination));
            } else if (entries.Count == 0 || entries.Any(item => item.Succeeded)) {
                CommitExportFile(temporary, destination, effective.OverwriteExisting);
                commit = true;
            } else {
                reportDiagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_EXPORT_NO_ITEMS_WRITTEN",
                    "Every selected item failed, so no mailbox was committed.",
                    EmailStoreDiagnosticSeverity.Error,
                    destination));
            }
        } catch (Exception exception) when (
            exception is IOException || exception is UnauthorizedAccessException) {
            reportDiagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_COMMIT_FAILED",
                exception.Message,
                EmailStoreDiagnosticSeverity.Error,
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
                        EmailStoreDiagnosticSeverity.Warning,
                        temporary));
                }
            }
        }

        return new EmailStoreMboxExportReport(
            commit ? destination : null,
            truncated,
            entries,
            Diagnostics.Concat(reportDiagnostics).ToArray());
    }

    /// <summary>
    /// Exports selected items one at a time through OfficeIMO.Email writers and records preservation diagnostics.
    /// The source store is never modified.
    /// </summary>
    public EmailStoreExportReport ExportToDirectory(string destinationDirectory,
        EmailStoreExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        ThrowIfDisposed();
        EmailStoreExportOptions effective = options ?? new EmailStoreExportOptions();
        string root = Path.GetFullPath(destinationDirectory);
        ThrowIfStoreSourceDestination(root, "Directory export");
        Directory.CreateDirectory(root);
        var writer = new EmailDocumentWriter(effective.WriterOptions);
        var entries = new List<EmailStoreExportEntry>();
        var exportDiagnostics = new List<EmailStoreDiagnostic>();
        var paths = new EmailStoreExportPathBuilder(root, Folders, effective.PreserveFolderHierarchy);
        int enumerationLimit = effective.MaxItems == int.MaxValue
            ? int.MaxValue
            : effective.MaxItems + 1;
        var enumeration = new EmailStoreEnumerationOptions(
            effective.FolderId,
            effective.IncludeDescendants,
            effective.IncludeAssociatedItems,
            effective.IncludeOrphanedItems,
            enumerationLimit);
        bool truncated = false;
        int attempted = 0;
        foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (attempted >= effective.MaxItems) {
                truncated = true;
                break;
            }
            attempted++;
            EmailStoreExportEntry entry = ExportItem(reference, effective, writer, paths, cancellationToken);
            entries.Add(entry);
            if (!entry.Succeeded && !effective.ContinueOnError) break;
        }

        string? manifestPath = null;
        if (effective.WriteManifest) {
            string candidate = Path.Combine(root, "officeimo-email-store-export.tsv");
            if (File.Exists(candidate) && !effective.OverwriteExisting) {
                exportDiagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_EXPORT_MANIFEST_EXISTS",
                    "The export manifest already exists and overwriteExisting is false.",
                    EmailStoreDiagnosticSeverity.Warning,
                    candidate));
            } else {
                try {
                    WriteExportManifest(candidate, root, entries, effective.OverwriteExisting);
                    manifestPath = candidate;
                } catch (Exception exception) when (
                    exception is IOException || exception is UnauthorizedAccessException) {
                    exportDiagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_EXPORT_MANIFEST_FAILED",
                        exception.Message,
                        EmailStoreDiagnosticSeverity.Error,
                        candidate));
                }
            }
        }

        return new EmailStoreExportReport(
            root,
            truncated,
            manifestPath,
            entries,
            Diagnostics.Concat(exportDiagnostics).ToArray());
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
        EmailStoreExportOptions options, EmailDocumentWriter writer,
        EmailStoreExportPathBuilder paths, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailStoreDiagnostic>();
        string? destinationPath = null;
        long bytesWritten = 0;
        string? temporaryPath = null;
        DateTimeOffset? receivedAt = null;
        try {
            EmailStoreItem item = ReadItem(reference, cancellationToken);
            receivedAt = item.Document.ReceivedDate;
            AddReceivedDateExportDiagnostic(item.Document, options.Format, options.WriteManifest,
                reference.Id, diagnostics);
            string path = paths.GetItemPath(reference, item.Document.Subject, options.Format);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            if (File.Exists(path) && !options.OverwriteExisting) {
                diagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_EXPORT_DESTINATION_EXISTS",
                    "The destination artifact already exists and overwriteExisting is false.",
                    EmailStoreDiagnosticSeverity.Error,
                    path));
                return new EmailStoreExportEntry(reference, null, 0, diagnostics);
            }

            temporaryPath = OfficeFileCommit.CreateStagingPath(path);
            EmailWriteResult result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = writer.Write(item.Document, stream, options.Format);
                stream.Flush();
            }
            foreach (EmailDiagnostic diagnostic in result.Diagnostics) {
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id));
            }
            if (!result.HasErrors) {
                OfficeFileCommit.CommitTemporaryFile(temporaryPath, path,
                    options.OverwriteExisting ? OfficeFileCommit.ConflictPolicy.Replace :
                        OfficeFileCommit.ConflictPolicy.FailIfExists);
                temporaryPath = null;
                destinationPath = path;
                bytesWritten = result.BytesWritten;
            }
        } catch (Exception exception) when (
            exception is EmailStoreLimitExceededException ||
            exception is EmailLimitExceededException) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_LIMIT",
                exception.Message,
                EmailStoreDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id)));
        } catch (Exception exception) when (
            exception is InvalidDataException ||
            exception is NotSupportedException ||
            exception is IOException ||
            exception is UnauthorizedAccessException) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_FAILED",
                exception.Message,
                EmailStoreDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id)));
        } finally {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
        return new EmailStoreExportEntry(reference, destinationPath, bytesWritten, diagnostics, receivedAt: receivedAt);
    }

    private EmailStoreMboxExportEntry AppendMboxEntry(EmailStoreItemReference reference,
        EmailMailboxWriter writer, Stream output, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailStoreDiagnostic>();
        long bytesWritten = 0;
        long initialLength = output.Length;
        try {
            EmailStoreItem item = ReadItem(reference, cancellationToken);
            AddOstContentAvailabilityDiagnostic(item, "export-mbox", diagnostics);
            // mbox has no preservation manifest, so a received time the MIME headers do not carry is lost.
            AddReceivedDateExportDiagnostic(item.Document, EmailFileFormat.Eml, writeManifest: false,
                reference.Id, diagnostics, operation: "export-mbox");
            MboxStatusFlags.WriteToHeaders(item.Document);
            EmailMailboxEntry mailboxEntry = CreateMboxEntry(item.Document);
            EmailWriteResult result = writer.WriteEntries(
                new[] { mailboxEntry }, output, cancellationToken);
            foreach (EmailDiagnostic diagnostic in result.Diagnostics) {
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id));
            }
            if (!result.HasErrors) {
                bytesWritten = result.BytesWritten;
            } else {
                RollBackMboxEntry(output, initialLength);
            }
        } catch (Exception exception) when (
            exception is EmailStoreLimitExceededException ||
            exception is EmailLimitExceededException) {
            RollBackMboxEntry(output, initialLength);
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_LIMIT",
                exception.Message,
                EmailStoreDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id)));
        } catch (Exception exception) when (
            exception is InvalidDataException ||
            exception is NotSupportedException ||
            exception is IOException ||
            exception is UnauthorizedAccessException) {
            RollBackMboxEntry(output, initialLength);
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_EXPORT_ITEM_FAILED",
                exception.Message,
                EmailStoreDiagnosticSeverity.Error,
                string.Concat("item/", reference.Id)));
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

    private static void CommitExportFile(string temporary, string destination, bool overwriteExisting) {
        if (!File.Exists(destination)) {
            File.Move(temporary, destination);
            return;
        }
        if (!overwriteExisting) {
            throw new IOException("The destination was created while the export was running.");
        }
        File.Replace(temporary, destination, destinationBackupFileName: null);
    }

    internal static EmailStoreDiagnostic ConvertDiagnostic(EmailDiagnostic diagnostic, string itemId) =>
        new EmailStoreDiagnostic(
            diagnostic.Code,
            diagnostic.Message,
            diagnostic.Severity == EmailDiagnosticSeverity.Error
                ? EmailStoreDiagnosticSeverity.Error
                : diagnostic.Severity == EmailDiagnosticSeverity.Information
                    ? EmailStoreDiagnosticSeverity.Information
                    : EmailStoreDiagnosticSeverity.Warning,
            diagnostic.Location == null
                ? string.Concat("item/", itemId)
                : string.Concat("item/", itemId, "/", diagnostic.Location),
            diagnostic.Operation, diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue,
            diagnostic.MaximumValue, diagnostic.Disposition, ResolveDataLossRisk(diagnostic),
            diagnostic.SuggestedAction, diagnostic.IsRetryable);

    // Loss accepted under the Allow policy arrives as information; keep its loss evidence so reports still show it.
    private static EmailDataLossRisk ResolveDataLossRisk(EmailDiagnostic diagnostic) {
        if (diagnostic.DataLossRisk != EmailDataLossRisk.None) return diagnostic.DataLossRisk;
        return diagnostic.LossKind switch {
            OfficeConversionLossKind.None => EmailDataLossRisk.None,
            OfficeConversionLossKind.Approximation => EmailDataLossRisk.Possible,
            OfficeConversionLossKind.Unassessed => EmailDataLossRisk.Unknown,
            _ => EmailDataLossRisk.Confirmed
        };
    }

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
                    writer.Write(EscapeManifest(entry.Reference.Id));
                    writer.Write('\t');
                    writer.Write(EscapeManifest(entry.Reference.FolderId));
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

    private static string GetRelativePath(string root, string path) {
        var rootUri = new Uri(AppendDirectorySeparator(root));
        var pathUri = new Uri(path);
        return Uri.UnescapeDataString(rootUri.MakeRelativeUri(pathUri).ToString())
            .Replace('/', Path.DirectorySeparatorChar);
    }

    private static string AppendDirectorySeparator(string path) =>
        path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? path
            : string.Concat(path, Path.DirectorySeparatorChar.ToString());

    private static string EscapeManifest(string value) =>
        value.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');

    private void AddOstContentAvailabilityDiagnostic(EmailStoreItem item, string operation,
        List<EmailStoreDiagnostic> diagnostics) {
        if (Format != EmailStoreFormat.Ost) return;

        EmailStoreItemContentAvailability availability = item.ContentAvailability;
        if (availability.IsHeaderOnly == true) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_OST_HEADER_ONLY",
                "Outlook marked this item as header-only. The conversion can include only the contents cached in the OST.",
                EmailStoreDiagnosticSeverity.Warning, item.Id, operation,
                byteOffset: null, limitName: null, actualValue: null, maximumValue: null,
                EmailDiagnosticDisposition.Observed, EmailDataLossRisk.Confirmed,
                "Download the full item in Outlook and retry with an updated copy of the OST."));
        } else if (availability.IsMarkedForDownload && availability.IndeterminateParts != EmailStoreItemReadParts.None) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_OST_DOWNLOAD_PENDING",
                "Outlook marked this item for download. Completeness of the cached content could not be established.",
                EmailStoreDiagnosticSeverity.Information, item.Id, operation,
                byteOffset: null, limitName: null, actualValue: null, maximumValue: null,
                EmailDiagnosticDisposition.Observed, EmailDataLossRisk.None,
                "If completeness matters, finish downloading the item in Outlook and retry with an updated copy of the OST."));
        }
    }

    private static void AddReceivedDateExportDiagnostic(EmailDocument document, EmailFileFormat format,
        bool writeManifest, string itemId, ICollection<EmailStoreDiagnostic> diagnostics,
        bool includeEmlxMetadata = false, string? operation = null) {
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
            EmailStoreDiagnosticSeverity.Warning, string.Concat("item/", itemId),
            operation ?? (format == EmailFileFormat.Emlx ? "export-emlx" : "export-eml"), null,
            null, null, null, hasEmlxMetadata ? EmailDiagnosticDisposition.Observed : EmailDiagnosticDisposition.Skipped,
            EmailDataLossRisk.Possible,
            "Enable the preservation manifest to retain the received time beside the exported artifact."));
    }
}
