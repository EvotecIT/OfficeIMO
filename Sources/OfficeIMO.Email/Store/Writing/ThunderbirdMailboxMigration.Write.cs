using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed partial class ThunderbirdMailboxMigration {
    private static readonly EmailStoreItemReadOptions _itemReadOptions = new EmailStoreItemReadOptions {
        PreferStreamingAttachmentContent = true
    };
    private int _nextCatalogDiagnostic;
    private bool _sourceCatalogLossRecorded;
    private long _writtenBytes;

    private void WriteMailboxes(EmailStore session, IReadOnlyList<ThunderbirdMailboxFolder> folders,
        ThunderbirdMigrationCheckpoint state, CancellationToken cancellationToken) {
        var messageOptions = new EmailSaveOptions {
            IncludeBccHeader = true,
            MaxOutputBytes = EmailLoadOptions.Defaults.MaxInputBytes,
            RequirePortableMailboxAddresses = true
        };
        var mailboxOptions = new EmailMailboxSaveOptions { MessageOptions = messageOptions };
        _options.CopyLossPolicyTo(mailboxOptions);
        var writer = new EmailMailboxWriter(mailboxOptions);
        string manifest = Path.Combine(StagedBundle, ThunderbirdMigrationJournal.FileName);
        using var journal = new ThunderbirdMigrationJournal(manifest, true, state.JournalHash);
        // A resumed migration counts what the earlier run wrote.
        _writtenBytes = folders.Sum(folder => new FileInfo(ThunderbirdMigrationPaths.ResolveMailbox(StagedBundle, folder.RelativePath)).Length);
        ThrowIfOverOutputLimit();
        for (int index = state.FolderIndex; index < folders.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            ThunderbirdMailboxFolder folder = folders[index];
            string mailbox = ThunderbirdMigrationPaths.ResolveMailbox(StagedBundle, folder.RelativePath);
            ThunderbirdMigrationPaths.RequireFile(mailbox);
            using var output = new FileStream(mailbox, FileMode.Open, FileAccess.Write, FileShare.Read, 64 * 1024);
            output.Position = output.Length;
            bool budgetReached = WriteFolder(session, folder, index, state, writer, output, journal,
                cancellationToken);
            journal.Append(budgetReached ? "budget-stop" : "folder-complete", ThunderbirdMigrationJournal.Number(index),
                ThunderbirdMigrationJournal.Number(state.FolderItems));
            state.FolderIndex = budgetReached ? folders.Count : index + 1;
            state.FolderItems = 0;
            SaveCheckpoint(session, journal, state, output);
            if (budgetReached) break;
        }
        AddSourceDiagnostics(session.Diagnostics);
    }

    private bool WriteFolder(EmailStore session, ThunderbirdMailboxFolder folder, int folderIndex,
        ThunderbirdMigrationCheckpoint state, EmailMailboxWriter writer, FileStream output,
        ThunderbirdMigrationJournal journal, CancellationToken cancellationToken) {
        int committed = state.FolderItems;
        int ordinal = 0;
        var seenIds = new HashSet<string>(StringComparer.Ordinal);
        foreach (EmailStoreItemReference reference in session.EnumerateItems(new EmailStoreEnumerationOptions { FolderId = folder.Info.Id }, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ordinal++ < committed) {
                seenIds.Add(reference.Id.Value);
                continue;
            }
            if (state.ItemsScanned == _options.MaxItems) {
                state.HasLoss = state.HasBlockingLoss = true;
                journal.Append("note", ThunderbirdMigrationJournal.Number(folderIndex), "EMAIL_STORE_MAILBOX_MIGRATION_ITEM_LIMIT", "1");
                Add("EMAIL_STORE_MAILBOX_MIGRATION_ITEM_LIMIT",
                    "The selected source contains additional items beyond the migration budget.",
                    OfficeDiagnosticSeverity.Warning);
                return true;
            }
            if (!seenIds.Add(reference.Id.Value)) {
                SkipItem(reference, folderIndex, state, journal, "EMAIL_STORE_MAILBOX_MIGRATION_DUPLICATE_ITEM",
                    "The source folder contains more than one row for this item.");
            } else if (WriteItem(session, reference, folderIndex, state, writer, output, journal, cancellationToken)) {
                state.ItemsWritten = checked(state.ItemsWritten + 1);
            }
            state.ItemsScanned = checked(state.ItemsScanned + 1);
            state.FolderItems = checked(state.FolderItems + 1);
            if (state.FolderItems % _options.CheckpointInterval == 0) {
                SaveCheckpoint(session, journal, state, output);
            }
        }
        if (ordinal < committed) throw new InvalidDataException("A resumed folder contains fewer items than its checkpoint.");
        if (folder.DeclaredItemCount is int declaredItemCount && declaredItemCount != ordinal) {
            state.HasLoss = state.HasBlockingLoss = true;
            journal.Append("note", ThunderbirdMigrationJournal.Number(folderIndex), "EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_COUNT", "1");
            Add("EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_COUNT",
                "The source folder's declared count does not match the discovered normal items.",
                OfficeDiagnosticSeverity.Warning, "folder/" + folder.Info.Id.Value);
        }
        return false;
    }

    private bool WriteItem(EmailStore session, EmailStoreItemReference reference, int folderIndex,
        ThunderbirdMigrationCheckpoint state, EmailMailboxWriter writer, FileStream output,
        ThunderbirdMigrationJournal journal, CancellationToken cancellationToken) {
        int previousDiagnostics = session.Diagnostics.Count;
        EmailStoreItem? item = null;
        ThunderbirdMigrationContentEvidence evidence;
        try {
            item = session.ReadItem(reference, _itemReadOptions, cancellationToken);
            evidence = ThunderbirdMigrationContentEvidence.ReadSource(item.Document, cancellationToken);
        } catch (Exception exception) when ((item == null && exception is KeyNotFoundException) ||
            exception is InvalidDataException or IOException or
            UnauthorizedAccessException or NotSupportedException or OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } or OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            return SkipItem(reference, folderIndex, state, journal, "EMAIL_STORE_MAILBOX_MIGRATION_READ_FAILED",
                exception.Message);
        }
        EmailDocument document = item.Document;
        var sourceLoss = session.Diagnostics.Skip(previousDiagnostics)
            .Where(static diagnostic => diagnostic.IndicatesIncompleteCatalog || diagnostic.HasEstablishedLoss)
            .Select(static diagnostic => diagnostic.Code).ToList();
        if (item.ContentAvailability.IsPotentiallyPartial) sourceLoss.Add("EMAIL_STORE_MAILBOX_MIGRATION_PARTIAL_MESSAGE");
        int flags = ThunderbirdMboxStatus.GetFlags(document, out bool deleted);
        if (deleted || item.ContentAvailability.IsMarkedForRemoteDeletion)
            sourceLoss.Add("EMAIL_STORE_MAILBOX_MIGRATION_DELETION_STATE");
        if (sourceLoss.Count > 0) {
            if (_options.LossPolicy == OfficeLossPolicy.Fail) {
                return SkipItem(reference, folderIndex, state, journal, "EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_ITEM_LOSS",
                    "The source item has incomplete content or state that the destination cannot represent.", sourceLoss.ToArray());
            }
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_ITEM_LOSS",
                "The output preserves the readable message and records source content or state loss in the manifest.",
                OfficeDiagnosticSeverity.Warning, "item/" + reference.Id.Value);
        }
        // The status header holds these. The deletion state is reported above.
        document.MailboxStateHeldByTarget = new[] { "Flagged", "Answered", "Forwarded", "Deleted" };
        ThunderbirdMboxStatus.RemoveHeaders(document);
        // A PST text body remains message content even when the item also projects a vCard or calendar part.
        if (document.Body.Text != null) document.MimeHasMessageBody = true;
        long start = output.Position;
        EmailSaveReport write;
        string rawFingerprint;
        try {
            write = writer.WriteThunderbirdEntry(EmailStore.CreateMboxEntry(document), output, flags,
                cancellationToken, out rawFingerprint);
        } catch (Exception exception) when (exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email } or OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore }) {
            return SkipItem(reference, folderIndex, state, journal, "EMAIL_STORE_MAILBOX_MIGRATION_WRITE_LIMIT",
                exception.Message);
        } catch (InvalidDataException exception) {
            return SkipItem(reference, folderIndex, state, journal, "EMAIL_STORE_MAILBOX_MIGRATION_WRITE_FAILED",
                exception.Message);
        }
        string[] lossCodes = write.NativeDiagnostics.Where(IsWriteLoss)
            .Select(static diagnostic => diagnostic.Code).Concat(sourceLoss).Distinct(StringComparer.Ordinal).ToArray();
        foreach (EmailDiagnostic diagnostic in write.NativeDiagnostics) {
            // The report says once, even when it is full, that signatures were removed. The manifest lists the messages.
            if (EmailTransportIntegrity.IsAcceptedLoss(diagnostic)) {
                if (_reportedSignatureRemoval) continue;
                _reportedSignatureRemoval = true;
                _diagnostics.Add(EmailDiagnostic.ForStore(diagnostic.Code, diagnostic.Message, diagnostic.Severity, "item/" + reference.Id.Value));
                continue;
            }
            OfficeDiagnosticSeverity severity = IsWriteLoss(diagnostic) ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Warning;
            if (diagnostic.Severity == OfficeDiagnosticSeverity.Information) severity = OfficeDiagnosticSeverity.Information;
            string location = "item/" + reference.Id.Value;
            if (diagnostic.Code == EmailDiagnosticCodes.NativeAddressUnresolvedForEml && diagnostic.Location != null)
                location += "/" + diagnostic.Location;
            Add(diagnostic.Code, diagnostic.Message, severity, location);
        }
        if (write.HasErrors || write.BytesWritten == 0) {
            if (output.Position != start) {
                output.SetLength(start);
                output.Position = start;
            }
            return SkipItem(reference, folderIndex, state, journal, "EMAIL_STORE_MAILBOX_MIGRATION_WRITE_FAILED",
                "The message writer could not create a complete EML frame.", lossCodes);
        }
        _writtenBytes += output.Position - start;
        ThrowIfOverOutputLimit();
        // A removed transport signature is a loss, but the signature policy already accepted it, so it does not stop the migration.
        state.HasLoss |= lossCodes.Length > 0;
        state.HasBlockingLoss |= lossCodes.Any(static code => code != EmailTransportIntegrity.Code);
        journal.Append("item", ThunderbirdMigrationJournal.Number(folderIndex),
            ThunderbirdMigrationJournal.Encode(reference.Id.Value), ThunderbirdMigrationJournal.Number(write.BytesWritten),
            rawFingerprint, ThunderbirdMigrationJournal.Number(flags),
            ThunderbirdMigrationJournal.Number(evidence.AttachmentCount), evidence.Digest,
            string.Join(",", lossCodes), ThunderbirdMigrationJournal.Number(evidence.BodyFields.GetValueOrDefault()),
            document.ReceivedDate?.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture) ?? string.Empty);
        return true;
    }

    private void ThrowIfOverOutputLimit() {
        if (_writtenBytes > _options.MaxOutputBytes)
            throw EmailStoreLimit.Exceeded(nameof(_options.MaxOutputBytes), _writtenBytes, _options.MaxOutputBytes);
    }

    private static bool IsWriteLoss(EmailDiagnostic diagnostic) => diagnostic.HasEstablishedLoss ||
        diagnostic.LossKind != OfficeConversionLossKind.None || diagnostic.Severity == OfficeDiagnosticSeverity.Error;

    private bool SkipItem(EmailStoreItemReference reference, int folderIndex, ThunderbirdMigrationCheckpoint state,
        ThunderbirdMigrationJournal journal, string code, string message, string[]? details = null) {
        state.HasLoss = state.HasBlockingLoss = true;
        Add(code, message, OfficeDiagnosticSeverity.Warning, "item/" + reference.Id.Value);
        string codes = details == null || details.Length == 0 ? code : code + "," + string.Join(",", details);
        journal.Append("skip", ThunderbirdMigrationJournal.Number(folderIndex),
            ThunderbirdMigrationJournal.Encode(reference.Id.Value), codes);
        return false;
    }

    private void SaveCheckpoint(EmailStore session, ThunderbirdMigrationJournal journal,
        ThunderbirdMigrationCheckpoint state, FileStream output) {
        if (!_sourceCatalogLossRecorded && HasSourceCatalogLoss(session.Diagnostics))
            RecordCatalogLoss(journal, state);
        output.Flush(flushToDisk: true);
        journal.Checkpoint(state);
        state.Save(_workspace);
        ReportProgress(OfficeProgressStage.Rendering, state);
    }

    private void ReportProgress(OfficeProgressStage stage, ThunderbirdMigrationCheckpoint state) =>
        _options.Progress?.Report(new OfficeProgress(stage, state.ItemsScanned, destinationPath: _destination, completedBytes: _writtenBytes));

    private bool HasSourceCatalogLoss(IReadOnlyList<EmailDiagnostic> diagnostics) {
        for (; _nextCatalogDiagnostic < diagnostics.Count; _nextCatalogDiagnostic++) {
            // Leave the first loss available until a checkpoint journals it.
            if (diagnostics[_nextCatalogDiagnostic].IndicatesIncompleteCatalog) return true;
        }
        return false;
    }

    private void RecordCatalogLoss(ThunderbirdMigrationJournal journal, ThunderbirdMigrationCheckpoint state) {
        state.HasLoss = state.HasBlockingLoss = true;
        journal.Append("note", "-", "EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_CATALOG", "1");
        _sourceCatalogLossRecorded = true;
    }

    private void FinishManifest(ThunderbirdMigrationCheckpoint state) {
        using var journal = new ThunderbirdMigrationJournal(
            Path.Combine(StagedBundle, ThunderbirdMigrationJournal.FileName), true, state.JournalHash);
        journal.Append("complete", ThunderbirdMigrationJournal.Number(state.ItemsScanned),
            ThunderbirdMigrationJournal.Number(state.ItemsWritten), ThunderbirdMigrationJournal.Number(state.ItemsSkipped),
            state.HasLoss ? "1" : "0");
        journal.Checkpoint(new ThunderbirdMigrationCheckpoint());
    }
}
