using System.IO.Compression;

namespace OfficeIMO.Email.Store;

// Exports the items of the rebuilt archive.
internal sealed partial class OlmSalvage {
    private void ExportItems(Stream rebuilt) {
        bool catalogRead = false;
        try {
            using var archive = new ZipArchive(rebuilt, ZipArchiveMode.Read, leaveOpen: true);
            var entries = new List<RecoveryEntry>();
            var outcomes = new List<Outcome>(_failures.Count);
            foreach (EmailStoreSalvageEntry failure in _failures) outcomes.Add(new Outcome(-1, failure));
            foreach (KeyValuePair<string, List<int>> omitted in _omittedRecords)
                foreach (int ordinal in omitted.Value) outcomes.Add(new Outcome(ordinal, OmittedRecord(omitted.Key, ordinal)));

            // The source and archive bounds were enforced during rebuild. The uncompressed spill and re-serialized
            // records can be larger, so the reader's archive/XML bounds cover what was actually written.
            EmailStoreReaderOptions rebuiltLimits = _limits.WithArchiveLimits(
                Math.Max(_limits.MaxInputBytes, rebuilt.Length),
                Math.Max(_limits.MaxArchiveEntryBytes, _largestRebuiltEntry),
                Math.Max(_limits.MaxArchiveDecodedBytes, _rebuiltBytes),
                Math.Max(_limits.MaxXmlCharactersPerItem, _largestRepairedXml));
            var reader = new OlmStoreReader(rebuiltLimits, isolateItemFailures: true);
            EmailStoreReadResult catalog = reader.ReadArchive(archive, _archiveName, rebuilt.Length, _cancellationToken,
                (item, path, index, kind) => {
                    if (entries.Count == 0 || entries[entries.Count - 1].Path != path)
                        entries.Add(new RecoveryEntry(path, EntryOffset(path), item.FolderId.Value, kind));

                    // The path, folder and kind are shared by the collection. Retain only the entry
                    // index and ordinal for each projected record, and construct its ID at export time.
                    outcomes.Add(new Outcome(entries.Count - 1, index));
                });
            catalogRead = true;

            // Isolated failures keep their rows even when the reader's diagnostic catalog fills up.
            foreach (EmailDiagnostic diagnostic in reader.IsolatedFailures) {
                if (diagnostic.Code == "EMAIL_STORE_OLM_XML_INVALID" && diagnostic.Location != null &&
                    OlmStoreReader.TryNormalizeArchivePath(diagnostic.Location, out string entryPath)) {
                    long? offset = EntryOffset(entryPath);
                    outcomes.Add(new Outcome(-1, new EmailStoreSalvageEntry("olm:entry:" + entryPath,
                        EmailStoreSalvageStatus.NotRecovered, entryPath, offset, 0, null, null, offset, diagnostic.Code,
                        null, null, null, 0, new[] { diagnostic })));
                } else if (diagnostic.Code == "EMAIL_STORE_OLM_ITEM_UNREADABLE" && diagnostic.Location != null &&
                           TrySplitItemLocation(diagnostic.Location, out string itemEntry, out int index)) {
                    index = SourceOrdinal(itemEntry, index);
                    long? offset = EntryOffset(itemEntry);
                    string location = itemEntry + "#" + index.ToString(CultureInfo.InvariantCulture);
                    outcomes.Add(new Outcome(index, new EmailStoreSalvageEntry(ItemPrefix + location,
                        EmailStoreSalvageStatus.NotRecovered, location, offset, 0, null, null, offset, diagnostic.Code,
                        null, null, null, 0, new[] { diagnostic.At(location) })));
                } else {
                    _diagnostics.Add(diagnostic);
                }
            }
            foreach (EmailDiagnostic diagnostic in reader.Diagnostics) {
                if (diagnostic.Code != "EMAIL_STORE_OLM_XML_INVALID" && diagnostic.Code != "EMAIL_STORE_OLM_ITEM_UNREADABLE" &&
                    diagnostic.Code != "EMAIL_STORE_OLM_ATTACHMENT_MISSING" && diagnostic.Code != "EMAIL_STORE_OLM_ATTACHMENT_PATH_MISSING") {
                    _diagnostics.Add(diagnostic);
                }
            }
            var folders = catalog.Store.Folders.Select(folder => new EmailStoreFolderInfo(folder.Id.Value, folder.ParentId?.Value, folder.Name, 0, 0));
            var paths = new EmailStoreExportPathBuilder(_output.Root, folders, preserveHierarchy: true);
            EmailFileFormat format = _options.Format ?? EmailFileFormat.OutlookMsg;
            // Successes and failures share the same bound and are reported in source order. Each
            // collection's selected ordinals are therefore read in one forward pass.
            foreach (Outcome outcome in outcomes.OrderBy(outcome => outcome.GetOffset(entries) ?? long.MaxValue)
                         .ThenBy(outcome => outcome.Failure == null ? SourceOrdinal(entries[outcome.EntryIndex].Path, outcome.Index) : outcome.Index)) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (AtItemLimit()) break;
                _results.Add(outcome.Failure ?? ExportItem(reader, entries[outcome.EntryIndex], outcome.Index, paths, format));
            }
        } catch (Exception exception) when (!catalogRead && (exception is InvalidDataException || exception is IOException ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore })) {
            Add("EMAIL_STORE_OLM_SALVAGE_REBUILD_UNREADABLE", exception.Message, OfficeDiagnosticSeverity.Error, null);
            _discoveryCompleted = false;
            foreach (EmailStoreSalvageEntry failure in _failures.OrderBy(failure => failure.SourceOffset ?? long.MaxValue)) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (AtItemLimit()) break;
                _results.Add(failure);
            }
        }
    }

    private EmailStoreSalvageEntry OmittedRecord(string entryPath, int ordinal) {
        const string code = "EMAIL_STORE_OLM_SALVAGE_RECORD_LIMIT";
        string location = entryPath + "#" + ordinal.ToString(CultureInfo.InvariantCulture);
        long? offset = EntryOffset(entryPath);
        return new EmailStoreSalvageEntry(ItemPrefix + location, EmailStoreSalvageStatus.NotRecovered, location, offset, 0,
            null, null, offset, code, null, null, null, 0, new[] { EmailDiagnostic.ForStore(code, "The record has more fields than " +
                nameof(EmailStoreReaderOptions.MaxPropertiesPerItem) + " allows.", OfficeDiagnosticSeverity.Error, location) });
    }

    /// <summary>Position in the source entry of a record that was kept, which moved up when records before it were left out.</summary>
    private int SourceOrdinal(string entryPath, int index) {
        if (_omittedRecords.Count == 0 || !OlmStoreReader.TryNormalizeArchivePath(entryPath, out string normalized) ||
            !_omittedRecords.TryGetValue(normalized, out List<int>? omitted)) return index;
        // An omitted record has as many kept records before it as its position without the omitted ones before it.
        int low = 0, high = omitted.Count;
        while (low < high) {
            int middle = low + (high - low) / 2;
            if (omitted[middle] - middle <= index) low = middle + 1;
            else high = middle;
        }
        return index + low;
    }

    private long? EntryOffset(string entryPath) =>
        OlmStoreReader.TryNormalizeArchivePath(entryPath, out string normalized) &&
        _entryOffsets.TryGetValue(normalized, out long value) ? value : null;

    /// <summary>Splits an item location such as <c>path/Contacts.xml#3</c> into its entry path and record index.</summary>
    private static bool TrySplitItemLocation(string location, out string entryPath, out int index) {
        int hash = location.LastIndexOf('#');
        index = -1;
        entryPath = hash < 0 ? location : location.Substring(0, hash).Replace('\\', '/');
        return hash >= 0 && int.TryParse(location.Substring(hash + 1), NumberStyles.None, CultureInfo.InvariantCulture, out index);
    }

    private EmailStoreSalvageEntry ExportItem(OlmStoreReader reader, RecoveryEntry entry, int index,
        EmailStoreExportPathBuilder paths, EmailFileFormat format) {
        var diagnostics = new List<EmailDiagnostic>();
        string location = entry.Path.Replace('\\', '/') + "#" + SourceOrdinal(entry.Path, index).ToString(CultureInfo.InvariantCulture);
        var reference = new EmailStoreItemReference(ItemPrefix + location, entry.FolderId, false, false);
        long? sourceOffset = entry.Offset;
        long? damageOffset = null;
        string? damageCode = null;
        if (OlmStoreReader.TryNormalizeArchivePath(entry.Path, out string normalizedEntry) &&
            _repairedEntries.TryGetValue(normalizedEntry, out Repair repair)) {
            damageOffset = repair.Offset;
            damageCode = "EMAIL_STORE_OLM_SALVAGE_ENTRY_REPAIRED";
            diagnostics.Add(EmailDiagnostic.ForStore(damageCode,
                "The record came from a damaged XML entry and cannot be verified: " + repair.Reason,
                OfficeDiagnosticSeverity.Warning, location));
        }
        OutlookItemKind? kind = null;
        string? subject = null;
        EmailReadWorkspace? workspace = null;
        try {
            // Attachment content is staged inside the destination, in files that live only while this item is written.
            workspace = new EmailReadWorkspace(Path.Combine(_output.Root, ".officeimo-read-" + Guid.NewGuid().ToString("N")));
            EmailStoreItem item = reader.ReadSelected(entry.Path, index, entry.Kind, reference.Id.Value, reference.FolderId.Value,
                new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true }, workspace, _cancellationToken);
            kind = item.Document.OutlookItemKind;
            subject = item.Document.Subject;
            foreach (EmailAttachment attachment in item.Document.Attachments.ToArray()) {
                if (attachment.Content != null || attachment.ContentSource != null) continue;
                // The artifact omits an attachment whose bytes were lost instead of writing an empty placeholder.
                item.Document.AttachmentList.Remove(attachment);
                if (string.IsNullOrWhiteSpace(attachment.ContentLocation)) {
                    damageCode ??= "EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING";
                    diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING",
                        "An attachment record has no archive entry path, so its content was not recovered: " +
                        (attachment.FileName ?? "(unnamed)"), OfficeDiagnosticSeverity.Warning, location));
                    continue;
                }
                string attachmentPath = attachment.ContentLocation!.Replace('\\', '/').Trim();
                bool damaged = _damagedEntries.TryGetValue(attachmentPath, out long attachmentOffset);
                damageOffset ??= damaged ? attachmentOffset : null;
                damageCode ??= "EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING";
                diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING",
                    damaged
                        ? "The attachment entry is damaged and was not recovered: " + attachmentPath
                        : "The attachment entry is missing from the archive: " + attachmentPath,
                    OfficeDiagnosticSeverity.Warning, location));
            }
            string path = _output.ResolvePath(paths, reference, subject, format);
            long written = _output.WriteDocument(item.Document, path, format, reference.Id.Value, diagnostics);
            if (written < 0)
                return new EmailStoreSalvageEntry(reference.Id.Value, EmailStoreSalvageStatus.NotRecovered, location,
                    sourceOffset, 0, null, null, damageOffset, damageCode ?? "EMAIL_STORE_SALVAGE_ITEM_WRITE_FAILED",
                    kind, subject, null, 0, diagnostics.AsReadOnly());
            return new EmailStoreSalvageEntry(reference.Id.Value,
                damageCode == null ? EmailStoreSalvageStatus.Recovered : EmailStoreSalvageStatus.Partial,
                location, sourceOffset, item.DecodedPropertyBytes ?? 0, null, null, damageOffset, damageCode, kind, subject,
                path, written, diagnostics.AsReadOnly());
        } catch (Exception exception) when (exception is InvalidDataException || exception is IOException ||
                                             exception is UnauthorizedAccessException || exception is NotSupportedException ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_SALVAGE_ITEM_WRITE_FAILED", exception.Message,
                OfficeDiagnosticSeverity.Error, location));
            return new EmailStoreSalvageEntry(reference.Id.Value, EmailStoreSalvageStatus.NotRecovered, location,
                sourceOffset, 0, null, null, damageOffset, damageCode ?? "EMAIL_STORE_SALVAGE_ITEM_WRITE_FAILED",
                kind, subject, null, 0, diagnostics.AsReadOnly());
        } finally {
            workspace?.Dispose();
        }
    }
}
