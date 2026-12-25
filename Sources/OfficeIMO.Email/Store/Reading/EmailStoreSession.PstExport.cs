using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Streams this open store into a newly created Unicode PST. The source is read-only and is never mutated.
    /// </summary>
    public EmailStorePstConversionReport SaveAsPst(string destinationPath,
        EmailStorePstConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ThrowIfDisposed();
        var effective = EmailStorePstConversionOptions.Snapshot(options);
        string destination = Path.GetFullPath(destinationPath);
        ThrowIfStoreSourceDestination(destination, "PST export");
        ValidateVerificationManifestPath(destination, effective);
        ValidateMigrationCheckpointPath(destination, effective);
        bool resumeRequested = effective.CheckpointPath != null && File.Exists(effective.CheckpointPath);
        if (!resumeRequested && File.Exists(destination) && effective.FileConflict == OfficeFileConflictPolicy.Fail) {
            throw new IOException("The destination PST already exists and FileConflict is Fail.");
        }

        var sourceIdentity = new EmailStoreSourceIdentity(Format, SourceLength,
            GetCatalogFingerprint(cancellationToken), GetDurableSourceFingerprint(cancellationToken));
        string optionsFingerprint = effective.GetMigrationFingerprint(destination);
        var diagnostics = new List<EmailStoreDiagnostic>();
        string? stagingPath = null;
        string? manifestStagingPath = effective.VerificationManifestPath == null
            ? null
            : OfficeFileCommit.CreateTemporaryPath(
                Path.GetFullPath(effective.VerificationManifestPath));
        EmailStorePstWriter? writer = null;
        PstConversionMappingJournal? mappings = null;
        PstConversionCheckpointState state = null!;
        bool stateReady = false;
        bool writerCompleted = false;
        bool completionStarted = false;
        bool wasResumed = false;
        bool destinationMutationUncertain = false;
        using IDisposable itemStream = BeginItemStream(cancellationToken);
        try {
            if (resumeRequested) {
                writer = EmailStorePstWriter.Resume(effective.CheckpointPath!,
                    out byte[]? applicationState);
                state = PstConversionCheckpointState.Deserialize(applicationState ??
                    throw new InvalidDataException("The PST writer checkpoint has no migration state."));
                ValidateResumedMigration(state, sourceIdentity, optionsFingerprint, destination, effective);
                ValidateResumedBuiltInFolderMappings(writer, state.FolderMap);
                diagnostics.AddRange(state.Diagnostics);
                stagingPath = effective.VerifyAfterWrite ? state.WriterDestination : null;
                if (effective.VerifyAfterWrite) {
                    mappings = new PstConversionMappingJournal(state.MappingPath!, resume: true,
                        state.MappingLength, state.MappingCount);
                }
                wasResumed = true;
                stateReady = true;
            } else {
                stagingPath = effective.VerifyAfterWrite
                    ? OfficeFileCommit.CreateStagingPath(destination)
                    : null;
                string writerDestination = stagingPath ?? destination;
                var writerOptions = new EmailStorePstWriterOptions {
                    DisplayName = effective.DisplayName ?? DisplayName,
                    FileConflict = stagingPath == null ? effective.FileConflict : OfficeFileConflictPolicy.Fail,
                    LossPolicy = effective.LossPolicy,
                    MaxOutputBytes = effective.MaxOutputBytes,
                    MaxFolders = Math.Max(1, Folders.Count + 8),
                    MaxItems = effective.MaxItems,
                    MaxNestedMessageDepth = effective.MaxNestedMessageDepth,
                    CheckpointPath = effective.CheckpointPath,
                    CheckpointIntervalItems = int.MaxValue
                };
                writer = EmailStorePstWriter.Create(writerDestination, writerOptions);
                Dictionary<string, string> createdFolders = CreatePstFolderMap(writer, effective, diagnostics);
                state = new PstConversionCheckpointState {
                    SourceFormat = sourceIdentity.Format,
                    SourceLength = sourceIdentity.Length,
                    CatalogFingerprint = sourceIdentity.CatalogFingerprint,
                    DurableFingerprint = sourceIdentity.DurableFingerprint,
                    OptionsFingerprint = optionsFingerprint,
                    WriterDestination = writerDestination
                };
                foreach (KeyValuePair<string, string> folder in createdFolders) {
                    state.FolderMap.Add(folder.Key, folder.Value);
                }
                if (effective.VerifyAfterWrite) {
                    mappings = effective.CheckpointPath == null
                        ? new PstConversionMappingJournal(writerDestination)
                        : new PstConversionMappingJournal(
                            string.Concat(effective.CheckpointPath, ".verify-map"),
                            resume: false, committedLength: 0, committedCount: 0);
                    state.MappingPath = mappings.Path;
                }
                if (effective.CheckpointPath != null) {
                    CommitMigrationCheckpoint(writer, mappings, state, diagnostics);
                }
                stateReady = true;
            }

            IReadOnlyDictionary<EmailStoreSpecialFolderKind, string> expectedFolderRoles =
                ConfigurePstMigrationFolderRoles(writer, state.FolderMap, diagnostics);
            int probeLimit = effective.MaxItems == int.MaxValue ? int.MaxValue : effective.MaxItems + 1;
            var enumeration = new EmailStoreEnumerationOptions {
                IncludeAssociatedItems = effective.IncludeAssociatedItems,
                IncludeOrphanedItems = effective.IncludeOrphanedItems,
                MaxItems = probeLimit
            };
            var readOptions = new EmailStoreItemReadOptions {
                Parts = EmailStoreItemReadParts.All,
                PreferStreamingAttachmentContent = true
            };
            int sourceOrdinal = 0;
            bool truncated = false;
            foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (sourceOrdinal == effective.MaxItems) {
                    truncated = true;
                    diagnostics.Add(EmailStoreDiagnostic.FromLimit(
                        EmailStoreLimit.Exceeded(nameof(effective.MaxItems), probeLimit, effective.MaxItems),
                        "PST conversion", code: "EMAIL_STORE_PST_CONVERT_ITEM_LIMIT"));
                    break;
                }
                sourceOrdinal++;
                if (sourceOrdinal <= state.InspectedItems) continue;
                EmailStoreFolderInfo? sourceFolder = Folders.FirstOrDefault(item => item.Id == reference.FolderId);
                if (sourceFolder?.IsSearchFolder == true && !effective.IncludeSearchFolders) {
                    // A search folder only lists messages its other folders hold, so leaving it out loses nothing.
                    state.InspectedItems++;
                    ReportConversionProgress(effective, state, OfficeProgressStage.Rendering, destination);
                    CheckpointMigrationInterval(writer, mappings, state, diagnostics, effective);
                    continue;
                }
                if (!state.FolderMap.TryGetValue(reference.FolderId.Value, out string? destinationFolder)) {
                    state.SkippedItems++;
                    state.InspectedItems++;
                    diagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_PST_CONVERT_FOLDER_UNMAPPED",
                        "An item was skipped because its source folder could not be mapped.",
                        OfficeDiagnosticSeverity.Error, reference.Id.Value));
                    if (!effective.ContinueOnError) {
                        throw new InvalidDataException("A source item folder could not be mapped.");
                    }
                    ReportConversionProgress(effective, state, OfficeProgressStage.Rendering, destination);
                    CheckpointMigrationInterval(writer, mappings, state, diagnostics, effective);
                    continue;
                }
                EmailStoreItem? item = null;
                try {
                    item = ReadStreamedItem(reference, readOptions, cancellationToken);
                } catch (Exception exception) when (effective.ContinueOnError &&
                    (exception is InvalidDataException || exception is NotSupportedException ||
                     exception is IOException || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore })) {
                    state.SkippedItems++;
                    diagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_PST_CONVERT_ITEM_SKIPPED",
                        string.Concat("A source item could not be read: ", exception.Message),
                        OfficeDiagnosticSeverity.Error, reference.Id.Value));
                }
                if (item != null) {
                    AddContentAvailabilityDiagnostic(item, "export-pst", diagnostics);
                    destinationMutationUncertain = true;
                    EmailStoreItemId destinationItemId = writer.AddItem(new EmailStoreFolderId(destinationFolder), item.Document,
                        reference.IsAssociated, cancellationToken);
                    int conversionOrdinal = checked(state.ConvertedItems + 1);
                    if (effective.VerifyAfterWrite) {
                        mappings!.Add(conversionOrdinal, reference,
                            destinationFolder, destinationItemId.Value);
                    }
                    state.ConvertedItems = conversionOrdinal;
                    if (reference.IsOrphaned) {
                        diagnostics.Add(new EmailStoreDiagnostic(
                            "EMAIL_STORE_PST_CONVERT_ORPHAN_RECOVERED",
                            "An item absent from its source contents table was recovered from the source index and copied.",
                            OfficeDiagnosticSeverity.Information, reference.Id.Value));
                    }
                }
                state.InspectedItems++;
                destinationMutationUncertain = false;
                ReportConversionProgress(effective, state, OfficeProgressStage.Rendering, destination);
                CheckpointMigrationInterval(writer, mappings, state, diagnostics, effective);
            }

            cancellationToken.ThrowIfCancellationRequested();
            IncludeMigrationSourceDiagnostics(diagnostics);
            if (!effective.VerifyAfterWrite) itemStream.Dispose();
            if (!effective.VerifyAfterWrite) EnsureMigrationSourceUnchanged(sourceIdentity, cancellationToken);
            if (effective.LossPolicy == OfficeLossPolicy.Fail && diagnostics.Any(EmailStoreFidelityProjection.HasLoss)) {
                throw new InvalidOperationException(
                    EmailStoreFidelityProjection.BlockedMessage("Store conversion", diagnostics));
            }
            cancellationToken.ThrowIfCancellationRequested();
            using FileStream? directPublication = stagingPath == null
                ? AcquirePstPublicationLock(destination, cancellationToken) : null;
            // A cancellation from this report still leaves a checkpoint that can be resumed.
            ReportConversionProgress(effective, state, OfficeProgressStage.Saving, destination);
            cancellationToken.ThrowIfCancellationRequested();
            completionStarted = true;
            EmailStorePstWriteReport writeReport = writer.Complete(cancellationToken);
            writerCompleted = true;
            diagnostics.AddRange(writeReport.NativeDiagnostics);
            EmailStorePstVerificationReport? verification = effective.VerifyAfterWrite
                ? VerifyPstConversion(writeReport, mappings!, effective, diagnostics,
                    manifestStagingPath, cancellationToken, expectedFolderRoles)
                : null;
            if (effective.VerifyAfterWrite) {
                itemStream.Dispose();
                IncludeMigrationSourceDiagnostics(diagnostics);
                EnsureMigrationSourceUnchanged(sourceIdentity, cancellationToken);
            }
            if (effective.LossPolicy == OfficeLossPolicy.Fail && (verification?.IsSuccessful == false ||
                writeReport.HasLoss || diagnostics.Any(EmailStoreFidelityProjection.HasLoss))) {
                throw new InvalidOperationException(
                    EmailStoreFidelityProjection.BlockedMessage("PST conversion verification", diagnostics));
            }
            if (stagingPath != null) {
                cancellationToken.ThrowIfCancellationRequested();
                if (manifestStagingPath == null) {
                    PublishStagedPst(stagingPath, destination, effective.FileConflict == OfficeFileConflictPolicy.Replace, cancellationToken);
                } else {
                    string manifestDestination = Path.GetFullPath(effective.VerificationManifestPath!);
                    PublishPstWithManifest(stagingPath, destination, manifestStagingPath, manifestDestination,
                        effective.FileConflict == OfficeFileConflictPolicy.Replace, diagnostics, cancellationToken);
                    manifestStagingPath = null;
                    verification = verification!.WithManifestPath(manifestDestination);
                }
                stagingPath = null;
                writeReport = writeReport.WithDestination(destination);
            }
            mappings?.DeleteOnDispose();
            ReportConversionProgress(effective, state, OfficeProgressStage.Completed, destination, writeReport.BytesWritten);
            return new EmailStorePstConversionReport(Format, writeReport,
                Folders.Count, state.ConvertedItems, state.SkippedItems, verification,
                diagnostics.ToArray(), sourceIdentity, wasResumed, state.InspectedItems, truncated);
        } catch {
            if (destinationMutationUncertain && !writerCompleted && writer != null) {
                writer.Abandon();
                mappings?.DeleteOnDispose();
            } else if (completionStarted && !writerCompleted && writer != null) {
                writer.Abandon();
                mappings?.DeleteOnDispose();
            } else if (!writerCompleted && writer != null && effective.CheckpointPath != null && stateReady) {
                if (effective.PartialResultPolicy == EmailStorePartialResultPolicy.RetainResumableState) {
                    CommitMigrationCheckpoint(writer, mappings, state!, diagnostics);
                } else {
                    writer.Abandon();
                    mappings?.DeleteOnDispose();
                }
            } else if (!writerCompleted && writer != null && !stateReady) {
                if (!resumeRequested) {
                    writer.Abandon();
                    mappings?.DeleteOnDispose();
                }
            } else if (writerCompleted) {
                mappings?.DeleteOnDispose();
            }
            throw;
        } finally {
            mappings?.Dispose();
            writer?.Dispose();
            OfficeFileCommit.DeleteIfExists(stagingPath);
            OfficeFileCommit.DeleteIfExists(manifestStagingPath);
        }
    }

    private void IncludeMigrationSourceDiagnostics(List<EmailStoreDiagnostic> diagnostics) {
        var seen = new HashSet<(string, string, string?, OfficeDiagnosticSeverity, EmailDiagnosticDisposition, EmailDataLossRisk)>(
            diagnostics.Select(MigrationDiagnosticKey));
        foreach (EmailStoreDiagnostic diagnostic in Diagnostics) {
            if (seen.Add(MigrationDiagnosticKey(diagnostic))) diagnostics.Add(diagnostic);
        }
    }

    private static (string, string, string?, OfficeDiagnosticSeverity, EmailDiagnosticDisposition, EmailDataLossRisk)
        MigrationDiagnosticKey(EmailStoreDiagnostic diagnostic) =>
            (diagnostic.Code, diagnostic.Message, diagnostic.Location, diagnostic.Severity, diagnostic.Disposition, diagnostic.DataLossRisk);

    private static void CheckpointMigrationInterval(EmailStorePstWriter writer,
        PstConversionMappingJournal? mappings, PstConversionCheckpointState state,
        IList<EmailStoreDiagnostic> diagnostics, EmailStorePstConversionOptions options) {
        if (options.CheckpointPath == null ||
            state.InspectedItems % options.CheckpointIntervalItems != 0) return;
        CommitMigrationCheckpoint(writer, mappings, state, diagnostics);
    }

    private static void CommitMigrationCheckpoint(EmailStorePstWriter writer,
        PstConversionMappingJournal? mappings, PstConversionCheckpointState state,
        IList<EmailStoreDiagnostic> diagnostics) {
        if (mappings != null) {
            state.MappingLength = mappings.FlushDurable();
            state.MappingCount = mappings.Count;
        }
        state.Diagnostics.Clear();
        state.Diagnostics.AddRange(diagnostics);
        writer.Checkpoint(state.Serialize());
    }

    private void EnsureMigrationSourceUnchanged(EmailStoreSourceIdentity expected,
        CancellationToken cancellationToken) {
        if (!StringComparer.Ordinal.Equals(expected.CatalogFingerprint,
                GetCatalogFingerprint(cancellationToken)) ||
            !StringComparer.Ordinal.Equals(expected.DurableFingerprint,
                GetDurableSourceFingerprint(cancellationToken))) {
            throw new InvalidDataException(
                "The email-store source changed while the migration was running.");
        }
    }

    private static void ValidateResumedMigration(PstConversionCheckpointState state,
        EmailStoreSourceIdentity source, string optionsFingerprint, string destination,
        EmailStorePstConversionOptions options) {
        if (state.SourceFormat != source.Format || state.SourceLength != source.Length ||
            !StringComparer.Ordinal.Equals(state.CatalogFingerprint, source.CatalogFingerprint) ||
            !StringComparer.Ordinal.Equals(state.DurableFingerprint, source.DurableFingerprint)) {
            throw new InvalidDataException(
                "The migration checkpoint belongs to a changed or different email-store source.");
        }
        if (!StringComparer.Ordinal.Equals(state.OptionsFingerprint, optionsFingerprint)) {
            throw new InvalidDataException(
                "The migration checkpoint was created with different destination or conversion options.");
        }
        if (!options.VerifyAfterWrite &&
            !EmailStorePathIdentity.AreEquivalent(state.WriterDestination, destination)) {
            throw new InvalidDataException("The migration checkpoint destination is inconsistent.");
        }
        if (options.VerifyAfterWrite) {
            if (!IsOwnedMigrationStagingPath(state.WriterDestination, destination)) {
                throw new InvalidDataException(
                    "The migration checkpoint staging destination is inconsistent.");
            }
            string expectedMapping = string.Concat(options.CheckpointPath, ".verify-map");
            if (state.MappingPath == null ||
                !EmailStorePathIdentity.AreEquivalent(state.MappingPath, expectedMapping)) {
                throw new InvalidDataException("The migration verification journal path is inconsistent.");
            }
        } else if (state.MappingPath != null || state.MappingCount != 0 || state.MappingLength != 0) {
            throw new InvalidDataException("The migration checkpoint contains an unexpected verification journal.");
        }
    }

    private static bool IsOwnedMigrationStagingPath(string stagingPath, string destinationPath) {
        string staging = Path.GetFullPath(stagingPath);
        string destination = Path.GetFullPath(destinationPath);
        if (EmailStorePathIdentity.AreEquivalent(staging, destination) ||
            !EmailStorePathIdentity.AreEquivalent(
                Path.GetDirectoryName(staging) ?? Directory.GetCurrentDirectory(),
                Path.GetDirectoryName(destination) ?? Directory.GetCurrentDirectory()) ||
            !string.Equals(Path.GetExtension(staging), Path.GetExtension(destination),
                StringComparison.OrdinalIgnoreCase)) return false;
        string name = Path.GetFileNameWithoutExtension(staging);
        const string prefix = ".officeimo-";
        return name.StartsWith(prefix, StringComparison.Ordinal) &&
            Guid.TryParseExact(name.Substring(prefix.Length), "N", out _);
    }

    private static void ReportConversionProgress(EmailStorePstConversionOptions options, PstConversionCheckpointState state,
        OfficeProgressStage stage, string destination, long? bytes = null) =>
        options.Progress?.Report(new OfficeProgress(stage, state.InspectedItems, destinationPath: destination, completedBytes: bytes));

    private void ValidateMigrationCheckpointPath(string destination,
        EmailStorePstConversionOptions options) {
        if (options.CheckpointPath == null) return;
        ThrowIfStoreSourceDestination(options.CheckpointPath, "PST migration checkpoint");
        if (EmailStorePathIdentity.AreEquivalent(options.CheckpointPath, destination) ||
            (options.VerificationManifestPath != null && EmailStorePathIdentity.AreEquivalent(
                options.CheckpointPath, options.VerificationManifestPath))) {
            throw new InvalidOperationException(
                "The migration checkpoint must use a path distinct from source, destination, and manifest.");
        }
    }

    private void ValidateVerificationManifestPath(string destination,
        EmailStorePstConversionOptions options) {
        if (options.VerificationManifestPath == null) return;
        string manifest = Path.GetFullPath(options.VerificationManifestPath);
        ThrowIfStoreSourceDestination(manifest, "PST verification manifest");
        if (EmailStorePathIdentity.AreEquivalent(manifest, destination)) {
            throw new InvalidOperationException(
                "The verification manifest and destination PST must use different paths.");
        }
        if (File.Exists(manifest) && options.FileConflict == OfficeFileConflictPolicy.Fail) {
            throw new IOException(
                "The verification manifest already exists and FileConflict is Fail.");
        }
    }

    private Dictionary<string, string> CreatePstFolderMap(EmailStorePstWriter writer,
        EmailStorePstConversionOptions options, IList<EmailStoreDiagnostic> diagnostics) {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (EmailStoreFolderInfo folder in Folders) {
            string? builtIn = GetBuiltInDestinationFolder(writer, folder);
            if (builtIn != null) map[folder.Id.Value] = builtIn;
        }

        var pending = Folders.Where(item => !map.ContainsKey(item.Id.Value)).ToList();
        bool progress;
        do {
            progress = false;
            for (int index = pending.Count - 1; index >= 0; index--) {
                EmailStoreFolderInfo folder = pending[index];
                if (folder.IsSearchFolder && !options.IncludeSearchFolders) {
                    pending.RemoveAt(index);
                    progress = true;
                    continue;
                }
                string? parent;
                if (folder.ParentId is not { } parentId) parent = writer.RootFolderId.Value;
                else if (!map.TryGetValue(parentId.Value, out parent)) continue;
                map[folder.Id.Value] = writer.CopyFolder(folder.Name, parent, folder.ContainerClass);
                if (folder.IsSearchFolder) {
                    diagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_PST_CONVERT_SEARCH_FOLDER_STATIC",
                        "A search folder was copied as a static folder; its dynamic search definition is not regenerated.",
                        OfficeDiagnosticSeverity.Warning, folder.Id.Value));
                }
                pending.RemoveAt(index);
                progress = true;
            }
        } while (progress && pending.Count > 0);

        foreach (EmailStoreFolderInfo folder in pending) {
            map[folder.Id.Value] = writer.CopyFolder(folder.Name, writer.RootFolderId.Value, folder.ContainerClass);
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_CONVERT_FOLDER_PARENT_RECOVERED",
                "A folder with an unavailable or cyclic parent was attached to the destination root.",
                OfficeDiagnosticSeverity.Warning, folder.Id.Value));
        }
        return map;
    }

    private void ValidateResumedBuiltInFolderMappings(EmailStorePstWriter writer,
        IReadOnlyDictionary<string, string> folderMap) {
        EmailStoreFolderId root = writer.RootFolderId;
        string deleted = writer.DeletedItemsFolderId;
        EmailStoreFolderId search = writer.SearchRootFolderId;
        foreach (EmailStoreFolderInfo folder in Folders) {
            if (!folderMap.TryGetValue(folder.Id.Value, out string? mapped) ||
                (mapped != root.Value && mapped != deleted && mapped != search.Value) ||
                mapped == GetBuiltInDestinationFolder(writer, folder)) continue;
            throw new InvalidDataException(
                "The checkpoint maps an ordinary source folder to a built-in PST folder. " +
                "Discard it with EmailStoreConverter.DeletePstConversionCheckpoint and restart the migration.");
        }
    }

    private static string? GetBuiltInDestinationFolder(EmailStorePstWriter writer, EmailStoreFolderInfo folder) =>
        folder.ClassificationSource != EmailStoreFolderClassificationSource.SourceIdentifier ? null :
        folder.SpecialFolderKind switch {
            EmailStoreSpecialFolderKind.Root or EmailStoreSpecialFolderKind.IpmSubtree => writer.RootFolderId.Value,
            EmailStoreSpecialFolderKind.DeletedItems => writer.DeletedItemsFolderId,
            EmailStoreSpecialFolderKind.SearchRoot => writer.SearchRootFolderId.Value,
            _ => null
        };

    private IReadOnlyDictionary<EmailStoreSpecialFolderKind, string> ConfigurePstMigrationFolderRoles(
        EmailStorePstWriter writer, IReadOnlyDictionary<string, string> folderMap, List<EmailStoreDiagnostic> diagnostics) {
        var roles = new Dictionary<EmailStoreSpecialFolderKind, string>();
        foreach (EmailStoreFolderInfo folder in Folders) {
            EmailStoreSpecialFolderKind role = folder.SpecialFolderKind;
            if (folder.ClassificationSource != EmailStoreFolderClassificationSource.SourceIdentifier ||
                role == EmailStoreSpecialFolderKind.Unknown || folder.IsSearchFolder ||
                !folderMap.TryGetValue(folder.Id.Value, out string? destination)) continue;
            if (role == EmailStoreSpecialFolderKind.Root || role == EmailStoreSpecialFolderKind.IpmSubtree ||
                role == EmailStoreSpecialFolderKind.DeletedItems || role == EmailStoreSpecialFolderKind.SearchRoot) continue;

            // Existing checkpoints store roles in the writer journal. Replaying also upgrades
            // older checkpoints whose destination folders were created without provider roles.
            if (writer.TryConfigureFolderRole(destination, role)) {
                roles[role] = destination;
            } else if (!diagnostics.Any(diagnostic =>
                diagnostic.Code == "EMAIL_STORE_PST_CONVERT_FOLDER_ROLE_UNREPRESENTED" && diagnostic.Location == folder.Id.Value)) {
                diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_PST_CONVERT_FOLDER_ROLE_UNREPRESENTED",
                    "A native default-folder role could not be assigned in the destination PST.",
                    OfficeDiagnosticSeverity.Warning, folder.Id.Value));
            }
        }
        return roles;
    }
}
