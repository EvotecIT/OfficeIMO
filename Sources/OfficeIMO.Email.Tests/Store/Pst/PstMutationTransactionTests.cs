using OfficeIMO.Email;
using System.Collections;
using System.Reflection;
using System.Runtime.InteropServices;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMutationTransactionTests {
    [Fact]
    public void Existing_pst_mutation_rewrites_verifies_backs_up_and_replaces_atomically() {
        string path = TemporaryPstPath();
        string backupPath = string.Concat(path, ".backup.pst");
        try {
            CreateSource(path);
            string inboxId;
            string moveId;
            string replaceId;
            string deleteId;
            using (var transaction = EmailStorePstMutationTransaction.Open(path,
                new EmailStorePstMutationOptions { BackupPath = backupPath })) {
                inboxId = Assert.Single(transaction.Folders,
                    folder => folder.Name == "Inbox").Id.Value;
                Dictionary<string, string> ids = transaction.EnumerateItems().ToDictionary(
                    reference => transaction.ReadItem(reference.Id).Document.Subject!,
                    reference => reference.Id.Value, StringComparer.Ordinal);
                moveId = ids["Move me"];
                replaceId = ids["Replace me"];
                deleteId = ids["Delete me"];

                EmailStoreFolderId archiveId = transaction.CreateFolder("Archive", containerClass: "IPF.Note");
                transaction.RenameFolder(new EmailStoreFolderId(inboxId), "Inbox Renamed");
                transaction.MoveItem(new EmailStoreItemId(moveId), archiveId);
                transaction.ReplaceItem(new EmailStoreItemId(replaceId), EmailDocument.Create()
                    .Subject("Replacement")
                    .MessageClass("IPM.Note"));
                transaction.DeleteItem(new EmailStoreItemId(deleteId));
                EmailStoreItemId addedId = transaction.AddItem(archiveId, EmailDocument.Create()
                    .Subject("Added")
                    .MessageClass("IPM.Note"));

                EmailStorePstMutationReport report = transaction.Commit();
                Assert.Equal(EmailStorePathIdentity.ResolvePhysicalPath(path), report.SourcePath);
                Assert.Equal(Path.GetFullPath(backupPath), report.BackupPath);
                Assert.True(report.Verification?.IsSuccessful);
                Assert.Equal(1, report.CreatedFolders);
                Assert.Equal(1, report.RenamedFolders);
                Assert.Equal(1, report.AddedItems);
                Assert.Equal(1, report.ReplacedItems);
                Assert.Equal(1, report.MovedItems);
                Assert.Equal(1, report.DeletedItems);
                Assert.True(report.FolderIdMap.ContainsKey(archiveId));
                Assert.True(report.ItemIdMap.ContainsKey(addedId));
                Assert.False(report.ItemIdMap.ContainsKey(new EmailStoreItemId(deleteId)));
                Assert.False(report.HasLoss);
            }

            using (EmailStoreSession mutated = EmailStoreSession.Open(path)) {
                EmailStoreFolderInfo archive = Assert.Single(mutated.Folders,
                    folder => folder.Name == "Archive");
                Assert.Single(mutated.Folders, folder => folder.Name == "Inbox Renamed");
                EmailStoreItemReference[] references = mutated.EnumerateItems().ToArray();
                Dictionary<string, EmailStoreItemReference> bySubject = references.ToDictionary(
                    reference => mutated.ReadItem(reference).Document.Subject!,
                    reference => reference, StringComparer.Ordinal);
                Assert.Equal(new[] { "Added", "Move me", "Replacement" },
                    bySubject.Keys.OrderBy(value => value, StringComparer.Ordinal).ToArray());
                Assert.Equal(archive.Id, bySubject["Move me"].FolderId);
                Assert.Equal(archive.Id, bySubject["Added"].FolderId);
            }

            using (EmailStoreSession backup = EmailStoreSession.Open(backupPath)) {
                string[] subjects = backup.EnumerateItems()
                    .Select(reference => backup.ReadItem(reference).Document.Subject!)
                    .OrderBy(value => value, StringComparer.Ordinal).ToArray();
                Assert.Equal(new[] { "Delete me", "Move me", "Replace me" }, subjects);
                Assert.Single(backup.Folders, folder => folder.Name == "Inbox");
            }
        } finally {
            TryDelete(path);
            TryDelete(backupPath);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Source_change_aborts_before_creating_or_replacing_backup(bool backupExists) {
        string path = TemporaryPstPath();
        string backupPath = string.Concat(path, ".backup.pst");
        byte[] previousBackup = { 0x45, 0x56, 0x4F, 0x54, 0x45, 0x43 };
        try {
            CreateSource(path);
            if (backupExists) File.WriteAllBytes(backupPath, previousBackup);
            using EmailStorePstMutationTransaction transaction = EmailStorePstMutationTransaction.Open(path,
                new EmailStorePstMutationOptions { BackupPath = backupPath, OverwriteBackup = true });
            EmailStoreFolderId inbox = Assert.Single(transaction.Folders, folder => folder.Name == "Inbox").Id;
            transaction.RenameFolder(inbox, "Changed in transaction");
            FieldInfo sourceWriteTime = typeof(EmailStorePstMutationTransaction).GetField(
                "_sourceLastWriteTimeUtc", BindingFlags.Instance | BindingFlags.NonPublic)!;
            sourceWriteTime.SetValue(transaction, File.GetLastWriteTimeUtc(path).AddMinutes(-1));

            Assert.Throws<IOException>(() => transaction.Commit());

            if (backupExists) {
                Assert.Equal(previousBackup, File.ReadAllBytes(backupPath));
            } else {
                Assert.False(File.Exists(backupPath));
            }
        } finally {
            TryDelete(path);
            TryDelete(backupPath);
        }
    }

    [Fact]
    public void MutationPreservesStandardSpecialFolderIdentityAndDistinctRoots() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddFolder("Inbox source", EmailStoreSpecialFolderKind.Inbox,
                    containerClass: "IPF.Note");
                writer.AddFolder("Sent source", EmailStoreSpecialFolderKind.SentItems,
                    containerClass: "IPF.Note");
                writer.AddFolder("Outbox source", EmailStoreSpecialFolderKind.Outbox,
                    containerClass: "IPF.Note");
                writer.AddFolder("Calendar source", EmailStoreSpecialFolderKind.Calendar,
                    containerClass: "IPF.Appointment");
                writer.AddFolder("Contacts source", EmailStoreSpecialFolderKind.Contacts,
                    containerClass: "IPF.Contact");
                writer.Complete();
            }

            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                EmailStorePstMutationFolder inbox = Assert.Single(transaction.Folders,
                    folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Inbox);
                EmailStoreFolderId rootId = Assert.Single(transaction.Folders,
                    folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Root).Id;
                EmailStoreFolderId ipmSubtreeId = Assert.Single(transaction.Folders,
                    folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.IpmSubtree).Id;
                transaction.RenameFolder(inbox.Id, "Renamed but still Inbox");
                EmailStorePstMutationReport report = transaction.Commit();

                Assert.True(report.Verification?.IsSuccessful);
                Assert.NotEqual(report.FolderIdMap[rootId], report.FolderIdMap[ipmSubtreeId]);
            }

            using EmailStoreSession session = EmailStoreSession.Open(path);
            foreach (EmailStoreSpecialFolderKind role in new[] {
                EmailStoreSpecialFolderKind.Inbox,
                EmailStoreSpecialFolderKind.SentItems,
                EmailStoreSpecialFolderKind.Outbox,
                EmailStoreSpecialFolderKind.Calendar,
                EmailStoreSpecialFolderKind.Contacts
            }) {
                EmailStoreFolderInfo folder = Assert.Single(session.Folders,
                    candidate => candidate.SpecialFolderKind == role);
                Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier,
                    folder.ClassificationSource);
            }
            Assert.Equal("Renamed but still Inbox", Assert.Single(session.Folders,
                folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Inbox).Name);
            Assert.NotEqual(
                Assert.Single(session.Folders, folder =>
                    folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Root).Id,
                Assert.Single(session.Folders, folder =>
                    folder.SpecialFolderKind == EmailStoreSpecialFolderKind.IpmSubtree).Id);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void MutationPreservesMandatoryFolderDisplayMetadata() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.ConfigureFolderMetadata(writer.MessageStoreRootFolderId.Value, "Korzen skrzynki", null);
                writer.ConfigureFolderMetadata(writer.RootFolderId.Value, "Gora folderow osobistych", "IPF.Note");
                writer.ConfigureFolderMetadata(writer.DeletedItemsFolderId, "Elementy usuniete", "IPF.Note");
                writer.ConfigureFolderMetadata(writer.SearchRootFolderId.Value, "Wyszukiwanie", null);
                writer.ConfigureFolderMetadata(writer.SpamSearchFolderId, "Wyszukiwanie spamu", "IPF.Note");
                writer.Complete();
            }

            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                transaction.CreateFolder("Commit trigger");
                Assert.True(transaction.Commit().Verification?.IsSuccessful);
            }

            using EmailStoreSession session = EmailStoreSession.Open(path);
            Assert.Equal("Korzen skrzynki", Assert.Single(session.Folders,
                folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Root).Name);
            Assert.Equal("Gora folderow osobistych", Assert.Single(session.Folders,
                folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.IpmSubtree).Name);
            Assert.Equal("Elementy usuniete", Assert.Single(session.Folders,
                folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.DeletedItems).Name);
            Assert.Equal("Wyszukiwanie", Assert.Single(session.Folders,
                folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.SearchRoot).Name);
            Assert.Contains(session.Folders, folder => folder.Name == "Wyszukiwanie spamu");
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void MutationKeepsDisplayNameDuplicateSeparateFromSourceIdentifiedSystemFolder() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId duplicate = writer.AddFolder("Deleted Items", containerClass: "IPF.Note");
                writer.AddItem(duplicate, EmailDocument.Create().Subject("Keep duplicate separate"));
                writer.Complete();
            }
            string sourceSystemId;
            string sourceDuplicateId;
            using (EmailStoreSession source = EmailStoreSession.Open(path)) {
                EmailStoreFolderInfo[] matching = source.Folders.Where(folder =>
                    folder.Name == "Deleted Items").ToArray();
                sourceSystemId = Assert.Single(matching, folder =>
                    folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier).Id.Value;
                sourceDuplicateId = Assert.Single(matching, folder =>
                    folder.ClassificationSource == EmailStoreFolderClassificationSource.DisplayName).Id.Value;
            }

            EmailStorePstMutationReport report;
            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                transaction.CreateFolder("Commit trigger");
                report = transaction.Commit();
            }

            Assert.NotEqual(report.FolderIdMap[new EmailStoreFolderId(sourceSystemId)], report.FolderIdMap[new EmailStoreFolderId(sourceDuplicateId)]);
            using EmailStoreSession rewritten = EmailStoreSession.Open(path);
            EmailStoreFolderInfo[] rewrittenMatching = rewritten.Folders.Where(folder =>
                folder.Name == "Deleted Items").ToArray();
            Assert.Equal(2, rewrittenMatching.Length);
            EmailStoreFolderInfo duplicateFolder = Assert.Single(rewrittenMatching, folder =>
                folder.ClassificationSource == EmailStoreFolderClassificationSource.DisplayName);
            Assert.Equal("Keep duplicate separate", Assert.Single(rewritten.EnumerateItems(
                new EmailStoreEnumerationOptions { FolderId = duplicateFolder.Id })
                .Select(reference => rewritten.ReadSummary(reference))).Subject);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void MutationDoesNotAddWriterOwnedSpamSearchFolderWhenSourceDoesNotHaveOne() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.SuppressWriterOwnedSpamSearchFolder();
                writer.AddFolder("Inbox", containerClass: "IPF.Note");
                writer.Complete();
            }
            using (EmailStoreSession source = EmailStoreSession.Open(path)) {
                Assert.DoesNotContain(source.Folders, folder => folder.Name == "SPAM Search Folder 2");
            }

            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                transaction.CreateFolder("Commit trigger");
                Assert.True(transaction.Commit().Verification?.IsSuccessful);
            }

            using EmailStoreSession rewritten = EmailStoreSession.Open(path);
            Assert.DoesNotContain(rewritten.Folders, folder => folder.Name == "SPAM Search Folder 2");
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void FixedSearchFolderNidWithoutWriterProvenanceIsHandledConservatively() {
        string path = TemporaryPstPath();
        try {
            byte[] original = PstTestFileBuilder.Create(includeFixedNidSearchFolder: true);
            File.WriteAllBytes(path, original);
            using var transaction = EmailStorePstMutationTransaction.Open(path);
            transaction.CreateFolder("Commit trigger");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                transaction.Commit());

            Assert.Contains("EMAIL_STORE_PST_MUTATE_SEARCH_FOLDER_STATIC", exception.Message,
                StringComparison.Ordinal);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void VerificationRejectsWriterSeededFoldersAbsentFromSource() {
        string path = TemporaryPstPath();
        try {
            byte[] original = PstTestFileBuilder.Create();
            File.WriteAllBytes(path, original);
            using var transaction = EmailStorePstMutationTransaction.Open(path,
                new EmailStorePstMutationOptions { LossPolicy = OfficeLossPolicy.Report });
            transaction.CreateFolder("Commit trigger");

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                transaction.Commit());

            Assert.Contains("staged PST did not match", exception.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Theory]
    [InlineData(0x8022U)]
    [InlineData(0xA002U)]
    public void MissingOrSelfParentFolderTriggersTheDefaultFidelityGuard(uint parentNid) {
        string path = TemporaryPstPath();
        try {
            byte[] original = PstTestFileBuilder.Create(inboxParentNid: parentNid);
            File.WriteAllBytes(path, original);
            using var transaction = EmailStorePstMutationTransaction.Open(path);
            transaction.CreateFolder("Commit trigger");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                transaction.Commit());

            Assert.Contains("EMAIL_STORE_PST_MUTATE_FOLDER_PARENT_RECOVERED", exception.Message,
                StringComparison.Ordinal);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void MutationPreservesAndAcceptsSurroundingWhitespaceInOrdinaryFolderNames() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddFolder("  Existing folder  ", containerClass: "IPF.Note");
                writer.Complete();
            }

            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                EmailStoreFolderId existingId = Assert.Single(transaction.Folders,
                    folder => folder.Name == "  Existing folder  ").Id;
                transaction.RenameFolder(existingId, "  Renamed folder  ");
                transaction.CreateFolder("  Created folder  ", containerClass: "IPF.Note");
                Assert.True(transaction.Commit().Verification?.IsSuccessful);
            }

            using EmailStoreSession rewritten = EmailStoreSession.Open(path);
            Assert.Single(rewritten.Folders, folder => folder.Name == "  Renamed folder  ");
            Assert.Single(rewritten.Folders, folder => folder.Name == "  Created folder  ");
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void DeepFolderHierarchyMappingIsLinearAndCancellationAware() {
        string sourcePath = TemporaryPstPath();
        string destinationPath = TemporaryPstPath();
        const int depth = 20000;
        try {
            using (EmailStorePstWriter sourceWriter = EmailStorePstWriter.Create(sourcePath)) {
                sourceWriter.Complete();
            }
            using var transaction = EmailStorePstMutationTransaction.Open(sourcePath,
                new EmailStorePstMutationOptions { MaxFolderCount = depth + 100 });
            EmailStoreFolderId parent = transaction.RootFolderId;
            for (int index = 0; index < depth; index++) {
                parent = transaction.CreateFolder("Level " + index.ToString(), parent);
            }

            using var destinationWriter = EmailStorePstWriter.Create(destinationPath,
                new EmailStorePstWriterOptions { MaxFolders = depth + 100 });
            var folderMap = new Dictionary<string, string>(StringComparer.Ordinal);
            var parentMap = new Dictionary<string, string?>(StringComparer.Ordinal);
            var stopwatch = System.Diagnostics.Stopwatch.StartNew();

            transaction.BuildFolderMap(destinationWriter, folderMap, parentMap,
                CancellationToken.None);

            stopwatch.Stop();
            Assert.Equal(transaction.Folders.Count, folderMap.Count);
            Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10),
                "Deep hierarchy mapping took " + stopwatch.Elapsed + ".");
            using var cancelled = new CancellationTokenSource();
            cancelled.Cancel();
            Assert.Throws<OperationCanceledException>(() => transaction.BuildFolderMap(
                destinationWriter, new Dictionary<string, string>(),
                new Dictionary<string, string?>(), cancelled.Token));
        } finally {
            TryDelete(sourcePath);
            TryDelete(destinationPath);
        }
    }

    [Fact]
    public void PathIdentityUsesTheActualDirectoryCaseBehavior() {
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-path-identity-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "Mailbox.pst");
        string alias = Path.Combine(directory, "MAILBOX.PST");
        try {
            File.WriteAllText(path, "identity");
            bool actualCaseInsensitive = File.Exists(alias);

            Assert.Equal(EmailStorePathIdentity.Normalize(path, caseInsensitive: true),
                EmailStorePathIdentity.Normalize(alias, caseInsensitive: true));
            Assert.NotEqual(EmailStorePathIdentity.Normalize(path, caseInsensitive: false),
                EmailStorePathIdentity.Normalize(alias, caseInsensitive: false));
            Assert.Equal(actualCaseInsensitive, EmailStorePathIdentity.IsCaseInsensitiveFileSystem(path));
            Assert.Equal(actualCaseInsensitive, EmailStorePathIdentity.AreEquivalent(path, alias));
            string root = Path.GetPathRoot(directory)!;
            Assert.True(EmailStorePathIdentity.IsSameOrDescendant(
                Path.Combine(root, "officeimo-root-descendant"), root));
        } finally {
            try { Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void PathIdentityUsesTheCaseBehaviorOfAnEmptyDirectoryEntry() {
        string parent = Path.Combine(Path.GetTempPath(),
            "officeimo-empty-path-identity-" + Guid.NewGuid().ToString("N"));
        string directory = Path.Combine(parent, "EmptyMailboxDirectory");
        string alias = Path.Combine(parent, "EMPTYMAILBOXDIRECTORY");
        try {
            Directory.CreateDirectory(directory);
            bool actualCaseInsensitive = Directory.Exists(alias);

            Assert.Equal(actualCaseInsensitive,
                EmailStorePathIdentity.IsCaseInsensitiveFileSystem(directory));
        } finally {
            try { Directory.Delete(parent, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void UnixPathReplacementWithMatchingBytesAndTimestampAbortsMutation() {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string path = TemporaryPstPath();
        string replacement = string.Concat(path, ".replacement");
        try {
            CreateSource(path);
            byte[] original = File.ReadAllBytes(path);
            DateTime timestamp = File.GetLastWriteTimeUtc(path);
            using EmailStorePstMutationTransaction transaction = EmailStorePstMutationTransaction.Open(path);
            EmailStoreFolderId inbox = Assert.Single(transaction.Folders, folder => folder.Name == "Inbox").Id;
            transaction.RenameFolder(inbox, "Must not commit");

            File.WriteAllBytes(replacement, original);
            File.SetLastWriteTimeUtc(replacement, timestamp);
            File.Move(replacement, path, overwrite: true);
            Assert.Equal(original.Length, new FileInfo(path).Length);
            Assert.Equal(timestamp, File.GetLastWriteTimeUtc(path));

            IOException exception = Assert.Throws<IOException>(() => transaction.Commit());
            Assert.Contains("identity changed", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            TryDelete(replacement);
            TryDelete(path);
        }
    }

    [Fact]
    public void PhysicalPathAliasesCannotBypassBackupOrMutationLockOwnership() {
        string container = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-alias-" + Guid.NewGuid().ToString("N"));
        string sourceDirectory = Path.Combine(container, "source");
        string aliasDirectory = Path.Combine(container, "alias");
        string sourcePath = Path.Combine(sourceDirectory, "mailbox.pst");
        bool aliasCreated = false;
        try {
            Directory.CreateDirectory(sourceDirectory);
            CreateSource(sourcePath);
            try {
                Directory.CreateSymbolicLink(aliasDirectory, sourceDirectory);
                aliasCreated = true;
            } catch (UnauthorizedAccessException) when (
                System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(
                    System.Runtime.InteropServices.OSPlatform.Windows)) {
                return;
            } catch (IOException) when (
                System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(
                    System.Runtime.InteropServices.OSPlatform.Windows)) {
                return;
            }
            string aliasPath = Path.Combine(aliasDirectory, "mailbox.pst");

            Assert.True(EmailStorePathIdentity.AreEquivalent(sourcePath, aliasPath));
            Assert.Equal(EmailStorePathIdentity.Normalize(sourcePath),
                EmailStorePathIdentity.Normalize(aliasPath));
            Assert.Throws<ArgumentException>(() => EmailStorePstMutationTransaction.Open(sourcePath,
                new EmailStorePstMutationOptions {
                    BackupPath = aliasPath,
                    OverwriteBackup = true
                }));
            using (EmailStorePstMutationTransaction first =
                   EmailStorePstMutationTransaction.Open(sourcePath)) {
                IOException exception = Assert.Throws<IOException>(() =>
                    EmailStorePstMutationTransaction.Open(aliasPath));
                Assert.Contains("already owns", exception.Message, StringComparison.OrdinalIgnoreCase);
            }
        } finally {
            if (aliasCreated && Directory.Exists(aliasDirectory)) Directory.Delete(aliasDirectory);
            if (Directory.Exists(container)) Directory.Delete(container, recursive: true);
        }
    }

    [Fact]
    public void PhysicalFileAliasCommitsAgainstResolvedSource() {
        string container = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-file-alias-" + Guid.NewGuid().ToString("N"));
        string sourceDirectory = Path.Combine(container, "source");
        string aliasDirectory = Path.Combine(container, "alias");
        string sourcePath = Path.Combine(sourceDirectory, "mailbox.pst");
        string aliasPath = Path.Combine(aliasDirectory, "mailbox-link.pst");
        try {
            Directory.CreateDirectory(sourceDirectory);
            Directory.CreateDirectory(aliasDirectory);
            CreateSource(sourcePath);
            try {
                File.CreateSymbolicLink(aliasPath, sourcePath);
            } catch (UnauthorizedAccessException) when (
                System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(
                    System.Runtime.InteropServices.OSPlatform.Windows)) {
                return;
            } catch (IOException) when (
                System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(
                    System.Runtime.InteropServices.OSPlatform.Windows)) {
                return;
            }

            EmailStorePstMutationReport report;
            using (EmailStorePstMutationTransaction transaction =
                   EmailStorePstMutationTransaction.Open(aliasPath)) {
                Assert.Equal(EmailStorePathIdentity.ResolvePhysicalPath(sourcePath),
                    transaction.SourcePath);
                Assert.Empty(Directory.GetFiles(sourceDirectory, ".officeimo-pst-*.lock"));
                Assert.Empty(Directory.GetFiles(aliasDirectory, ".officeimo-pst-*.lock"));
                transaction.CreateFolder("Committed through alias");
                report = transaction.Commit();
            }

            FileSystemInfo? linkTarget = File.ResolveLinkTarget(aliasPath, returnFinalTarget: true);
            Assert.NotNull(linkTarget);
            Assert.True(EmailStorePathIdentity.AreEquivalent(sourcePath, linkTarget!.FullName));
            Assert.Equal(EmailStorePathIdentity.ResolvePhysicalPath(sourcePath), report.SourcePath);
            using EmailStoreSession session = EmailStoreSession.Open(sourcePath);
            Assert.Contains(session.Folders, folder => folder.Name == "Committed through alias");
        } finally {
            if (Directory.Exists(container)) Directory.Delete(container, recursive: true);
        }
    }
#endif

    [Fact]
    public void HardlinkAliasesCannotBypassMutationLockOwnership() {
        string container = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-hardlink-" + Guid.NewGuid().ToString("N"));
        string sourceDirectory = Path.Combine(container, "source");
        string aliasDirectory = Path.Combine(container, "alias");
        string sourcePath = Path.Combine(sourceDirectory, "mailbox.pst");
        string aliasPath = Path.Combine(aliasDirectory, "mailbox-hardlink.pst");
        try {
            Directory.CreateDirectory(sourceDirectory);
            Directory.CreateDirectory(aliasDirectory);
            CreateSource(sourcePath);
            CreateHardLink(aliasPath, sourcePath);

            Assert.True(EmailStorePathIdentity.AreEquivalent(sourcePath, aliasPath));
            using (EmailStorePstMutationTransaction first = EmailStorePstMutationTransaction.Open(sourcePath)) {
                IOException exception = Assert.Throws<IOException>(() =>
                    EmailStorePstMutationTransaction.Open(aliasPath));
                Assert.Contains("already owns", exception.Message, StringComparison.OrdinalIgnoreCase);
            }
        } finally {
            if (Directory.Exists(container)) Directory.Delete(container, recursive: true);
        }
    }

    [Fact]
    public void WindowsLocalAndUncAliasesCannotBypassMutationLockOwnershipWhenAvailable() {
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string sourcePath = TemporaryPstPath();
        try {
            string root = Path.GetPathRoot(sourcePath)!;
            if (root.Length < 2 || root[1] != ':') return;
            string uncPath = "\\\\localhost\\" + char.ToLowerInvariant(root[0]) + "$" + sourcePath.Substring(2);
            string? uncDirectory = Path.GetDirectoryName(uncPath);
            if (string.IsNullOrEmpty(uncDirectory) || !Directory.Exists(uncDirectory)) return;
            CreateSource(sourcePath);

            Assert.True(EmailStorePathIdentity.AreEquivalent(sourcePath, uncPath));
            using (EmailStorePstMutationTransaction first = EmailStorePstMutationTransaction.Open(sourcePath)) {
                IOException exception = Assert.Throws<IOException>(() =>
                    EmailStorePstMutationTransaction.Open(uncPath));
                Assert.Contains("already owns", exception.Message, StringComparison.OrdinalIgnoreCase);
            }
        } finally {
            TryDelete(sourcePath);
        }
    }

    [Fact]
    public void MutationLockRejectsASecondOfficeIMOTransactionForTheSamePath() {
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            using (EmailStorePstMutationTransaction first = EmailStorePstMutationTransaction.Open(path)) {
                IOException exception = Assert.Throws<IOException>(() =>
                    EmailStorePstMutationTransaction.Open(path));
                Assert.Contains("already owns", exception.Message, StringComparison.OrdinalIgnoreCase);
            }
            using EmailStorePstMutationTransaction reopened = EmailStorePstMutationTransaction.Open(path);
            Assert.NotEmpty(reopened.Folders);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void WriterOwnedSearchFolderRejectsAddedAndMovedItemsBeforeCommit() {
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            using EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(path);
            EmailStoreFolderId searchFolder = Assert.Single(transaction.Folders,
                folder => folder.Name == "SPAM Search Folder 2").Id;
            EmailStoreItemId item = transaction.EnumerateItems().First().Id;

            Assert.Throws<InvalidOperationException>(() => transaction.AddItem(
                searchFolder, EmailDocument.Create().Subject("Not searchable")).Value);
            Assert.Throws<InvalidOperationException>(() => transaction.MoveItem(item, searchFolder));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Disposing_uncommitted_transaction_leaves_source_bytes_unchanged() {
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            byte[] before = File.ReadAllBytes(path);
            using (EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(path)) {
                EmailStoreFolderId inbox = Assert.Single(transaction.Folders,
                    folder => folder.Name == "Inbox").Id;
                transaction.RenameFolder(inbox, "Not committed");
            }
            Assert.Equal(before, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Recursive_folder_delete_is_explicit_and_folder_cycles_are_rejected() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId parent = writer.AddFolder("Parent");
                EmailStoreFolderId child = writer.AddFolder("Child", parent);
                writer.AddItem(child, EmailDocument.Create()
                    .Subject("Nested")
                    .MessageClass("IPM.Note"));
                writer.Complete();
            }

            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                EmailStorePstMutationFolder parent = Assert.Single(transaction.Folders,
                    folder => folder.Name == "Parent");
                EmailStorePstMutationFolder child = Assert.Single(transaction.Folders,
                    folder => folder.Name == "Child");
                Assert.Throws<InvalidOperationException>(() =>
                    transaction.MoveFolder(parent.Id, child.Id));
                Assert.Throws<InvalidOperationException>(() =>
                    transaction.DeleteFolder(parent.Id));
                transaction.DeleteFolder(parent.Id, recursive: true);
                EmailStorePstMutationReport report = transaction.Commit();
                Assert.Equal(2, report.DeletedFolders);
                Assert.Equal(1, report.DeletedItems);
                Assert.True(report.Verification?.IsSuccessful);
            }

            using EmailStoreSession result = EmailStoreSession.Open(path);
            Assert.DoesNotContain(result.Folders, folder =>
                folder.Name == "Parent" || folder.Name == "Child");
            Assert.Empty(result.EnumerateItems());
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void MoveFolderRejectsAnExistingAncestorCycleInsteadOfLooping() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddFolder("First");
                writer.AddFolder("Second");
                writer.AddFolder("Moved");
                writer.Complete();
            }
            using EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(path);
            EmailStorePstMutationFolder first = Assert.Single(transaction.Folders,
                folder => folder.Name == "First");
            EmailStorePstMutationFolder second = Assert.Single(transaction.Folders,
                folder => folder.Name == "Second");
            EmailStorePstMutationFolder moved = Assert.Single(transaction.Folders,
                folder => folder.Name == "Moved");
            FieldInfo foldersField = typeof(EmailStorePstMutationTransaction).GetField(
                "_folders", BindingFlags.Instance | BindingFlags.NonPublic)!;
            var folders = (IDictionary)foldersField.GetValue(transaction)!;
            object firstState = folders[first.Id.Value]!;
            object secondState = folders[second.Id.Value]!;
            PropertyInfo parentId = firstState.GetType().GetProperty(
                "ParentId", BindingFlags.Instance | BindingFlags.NonPublic)!;
            parentId.SetValue(firstState, second.Id.Value);
            parentId.SetValue(secondState, first.Id.Value);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                transaction.MoveFolder(moved.Id, first.Id));

            Assert.Contains("already contains a cycle", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void CopyFolderRejectsAnExistingDescendantCycleBeforeStagingChanges() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddFolder("First");
                writer.AddFolder("Second");
                writer.AddFolder("Destination");
                writer.Complete();
            }
            using EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(path);
            EmailStorePstMutationFolder first = Assert.Single(transaction.Folders,
                folder => folder.Name == "First");
            EmailStorePstMutationFolder second = Assert.Single(transaction.Folders,
                folder => folder.Name == "Second");
            EmailStorePstMutationFolder destination = Assert.Single(transaction.Folders,
                folder => folder.Name == "Destination");
            int before = transaction.Folders.Count;
            FieldInfo foldersField = typeof(EmailStorePstMutationTransaction).GetField(
                "_folders", BindingFlags.Instance | BindingFlags.NonPublic)!;
            var folders = (IDictionary)foldersField.GetValue(transaction)!;
            object firstState = folders[first.Id.Value]!;
            object secondState = folders[second.Id.Value]!;
            PropertyInfo parentId = firstState.GetType().GetProperty(
                "ParentId", BindingFlags.Instance | BindingFlags.NonPublic)!;
            parentId.SetValue(firstState, second.Id.Value);
            parentId.SetValue(secondState, first.Id.Value);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                transaction.CopyFolder(first.Id, destination.Id, includeDescendants: true));

            Assert.Contains("already contains a cycle", exception.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.Equal(before, transaction.Folders.Count);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void InvalidMandatoryFolderParentTriggersTheDefaultFidelityGuard() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) writer.Complete();
            byte[] original = File.ReadAllBytes(path);
            using var transaction = EmailStorePstMutationTransaction.Open(path);
            EmailStoreFolderId ipmSubtreeId = Assert.Single(transaction.Folders,
                folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.IpmSubtree).Id;
            FieldInfo foldersField = typeof(EmailStorePstMutationTransaction).GetField(
                "_folders", BindingFlags.Instance | BindingFlags.NonPublic)!;
            var folders = (IDictionary)foldersField.GetValue(transaction)!;
            object ipmSubtree = folders[ipmSubtreeId.Value]!;
            PropertyInfo parentId = ipmSubtree.GetType().GetProperty(
                "ParentId", BindingFlags.Instance | BindingFlags.NonPublic)!;
            parentId.SetValue(ipmSubtree, ipmSubtreeId.Value);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                transaction.Commit());

            Assert.Contains("EMAIL_STORE_PST_MUTATE_FOLDER_PARENT_RECOVERED", exception.Message,
                StringComparison.Ordinal);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void RecursiveDeleteRejectsMalformedMandatoryDescendants() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddFolder("Ordinary parent");
                writer.Complete();
            }
            byte[] original = File.ReadAllBytes(path);
            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                EmailStorePstMutationFolder ordinary = Assert.Single(transaction.Folders,
                    folder => folder.Name == "Ordinary parent");
                EmailStoreFolderId ipmSubtreeId = Assert.Single(transaction.Folders,
                    folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.IpmSubtree).Id;
                FieldInfo foldersField = typeof(EmailStorePstMutationTransaction).GetField(
                    "_folders", BindingFlags.Instance | BindingFlags.NonPublic)!;
                var folders = (IDictionary)foldersField.GetValue(transaction)!;
                object ipmSubtree = folders[ipmSubtreeId.Value]!;
                PropertyInfo parentId = ipmSubtree.GetType().GetProperty(
                    "ParentId", BindingFlags.Instance | BindingFlags.NonPublic)!;
                parentId.SetValue(ipmSubtree, ordinary.Id.Value);

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    transaction.DeleteFolder(ordinary.Id, recursive: true));

                Assert.Contains("mandatory PST folder", exception.Message, StringComparison.Ordinal);
                Assert.Contains(transaction.Folders, folder => folder.Id == ordinary.Id);
                if (transaction.AllowsConcurrentReaders) {
                    Assert.Equal(original, File.ReadAllBytes(path));
                }
            }
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void LinuxAllowsCaseDistinctBackupAndSourcePaths() {
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Linux)) return;
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-backup-case-" + Guid.NewGuid().ToString("N"));
        string source = Path.Combine(directory, "Archive.pst");
        string backup = Path.Combine(directory, "archive.pst");
        try {
            Directory.CreateDirectory(directory);
            CreateSource(source);

            using EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(source,
                    new EmailStorePstMutationOptions { BackupPath = backup });

            Assert.NotEmpty(transaction.Folders);
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void Commit_without_an_effective_mutation_is_rejected_without_rewriting() {
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            byte[] before = File.ReadAllBytes(path);
            using (EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(path)) {
                Assert.Throws<InvalidOperationException>(() => transaction.Commit());
            }
            Assert.Equal(before, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Ansi_pst_is_rejected_instead_of_silently_converted_during_mutation() {
        string path = TemporaryPstPath();
        try {
            byte[] bytes = PstTestFileBuilder.Create(ansi: true);
            File.WriteAllBytes(path, bytes);
            Assert.Throws<NotSupportedException>(() =>
                EmailStorePstMutationTransaction.Open(path));
            Assert.Equal(bytes, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Password_protected_pst_is_rejected_when_protection_cannot_be_preserved() {
        string path = TemporaryPstPath();
        try {
            const string password = "OfficeIMO";
            uint checksum = PstPassword.ComputeChecksum(Encoding.ASCII.GetBytes(password));
            byte[] bytes = PstTestFileBuilder.Create(storePasswordChecksum: checksum);
            File.WriteAllBytes(path, bytes);

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
                EmailStorePstMutationTransaction.Open(path,
                    new EmailStorePstMutationOptions { PstPassword = password }));

            Assert.Contains("cannot preserve password protection", exception.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.Equal(bytes, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Late_source_read_diagnostics_abort_default_mutation() {
        string path = TemporaryPstPath();
        try {
            byte[] bytes = PstTestFileBuilder.Create(includeEmbeddedMessage: true);
            File.WriteAllBytes(path, bytes);
            using var transaction = EmailStorePstMutationTransaction.Open(path,
                new EmailStorePstMutationOptions { MaxNestedMessageDepth = 0 });
            EmailStoreFolderId inbox = Assert.Single(transaction.Folders, folder => folder.Name == "Inbox").Id;
            transaction.RenameFolder(inbox, "Inbox renamed");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                transaction.Commit());

            Assert.Contains("EMAIL_STORE_PST_EMBEDDED_DEPTH_LIMIT", exception.Message,
                StringComparison.Ordinal);
            Assert.Equal(bytes, File.ReadAllBytes(path));
        } finally {
            TryDelete(path);
        }
    }

    private static void CreateSource(string path) {
        using var writer = EmailStorePstWriter.Create(path,
            new EmailStorePstWriterOptions { DisplayName = "Mutation source" });
        EmailStoreFolderId inbox = writer.AddFolder("Inbox", containerClass: "IPF.Note");
        foreach (string subject in new[] { "Move me", "Replace me", "Delete me" }) {
            writer.AddItem(inbox, EmailDocument.Create()
                .Subject(subject)
                .MessageClass("IPM.Note"));
        }
        writer.Complete();
    }

    private static string TemporaryPstPath() => Path.Combine(Path.GetTempPath(),
        string.Concat("officeimo-pst-mutation-", Guid.NewGuid().ToString("N"), ".pst"));

    private static void CreateHardLink(string alias, string source) {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            if (!CreateHardLinkWindows(alias, source, IntPtr.Zero)) {
                throw new IOException("Unable to create a Windows hard link for the mutation-lock contract.");
            }
        } else if (CreateHardLinkUnix(source, alias) != 0) {
            throw new IOException("Unable to create a POSIX hard link for the mutation-lock contract.");
        }
    }

    [Fact]
    public void MutationLockReportsAndHonorsOrdinaryReaderCompatibility() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) writer.Complete();
            byte[] original = File.ReadAllBytes(path);
            using var transaction = EmailStorePstMutationTransaction.Open(path);

            if (transaction.AllowsConcurrentReaders) {
                Assert.Equal(original, File.ReadAllBytes(path));
                using EmailStoreSession reader = EmailStoreSession.Open(path);
                Assert.Equal(transaction.Folders.Count, reader.Folders.Count);
            } else {
                Assert.Throws<IOException>(() => File.ReadAllBytes(path));
            }
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void WindowsMutationSourceBlocksInPlaceWritersWhileItIsParsedAndStaged() {
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            using EmailStorePstMutationTransaction transaction =
                EmailStorePstMutationTransaction.Open(path);

            Assert.Throws<IOException>(() => {
                using var competingWriter = new FileStream(path, FileMode.Open,
                    FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
            });
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void WindowsPhysicalMutationLockBlocksWritersAfterTheParserHandleCloses() {
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            using var source = new FileStream(path, FileMode.Open, FileAccess.Read,
                FileShare.Read, 64 * 1024, FileOptions.RandomAccess);
            PstMutationTransactionLock physicalLock =
                PstMutationTransactionLock.Acquire(path, source.SafeFileHandle);
            source.Dispose();
            try {
                Assert.Throws<IOException>(() => {
                    using var competingWriter = new FileStream(path, FileMode.Open,
                        FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
                });
            } finally {
                physicalLock.Dispose();
            }

            using var writerAfterRelease = new FileStream(path, FileMode.Open,
                FileAccess.Write, FileShare.ReadWrite | FileShare.Delete);
        } finally {
            TryDelete(path);
        }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void UnixMutationCanReplaceAReadOnlyPstInAWritableDirectory() {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string path = TemporaryPstPath();
        try {
            CreateSource(path);
            File.SetUnixFileMode(path, UnixFileMode.UserRead | UnixFileMode.GroupRead |
                UnixFileMode.OtherRead);

            using (var transaction = EmailStorePstMutationTransaction.Open(path)) {
                transaction.CreateFolder("Committed from read-only source");
                Assert.True(transaction.Commit().Verification?.IsSuccessful);
            }

            using EmailStoreSession session = EmailStoreSession.Open(path);
            Assert.Contains(session.Folders, folder =>
                folder.Name == "Committed from read-only source");
        } finally {
            try {
                if (File.Exists(path)) File.SetUnixFileMode(path,
                    UnixFileMode.UserRead | UnixFileMode.UserWrite);
            } catch (IOException) { }
            TryDelete(path);
        }
    }
#endif

    [Fact]
    public void UnixMutationLockDescriptorsAreOpenedCloseOnExec() {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        int expected = RuntimeInformation.IsOSPlatform(OSPlatform.OSX)
            ? 0x01000000
            : 0x00080000;
        Assert.Equal(expected, PstMutationTransactionLock.GetUnixOpenFlags() & expected);
        Assert.Equal(0, PstMutationTransactionLock.GetUnixOpenFlags() & 3);
    }

    [DllImport("kernel32.dll", EntryPoint = "CreateHardLinkW", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CreateHardLinkWindows(string fileName, string existingFileName,
        IntPtr securityAttributes);

    [DllImport("libc", EntryPoint = "link", CharSet = CharSet.Ansi, SetLastError = true)]
    private static extern int CreateHardLinkUnix(string existingPath, string newPath);

    private static void TryDelete(string path) {
        try { if (File.Exists(path)) File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
