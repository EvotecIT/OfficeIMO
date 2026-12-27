using OfficeIMO.Email;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OfficeIMO.Email.Store.Tests;

public sealed class MailboxDirectorySessionTests(Xunit.Abstractions.ITestOutputHelper output) {
    [Fact]
    public void ContentFingerprintUsesStructuredFileBoundaries() {
        string firstRoot = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-fingerprint-a-" + Guid.NewGuid().ToString("N"));
        string secondRoot = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-fingerprint-b-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(firstRoot);
            Directory.CreateDirectory(secondRoot);
            File.WriteAllBytes(Path.Combine(firstRoot, "a.eml"),
                new byte[] { (byte)'X', 0, (byte)'b', (byte)'.', (byte)'e', (byte)'m', (byte)'l', 0, (byte)'Y' });
            File.WriteAllBytes(Path.Combine(secondRoot, "a.eml"), new byte[] { (byte)'X' });
            File.WriteAllBytes(Path.Combine(secondRoot, "b.eml"), new byte[] { (byte)'Y' });
            var options = new EmailStoreReaderOptions();
            using var first = new MailboxDirectoryStoreSessionBackend(
                firstRoot, options, CancellationToken.None);
            using var second = new MailboxDirectoryStoreSessionBackend(
                secondRoot, options, CancellationToken.None);

            Assert.NotEqual(first.GetContentFingerprint(CancellationToken.None),
                second.GetContentFingerprint(CancellationToken.None));
        } finally {
            if (Directory.Exists(firstRoot)) Directory.Delete(firstRoot, recursive: true);
            if (Directory.Exists(secondRoot)) Directory.Delete(secondRoot, recursive: true);
        }
    }

    [Fact]
    public void FingerprintsTellAnExactReceivedTimeFromAFileTime() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-mailbox-received-" + Guid.NewGuid().ToString("N"));
        try {
            foreach (string directory in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, "Inbox", directory));
            string message = Path.Combine(root, "Inbox", "new", "1.officeimo");
            // The exact time goes before this header, and a file time after it, so the message reads differently.
            File.WriteAllText(message, "Received: by example.com; Thu, 1 Jan 2026 10:00:00 +0000\r\nSubject: Message\r\n\r\nBody");
            var written = new DateTime(2026, 1, 5, 9, 30, 0, DateTimeKind.Utc);
            File.SetLastWriteTimeUtc(message, written);
            string manifest = Path.Combine(root, "officeimo-email-store-export.tsv");

            File.WriteAllText(manifest, "RelativePath\tMaildirFlags\nInbox/new/1.officeimo\t\n");
            var fileTime = Read();
            File.WriteAllText(manifest, "RelativePath\tMaildirFlags\tReceivedAtUtc\nInbox/new/1.officeimo\t\t" +
                new DateTimeOffset(written).ToString("O", CultureInfo.InvariantCulture) + "\n");
            var exact = Read();

            Assert.NotEqual(fileTime.Received, exact.Received);
            Assert.NotEqual(fileTime.Catalog, exact.Catalog);
            Assert.NotEqual(fileTime.Content, exact.Content);
        } finally {
            Directory.Delete(root, recursive: true);
        }

        (DateTimeOffset? Received, string Catalog, string Content) Read() {
            using var backend = new MailboxDirectoryStoreSessionBackend(root, new EmailStoreReaderOptions(), CancellationToken.None);
            EmailStoreItemReference item = Assert.Single(backend.EnumerateItems(new EmailStoreEnumerationOptions(), CancellationToken.None));
            return (backend.ReadItem(item, EmailStoreItemReadOptions.Defaults, CancellationToken.None).Document.ReceivedDate,
                backend.GetCatalogFingerprint(CancellationToken.None), backend.GetContentFingerprint(CancellationToken.None));
        }
    }

    [Fact]
    public void TrailingSeparatorNormalizationPreservesFilesystemRoots() {
        string root = Path.GetPathRoot(Path.GetFullPath(Path.GetTempPath()))!;
        string nested = Path.Combine(root, "mailbox") + Path.DirectorySeparatorChar;

        Assert.Equal(root,
            MailboxDirectoryStoreSessionBackend.TrimTrailingDirectorySeparators(root));
        Assert.Equal(Path.Combine(root, "mailbox"),
            MailboxDirectoryStoreSessionBackend.TrimTrailingDirectorySeparators(nested));
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void WindowsMailboxRootAliasUsesItsPhysicalIdentityForSafeReads() {
        if (!OperatingSystem.IsWindows()) return;
        string physicalRoot = CreateMailboxDirectory();
        string aliasRoot = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-root-alias-" + Guid.NewGuid().ToString("N"));
        try {
            try {
                Directory.CreateSymbolicLink(aliasRoot, physicalRoot);
            } catch (Exception exception) when (
                exception is IOException || exception is UnauthorizedAccessException
                || exception is PlatformNotSupportedException) {
                return;
            }

            using EmailStore session = EmailStore.Open(aliasRoot);
            EmailStoreItemReference reference = Assert.Single(
                session.EnumerateItems(), item =>
                    session.ReadSummary(item).Subject == "Apple directory message");

            Assert.Equal("Apple directory message",
                session.ReadItem(reference).Document.Subject);
        } finally {
            if (Directory.Exists(aliasRoot)) Directory.Delete(aliasRoot);
            if (Directory.Exists(physicalRoot)) {
                Directory.Delete(physicalRoot, recursive: true);
            }
        }
    }
#endif

    [Fact]
    public void FilesystemCaseDetectionUsesExistingNamedAncestorsForNumericDirectories() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-case-ancestor-" + Guid.NewGuid().ToString("N"));
        string numeric = Path.Combine(root, "123456");
        try {
            Directory.CreateDirectory(numeric);

            Assert.Equal(
                EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root),
                EmailStorePathIdentity.IsCaseInsensitiveFileSystem(numeric));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void MailboxDirectorySkipsNamedPipeCandidatesWithoutBlocking() {
        if (OperatingSystem.IsWindows()) return;
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-fifo-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            string fifo = Path.Combine(root, "blocking.emlx");
            Assert.Equal(0, CreateNamedPipe(fifo, 0x180));

            var stopwatch = Stopwatch.StartNew();
            using EmailStore session = EmailStore.Open(root);
            stopwatch.Stop();

            Assert.Empty(session.EnumerateItems());
            Assert.Contains(session.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_DIRECTORY_SPECIAL_FILE_SKIPPED");
            Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(2), stopwatch.Elapsed.ToString());
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MailboxRegularFileCheckRejectsSeekableDeviceDescriptors() {
        if (OperatingSystem.IsWindows()) return;
        int descriptor = OpenNamedPipe("/dev/null", 0);
        Assert.True(descriptor >= 0);
        Type backend = typeof(EmailStore).Assembly.GetType(
            "OfficeIMO.Email.Store.MailboxDirectoryStoreSessionBackend",
            throwOnError: true)!;
        System.Reflection.MethodInfo method = backend.GetMethod(
            "IsRegularUnixDescriptor",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
        try {
            Assert.False(Assert.IsType<bool>(method.Invoke(null,
                new object[] { descriptor })));
        } finally {
            CloseDescriptor(descriptor);
        }
    }

    [Fact]
    public async Task MailboxDirectoryReadRejectsFileReplacedWithNamedPipeWithoutBlocking() {
        if (OperatingSystem.IsWindows()) return;
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-fifo-swap-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            string path = Path.Combine(root, "message.eml");
            File.WriteAllText(path, "Subject: Safe\r\n\r\nBody");
            using EmailStore session = EmailStore.Open(root);
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            File.Delete(path);
            Assert.Equal(0, CreateNamedPipe(path, 0x180));

            using var readStarted = new ManualResetEventSlim();
            Task<Exception> read = Task.Factory.StartNew(
                () => {
                    readStarted.Set();
                    return Record.Exception(() => session.ReadItem(reference));
                },
                CancellationToken.None,
                TaskCreationOptions.LongRunning,
                TaskScheduler.Default);
            Assert.True(readStarted.Wait(TimeSpan.FromSeconds(2)), "The dedicated reader did not start.");
            bool completedWithoutWriter = ReferenceEquals(
                await Task.WhenAny(read, Task.Delay(TimeSpan.FromMilliseconds(500))),
                read);
            if (!completedWithoutWriter) {
                int nonBlocking = OperatingSystem.IsMacOS() ? 0x0004 : 0x0800;
                int descriptor = OpenNamedPipe(path, 0x0002 | nonBlocking);
                if (descriptor >= 0) CloseDescriptor(descriptor);
                Assert.Same(read, await Task.WhenAny(read, Task.Delay(TimeSpan.FromSeconds(2))));
            }

            Assert.True(completedWithoutWriter, "Reading a swapped FIFO waited for a writer.");
            Assert.IsType<IOException>(await read);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MailboxDirectoryReadRejectsParentDirectoryReplacedWithSymlink() {
        if (OperatingSystem.IsWindows()) return;
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-parent-swap-" + Guid.NewGuid().ToString("N"));
        string outside = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-parent-target-" + Guid.NewGuid().ToString("N"));
        string indexedDirectory = Path.Combine(root, "Inbox");
        try {
            Directory.CreateDirectory(indexedDirectory);
            Directory.CreateDirectory(outside);
            File.WriteAllText(Path.Combine(indexedDirectory, "message.eml"),
                "Subject: Indexed\r\n\r\nSafe");
            File.WriteAllText(Path.Combine(outside, "message.eml"),
                "Subject: Outside\r\n\r\nUnsafe");
            using EmailStore session = EmailStore.Open(root);
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            Directory.Delete(indexedDirectory, recursive: true);
            Directory.CreateSymbolicLink(indexedDirectory, outside);

            Assert.Throws<IOException>(() => session.ReadItem(reference));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
            if (Directory.Exists(outside)) Directory.Delete(outside, recursive: true);
        }
    }

    [DllImport("libc", EntryPoint = "mkfifo", SetLastError = true, CharSet = CharSet.Ansi)]
    private static extern int CreateNamedPipe(string path, uint mode);

    [DllImport("libc", EntryPoint = "open", SetLastError = true, CharSet = CharSet.Ansi)]
    private static extern int OpenNamedPipe(string path, int flags);

    [DllImport("libc", EntryPoint = "close", SetLastError = true)]
    private static extern int CloseDescriptor(int descriptor);
#endif

    [Fact]
    public void Opens_apple_mail_and_maildir_trees_as_one_lazy_store() {
        string root = CreateMailboxDirectory();
        try {
            Assert.Equal(EmailStoreFormat.MailboxDirectory, EmailStore.DetectFormat(root));
            using EmailStore session = EmailStore.Open(root);

            Assert.Equal(EmailStoreFormat.MailboxDirectory, session.Format);
            Assert.Equal(2, session.Folders.Count);
            EmailStoreFolderInfo inbox = Assert.Single(session.Folders, folder => folder.Name == "Inbox");
            EmailStoreFolderInfo sent = Assert.Single(session.Folders, folder => folder.Name == "Sent");
            Assert.Equal(1, inbox.ItemCount);
            Assert.Equal(1, sent.ItemCount);

            EmailStoreItemReference inboxReference = Assert.Single(session.EnumerateItems(
                new EmailStoreScope { FolderId = inbox.Id }));
            EmailStoreItemReference sentReference = Assert.Single(session.EnumerateItems(
                new EmailStoreScope { FolderId = sent.Id }));
            Assert.Contains("123.emlx", inboxReference.Id.Value);
            Assert.Contains("maildir-message", sentReference.Id.Value);
            Assert.Equal("Apple directory message", session.ReadItem(inboxReference).Document.Subject);
            Assert.Equal("Maildir message", session.ReadItem(sentReference).Document.Subject);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void Materializes_and_searches_a_mailbox_directory_through_shared_store_contracts() {
        string root = CreateMailboxDirectory();
        try {
            using EmailStore session = EmailStore.Open(root);

            EmailStoreSearchResult search = Assert.Single(session.Search(
                new EmailStoreQuery { SubjectContains = "maildir", MaxResults = 1 }).Results);
            EmailStoreReadResult materialized = EmailStore.ReadAll(root);

            Assert.Equal("Maildir message", search.Summary.Subject);
            Assert.Equal(2, materialized.Store.Folders.Sum(folder => folder.Items.Count));
            Assert.Equal(EmailStoreFormat.MailboxDirectory, materialized.Store.Format);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void Enforces_mailbox_directory_file_bounds_during_indexing() {
        string root = CreateMailboxDirectory();
        try {
            var options = new EmailStoreReaderOptions { MaxDirectoryFileCount = 1 };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => EmailStore.Open(root, options));

            Assert.Equal(nameof(EmailStoreReaderOptions.MaxDirectoryFileCount), exception.LimitName);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void Materialized_read_enforces_total_attachment_bytes_across_items() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-attachment-budget-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            File.WriteAllText(Path.Combine(root, "first.eml"), CreateMessageWithAttachment("First"));
            File.WriteAllText(Path.Combine(root, "second.eml"), CreateMessageWithAttachment("Second"));
            var options = new EmailStoreReaderOptions {
                MaxAttachmentBytes = 10,
                MaxTotalAttachmentBytes = 10
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => EmailStore.ReadAll(root, options));

            Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), exception.LimitName);
            Assert.Equal(12, exception.Actual);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void SummaryReadsDoNotMaterializeMailboxDirectoryAttachments() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-summary-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            File.WriteAllText(Path.Combine(root, "message.eml"),
                CreateMessageWithAttachment("Bounded summary").Replace("MTIzNDU2", "%%%"));
            var options = new EmailStoreReaderOptions {
                MaxAttachmentBytes = 10,
                MaxTotalAttachmentBytes = 10,
                RetainAttachmentContent = false
            };
            using EmailStore session = EmailStore.Open(root, options);
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

            EmailStoreItemSummary summary = session.ReadSummary(reference);

            Assert.Equal("Bounded summary", summary.Subject);
            Assert.True(summary.HasAttachments);
            EmailDiagnostic diagnostic = Assert.Single(session.Diagnostics,
                item => item.Code == "EMAIL_MIME_BASE64_INVALID");
            Assert.Equal("The invalid Base64 payload was preserved without decoding.", diagnostic.Message);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData("cur")]
    [InlineData("Cur")]
    [InlineData("CUR")]
    public void CanonicalMaildirFlagsProjectIntoMessageMetadataAndProperties(string parentDirectoryName) {
        string? flags = MailboxDirectoryStoreSessionBackend.ParseMaildirFlags(
            "maildir-message:2,DFPRST", parentDirectoryName);
        var document = EmailDocument.Create();

        MailboxDirectoryStoreSessionBackend.ApplyMaildirFlags(document, flags);

        Assert.Equal("DFPRST", flags);
        Assert.True(document.MessageMetadata.IsDraft);
        Assert.True(document.MessageMetadata.IsRead);
        Assert.Equal(true, document.Properties["Emlx:Flag:Flagged"]);
        Assert.Equal(true, document.Properties["Emlx:Flag:Forwarded"]);
        Assert.Equal(true, document.Properties["Emlx:Flag:Answered"]);
        Assert.Equal(true, document.Properties["Emlx:Flag:Deleted"]);
    }

    [Theory]
    [InlineData("archive:2,S.eml", "cur")]
    [InlineData("archive:2,S", "new")]
    [InlineData("archive:2,S", "Messages")]
    [InlineData(":2,S", "cur")]
    [InlineData("archive:2,s", "cur")]
    public void MaildirFlagsRequireACanonicalTerminalCurSuffix(string name, string parent) {
        Assert.Null(MailboxDirectoryStoreSessionBackend.ParseMaildirFlags(name, parent));
    }

    [Fact]
    public void MaildirTreatsOpaqueEmlxFileNamesAsRfcMessages() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-maildir-opaque-emlx-" + Guid.NewGuid().ToString("N"));
        try {
            string directory = Path.Combine(root, "new");
            Directory.CreateDirectory(directory);
            File.WriteAllText(Path.Combine(directory, "123.emlx"),
                "From: sender@example.test\r\nSubject: Opaque Maildir name\r\n\r\nBody\r\n");

            using EmailStore session = EmailStore.Open(root);
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            EmailStoreItem item = session.ReadItem(reference);

            Assert.Equal("Opaque Maildir name", item.Document.Subject);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MailboxDirectoryDetectsEmlxContentInsideMaildirNamedFolders() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-maildir-real-emlx-" + Guid.NewGuid().ToString("N"));
        try {
            string directory = Path.Combine(root, "new");
            Directory.CreateDirectory(directory);
            byte[] message = Encoding.ASCII.GetBytes(
                "From: sender@example.test\r\nSubject: Real EMLX in new\r\n\r\nBody\r\n");
            File.WriteAllBytes(Path.Combine(directory, "123.emlx"), CreateEmlx(message));

            using EmailStore session = EmailStore.Open(root);
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            EmailStoreItem item = session.ReadItem(reference);

            Assert.Equal("Real EMLX in new", item.Document.Subject);
            Assert.Equal((long)message.Length, item.Document.Properties["Emlx:DeclaredMessageBytes"]);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void CaseDistinctFoldersRemainDistinctOnCaseSensitiveFileSystems() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-directory-case-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            if (EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root)) return;
            string upper = Path.Combine(root, "Inbox");
            string lower = Path.Combine(root, "inbox");
            Directory.CreateDirectory(upper);
            Directory.CreateDirectory(lower);
            File.WriteAllText(Path.Combine(upper, "upper.eml"),
                "Subject: Upper folder\r\n\r\nBody\r\n");
            File.WriteAllText(Path.Combine(lower, "lower.eml"),
                "Subject: Lower folder\r\n\r\nBody\r\n");

            using EmailStore session = EmailStore.Open(root);
            EmailStoreReadResult materialized = session.ReadAll();

            Assert.Equal(2, session.Folders.Count);
            Assert.Contains(session.Folders, folder => folder.Name == "Inbox");
            Assert.Contains(session.Folders, folder => folder.Name == "inbox");
            Assert.Equal(2, materialized.Store.Folders.Sum(folder => folder.Items.Count));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void WindowsPerDirectoryCaseSensitivityKeepsDistinctFolders() {
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string root = Path.Combine(Path.GetTempPath(),
            "oims-caseflag-" + Guid.NewGuid().ToString("N").Substring(0, 12));
        try {
            Directory.CreateDirectory(root);
            if (!TryEnableWindowsDirectoryCaseSensitivity(root)) return;
            string upper = Path.Combine(root, "Inbox");
            string lower = Path.Combine(root, "inbox");
            Directory.CreateDirectory(upper);
            Directory.CreateDirectory(lower);
            File.WriteAllText(Path.Combine(upper, "upper.eml"),
                "Subject: Upper folder\r\n\r\nBody\r\n");
            File.WriteAllText(Path.Combine(lower, "lower.eml"),
                "Subject: Lower folder\r\n\r\nBody\r\n");

            Assert.False(EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root));
            using EmailStore session = EmailStore.Open(root);
            EmailStoreReadResult materialized = session.ReadAll();

            Assert.Equal(2, session.Folders.Count);
            Assert.Contains(session.Folders, folder => folder.Name == "Inbox");
            Assert.Contains(session.Folders, folder => folder.Name == "inbox");
            Assert.Equal(2, materialized.Store.Folders.Sum(folder => folder.Items.Count));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void WindowsNestedCaseSensitiveDirectoryKeepsDistinctFolders() {
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        string root = Path.Combine(Path.GetTempPath(),
            "oims-nested-caseflag-" + Guid.NewGuid().ToString("N").Substring(0, 8));
        try {
            Directory.CreateDirectory(root);
            if (!EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root)) return;
            string caseSensitive = Path.Combine(root, "CaseSensitive");
            Directory.CreateDirectory(caseSensitive);
            if (!TryEnableWindowsDirectoryCaseSensitivity(caseSensitive)) return;
            string upper = Path.Combine(caseSensitive, "Inbox");
            string lower = Path.Combine(caseSensitive, "inbox");
            Directory.CreateDirectory(upper);
            Directory.CreateDirectory(lower);
            File.WriteAllText(Path.Combine(upper, "upper.eml"),
                "Subject: Upper nested folder\r\n\r\nBody\r\n");
            File.WriteAllText(Path.Combine(lower, "lower.eml"),
                "Subject: Lower nested folder\r\n\r\nBody\r\n");

            Assert.True(EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root));
            Assert.False(EmailStorePathIdentity.IsCaseInsensitiveFileSystem(caseSensitive));
            using EmailStore session = EmailStore.Open(root);
            EmailStoreReadResult materialized = session.ReadAll();

            Assert.Equal(3, session.Folders.Count);
            EmailStoreFolderInfo upperFolder = Assert.Single(session.Folders,
                folder => folder.Name == "Inbox");
            EmailStoreFolderInfo lowerFolder = Assert.Single(session.Folders,
                folder => folder.Name == "inbox");
            Assert.Equal(upperFolder.ParentId, lowerFolder.ParentId);
            Assert.NotEqual(upperFolder.Id, lowerFolder.Id);
            Assert.Equal(2, materialized.Store.Folders.Sum(folder => folder.Items.Count));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void OpeningMailboxDirectoryDoesNotCreateCaseProbeArtifacts() {
        string root = CreateMailboxDirectory();
        try {
            string[] before = Directory.EnumerateFileSystemEntries(root)
                .Select(path => Path.GetFileName(path) ?? string.Empty)
                .OrderBy(value => value, StringComparer.Ordinal).ToArray();
            using var probeCreated = new ManualResetEventSlim();
            using var watcher = new FileSystemWatcher(root, ".officeimo-case-probe-*") {
                EnableRaisingEvents = true
            };
            watcher.Created += (_, _) => probeCreated.Set();

            using (EmailStore session = EmailStore.Open(root)) {
                Assert.NotEmpty(session.Folders);
            }

            string[] after = Directory.EnumerateFileSystemEntries(root)
                .Select(path => Path.GetFileName(path) ?? string.Empty)
                .OrderBy(value => value, StringComparer.Ordinal).ToArray();
            Assert.Equal(before, after);
            Assert.False(probeCreated.Wait(TimeSpan.FromMilliseconds(250)),
                "Opening the read-only mailbox session created a filesystem case probe in its source.");
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void AMaildirFileTimeThatChangesWhileTheSessionIsOpenIsRead() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-maildir-time-" + Guid.NewGuid().ToString("N"));
        try {
            foreach (string directory in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, directory));
            string message = Path.Combine(root, "new", "message");
            File.WriteAllText(message, "Subject: Message\r\n\r\nBody");
            var before = new DateTime(2026, 1, 5, 9, 30, 0, DateTimeKind.Utc);
            File.SetLastWriteTimeUtc(message, before);
            using EmailStore session = EmailStore.Open(root);
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            Assert.Equal(new DateTimeOffset(before), session.ReadSummary(reference).ReceivedAt);
            string fingerprint = session.GetDurableSourceFingerprint();

            DateTime after = before.AddDays(1);
            File.SetLastWriteTimeUtc(message, after);

            Assert.Equal(new DateTimeOffset(after), session.ReadSummary(reference).ReceivedAt);
            Assert.NotEqual(fingerprint, session.GetDurableSourceFingerprint());
            File.SetLastWriteTimeUtc(message, before);
            Assert.Equal(new DateTimeOffset(before), session.ReadItem(reference).Document.ReceivedDate);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData("EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ", "a.msg", "sub/b.OFT", "notes.txt")]
    [InlineData("EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ", "a.msg", "read.eml")]
    [InlineData("EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ", "WinMail.dat", "read.eml")]
    [InlineData("EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ", "Archive.pst", "Inbox.mbox")]
    [InlineData("EMAIL_STORE_DIRECTORY_NO_MESSAGES", "notes.txt", "Inbox")]
    public void FilesLeftOutOfADirectoryAreALossInEveryOutput(string code, params string[] files) {
        string parent = Path.Combine(Path.GetTempPath(), "officeimo-directory-left-out-" + Guid.NewGuid().ToString("N"));
        string root = Path.Combine(parent, "source");
        try {
            foreach (string file in files) {
                string path = Path.Combine(root, file);
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                File.WriteAllText(path, "Subject: Message\r\n\r\nBody");
            }
            int readable = files.Count(file => file.EndsWith(".eml", StringComparison.Ordinal));
            using EmailStore store = EmailStore.Open(root);

            EmailDiagnostic finding = Assert.Single(store.Diagnostics);
            Assert.Equal(code, finding.Code);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, finding.Severity);
            Assert.Equal(readable, store.EnumerateItems().Count());

            EmailStorePstExportReport pst = store.SaveAsPst(Path.Combine(parent, "out.pst"),
                new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(pst.HasLoss);
            Assert.Contains(pst.NativeDiagnostics, diagnostic => diagnostic.Code == code);
            EmailStoreExportReport messages = store.SaveAsMessages(Path.Combine(parent, "messages"),
                new EmailStoreExportOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(messages.HasLoss);
            EmailStoreExportReport mbox = store.SaveAsMbox(Path.Combine(parent, "out.mbox"),
                new EmailStoreMboxExportOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(mbox.HasLoss);
            Assert.True(store.SaveAsMaildirTree(Path.Combine(parent, "maildir"),
                new EmailStoreFolderExportOptions { LossPolicy = OfficeLossPolicy.Report }).HasLoss);
            EmailStorePstMergeReport merge = EmailStore.MergeToPst(new[] { new EmailStoreMergeSource(root) },
                Path.Combine(parent, "merged.pst"), new EmailStorePstMergeOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(merge.HasLoss);
            Assert.Contains(merge.NativeDiagnostics, diagnostic => diagnostic.Code == code);
            Assert.False(Assert.Single(merge.Sources).Completed);

            string refused = Path.Combine(parent, "refused.pst");
            Assert.ThrowsAny<InvalidOperationException>(() => store.SaveAsPst(refused,
                new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.ThrowsAny<InvalidOperationException>(() => store.SplitToPst(Path.Combine(parent, "refused"),
                new EmailStorePstSplitOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.Empty(Directory.GetFiles(parent, "refused*"));
            if (readable > 0) {
                EmailStorePstSplitReport split = store.SplitToPst(Path.Combine(parent, "split"),
                    new EmailStorePstSplitOptions { LossPolicy = OfficeLossPolicy.Report });
                Assert.Equal(readable, split.WrittenItems);
                Assert.True(split.HasLoss);
            }
        } finally {
            if (Directory.Exists(parent)) Directory.Delete(parent, recursive: true);
        }
    }

    [Theory]
    [InlineData]
    [InlineData("Inbox/cur/", "Inbox/new/", "Inbox/dovecot-uidlist", "subscriptions")]
    [InlineData("officeimo-email-store-export.tsv")]
    [InlineData("message.eml", "notes.txt", "index.dat")]
    public void ADirectoryWithoutLeftOutMailHasNoFinding(params string[] entries) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-directory-complete-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(root);
            foreach (string entry in entries) {
                string path = Path.Combine(root, entry);
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                if (!entry.EndsWith("/", StringComparison.Ordinal)) File.WriteAllText(path, "Subject: Message\r\n\r\nBody");
            }
            using EmailStore store = EmailStore.Open(root);

            Assert.DoesNotContain(store.Diagnostics, diagnostic => diagnostic.Code is "EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ" or "EMAIL_STORE_DIRECTORY_NO_MESSAGES");
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    private static string CreateMailboxDirectory() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-mailbox-directory-" + Guid.NewGuid().ToString("N"));
        string apple = Path.Combine(root, "Inbox.mbox", "Messages");
        string maildir = Path.Combine(root, ".Sent", "cur");
        Directory.CreateDirectory(apple);
        Directory.CreateDirectory(maildir);

        byte[] appleMessage = Encoding.ASCII.GetBytes(
            "From: apple@example.test\r\nSubject: Apple directory message\r\n\r\nApple body\r\n");
        File.WriteAllBytes(Path.Combine(apple, "123.emlx"), CreateEmlx(appleMessage));
        File.WriteAllText(Path.Combine(maildir, "maildir-message"),
            "From: maildir@example.test\r\nSubject: Maildir message\r\n\r\nMaildir body\r\n");
        return root;
    }

    private bool TryEnableWindowsDirectoryCaseSensitivity(string path) {
        var startInfo = new ProcessStartInfo {
            FileName = "fsutil.exe",
            Arguments = "file setCaseSensitiveInfo \"" + path + "\" enable",
            CreateNoWindow = true,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        Process? process;
        try {
            process = Process.Start(startInfo);
        } catch (System.ComponentModel.Win32Exception exception) {
            output.WriteLine("Case-sensitive directory setup is unavailable: fsutil.exe could not start (native error {0}).", exception.NativeErrorCode);
            return false;
        }
        using var processScope = process;
        if (process == null) {
            output.WriteLine("Case-sensitive directory setup is unavailable: fsutil.exe did not start.");
            return false;
        }
        if (!process.WaitForExit(10_000)) {
            output.WriteLine("Case-sensitive directory setup is unavailable: fsutil.exe timed out.");
            process.Kill();
            return false;
        }
        if (process.ExitCode != 0) {
            output.WriteLine("Case-sensitive directory setup is unavailable: fsutil.exe exited with code {0}.", process.ExitCode);
            return false;
        }

        // fsutil can return zero even when setting the flag failed (for example, access denied).
        // Verify behavior independently of the product's path-identity implementation.
        const string lowerName = ".officeimo-case-setup-probe-a";
        const string upperName = ".officeimo-case-setup-probe-A";
        string lower = Path.Combine(path, lowerName);
        string upper = Path.Combine(path, upperName);
        try {
            File.WriteAllText(lower, "lower");
            File.WriteAllText(upper, "upper");
            bool enabled = Directory.EnumerateFiles(path).Select(Path.GetFileName)
                .Count(name => string.Equals(name, lowerName, StringComparison.Ordinal) ||
                    string.Equals(name, upperName, StringComparison.Ordinal)) == 2;
            if (!enabled) output.WriteLine("Case-sensitive directory qualification is unavailable: fsutil returned success, but case-distinct files were not created.");
            return enabled;
        } finally {
            File.Delete(lower);
            File.Delete(upper);
        }
    }

    private static byte[] CreateEmlx(byte[] message) {
        byte[] prefix = Encoding.ASCII.GetBytes(message.Length.ToString(CultureInfo.InvariantCulture) + "\n");
        var result = new byte[prefix.Length + message.Length];
        Buffer.BlockCopy(prefix, 0, result, 0, prefix.Length);
        Buffer.BlockCopy(message, 0, result, prefix.Length, message.Length);
        return result;
    }

    private static string CreateMessageWithAttachment(string subject) =>
        "Subject: " + subject + "\r\n" +
        "MIME-Version: 1.0\r\n" +
        "Content-Type: multipart/mixed; boundary=store-boundary\r\n\r\n" +
        "--store-boundary\r\nContent-Type: text/plain\r\n\r\nBody\r\n" +
        "--store-boundary\r\nContent-Type: application/octet-stream\r\n" +
        "Content-Disposition: attachment; filename=payload.bin\r\n" +
        "Content-Transfer-Encoding: base64\r\n\r\nMTIzNDU2\r\n" +
        "--store-boundary--\r\n";
}
