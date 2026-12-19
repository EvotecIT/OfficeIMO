using OfficeIMO.Email;
using OfficeIMO.Email.Store.Tests.Olm;
using System.Globalization;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMergeTests {
    [Fact]
    public void MergesMultipleStoresWithSeparateRootsAndSemanticDeduplication() {
        string root = CreateTemporaryDirectory();
        string first = Path.Combine(root, "first.pst");
        string second = Path.Combine(root, "second.pst");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateSource(first, "First", CreateDocument("one"), CreateDocument("shared"));
            CreateSource(second, "Second", CreateDocument("shared"), CreateDocument("two"));

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(first, "Source One"),
                new EmailStoreMergeSource(second, "Source Two")
            }, destination);

            Assert.Equal(4, report.InspectedItems);
            Assert.Equal(3, report.WrittenItems);
            Assert.Equal(1, report.DuplicateItems);
            Assert.Equal(0, report.SkippedItems);
            Assert.Equal(3, report.WriteReport.ItemCount);
            Assert.All(report.Sources, source => Assert.True(source.Completed));
            EmailStorePstVerificationReport verification = Assert.IsType<EmailStorePstVerificationReport>(report.Verification);
            Assert.True(verification.IsSuccessful);
            Assert.Equal(3, verification.MatchedItems);
            OfficeConversionReport typed = report;
            Assert.True(typed.HasLoss);
            Assert.Contains(typed.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MERGE_DUPLICATES_OMITTED" &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.ThrowsAny<OfficeConversionException>(typed.ThrowIfLoss);
            using EmailStoreSession merged = EmailStoreSession.Open(destination);
            Assert.Equal(3, merged.EnumerateItems().Count());
            Assert.Contains(merged.Folders, folder => folder.Name == "Source One");
            Assert.Contains(merged.Folders, folder => folder.Name == "Source Two");
        } finally {
            DeleteDirectory(root);
        }
    }

    [Theory]
    [InlineData(1, false, false)]
    [InlineData(2, true, false)]
    [InlineData(3, true, true)]
    public void Merge_reports_capped_and_unopened_sources_independently_of_verification(
        int budget, bool firstComplete, bool secondComplete) {
        string root = CreateTemporaryDirectory();
        string first = Path.Combine(root, "first.pst");
        string second = Path.Combine(root, "second.pst");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateSource(first, "First", CreateDocument("one"), CreateDocument("two"));
            CreateSource(second, "Second", CreateDocument("three"));
            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(first), new EmailStoreMergeSource(second)
            }, destination, new EmailStorePstMergeOptions { Deduplicate = false, MaxItems = budget });

            Assert.Equal(budget, report.WrittenItems);
            Assert.Equal(!secondComplete, report.WasTruncated);
            Assert.Equal(new[] { firstComplete, secondComplete }, report.Sources.Select(source => source.Completed));
            Assert.Equal(new[] { !firstComplete, !secondComplete }, report.Sources.Select(source => source.WasTruncated));
            Assert.Equal(new[] { first, second }, report.Sources.Select(source => source.SourcePath));
            if (!secondComplete) Assert.Equal(EmailStoreFormat.Unknown, report.Sources[1].Format);
            Assert.True(report.Verification?.IsSuccessful);
            using EmailStoreSession output = EmailStoreSession.Open(destination);
            Assert.Equal(budget, output.EnumerateItems().Count());
        } finally {
            DeleteDirectory(root);
        }
    }

    [Theory]
    [InlineData(EmailStoreMergeFolderMode.SeparateSourceRoots, false, true)]
    [InlineData(EmailStoreMergeFolderMode.SeparateSourceRoots, true, false)]
    [InlineData(EmailStoreMergeFolderMode.MergeByFolderPath, true, true)]
    [InlineData(EmailStoreMergeFolderMode.Flatten, false, false)]
    public void Merge_preserves_unambiguous_native_default_roles_and_reports_omissions(
        EmailStoreMergeFolderMode mode, bool secondHasDefault, bool expectedRolePreserved) {
        string root = CreateTemporaryDirectory();
        string first = Path.Combine(root, "first.pst");
        string second = Path.Combine(root, "second.pst");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateStoreWithCalendar(first, hasDefault: true);
            CreateStoreWithCalendar(second, secondHasDefault);
            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(first), new EmailStoreMergeSource(second)
            }, destination, new EmailStorePstMergeOptions { FolderMode = mode });

            using EmailStoreSession output = EmailStoreSession.Open(destination);
            Assert.Equal(expectedRolePreserved ? 1 : 0, output.Folders.Count(folder =>
                folder.Name == "Terminkalender" && folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Calendar &&
                folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier));
            Assert.Equal(!expectedRolePreserved, report.NativeDiagnostics.Any(diagnostic =>
                diagnostic.Code == "EMAIL_STORE_PST_MERGE_FOLDER_ROLE_UNREPRESENTED"));
            Assert.True(report.Verification?.IsSuccessful);
        } finally {
            DeleteDirectory(root);
        }
    }

    private static void CreateStoreWithCalendar(string path, bool hasDefault) {
        using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
        if (hasDefault)
            writer.AddFolder("Terminkalender", EmailStoreSpecialFolderKind.Calendar, containerClass: "IPF.Appointment");
        else
            writer.AddFolder("Terminkalender", containerClass: "IPF.Appointment");
        writer.Complete();
    }

    [Fact]
    public void Staged_merge_verifies_embedded_content_to_the_configured_depth() {
        string root = CreateTemporaryDirectory();
        string source = Path.Combine(root, "source.pst");
        string destination = Path.Combine(root, "merged.pst");
        const int depth = 17;
        try {
            EmailDocument item = CreateDocument("innermost");
            for (int level = 0; level < depth; level++) {
                EmailDocument parent = CreateDocument("parent-" + level);
                parent.AddAttachment(new EmailAttachment { FileName = "nested.msg", EmbeddedDocument = item });
                item = parent;
            }
            CreateSource(source, "source", item);

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(source, readerOptions: new EmailStoreReaderOptions { MaxNestedMessageDepth = depth })
            }, destination, new EmailStorePstMergeOptions { Deduplicate = false, MaxNestedMessageDepth = depth });

            Assert.Equal(1, report.WrittenItems);
            EmailStorePstVerificationReport verification = Assert.IsType<EmailStorePstVerificationReport>(report.Verification);
            Assert.True(verification.IsSuccessful);
            Assert.Equal(1, verification.MatchedItems);
            using EmailStoreSession output = EmailStoreSession.Open(destination,
                new EmailStoreReaderOptions { MaxNestedMessageDepth = depth });
            EmailDocument reopened = output.ReadItem(Assert.Single(output.EnumerateItems())).Document;
            for (int level = 0; level < depth; level++) {
                EmailAttachment nested = Assert.Single(reopened.Attachments, attachment => attachment.EmbeddedDocument != null);
                reopened = Assert.IsType<EmailDocument>(nested.EmbeddedDocument);
            }
            Assert.Equal("innermost", reopened.Subject);
        } finally {
            DeleteDirectory(root);
        }
    }

    [Fact]
    public void MergeByFolderPathConsolidatesEquivalentHierarchies() {
        string root = CreateTemporaryDirectory();
        string first = Path.Combine(root, "first.pst");
        string second = Path.Combine(root, "second.pst");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateSource(first, "First", CreateDocument("one"));
            CreateSource(second, "Second", CreateDocument("two"));

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(first), new EmailStoreMergeSource(second)
            }, destination, new EmailStorePstMergeOptions {
                FolderMode = EmailStoreMergeFolderMode.MergeByFolderPath
            });

            Assert.Equal(2, report.WrittenItems);
            Assert.False(report.HasLoss);
            report.ThrowIfLoss();
            using EmailStoreSession merged = EmailStoreSession.Open(destination);
            EmailStoreFolderInfo projects = Assert.Single(merged.Folders,
                folder => folder.Name == "Projects");
            Assert.Equal(2, merged.EnumerateItems(new EmailStoreEnumerationOptions {
                FolderId = projects.Id,
                IncludeDescendants = false
            }).Count());
        } finally {
            DeleteDirectory(root);
        }
    }

    [Fact]
    public void UnreadableSourceIsDiagnosedWithoutDiscardingCompletedSources() {
        string root = CreateTemporaryDirectory();
        string valid = Path.Combine(root, "valid.pst");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateSource(valid, "Valid", CreateDocument("kept"));

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(valid),
                new EmailStoreMergeSource(Path.Combine(root, "missing.pst"))
            }, destination, new EmailStorePstMergeOptions { MaxRetries = 1, RetryDelay = TimeSpan.Zero });

            Assert.Equal(1, report.WrittenItems);
            Assert.True(report.HasIssues);
            Assert.Equal(2, report.Sources.Count);
            Assert.True(report.Sources[0].Completed);
            Assert.False(report.Sources[1].Completed);
            Assert.Equal(1, report.RetryCount);
            Assert.Equal(1, report.Sources[1].RetryCount);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MERGE_SOURCE_SKIPPED");
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MERGE_SOURCE_INCOMPLETE" &&
                diagnostic.LossKind == OfficeConversionLossKind.Failure);
            Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
            using EmailStoreSession merged = EmailStoreSession.Open(destination);
            Assert.Single(merged.EnumerateItems());
        } finally {
            DeleteDirectory(root);
        }
    }

    [Fact]
    public void MergeByFolderPathReportsContainerClassConflicts() {
        string root = CreateTemporaryDirectory();
        string first = Path.Combine(root, "first.pst");
        string second = Path.Combine(root, "second.pst");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateSourceWithFolderClass(first, "First", "IPF.Note", CreateDocument("one"));
            CreateSourceWithFolderClass(second, "Second", "IPF.Appointment", CreateDocument("two"));

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(first), new EmailStoreMergeSource(second)
            }, destination, new EmailStorePstMergeOptions {
                FolderMode = EmailStoreMergeFolderMode.MergeByFolderPath,
                Deduplicate = false
            });

            Assert.Equal(2, report.WrittenItems);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MERGE_FOLDER_CLASS_CONFLICT");
            using EmailStoreSession merged = EmailStoreSession.Open(destination);
            EmailStoreFolderInfo projects = Assert.Single(merged.Folders,
                folder => folder.Name == "Projects");
            Assert.Equal("IPF.Note", projects.ContainerClass);
            Assert.Equal(2, merged.EnumerateItems(new EmailStoreEnumerationOptions {
                FolderId = projects.Id,
                IncludeDescendants = false
            }).Count());
        } finally {
            DeleteDirectory(root);
        }
    }

    [Fact]
    public void MergesPstOstOlmEmlxAndMailboxDirectoryThroughOneSurface() {
        string root = CreateTemporaryDirectory();
        string pst = Path.Combine(root, "source.pst");
        string ost = Path.Combine(root, "source.ost");
        string olm = Path.Combine(root, "source.olm");
        string emlx = Path.Combine(root, "source.emlx");
        string mailbox = Path.Combine(root, "mailbox");
        string destination = Path.Combine(root, "merged.pst");
        try {
            CreateSource(pst, "PST", CreateDocument("pst"));
            File.WriteAllBytes(ost, PstTestFileBuilder.Create(ost: true));
            const string olmXml = "<emails><email><OPFMessageCopySubject>olm</OPFMessageCopySubject>" +
                "<OPFMessageCopyBody>body-olm</OPFMessageCopyBody></email></emails>";
            using (var builder = new OlmTestArchiveBuilder()) {
                File.WriteAllBytes(olm, builder.AddText(
                    "Local/com.microsoft.__Messages/Inbox/message_00000.xml", olmXml).Build());
            }
            byte[] emlxMessage = Encoding.ASCII.GetBytes(
                "From: source@example.test\r\nSubject: emlx\r\n\r\nbody-emlx\r\n");
            File.WriteAllBytes(emlx, CreateEmlx(emlxMessage));
            Directory.CreateDirectory(Path.Combine(mailbox, "Inbox"));
            File.WriteAllText(Path.Combine(mailbox, "Inbox", "message.eml"),
                "From: source@example.test\r\nSubject: directory\r\n\r\nbody-directory\r\n");

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(new[] {
                new EmailStoreMergeSource(pst), new EmailStoreMergeSource(ost),
                new EmailStoreMergeSource(olm), new EmailStoreMergeSource(emlx),
                new EmailStoreMergeSource(mailbox)
            }, destination, new EmailStorePstMergeOptions {
                FolderMode = EmailStoreMergeFolderMode.Flatten,
                Deduplicate = false
            });

            Assert.Equal(5, report.WrittenItems);
            Assert.Equal(new[] { EmailStoreFormat.Pst, EmailStoreFormat.Ost,
                EmailStoreFormat.Olm, EmailStoreFormat.Emlx, EmailStoreFormat.MailboxDirectory },
                report.Sources.Select(source => source.Format));
            using EmailStoreSession merged = EmailStoreSession.Open(destination);
            Assert.Equal(5, merged.EnumerateItems().Count());
        } finally {
            DeleteDirectory(root);
        }
    }

    [Fact]
    public void Merge_publishes_readable_items_with_reported_semantic_differences() {
        string root = CreateTemporaryDirectory();
        string source = Path.Combine(root, "mailbox");
        string sourceMessage = Path.Combine(source, "source.eml");
        string destination = Path.Combine(root, "merged.pst");
        const string parameter = "x-archive-label";
        byte[] expectedPayload = { 0, 1, 2, 3, 255 };
        try {
            Directory.CreateDirectory(source);
            File.WriteAllText(sourceMessage,
                "From: source@example.test\r\nSubject: Imported message\r\nMIME-Version: 1.0\r\n" +
                "Content-Type: multipart/mixed; boundary=archive\r\n\r\n" +
                "--archive\r\nContent-Type: text/plain\r\n\r\nBody text\r\n" +
                "--archive\r\nContent-Type: application/octet-stream; x-archive-label=retained-in-mime\r\n" +
                "Content-Disposition: attachment; filename=payload.bin\r\nContent-Transfer-Encoding: base64\r\n\r\n" +
                "AAECA/8=\r\n--archive--\r\n", Encoding.ASCII);

            using (EmailStoreSession input = EmailStoreSession.Open(source)) {
                EmailDocument original = input.ReadItem(Assert.Single(input.EnumerateItems())).Document;
                Assert.Equal("retained-in-mime", Assert.Single(original.Attachments).ContentTypeParameters[parameter]);
            }
            CreateSource(destination, "Original destination", CreateDocument("preexisting"));
            byte[] originalDestination = File.ReadAllBytes(destination);

            EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(
                new[] { new EmailStoreMergeSource(source) }, destination,
                new EmailStorePstMergeOptions { FileConflict = OfficeFileConflictPolicy.Replace });

            EmailStorePstVerificationReport verification = Assert.IsType<EmailStorePstVerificationReport>(report.Verification);
            Assert.False(verification.IsSuccessful);
            Assert.Equal(1, verification.MismatchedItems);
            Assert.Equal(0, verification.FailedItems);
            Assert.True(report.HasLoss);
            Assert.Equal(destination, report.WriteReport.DestinationPath);
            Assert.False(originalDestination.SequenceEqual(File.ReadAllBytes(destination)));

            using EmailStoreSession published = EmailStoreSession.Open(destination);
            EmailDocument imported = published.ReadItem(Assert.Single(published.EnumerateItems())).Document;
            Assert.Equal("Imported message", imported.Subject);
            EmailAttachment attachment = Assert.Single(imported.Attachments);
            Assert.Equal("payload.bin", attachment.FileName);
            Assert.Equal(expectedPayload, attachment.Content);
            Assert.False(attachment.ContentTypeParameters.ContainsKey(parameter));
        } finally {
            DeleteDirectory(root);
        }
    }

    [Fact]
    public void Destination_cannot_be_created_inside_a_mailbox_directory_source() {
        string root = CreateTemporaryDirectory();
        string mailbox = Path.Combine(root, "mailbox");
        string destination = Path.Combine(mailbox, "merged.pst");
        try {
            Directory.CreateDirectory(mailbox);
            File.WriteAllText(Path.Combine(mailbox, "message.eml"),
                "From: source@example.test\r\nSubject: source\r\n\r\nbody\r\n");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                EmailStoreConverter.MergeToPst(new[] { new EmailStoreMergeSource(mailbox) },
                    destination));

            Assert.Contains("inside", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(destination));
        } finally {
            DeleteDirectory(root);
        }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void Physical_file_alias_cannot_be_used_as_merge_destination() {
        string container = CreateTemporaryDirectory();
        string sourceDirectory = Path.Combine(container, "source");
        string aliasDirectory = Path.Combine(container, "alias");
        string sourcePath = Path.Combine(sourceDirectory, "source.pst");
        string destinationAlias = Path.Combine(aliasDirectory, "source.pst");
        bool aliasCreated = false;
        try {
            Directory.CreateDirectory(sourceDirectory);
            CreateSource(sourcePath, "Source", CreateDocument("preserved"));
            byte[] original = File.ReadAllBytes(sourcePath);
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

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                EmailStoreConverter.MergeToPst(
                    new[] { new EmailStoreMergeSource(sourcePath) }, destinationAlias,
                    new EmailStorePstMergeOptions { FileConflict = OfficeFileConflictPolicy.Replace }));

            Assert.Contains("source", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(original, File.ReadAllBytes(sourcePath));
        } finally {
            if (aliasCreated && Directory.Exists(aliasDirectory)) Directory.Delete(aliasDirectory);
            DeleteDirectory(container);
        }
    }

    [Fact]
    public void Physical_directory_alias_cannot_place_merge_destination_inside_source() {
        string container = CreateTemporaryDirectory();
        string sourceDirectory = Path.Combine(container, "source");
        string aliasDirectory = Path.Combine(container, "alias");
        string sourceMessage = Path.Combine(sourceDirectory, "message.eml");
        string destinationAlias = Path.Combine(aliasDirectory, "merged.pst");
        bool aliasCreated = false;
        try {
            Directory.CreateDirectory(sourceDirectory);
            const string message = "From: source@example.test\r\nSubject: preserved\r\n\r\nbody\r\n";
            File.WriteAllText(sourceMessage, message);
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

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                EmailStoreConverter.MergeToPst(
                    new[] { new EmailStoreMergeSource(sourceDirectory) }, destinationAlias));

            Assert.Contains("inside", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(message, File.ReadAllText(sourceMessage));
            Assert.False(File.Exists(destinationAlias));
        } finally {
            if (aliasCreated && Directory.Exists(aliasDirectory)) Directory.Delete(aliasDirectory);
            DeleteDirectory(container);
        }
    }
#endif

    private static void CreateSource(string path, string displayName, params EmailDocument[] documents) {
        using var writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions { DisplayName = displayName });
        EmailStoreFolderId folder = writer.AddFolder("Projects");
        foreach (EmailDocument document in documents) writer.AddItem(folder, document);
        writer.Complete();
    }

    private static void CreateSourceWithFolderClass(string path, string displayName,
        string containerClass, params EmailDocument[] documents) {
        using var writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions { DisplayName = displayName });
        EmailStoreFolderId folder = writer.AddFolder("Projects", containerClass: containerClass);
        foreach (EmailDocument document in documents) writer.AddItem(folder, document);
        writer.Complete();
    }

    private static EmailDocument CreateDocument(string identity) {
        var document = EmailDocument.Create()
            .Subject(identity)
            .MessageClass("IPM.Note")
            .Date(new DateTimeOffset(2026, 7, 17, 0, 0, 0, TimeSpan.Zero))
            .From(new EmailAddress("sender@example.test", "Sender"));
        document.Body.Text = string.Concat("body-", identity);
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("recipient@example.test", "Recipient")));
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = Encoding.UTF8.GetBytes(string.Concat("attachment-", identity))
        });
        return document;
    }

    private static string CreateTemporaryDirectory() {
        string path = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-merge-tests-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(path);
        return path;
    }

    private static byte[] CreateEmlx(byte[] message) {
        byte[] prefix = Encoding.ASCII.GetBytes(
            string.Concat(message.Length.ToString(CultureInfo.InvariantCulture), "\n"));
        var result = new byte[prefix.Length + message.Length];
        Buffer.BlockCopy(prefix, 0, result, 0, prefix.Length);
        Buffer.BlockCopy(message, 0, result, prefix.Length, message.Length);
        return result;
    }

    private static void DeleteDirectory(string path) {
        try { if (Directory.Exists(path)) Directory.Delete(path, recursive: true); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
