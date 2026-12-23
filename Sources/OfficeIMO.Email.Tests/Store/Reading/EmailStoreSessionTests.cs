using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreSessionTests {
    [Fact]
    public void Opens_catalog_enumerates_references_and_reads_only_selected_item() {
        using var source = new MemoryStream(PstTestFileBuilder.Create());
        source.Position = 7;

        EmailStoreItemReference reference;
        using (EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst")) {
            Assert.Equal(EmailStoreFormat.Pst, session.Format);
            Assert.Equal("Test Store", session.DisplayName);
            EmailStoreFolderInfo inbox = Assert.Single(session.Folders, folder => folder.Name == "Inbox");

            reference = Assert.Single(session.EnumerateItems(
                new EmailStoreEnumerationOptions { FolderId = inbox.Id, MaxItems = 1 }));
            EmailStoreItem item = session.ReadItem(reference);

            Assert.Equal("Synthetic PST message", item.Document.Subject);
            Assert.Equal(inbox.Id, item.FolderId);
            Assert.False(item.IsAssociated);
        }

        Assert.Equal(7, source.Position);
    }

    [Fact]
    public void Canceling_a_read_between_matches_does_not_cancel_the_enumeration() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-match-token-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                foreach (string name in new[] { "First", "Second" }) {
                    writer.AddItem(writer.AddFolder(name), EmailDocument.Create().MessageClass("IPM.Note").Subject(name));
                }
                writer.Complete();
            }
            using EmailStoreSession session = EmailStoreSession.Open(path);
            using var canceled = new CancellationTokenSource();
            canceled.Cancel();
            var subjects = new List<string?>();

            foreach (EmailStoreSearchResult match in session.EnumerateMatches(new EmailStoreQuery())) {
                subjects.Add(match.Summary.Subject);
                Assert.ThrowsAny<OperationCanceledException>(() => session.ReadItem(match.Reference, canceled.Token));
            }

            Assert.Equal(new[] { "First", "Second" }, subjects);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void Folder_descendant_enumeration_is_explicit() {
        using var source = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");
        EmailStoreFolderInfo root = Assert.Single(session.Folders, folder => folder.Name == "Root");

        Assert.Empty(session.EnumerateItems(new EmailStoreEnumerationOptions { FolderId = root.Id }));
        Assert.Single(session.EnumerateItems(new EmailStoreEnumerationOptions {
            FolderId = root.Id,
            IncludeDescendants = true
        }));
    }

    [Fact]
    public void Default_session_accepts_virtual_sources_larger_than_legacy_eight_gigabyte_limit() {
        const long virtualLength = 64L * 1024 * 1024 * 1024;
        using var source = new VirtualLengthStream(PstTestFileBuilder.Create(), virtualLength);
        using EmailStoreSession session = EmailStoreSession.Open(source, "large.pst");

        Assert.Equal(virtualLength, session.SourceLength);
        Assert.Single(session.EnumerateItems(new EmailStoreEnumerationOptions { MaxItems = 1 }));
        Assert.True(source.TotalBytesRead < 1024 * 1024,
            $"Opening and enumerating a virtual 64 GiB store read {source.TotalBytesRead} bytes.");
    }

    [Fact]
    public void Selective_workflows_stay_bounded_on_a_virtual_sixty_four_gibibyte_store() {
        const long virtualLength = 64L * 1024 * 1024 * 1024;
        byte[] attachmentContent = Enumerable.Repeat((byte)0x5A, 4096).ToArray();
        using var source = new VirtualLengthStream(
            PstTestFileBuilder.Create(attachmentContent: attachmentContent), virtualLength);
        var readerOptions = new EmailStoreReaderOptions {
            MaxCachedBTreePages = 4,
            RetainAttachmentContent = false
        };
        using EmailStoreSession session = EmailStoreSession.Open(source, "large.pst", readerOptions);

        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems(
            new EmailStoreEnumerationOptions { MaxItems = 1 }));
        EmailStoreItemSummary summary = session.ReadSummary(reference);
        EmailStoreItem item = session.ReadItem(reference, new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.Metadata |
            EmailStoreItemReadParts.Bodies |
            EmailStoreItemReadParts.AttachmentMetadata |
            EmailStoreItemReadParts.AttachmentContent,
            MaxDecodedPropertyBytes = 1024 * 1024,
            PreferStreamingAttachmentContent = true
        });
        EmailAttachment attachment = Assert.Single(item.Document.Attachments);

        Assert.Equal("Synthetic PST message", summary.Subject);
        Assert.Null(attachment.Content);
        Assert.NotNull(attachment.ContentSource);
        long beforeOpen = source.TotalBytesRead;
        using Stream content = attachment.OpenContentStream();
        Assert.Equal(beforeOpen, source.TotalBytesRead);
        Assert.Equal(0x5A, content.ReadByte());
        Assert.True(source.TotalBytesRead > beforeOpen);

        EmailStoreValidationReport validation = session.Validate(
            new EmailStoreValidationOptions {
                Mode = EmailStoreValidationMode.Shallow,
                MaxItems = 1,
                VerifyStructuralIntegrity = true,
                MaxStructuralPages = 4,
                MaxStructuralBlocks = 4,
                MaxStructuralBytes = 64 * 1024
            });

        Assert.True(validation.StructuralIntegritySupported);
        Assert.Equal(0, validation.StructuralFailures);
        Assert.True(source.TotalBytesRead < 4 * 1024 * 1024,
            $"Selective workflows over a virtual 64 GiB store read {source.TotalBytesRead} bytes.");
        Assert.True(source.MaxSingleRead <= 128 * 1024,
            $"A single source read requested {source.MaxSingleRead} bytes.");
    }

    [Fact]
    public void Durable_fingerprint_rejects_premature_end_of_declared_source() {
        const long virtualLength = 64L * 1024 * 1024 * 1024;
        using var source = new VirtualLengthStream(PstTestFileBuilder.Create(), virtualLength);
        using EmailStoreSession session = EmailStoreSession.Open(source, "large.pst");

        Assert.Throws<InvalidDataException>(() => session.GetDurableSourceFingerprint());
    }

    [Fact]
    public void Explicit_source_limit_still_rejects_oversized_store() {
        const long virtualLength = 64L * 1024 * 1024 * 1024;
        using var source = new VirtualLengthStream(PstTestFileBuilder.Create(), virtualLength);
        var options = new EmailStoreReaderOptions { MaxInputBytes = 32L * 1024 * 1024 * 1024 };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => EmailStoreSession.Open(source, "large.pst", options));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxInputBytes), exception.LimitName);
    }

    [Fact]
    public void Durable_fingerprint_reapplies_source_limit_after_stream_growth() {
        byte[] store = PstTestFileBuilder.Create();
        using var source = new MemoryStream(store.Length + 32);
        source.Write(store, 0, store.Length);
        source.Position = 0;
        var options = new EmailStoreReaderOptions { MaxInputBytes = store.Length + 8L };
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst", options);
        source.SetLength(store.Length + 9L);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => session.GetDurableSourceFingerprint());

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxInputBytes), exception.LimitName);
    }

    [Fact]
    public void Durable_fingerprint_reapplies_aggregate_limit_after_mailbox_directory_growth() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-mailbox-fingerprint-limit-" + Guid.NewGuid().ToString("N"));
        string message = Path.Combine(root, "message.eml");
        try {
            Directory.CreateDirectory(root);
            File.WriteAllText(message, "Subject: bounded\r\n\r\nbody");
            long originalLength = new FileInfo(message).Length;
            var options = new EmailStoreReaderOptions { MaxInputBytes = originalLength + 4 };
            using EmailStoreSession session = EmailStoreSession.Open(root, options);
            File.AppendAllText(message, "growth");

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => session.GetDurableSourceFingerprint());

            Assert.Equal(nameof(EmailStoreReaderOptions.MaxInputBytes), exception.LimitName);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void Searches_selective_pst_summaries_without_decoding_message_bodies() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(attachmentContent: new byte[128]));
        var options = new EmailStoreReaderOptions {
            MaxPropertiesPerItem = 3,
            MaxAttachmentBytes = 64
        };
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst", options);

        EmailStoreSearchResult result = Assert.Single(session.Search(new EmailStoreQuery(
            subjectContains: "synthetic pst",
            itemKind: OfficeIMO.Email.OutlookItemKind.Message,
            maxItemsScanned: 1,
            maxResults: 1)).Results);

        Assert.Equal("Synthetic PST message", result.Summary.Subject);
        Assert.Equal("IPM.Note", result.Summary.MessageClass);
        Assert.Null(result.Reference.Summary);
        Assert.Throws<OfficeLimitExceededException>(() => session.ReadItem(result.Reference));
    }

    [Fact]
    public void Search_does_not_match_unknown_values_for_explicit_boolean_filters() {
        using var source = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");

        Assert.Empty(session.Search(new EmailStoreQuery(hasAttachments: false)).Results);
        Assert.Empty(session.Search(new EmailStoreQuery(isRead: true)).Results);
    }

    [Fact]
    public void Query_rejects_unbounded_or_inverted_ranges() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailStoreQuery(maxItemsScanned: 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailStoreQuery(maxResults: 0));
        Assert.Throws<ArgumentException>(() => new EmailStoreQuery(
            since: new DateTimeOffset(2026, 2, 1, 0, 0, 0, TimeSpan.Zero),
            before: new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero)));
    }

    [Fact]
    public void Inspects_catalog_without_enumerating_item_payloads() {
        using var source = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");

        EmailStoreInspectionReport report = session.Inspect();

        Assert.Equal(EmailStoreFormat.Pst, report.Format);
        Assert.Equal("Test Store", report.DisplayName);
        Assert.Equal(2, report.FolderCount);
        Assert.Equal(2, report.FoldersWithUnknownItemCount);
        Assert.False(report.HasCompleteDeclaredItemCount);
        Assert.False(report.HasErrors);
    }

    [Fact]
    public void Validates_summaries_and_reports_bounded_full_item_failures() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(attachmentContent: new byte[128]));
        var readerOptions = new EmailStoreReaderOptions {
            MaxPropertiesPerItem = 3,
            MaxAttachmentBytes = 64
        };
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst", readerOptions);

        EmailStoreValidationReport summaries = session.Validate(
            new EmailStoreValidationOptions { Mode = EmailStoreValidationMode.Summaries });
        EmailStoreValidationReport full = session.Validate(
            new EmailStoreValidationOptions { Mode = EmailStoreValidationMode.FullItems });

        Assert.True(summaries.IsComplete);
        Assert.True(summaries.IsValid);
        Assert.Equal(1, summaries.ItemsExamined);
        Assert.False(full.IsComplete);
        Assert.True(full.IsValid);
        Assert.Equal(1, full.ItemsFailed);
        Assert.Contains(full.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_VALIDATION_ITEM_LIMIT");
    }

    [Fact]
    public void Recovery_discovery_does_not_misclassify_index_fallback_as_orphaned() {
        using var source = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");

        EmailStoreRecoveryReport report = session.DiscoverRecoverableItems();

        Assert.Equal(1, report.ItemsScanned);
        Assert.Empty(report.RecoveredItems);
        Assert.False(report.StoppedAtLimit);
    }

    [Fact]
    public void Validation_and_recovery_require_positive_bounds() {
        using var source = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStoreSession session = EmailStoreSession.Open(source, new EmailStoreReaderOptions { SourceName = "archive.pst" });

        Assert.Throws<ArgumentOutOfRangeException>(() => session.Validate(new EmailStoreValidationOptions { MaxItems = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => session.DiscoverRecoverableItems(new EmailStoreRecoveryOptions { MaxItemsScanned = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => session.DiscoverRecoverableItems(new EmailStoreRecoveryOptions { MaxRecoveredItems = 0 }));
    }

    [Fact]
    public void Exports_selected_items_through_officeimo_email_with_a_manifest() {
        string destination = Path.Combine(Path.GetTempPath(), "officeimo-store-export-" + Guid.NewGuid().ToString("N"));
        try {
            using var source = new MemoryStream(PstTestFileBuilder.Create());
            using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");

            EmailStoreExportReport report = session.SaveAsMessages(destination, new EmailStoreExportOptions {
                LossPolicy = OfficeLossPolicy.Report
            });

            EmailStoreExportEntry entry = Assert.Single(report.Entries);
            Assert.True(entry.Succeeded);
            Assert.Equal(1, report.SucceededCount);
            Assert.NotNull(entry.DestinationPath);
            Assert.EndsWith(".eml", entry.DestinationPath!, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Root", entry.DestinationPath!);
            Assert.Contains("Inbox", entry.DestinationPath!);
            Assert.NotNull(report.ManifestPath);
            Assert.True(File.Exists(report.ManifestPath!));
            Assert.Contains(entry.Reference.Id.Value, File.ReadAllText(report.ManifestPath!));

            EmailDocument exported = EmailDocument.Load(entry.DestinationPath!);
            Assert.Equal("Synthetic PST message", exported.Subject);
            Assert.Equal("Body from the PST property context", exported.Body.Text);
        } finally {
            if (Directory.Exists(destination)) Directory.Delete(destination, recursive: true);
        }
    }

    [Fact]
    public void Export_keeps_existing_artifacts_when_file_conflict_is_fail() {
        string destination = Path.Combine(Path.GetTempPath(), "officeimo-store-export-" + Guid.NewGuid().ToString("N"));
        try {
            using var source = new MemoryStream(PstTestFileBuilder.Create());
            using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");
            EmailStoreExportReport first = session.SaveAsMessages(destination, new EmailStoreExportOptions {
                LossPolicy = OfficeLossPolicy.Report
            });
            string path = Assert.Single(first.Entries).DestinationPath!;
            byte[] sentinel = Encoding.ASCII.GetBytes("existing artifact");
            File.WriteAllBytes(path, sentinel);

            EmailStoreExportReport second = session.SaveAsMessages(destination, new EmailStoreExportOptions {
                FileConflict = OfficeFileConflictPolicy.Fail,
                LossPolicy = OfficeLossPolicy.Report
            });

            Assert.Equal(1, first.SucceededCount);
            EmailStoreExportEntry failed = Assert.Single(second.Entries);
            Assert.False(failed.Succeeded);
            Assert.Contains(failed.Diagnostics,
                diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_DESTINATION_EXISTS");
            Assert.Equal(sentinel, File.ReadAllBytes(path));
            Assert.Contains(second.Diagnostics,
                diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_MANIFEST_EXISTS");
        } finally {
            if (Directory.Exists(destination)) Directory.Delete(destination, recursive: true);
        }
    }

    [Theory]
    [InlineData("directory")]
    [InlineData("mbox")]
    [InlineData("pst")]
    public void MailboxDirectoryExportsRejectDestinationsInsideTheirSourceTree(string exportKind) {
        string sourceRoot = Path.Combine(Path.GetTempPath(),
            "oims-export-" + Guid.NewGuid().ToString("N").Substring(0, 12));
        try {
            Directory.CreateDirectory(sourceRoot);
            string sourceMessage = Path.Combine(sourceRoot, "source.eml");
            File.WriteAllText(sourceMessage, "Subject: Source\r\n\r\nBody\r\n");
            using EmailStoreSession session = EmailStoreSession.Open(sourceRoot);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => {
                if (exportKind == "directory") {
                    session.SaveAsMessages(Path.Combine(sourceRoot, "export"));
                } else if (exportKind == "mbox") {
                    session.SaveAsMbox(Path.Combine(sourceRoot, "export.mbox"));
                } else {
                    session.SaveAsPst(Path.Combine(sourceRoot, "export.pst"));
                }
            });

            Assert.Contains("source tree", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(new[] { sourceMessage }, Directory.EnumerateFiles(
                sourceRoot, "*", SearchOption.AllDirectories).ToArray());
        } finally {
            if (Directory.Exists(sourceRoot)) Directory.Delete(sourceRoot, recursive: true);
        }
    }

    [Fact]
    public void Streams_store_items_to_an_atomically_committed_mbox() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-store-mbox-" + Guid.NewGuid().ToString("N"));
        string destination = Path.Combine(directory, "archive.mbox");
        try {
            using var source = new MemoryStream(PstTestFileBuilder.Create());
            using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination, new EmailStoreMboxExportOptions {
                LossPolicy = OfficeLossPolicy.Report
            });

            Assert.Equal(Path.GetFullPath(destination), report.DestinationPath);
            Assert.Equal(1, report.SucceededCount);
            Assert.False(report.HasErrors);
            Assert.True(report.BytesWritten > 0);
            Assert.False(report.WasTruncated);
            EmailMailbox mailbox = EmailMailbox.Load(destination);
            Assert.Equal("Synthetic PST message", Assert.Single(mailbox.Messages).Document.Subject);
            Assert.Empty(Directory.GetFiles(directory, "*.tmp"));
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void Mbox_export_keeps_an_existing_destination_when_asked() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-store-mbox-" + Guid.NewGuid().ToString("N"));
        string destination = Path.Combine(directory, "archive.mbox");
        try {
            Directory.CreateDirectory(directory);
            File.WriteAllText(destination, "existing");
            using var source = new MemoryStream(PstTestFileBuilder.Create());
            using EmailStoreSession session = EmailStoreSession.Open(source, "archive.pst");

            Assert.Throws<IOException>(() => session.SaveAsMbox(destination,
                new EmailStoreMboxExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));

            Assert.Equal("existing", File.ReadAllText(destination));
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void Mbox_export_continues_after_attachment_content_access_is_denied() {
        string destination = Path.Combine(Path.GetTempPath(),
            "officeimo-store-denied-" + Guid.NewGuid().ToString("N") + ".mbox");
        try {
            using EmailStoreSession session = CreateSession(new AttachmentAccessDeniedBackend());

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination,
                new EmailStoreMboxExportOptions());

            Assert.Equal(2, report.Entries.Count);
            Assert.Equal(1, report.SucceededCount);
            Assert.Contains(report.Entries, entry => entry.Diagnostics.Any(diagnostic =>
                diagnostic.Code == "EMAIL_STORE_EXPORT_ITEM_FAILED" &&
                diagnostic.Message.Contains("denied", StringComparison.OrdinalIgnoreCase)));
            Assert.True(report.HasLoss);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MBOX_ITEMS_OMITTED" &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Equal("Valid", Assert.Single(EmailMailbox.Load(destination).Messages).Document.Subject);
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    [Fact]
    public void Strict_mbox_export_rejects_partial_artifact_before_commit() {
        string destination = Path.Combine(Path.GetTempPath(),
            "officeimo-store-strict-" + Guid.NewGuid().ToString("N") + ".mbox");
        try {
            using EmailStoreSession session = CreateSession(new AttachmentAccessDeniedBackend());

            var refused = Assert.Throws<OfficeConversionException>(() => session.SaveAsMbox(destination,
                new EmailStoreMboxExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
            var report = Assert.IsType<EmailStoreMboxExportReport>(refused.Report);

            Assert.Null(report.DestinationPath);
            Assert.False(File.Exists(destination));
            Assert.Equal(1, report.SucceededCount);
            Assert.Equal(1, report.FailedCount);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MBOX_ITEMS_OMITTED" &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MBOX_STRICT_REJECTED" &&
                diagnostic.LossKind == OfficeConversionLossKind.Failure);
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    [Theory]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    public void Mbox_export_carries_store_received_time_the_received_header_does_not(
        bool hasReceivedHeader, bool nativeMatchesHeader, bool expectCarrier) {
        var headerReceived = new DateTimeOffset(2025, 1, 2, 3, 4, 5, TimeSpan.Zero);
        DateTimeOffset nativeReceived = nativeMatchesHeader
            ? headerReceived
            : new DateTimeOffset(2026, 11, 6, 10, 0, 0, TimeSpan.FromHours(2));
        string destination = Path.Combine(Path.GetTempPath(),
            "officeimo-store-received-" + Guid.NewGuid().ToString("N") + ".mbox");
        try {
            using EmailStoreSession session = CreateSession(
                new ReceivedTimeBackend(nativeReceived, hasReceivedHeader ? headerReceived : null));

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination);

            Assert.Equal(1, report.SucceededCount);
            Assert.False(report.HasLoss);
            Assert.DoesNotContain(report.Entries.SelectMany(entry => entry.Diagnostics), diagnostic =>
                diagnostic.Code.StartsWith("EMAIL_STORE_EXPORT_RECEIVED_TIME", StringComparison.Ordinal));
            EmailDocument reopened = Assert.Single(EmailMailbox.Load(destination).Messages).Document;
            string? carrier = reopened.Headers
                .SingleOrDefault(header => header.Name == "X-OfficeIMO-Received-Time")?.Value;
            Assert.Equal(expectCarrier ? "2026-11-06T10:00:00.0000000+02:00" : null, carrier);
            Assert.Equal(nativeReceived, reopened.ReceivedDate);
            Assert.Equal(nativeReceived.Offset, reopened.ReceivedDate!.Value.Offset);
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    [Fact]
    public void Mbox_export_keeps_the_fraction_of_a_second_of_the_store_received_time() {
        DateTimeOffset nativeReceived = new DateTimeOffset(2026, 11, 6, 10, 0, 0, TimeSpan.Zero).AddMilliseconds(123);
        string destination = Path.Combine(Path.GetTempPath(),
            "officeimo-store-received-" + Guid.NewGuid().ToString("N") + ".mbox");
        try {
            using EmailStoreSession session = CreateSession(new ReceivedTimeBackend(nativeReceived, null));

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination);

            Assert.DoesNotContain(report.Entries.SelectMany(entry => entry.Diagnostics), item =>
                item.Code.StartsWith("EMAIL_STORE_EXPORT_RECEIVED_TIME", StringComparison.Ordinal));
            Assert.Equal(nativeReceived, Assert.Single(EmailMailbox.Load(destination).Messages).Document.ReceivedDate);
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    private static EmailStoreSession CreateSession(IEmailStoreSessionBackend backend) {
        System.Reflection.ConstructorInfo? constructor = typeof(EmailStoreSession).GetConstructor(
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
            binder: null,
            new[] {
                typeof(Stream), typeof(bool), typeof(long), typeof(EmailStoreReaderOptions),
                typeof(IEmailStoreSessionBackend)
            },
            modifiers: null);
        Assert.NotNull(constructor);
        return (EmailStoreSession)constructor!.Invoke(new object[] {
            Stream.Null, true, 0L, EmailStoreReaderOptions.Defaults, backend
        });
    }

    private sealed class AttachmentAccessDeniedBackend : IEmailStoreSessionBackend {
        private const string FolderId = "folder";
        private readonly EmailStoreItemReference[] _references = {
            new EmailStoreItemReference("denied", FolderId, false, false),
            new EmailStoreItemReference("valid", FolderId, false, false)
        };
        private readonly EmailStoreFolderInfo[] _folders = {
            new EmailStoreFolderInfo(FolderId, null, "Inbox")
        };

        public EmailStoreFormat Format => EmailStoreFormat.Mbox;
        public string? DisplayName => "Test";
        public long SourceLength => 0;
        public IReadOnlyList<EmailStoreFolderInfo> Folders => _folders;
        public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => Array.Empty<EmailStoreDiagnostic>();

        public IEnumerable<EmailStoreItemReference> EnumerateItems(
            EmailStoreEnumerationOptions options, CancellationToken cancellationToken) {
            foreach (EmailStoreItemReference reference in _references.Take(options.MaxItems)) {
                cancellationToken.ThrowIfCancellationRequested();
                yield return reference;
            }
        }

        public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
            CancellationToken cancellationToken) =>
            EmailStoreItemSummary.FromItem(ReadItem(
                reference, EmailStoreItemReadOptions.Defaults, cancellationToken));

        public EmailStoreItem ReadItem(EmailStoreItemReference reference,
            EmailStoreItemReadOptions options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            var document = EmailDocument.Create()
                .Subject(reference.Id.Value == "denied" ? "Denied" : "Valid")
                .Body(mailBody => { mailBody.Text = "Body"; });
            if (reference.Id.Value == "denied") {
                document.AddAttachment(new EmailAttachment {
                    FileName = "denied.bin",
                    ContentType = "application/octet-stream",
                    Length = 1,
                    ContentSource = new DeniedContentSource()
                });
            }
            return new EmailStoreItem(reference.Id.Value, reference.FolderId.Value, document,
                format: EmailStoreFormat.Mbox);
        }

        public void Dispose() { }
    }

    private sealed class ReceivedTimeBackend : IEmailStoreSessionBackend {
        private const string FolderId = "folder";
        private readonly DateTimeOffset _nativeReceived;
        private readonly DateTimeOffset? _headerReceived;
        private readonly EmailStoreItemReference[] _references = {
            new EmailStoreItemReference("item", FolderId, false, false)
        };
        private readonly EmailStoreFolderInfo[] _folders = {
            new EmailStoreFolderInfo(FolderId, null, "Inbox")
        };

        internal ReceivedTimeBackend(DateTimeOffset nativeReceived, DateTimeOffset? headerReceived) {
            _nativeReceived = nativeReceived;
            _headerReceived = headerReceived;
        }

        public EmailStoreFormat Format => EmailStoreFormat.Pst;
        public string? DisplayName => "Test";
        public long SourceLength => 0;
        public IReadOnlyList<EmailStoreFolderInfo> Folders => _folders;
        public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => Array.Empty<EmailStoreDiagnostic>();

        public IEnumerable<EmailStoreItemReference> EnumerateItems(
            EmailStoreEnumerationOptions options, CancellationToken cancellationToken) =>
            _references.Take(options.MaxItems);

        public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
            CancellationToken cancellationToken) =>
            EmailStoreItemSummary.FromItem(ReadItem(
                reference, EmailStoreItemReadOptions.Defaults, cancellationToken));

        public EmailStoreItem ReadItem(EmailStoreItemReference reference,
            EmailStoreItemReadOptions options, CancellationToken cancellationToken) {
            var document = EmailDocument.Create()
                .Subject("Delivered")
                .Date(new DateTimeOffset(2020, 2, 1, 2, 3, 4, TimeSpan.Zero))
                .From(new EmailAddress("sender@example.com"))
                .ReceivedDate(_nativeReceived)
                .Body(mailBody => { mailBody.Text = "Body"; });
            if (_headerReceived.HasValue) {
                document.AddHeader(new EmailHeader("Received", string.Concat(
                    "from relay.example.com by mx.example.com; ",
                    _headerReceived.Value.ToString("ddd, dd MMM yyyy HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture),
                    " +0000")));
            }
            return new EmailStoreItem(reference.Id.Value, reference.FolderId.Value, document, format: Format);
        }

        public void Dispose() { }
    }

    private sealed class DeniedContentSource : IEmailContentSource {
        public long? Length => 1;

        public Stream OpenRead() =>
            throw new UnauthorizedAccessException("Attachment content access was denied.");

        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) =>
            Task.FromException<Stream>(
                new UnauthorizedAccessException("Attachment content access was denied."));
    }

    private sealed class VirtualLengthStream : Stream {
        private readonly byte[] _data;
        private readonly long _length;
        private long _position;

        internal VirtualLengthStream(byte[] data, long length) {
            _data = data;
            _length = length;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _length;
        internal long TotalBytesRead { get; private set; }
        public override long Position {
            get => _position;
            set {
                ArgumentOutOfRangeException.ThrowIfNegative(value);
                ArgumentOutOfRangeException.ThrowIfGreaterThan(value, _length);
                _position = value;
            }
        }

        public override int Read(byte[] buffer, int offset, int count) {
            MaxSingleRead = Math.Max(MaxSingleRead, count);
            if (_position >= _data.LongLength) return 0;
            int available = checked((int)Math.Min(count, _data.LongLength - _position));
            Buffer.BlockCopy(_data, checked((int)_position), buffer, offset, available);
            _position += available;
            TotalBytesRead += available;
            return available;
        }

        internal int MaxSingleRead { get; private set; }

        public override long Seek(long offset, SeekOrigin origin) {
            long target = origin == SeekOrigin.Begin ? offset
                : origin == SeekOrigin.Current ? checked(_position + offset)
                : checked(_length + offset);
            Position = target;
            return _position;
        }

        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
