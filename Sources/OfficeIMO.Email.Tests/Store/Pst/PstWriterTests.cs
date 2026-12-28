using OfficeIMO.Email;
using System.Globalization;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstWriterTests {
    [Fact]
    public void Empty_unicode_pst_reopens_with_mandatory_store_and_folder_structure() {
        string path = TemporaryPstPath();
        try {
            EmailStorePstWriteReport report;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { DisplayName = "Synthetic Store" })) {
                report = writer.Complete();
            }

            Assert.True(File.Exists(path));
            Assert.True(report.BytesWritten >= 0x4800);
            Assert.Equal(0, report.ItemsWritten);
            AssertMaterializedNameToIdStreams(path);
            using EmailStore session = EmailStore.Open(path);
            Assert.Equal(EmailStoreFormat.Pst, session.Format);
            Assert.Equal("Synthetic Store", session.DisplayName);
            Assert.Contains(session.Folders, item => item.Name == "Top of Personal Folders");
            Assert.Contains(session.Folders, item => item.Name == "Deleted Items");
            Assert.Empty(session.EnumerateItems());
            Assert.DoesNotContain(session.Diagnostics,
                item => item.Severity == OfficeDiagnosticSeverity.Error);
            EmailStoreValidationReport validation = session.Validate(
                new EmailStoreValidationOptions {
                    Mode = EmailStoreValidationMode.Shallow,
                    VerifyStructuralIntegrity = true,
                    MaxStructuralPages = 10_000,
                    MaxStructuralBlocks = 10_000,
                    MaxStructuralBytes = 128 * 1024 * 1024
                });
            Assert.True(validation.StructuralFailures == 0,
                string.Join(" | ", validation.Diagnostics.Select(item => item.Code + ":" + item.Message)));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void MessageWithoutAKnownDateIsStoredWithARequiredTimeAndReadBackUndated() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Mailbox"), EmailDocument.Create().Subject("Undated"));
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(path);
            EmailDocument stored = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
            Assert.Equal("Undated", stored.Subject);
            Assert.Contains(stored.MapiProperties, property => property.PropertyId == 0x3007);
            Assert.Null(stored.Date);
            Assert.Null(stored.MessageMetadata.CreatedDate);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void StandardSpecialFolderRolesRoundTripAsSourceIdentifiers() {
        string path = TemporaryPstPath();
        try {
            Assert.True(EmailStorePstWriter.CanAssignSpecialFolderKind(EmailStoreSpecialFolderKind.Inbox));
            Assert.False(EmailStorePstWriter.CanAssignSpecialFolderKind(EmailStoreSpecialFolderKind.JunkEmail));
            var roles = new[] {
                EmailStoreSpecialFolderKind.Inbox,
                EmailStoreSpecialFolderKind.Outbox,
                EmailStoreSpecialFolderKind.SentItems,
                EmailStoreSpecialFolderKind.Drafts,
                EmailStoreSpecialFolderKind.Calendar,
                EmailStoreSpecialFolderKind.Contacts,
                EmailStoreSpecialFolderKind.Tasks,
                EmailStoreSpecialFolderKind.Notes,
                EmailStoreSpecialFolderKind.Journal,
                EmailStoreSpecialFolderKind.CommonViews,
                EmailStoreSpecialFolderKind.PersonalViews
            };
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                foreach (EmailStoreSpecialFolderKind role in roles) {
                    string name = role == EmailStoreSpecialFolderKind.Inbox
                        ? "Skrzynka odbiorcza"
                        : role + " custom name";
                    writer.AddFolder(name, role, containerClass: "IPF.Note");
                }
                Assert.Throws<InvalidOperationException>(() => writer.AddFolder(
                    "Second Inbox", EmailStoreSpecialFolderKind.Inbox).Value);
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(path);
            foreach (EmailStoreSpecialFolderKind role in roles) {
                EmailStoreFolderInfo folder = Assert.Single(session.Folders,
                    candidate => candidate.SpecialFolderKind == role);
                Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier,
                    folder.ClassificationSource);
            }
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Unmapped_named_property_is_preserved_under_a_diagnostic_placeholder_mapping() {
        string path = TemporaryPstPath();
        try {
            var document = EmailDocument.Create().Subject("Unknown named property");
            document.AddMapiProperty(new MapiProperty(0x8000,
                MapiPropertyType.Unicode, "preserved-value"));
            EmailStorePstWriteReport report;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { LossPolicy = OfficeLossPolicy.Report })) {
                EmailStoreFolderId folder = writer.AddFolder("Mailbox");
                writer.AddItem(folder, document);
                report = writer.Complete();
            }

            Assert.Contains(report.NativeDiagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_PST_WRITE_NAMED_PROPERTY_PLACEHOLDER" &&
                diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
            using EmailStore session = EmailStore.Open(path);
            EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));
            MapiProperty property = Assert.Single(item.Document.MapiProperties,
                candidate => candidate.Name?.PropertySet ==
                    new Guid("E962B602-9F1E-4F76-BC29-4795CD1752F7") &&
                    candidate.Name.LocalId == 0x8000);
            Assert.Equal("preserved-value", property.Value);
        } finally {
            TryDelete(path);
        }
    }

    [Theory]
    [InlineData("<p>\u03b1<\u03b2</p>", "\u03b1<\u03b2")]
    [InlineData("<html><head><title>Hidden</title><body><p>Visible</p></body></html>", "Visible")]
    [InlineData("<table><tr><td>Left<td>Right</tr></table>", "Left Right")]
    public void HtmlOnlyPstBodyTextFollowsHtmlTagAndOmittedEndTagRules(string html, string expected) {
        Assert.Equal(expected, PstHtmlBodyText.Extract(html, 1000, CancellationToken.None));
    }

    [Fact]
    public void HtmlOnlyPstBodyPreservesInlineWordsAndParagraphsInMime() {
        const string html = "<html><head><title>Hidden</title></head><body>" +
            "<p>Use pass<strong title='> ignored'>word</strong> &eacute; & ready<!-- draft > note --></p>" +
            "<p>Next<br>line &amp; item</p></body></html>";
        const string expected = "Use password é & ready\nNext\nline & item";
        string path = TemporaryPstPath();
        try {
            var document = EmailDocument.Create().Subject("HTML-only body").MessageClass("IPM.Note");
            document.Body.Html = html;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Mailbox"), document);
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(path);
            EmailDocument item = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
            Assert.Equal(html, item.Body.Html);
            Assert.Equal(expected, item.Body.Text?.Replace("\r\n", "\n"));
            byte[] mime = item.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, LossPolicy = OfficeLossPolicy.Report });
            using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(mime);
            Assert.Equal(expected, reopened.Document.Body.Text?.Replace("\r\n", "\n").TrimEnd());
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Message_recipient_attachment_named_and_multi_value_properties_round_trip() {
        string path = TemporaryPstPath();
        try {
            var document = EmailDocument.Create()
                .Subject("Round-trip subject")
                .MessageClass("IPM.Note")
                .From(new EmailAddress("sender@example.test", "Sender"))
                .Date(new DateTimeOffset(2025, 1, 2, 3, 4, 5, TimeSpan.Zero));
            document.Body.Text = "Plain body";
            document.Body.Html = "<p>HTML body</p>";
            document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
                new EmailAddress("recipient@example.test", "Recipient")));
            document.AddAttachment(new EmailAttachment {
                FileName = "payload.bin",
                ContentType = "application/octet-stream",
                Content = new byte[] { 1, 2, 3, 4, 5 },
                Length = 5
            });
            var named = new MapiNamedProperty(
                new Guid("00020329-0000-0000-C000-000000000046"), "OfficeIMO-Test");
            document.AddMapiProperty(new MapiProperty(0x8000,
                MapiPropertyType.Unicode, "named-value", name: named));
            document.AddMapiProperty(new MapiProperty(0x7001,
                MapiPropertyType.MultipleUnicode, new[] { "one", "two" }));

            string folderId;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                folderId = writer.AddFolder("Inbox", containerClass: "IPF.Note").Value;
                writer.AddItem(new EmailStoreFolderId(folderId), document);
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(path);
            EmailStoreFolderInfo folder = Assert.Single(session.Folders, item => item.Name == "Inbox");
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems(
                new EmailStoreScope { FolderId = folder.Id }));
            EmailStoreItem item = session.ReadItem(reference);
            Assert.Equal(document.Subject, item.Document.Subject);
            Assert.Equal(document.Body.Text, item.Document.Body.Text);
            Assert.Equal(document.Body.Html, item.Document.Body.Html);
            Assert.Equal("recipient@example.test", Assert.Single(item.Document.Recipients).Address.Address);
            EmailAttachment attachment = Assert.Single(item.Document.Attachments);
            Assert.Equal("payload.bin", attachment.FileName);
            Assert.Equal(new byte[] { 1, 2, 3, 4, 5 }, attachment.Content);
            MapiProperty mapped = Assert.Single(item.Document.MapiProperties,
                property => property.Name?.Name == "OfficeIMO-Test");
            Assert.Equal("named-value", mapped.Value);
            Assert.Equal(new[] { "one", "two" }, Assert.IsType<string[]>(
                Assert.Single(item.Document.MapiProperties,
                    property => property.PropertyId == 0x7001).Value));
            Assert.DoesNotContain(session.Diagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void LazySessionReadsCountTheAttachmentsOfOneItemAtATime() {
        string path = TemporaryPstPath();
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId folder = writer.AddFolder("Mailbox");
                for (int index = 0; index < 2; index++) {
                    var document = EmailDocument.Create().Subject("Item " + index);
                    document.AddAttachment(new EmailAttachment {
                        FileName = "payload.bin",
                        Content = new byte[] { 1, 2, 3, 4, 5, 6 },
                        Length = 6
                    });
                    writer.AddItem(folder, document);
                }
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(
                path,
                new EmailStoreReaderOptions {
                    MaxAttachmentBytes = 10,
                    MaxTotalAttachmentBytes = 10
                });
            EmailStoreItemReference[] references = session.EnumerateItems().ToArray();

            Assert.All(references.Concat(references), reference =>
                Assert.Equal(6, Assert.Single(session.ReadItem(reference).Document.Attachments).Content!.Length));
            Assert.Equal(2, session.SaveAsMbox(path + ".mbox").ItemsWritten);

            // Reading the whole store at once keeps every attachment, so there the limit covers all of them.
            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => session.ReadAll());
            Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), exception.LimitName);
        } finally {
            TryDelete(path + ".mbox");
            TryDelete(path);
        }
    }

    [Fact]
    public void Ost_session_converts_to_a_different_new_pst_without_mutating_source() {
        byte[] sourceBytes = PstTestFileBuilder.Create(ost: true,
            attachmentContent: new byte[] { 9, 8, 7 });
        using var source = new MemoryStream(sourceBytes, writable: false);
        string path = TemporaryPstPath();
        try {
            using (EmailStore sourceSession = EmailStore.Open(
                source, "mailbox.ost", leaveOpen: true)) {
                EmailStorePstExportReport report = sourceSession.SaveAsPst(path, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail });
                Assert.Equal(EmailStoreFormat.Ost, report.SourceFormat);
                Assert.Equal(1, report.ItemsWritten);
                Assert.Equal(0, report.ItemsSkipped);
                Assert.NotNull(report.Verification);
                Assert.True(report.Verification.IsSuccessful,
                    string.Join(" | ", report.Verification.Issues.SelectMany(issue =>
                        issue.Differences.Select(difference => string.Concat(
                            difference.Kind.ToString(), ":", difference.Path,
                            "[", difference.SourceLength?.ToString() ?? "null", ",",
                            difference.DestinationLength?.ToString() ?? "null", "]")))));
                Assert.Equal(1, report.Verification.AttemptedItems);
                Assert.Equal(1, report.Verification.MatchedItems);
                Assert.Empty(report.Verification.Issues);
                Assert.Equal(Path.GetFullPath(path), report.WriteReport.DestinationPath);
            }
            Assert.Equal(sourceBytes, source.ToArray());
            Assert.DoesNotContain(Directory.EnumerateFiles(Path.GetDirectoryName(path)!), file =>
                Path.GetFileName(file).StartsWith(
                    string.Concat(".", Path.GetFileNameWithoutExtension(path), "."),
                    StringComparison.Ordinal) &&
                string.Equals(Path.GetExtension(file), ".pst", StringComparison.OrdinalIgnoreCase));

            using EmailStore converted = EmailStore.Open(path);
            EmailStoreItemReference reference = Assert.Single(converted.EnumerateItems());
            EmailStoreItem item = converted.ReadItem(reference);
            Assert.Equal("Synthetic PST message", item.Document.Subject);
            Assert.Equal(new byte[] { 9, 8, 7 }, Assert.Single(item.Document.Attachments).Content);
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Conversion_manifest_contains_keyed_proof_without_private_message_values() {
        const string privateSubject = "private-subject-do-not-persist";
        const string privateAddress = "private-address@example.test";
        const string privateFileName = "private-filename.bin";
        string sourcePath = TemporaryPstPath();
        string destinationPath = TemporaryPstPath();
        string manifestPath = string.Concat(destinationPath, ".verification.tsv");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(sourcePath)) {
                EmailStoreFolderId folder = writer.AddFolder("Mailbox");
                var document = EmailDocument.Create()
                    .Subject(privateSubject)
                    .From(new EmailAddress(privateAddress))
                    .MessageClass("IPM.Note");
                document.AddAttachment(new EmailAttachment {
                    FileName = privateFileName,
                    Content = new byte[] { 1, 2, 3, 4 },
                    Length = 4
                });
                writer.AddItem(folder, document);
                writer.Complete();
            }

            using (EmailStore source = EmailStore.Open(sourcePath)) {
                EmailStorePstExportReport report = source.SaveAsPst(destinationPath,
                    new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, VerificationManifestPath = manifestPath });
                Assert.NotNull(report.Verification);
                Assert.True(report.Verification.IsSuccessful);
                Assert.Equal(Path.GetFullPath(manifestPath), report.Verification.ManifestPath);
            }

            string manifest = File.ReadAllText(manifestPath);
            Assert.Contains("digest_algorithm\tHMAC-SHA-256", manifest, StringComparison.Ordinal);
            Assert.Contains("\tMATCH\t", manifest, StringComparison.Ordinal);
            Assert.Contains("summary\t1\t1\t0\t0\t", manifest, StringComparison.Ordinal);
            Assert.DoesNotContain(privateSubject, manifest, StringComparison.Ordinal);
            Assert.DoesNotContain(privateAddress, manifest, StringComparison.Ordinal);
            Assert.DoesNotContain(privateFileName, manifest, StringComparison.Ordinal);
            Assert.DoesNotContain(Directory.EnumerateFiles(Path.GetDirectoryName(manifestPath)!), file =>
                Path.GetFileName(file).StartsWith(
                    string.Concat(".", Path.GetFileName(manifestPath), "."),
                    StringComparison.Ordinal));
        } finally {
            TryDelete(sourcePath);
            TryDelete(destinationPath);
            TryDelete(manifestPath);
        }
    }

    [Fact]
    public void Verification_manifest_replaces_difference_paths_with_repeatable_keyed_tokens() {
        const string privateSource = "private-source-subject";
        const string privateDestination = "private-destination-subject";
        string firstPath = string.Concat(TemporaryPstPath(), ".first.tsv");
        string secondPath = string.Concat(TemporaryPstPath(), ".second.tsv");
        byte[] key = Enumerable.Range(1, 32).Select(value => checked((byte)value)).ToArray();
        var options = new EmailSemanticComparisonOptions { DigestKey = key };
        EmailSemanticComparisonReport comparison = EmailSemanticComparer.Compare(
            EmailDocument.Create().Subject(privateSource),
            EmailDocument.Create().Subject(privateDestination), options);
        Assert.False(comparison.IsMatch);

        try {
            string WriteManifest(string path) {
                using VerificationManifestWriter writer =
                    VerificationManifestWriter.TryCreate(path, overwrite: false,
                        semanticOptions: options)!;
                writer.Write(0, associated: false, orphaned: false, "MISMATCH",
                    comparison, comparison.Differences);
                writer.Complete(attempted: 1, matched: 0, mismatched: 1, failed: 0);
                return File.ReadAllText(path);
            }

            string first = WriteManifest(firstPath);
            string second = WriteManifest(secondPath);

            Assert.Equal(first, second);
            Assert.Contains("officeimo_email_store_verification_v2", first, StringComparison.Ordinal);
            Assert.Contains("difference_token_algorithm\tHMAC-SHA-256", first, StringComparison.Ordinal);
            Assert.Contains("difference_count\tdifference_path_tokens", first, StringComparison.Ordinal);
            Assert.DoesNotContain(privateSource, first, StringComparison.Ordinal);
            Assert.DoesNotContain(privateDestination, first, StringComparison.Ordinal);
            Assert.All(comparison.Differences, difference =>
                Assert.DoesNotContain(difference.Path, first, StringComparison.Ordinal));

            string itemLine = Assert.Single(first.Split('\n'), line =>
                line.StartsWith("0\t", StringComparison.Ordinal));
            string[] fields = itemLine.Split('\t');
            Assert.Equal(8, fields.Length);
            Assert.Equal(comparison.Differences.Count.ToString(CultureInfo.InvariantCulture), fields[6]);
            Assert.All(fields[7].Split(','), token => {
                string[] parts = token.Split(':');
                Assert.Equal(2, parts.Length);
                Assert.True(int.TryParse(parts[0], NumberStyles.None,
                    CultureInfo.InvariantCulture, out int kind));
                Assert.True(Enum.IsDefined(typeof(EmailSemanticDifferenceKind), kind));
                Assert.Equal(64, parts[1].Length);
                Assert.All(parts[1], character => Assert.True(Uri.IsHexDigit(character)));
            });
        } finally {
            TryDelete(firstPath);
            TryDelete(secondPath);
            Array.Clear(key, 0, key.Length);
        }
    }

    [Fact]
    public void Failed_semantic_verification_preserves_existing_destination_and_manifest() {
        string directory = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-pst-verified-commit-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string sourcePath = Path.Combine(directory, "source.pst");
        string destinationPath = Path.Combine(directory, "destination.pst");
        string manifestPath = Path.Combine(directory, "verification.tsv");
        byte[] originalDestination = Encoding.ASCII.GetBytes("existing-destination");
        const string originalManifest = "existing-manifest";
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(sourcePath)) {
                EmailStoreFolderId folder = writer.AddFolder("Mailbox");
                var document = EmailDocument.Create().Subject("verification failure");
                document.AddAttachment(new EmailAttachment {
                    FileName = "payload.bin",
                    Content = new byte[] { 1, 2, 3, 4 },
                    Length = 4
                });
                writer.AddItem(folder, document);
                writer.Complete();
            }
            File.WriteAllBytes(destinationPath, originalDestination);
            File.WriteAllText(manifestPath, originalManifest);
            byte[] key = Enumerable.Range(1, 32).Select(value => checked((byte)value)).ToArray();

            using EmailStore source = EmailStore.Open(sourcePath);
            Assert.Throws<InvalidOperationException>(() => source.SaveAsPst(destinationPath,
                new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    VerificationOptions = new EmailSemanticComparisonOptions { DigestKey = key, MaxAttachmentBytes = 1 },
                    VerificationManifestPath = manifestPath
                }));

            Assert.Equal(originalDestination, File.ReadAllBytes(destinationPath));
            Assert.Equal(originalManifest, File.ReadAllText(manifestPath));
            Assert.Equal(new[] { sourcePath, destinationPath, manifestPath }
                    .OrderBy(value => value, StringComparer.Ordinal),
                Directory.EnumerateFiles(directory).OrderBy(value => value, StringComparer.Ordinal));
        } finally {
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Checkpoint_resume_continues_without_duplicates_and_cleans_working_files() {
        string directory = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-pst-resume-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "resumed.pst");
        string checkpoint = Path.Combine(directory, "resumed.checkpoint");
        string folderId;
        var stages = new List<OfficeProgressStage>();
        var progress = new InlineProgress<OfficeProgress>(value => stages.Add(value.Stage));
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions {
                    CheckpointPath = checkpoint,
                    CheckpointInterval = 1,
                    Progress = progress
                })) {
                folderId = writer.AddFolder("Inbox", EmailStoreSpecialFolderKind.Inbox).Value;
                writer.AddItem(new EmailStoreFolderId(folderId), EmailDocument.Create().Subject("first"));
                Assert.True(File.Exists(checkpoint));
            }
            Assert.False(File.Exists(path));

            using (EmailStorePstWriter resumed = EmailStorePstWriter.Resume(checkpoint, progress)) {
                resumed.AddItem(new EmailStoreFolderId(folderId), EmailDocument.Create().Subject("second"));
                EmailStorePstWriteReport report = resumed.Complete();
                Assert.Equal(2, report.ItemsWritten);
            }

            Assert.True(File.Exists(path));
            Assert.False(File.Exists(checkpoint));
            Assert.DoesNotContain(Directory.EnumerateFiles(directory), file =>
                !string.Equals(file, path, StringComparison.OrdinalIgnoreCase));
            using EmailStore session = EmailStore.Open(path);
            Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier,
                Assert.Single(session.Folders,
                    folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Inbox)
                    .ClassificationSource);
            string[] subjects = session.EnumerateItems()
                .Select(reference => session.ReadItem(reference).Document.Subject ?? string.Empty)
                .OrderBy(value => value, StringComparer.Ordinal).ToArray();
            Assert.Equal(new[] { "first", "second" }, subjects);
            Assert.Contains(OfficeProgressStage.Rendering, stages);
            Assert.Contains(OfficeProgressStage.Completed, stages);
        } finally {
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Checkpoint_commits_bounded_application_state_with_writer_progress() {
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-application-checkpoint-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "resumed.pst");
        string checkpoint = Path.Combine(directory, "resumed.checkpoint");
        byte[] expectedState = Encoding.UTF8.GetBytes("source=v1;ordinal=1");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint, CheckpointInterval = int.MaxValue })) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                writer.AddItem(folder, EmailDocument.Create().Subject("first"));
                writer.Checkpoint(expectedState);
            }

            using (EmailStorePstWriter resumed = EmailStorePstWriter.Resume(
                checkpoint, out byte[]? applicationState)) {
                Assert.Equal(expectedState, applicationState);
                resumed.Complete();
            }
        } finally {
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void StoreMigration_resume_rejects_changes_and_completes_without_duplicates() {
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-store-migration-resume-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string source = Path.Combine(directory, "source.mbox");
        string destination = Path.Combine(directory, "destination.pst");
        string checkpoint = Path.Combine(directory, "migration.checkpoint");
        string mailbox = CreateThreeMessageMbox();
        File.WriteAllText(source, mailbox, Encoding.ASCII);
        try {
            using (var cancellation = new CancellationTokenSource()) {
                var progress = new InlineProgress<OfficeProgress>(value => {
                    if (value.CompletedCount == 1) cancellation.Cancel();
                });
                Assert.ThrowsAny<OperationCanceledException>(() =>
                    StoreConversion.ToPst(source, destination,
                        conversionOptions: new EmailStorePstExportOptions {
                            LossPolicy = OfficeLossPolicy.Fail,
                            VerifyAfterWrite = false,
                            CheckpointPath = checkpoint,
                            CheckpointInterval = 1,
                            Progress = progress
                        },
                        cancellationToken: cancellation.Token));
            }

            Assert.True(File.Exists(checkpoint));
            Assert.False(File.Exists(destination));
            string changed = mailbox.Replace("Body 2", "B0dy 2");
            Assert.Equal(mailbox.Length, changed.Length);
            File.WriteAllText(source, changed, Encoding.ASCII);
            InvalidDataException changedSource = Assert.Throws<InvalidDataException>(() =>
                StoreConversion.ToPst(source, destination,
                    conversionOptions: new EmailStorePstExportOptions {
                        LossPolicy = OfficeLossPolicy.Fail,
                        VerifyAfterWrite = false,
                        CheckpointPath = checkpoint,
                        CheckpointInterval = 1
                    }));
            Assert.Contains("changed or different", changedSource.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.True(File.Exists(checkpoint));

            File.WriteAllText(source, mailbox, Encoding.ASCII);
            EmailStorePstExportReport report = StoreConversion.ToPst(
                source, destination,
                conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    VerifyAfterWrite = false,
                    CheckpointPath = checkpoint,
                    CheckpointInterval = 1
                });

            Assert.True(report.WasResumed);
            Assert.Equal(EmailStoreFormat.Mbox, report.SourceIdentity.Format);
            Assert.Equal(new FileInfo(source).Length, report.SourceIdentity.Length);
            Assert.Equal(64, report.SourceIdentity.CatalogFingerprint.Length);
            Assert.Equal(64, report.SourceIdentity.DurableFingerprint.Length);
            Assert.Equal(3, report.ItemsWritten);
            Assert.Equal(0, report.ItemsSkipped);
            Assert.False(report.HasLoss);
            Assert.False(report.HasLoss);
            Assert.Null(report.Verification);
            Assert.False(File.Exists(checkpoint));
            Assert.False(File.Exists(checkpoint + ".verify-map"));
            using EmailStore result = EmailStore.Open(destination);
            Assert.Equal(new[] { "Message 1", "Message 2", "Message 3" },
                result.EnumerateItems().Select(item => result.ReadSummary(item).Subject).ToArray());
            Assert.Equal(new[] { source, destination }.OrderBy(value => value, StringComparer.Ordinal),
                Directory.EnumerateFiles(directory).OrderBy(value => value, StringComparer.Ordinal));
        } finally {
            if (File.Exists(checkpoint)) {
                EmailStorePstWriter.DeleteCheckpoint(checkpoint);
            }
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void VerifiedStoreMigration_resume_preserves_mapping_provenance() {
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-store-migration-verified-resume-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string source = Path.Combine(directory, "source.pst");
        string destination = Path.Combine(directory, "destination.pst");
        string checkpoint = Path.Combine(directory, "migration.checkpoint");
        try {
            using (EmailStorePstWriter sourceWriter = EmailStorePstWriter.Create(source)) {
                EmailStoreFolderId folder = sourceWriter.AddFolder("Inbox");
                for (int index = 1; index <= 3; index++) {
                    sourceWriter.AddItem(folder, EmailDocument.Create().Subject("Message " + index));
                }
                sourceWriter.Complete();
            }
            using (var cancellation = new CancellationTokenSource()) {
                var progress = new InlineProgress<OfficeProgress>(value => {
                    if (value.CompletedCount == 1) cancellation.Cancel();
                });
                Assert.ThrowsAny<OperationCanceledException>(() =>
                    StoreConversion.ToPst(source, destination,
                        conversionOptions: new EmailStorePstExportOptions {
                            LossPolicy = OfficeLossPolicy.Fail,
                            CheckpointPath = checkpoint,
                            CheckpointInterval = 1,
                            Progress = progress
                        },
                        cancellationToken: cancellation.Token));
            }

            Assert.True(File.Exists(checkpoint));
            Assert.True(File.Exists(checkpoint + ".verify-map"));
            EmailStorePstExportReport report = StoreConversion.ToPst(
                source, destination,
                conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    CheckpointPath = checkpoint,
                    CheckpointInterval = 1
                });

            Assert.True(report.WasResumed);
            Assert.Equal(3, report.ItemsWritten);
            Assert.True(report.Verification?.IsSuccessful);
            Assert.Equal(3, report.Verification?.AttemptedItems);
            Assert.False(File.Exists(checkpoint));
            Assert.False(File.Exists(checkpoint + ".verify-map"));
        } finally {
            if (File.Exists(checkpoint)) {
                EmailStorePstWriter.DeleteCheckpoint(checkpoint);
            }
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Checkpoint_resume_preserves_attachment_nid_high_water_mark(bool legacyVersionOne) {
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-v1-checkpoint-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "legacy-resumed.pst");
        string checkpoint = Path.Combine(directory, "legacy.checkpoint");
        string folderId;
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint, CheckpointInterval = 1 })) {
                folderId = writer.AddFolder("Legacy folder").Value;
                var document = EmailDocument.Create().Subject("before upgrade");
                for (int index = 0; index < 1010; index++) {
                    document.AddAttachment(new EmailAttachment {
                        FileName = $"attachment-{index:D4}.bin",
                        Content = new byte[] { 42 },
                        Length = 1
                    });
                }
                writer.AddItem(new EmailStoreFolderId(folderId), document);
            }
            if (legacyVersionOne) DowngradeCheckpointToVersionOne(checkpoint);

            using (EmailStorePstWriter resumed = EmailStorePstWriter.Resume(checkpoint)) {
                resumed.AddItem(new EmailStoreFolderId(folderId), EmailDocument.Create().Subject("after upgrade"));
                resumed.Complete();
            }

            using (var file = File.OpenRead(path))
            using (var reader = new BinaryReader(file)) {
                file.Position = 44 + 4 * 0x05;
                Assert.Equal(1025u, reader.ReadUInt32());
            }

            using EmailStore session = EmailStore.Open(path);
            Assert.True(session.IsOfficeImoWriterStore);
            Assert.Equal(new[] { "after upgrade", "before upgrade" }, session.EnumerateItems()
                .Select(reference => session.ReadSummary(reference).Subject)
                .OrderBy(value => value, StringComparer.Ordinal).ToArray());
        } finally {
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Legacy_checkpoint_free_map_overlap_is_rejected_without_mutating_the_working_store() {
        const long firstFreeMap = 0x1F04800;
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-legacy-fmap-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "archive.pst");
        string checkpoint = Path.Combine(directory, "writer.checkpoint");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                var document = EmailDocument.Create().Subject("Legacy Free Map allocation");
                const int attachmentBytes = 33 * 1024 * 1024;
                document.AddAttachment(new EmailAttachment {
                    FileName = "crossing.bin",
                    Content = new byte[attachmentBytes],
                    Length = attachmentBytes
                });
                writer.AddItem(writer.AddFolder("Inbox"), document);
                writer.Checkpoint();
            }

            DowngradeCheckpointToVersionOne(checkpoint);
            string blockJournal = Assert.Single(Directory.GetFiles(directory, "*.tmp.blocks"));
            string workingFile = blockJournal.Substring(0, blockJournal.Length - ".blocks".Length);
            MoveFirstPostFreeMapBlockBack(blockJournal, workingFile, firstFreeMap);

            byte[] checkpointBefore = File.ReadAllBytes(checkpoint);
            byte[] journalBefore = File.ReadAllBytes(blockJournal);
            byte[] workingBefore;
            using (var input = File.OpenRead(workingFile))
            using (SHA256 sha = SHA256.Create()) workingBefore = sha.ComputeHash(input);

            NotSupportedException error = Assert.Throws<NotSupportedException>(() => {
                using EmailStorePstWriter resumed = EmailStorePstWriter.Resume(checkpoint);
            });
            Assert.Contains("Free Map", error.Message, StringComparison.Ordinal);
            Assert.Equal(checkpointBefore, File.ReadAllBytes(checkpoint));
            Assert.Equal(journalBefore, File.ReadAllBytes(blockJournal));
            using (var input = File.OpenRead(workingFile))
            using (SHA256 sha = SHA256.Create()) Assert.Equal(workingBefore, sha.ComputeHash(input));
            Assert.False(File.Exists(path));
            EmailStorePstWriter.DeleteCheckpoint(checkpoint);
            Assert.False(File.Exists(workingFile));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static void MoveFirstPostFreeMapBlockBack(string blockJournal, string workingFile, long offset) {
        using var journal = File.Open(blockJournal, FileMode.Open, FileAccess.ReadWrite);
        using var reader = new BinaryReader(journal, Encoding.UTF8, leaveOpen: true);
        using var writer = new BinaryWriter(journal, Encoding.UTF8, leaveOpen: true);
        while (journal.Position < journal.Length) {
            ulong bid = reader.ReadUInt64();
            long offsetField = journal.Position;
            long oldOffset = reader.ReadInt64();
            int payloadBytes = reader.ReadInt32();
            reader.ReadInt32(); // Reference count.
            if (oldOffset < offset + 512) continue;

            using var pst = File.Open(workingFile, FileMode.Open, FileAccess.ReadWrite);
            pst.Position = oldOffset;
            using var pstReader = new BinaryReader(pst, Encoding.UTF8, leaveOpen: true);
            int length = PstBinary.Align(payloadBytes + 16, 64);
            byte[] block = pstReader.ReadBytes(length);
            Assert.Equal(length, block.Length);
            EmailBinary.WriteUInt16(block, length - 14, PstSignature.Compute(offset, bid));
            pst.Position = offset;
            pst.Write(block, 0, block.Length);
            journal.Position = offsetField;
            writer.Write(offset);
            return;
        }
        Assert.Fail("The fixture must contain a block past the first Free Map.");
    }

    [Fact]
    public void Delete_checkpoint_removes_only_its_writer_owned_crash_artifacts() {
        string directory = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-pst-abandon-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "abandoned.pst");
        string checkpoint = Path.Combine(directory, "abandoned.checkpoint");
        string unrelated = Path.Combine(directory, "keep.txt");
        string? similarName = null;
        try {
            File.WriteAllText(unrelated, "keep");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                EmailStoreFolderId folder = writer.AddFolder("Mailbox");
                writer.AddItem(folder, EmailDocument.Create().Subject("checkpointed"));
                writer.Checkpoint();
            }
            Assert.True(File.Exists(checkpoint));
            string workingFile = Assert.Single(Directory.EnumerateFiles(directory), file =>
                Path.GetFileName(file).EndsWith(".tmp", StringComparison.Ordinal));
            similarName = string.Concat(workingFile, ".notes");
            File.WriteAllText(similarName, "keep-similar");
            string[] tableArtifacts = {
                string.Concat(workingFile, ".table-matrix.", Guid.NewGuid().ToString("N")),
                string.Concat(workingFile, ".table-row-index.", Guid.NewGuid().ToString("N")),
                string.Concat(workingFile, ".table-subnodes.", Guid.NewGuid().ToString("N"))
            };
            foreach (string artifact in tableArtifacts) File.WriteAllText(artifact, "remove");
            string malformedTableArtifact = string.Concat(workingFile, ".table-matrix.not-a-guid");
            File.WriteAllText(malformedTableArtifact, "keep-malformed");
            string checkpointCommitArtifact = Path.Combine(directory, string.Concat(
                ".", Path.GetFileName(checkpoint), ".", Guid.NewGuid().ToString("N"), ".tmp"));
            File.WriteAllText(checkpointCommitArtifact, "remove");
            string malformedCheckpointArtifact = Path.Combine(directory, string.Concat(
                ".", Path.GetFileName(checkpoint), ".not-a-guid.tmp"));
            File.WriteAllText(malformedCheckpointArtifact, "keep-malformed");

            EmailStorePstWriter.DeleteCheckpoint(checkpoint);

            Assert.False(File.Exists(checkpoint));
            Assert.All(tableArtifacts, artifact => Assert.False(File.Exists(artifact)));
            Assert.False(File.Exists(checkpointCommitArtifact));
            Assert.True(File.Exists(unrelated));
            Assert.True(File.Exists(similarName));
            Assert.True(File.Exists(malformedTableArtifact));
            Assert.True(File.Exists(malformedCheckpointArtifact));
            Assert.Equal(new[] { unrelated, similarName, malformedTableArtifact,
                    malformedCheckpointArtifact }.OrderBy(value => value, StringComparer.Ordinal),
                Directory.EnumerateFiles(directory).OrderBy(value => value, StringComparer.Ordinal));
        } finally {
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Migration_checkpoint_cleanup_never_deletes_an_unauthenticated_adjacent_file() {
        string directory = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-migration-delete-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string missingCheckpoint = Path.Combine(directory, "missing.checkpoint");
        string missingSidecar = string.Concat(missingCheckpoint, ".verify-map");
        string writerCheckpoint = Path.Combine(directory, "writer.checkpoint");
        string writerSidecar = string.Concat(writerCheckpoint, ".verify-map");
        string destination = Path.Combine(directory, "writer.pst");
        try {
            File.WriteAllText(missingSidecar, "unrelated");
            EmailStorePstWriter.DeleteCheckpoint(missingCheckpoint);
            Assert.True(File.Exists(missingSidecar));

            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(destination,
                new EmailStorePstWriterOptions { CheckpointPath = writerCheckpoint })) {
                writer.Checkpoint();
            }
            File.WriteAllText(writerSidecar, "unrelated");

            EmailStorePstWriter.DeleteCheckpoint(writerCheckpoint);
            Assert.False(File.Exists(writerCheckpoint));
            Assert.True(File.Exists(writerSidecar));
        } finally {
            if (File.Exists(writerCheckpoint)) EmailStorePstWriter.DeleteCheckpoint(writerCheckpoint);
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Migration_checkpoint_cleanup_can_retry_when_the_authenticated_journal_is_busy() {
        if (!System.Runtime.InteropServices.RuntimeInformation.IsOSPlatform(
                System.Runtime.InteropServices.OSPlatform.Windows)) return;
        string directory = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-migration-delete-retry-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string checkpoint = Path.Combine(directory, "migration.checkpoint");
        string mapping = string.Concat(checkpoint, ".verify-map");
        string destination = Path.Combine(directory, "destination.pst");
        try {
            var state = new PstConversionCheckpointState {
                SourceFormat = EmailStoreFormat.Pst,
                CatalogFingerprint = new string('1', 64),
                DurableFingerprint = new string('2', 64),
                OptionsFingerprint = new string('3', 64),
                WriterDestination = destination,
                MappingPath = mapping
            };
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(destination,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint, KeepCheckpoint = true })) {
                writer.Checkpoint(state.Serialize());
            }
            File.WriteAllBytes(mapping, Array.Empty<byte>());

            using (var heldMapping = new FileStream(mapping, FileMode.Open, FileAccess.Read,
                FileShare.None)) {
                Assert.Throws<IOException>(() =>
                    EmailStorePstWriter.DeleteCheckpoint(checkpoint));
                Assert.True(File.Exists(checkpoint));
                Assert.True(File.Exists(mapping));
            }

            EmailStorePstWriter.DeleteCheckpoint(checkpoint);
            Assert.False(File.Exists(checkpoint));
            Assert.False(File.Exists(mapping));
        } finally {
            if (File.Exists(checkpoint)) EmailStorePstWriter.DeleteCheckpoint(checkpoint);
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Checkpoint_path_cannot_replace_the_destination() {
        string path = TemporaryPstPath();
        try {
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                EmailStorePstWriter.Create(path,
                    new EmailStorePstWriterOptions { CheckpointPath = path }));

            Assert.Contains("different paths", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(path));
        } finally {
            TryDelete(path);
        }
    }

    [Fact]
    public void Verification_manifest_paths_are_preflighted_before_destination_creation() {
        string directory = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-pst-manifest-preflight-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string sourcePath = Path.Combine(directory, "source.pst");
        string destinationPath = Path.Combine(directory, "destination.pst");
        string existingManifest = Path.Combine(directory, "existing.tsv");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(sourcePath)) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                writer.AddItem(folder, EmailDocument.Create().Subject("preflight"));
                writer.Complete();
            }
            File.WriteAllText(existingManifest, "keep");

            Assert.Throws<InvalidOperationException>(() => StoreConversion.ToPst(
                sourcePath, destinationPath, conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    VerificationManifestPath = destinationPath
                }));
            Assert.False(File.Exists(destinationPath));

            Assert.Throws<InvalidOperationException>(() => StoreConversion.ToPst(
                sourcePath, destinationPath, conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    VerificationManifestPath = sourcePath
                }));
            Assert.False(File.Exists(destinationPath));

            Assert.Throws<IOException>(() => StoreConversion.ToPst(
                sourcePath, destinationPath, conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    FileConflict = OfficeFileConflictPolicy.Fail,
                    VerificationManifestPath = existingManifest
                }));
            Assert.False(File.Exists(destinationPath));
            Assert.Equal("keep", File.ReadAllText(existingManifest));
        } finally {
            try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void Verification_manifest_physical_alias_cannot_replace_destination() {
        string container = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-pst-manifest-alias-", Guid.NewGuid().ToString("N")));
        string destinationDirectory = Path.Combine(container, "destination");
        string aliasDirectory = Path.Combine(container, "alias");
        string sourcePath = Path.Combine(container, "source.pst");
        string destinationPath = Path.Combine(destinationDirectory, "converted.pst");
        string manifestAlias = Path.Combine(aliasDirectory, "converted.pst");
        bool aliasCreated = false;
        try {
            Directory.CreateDirectory(destinationDirectory);
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(sourcePath)) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                writer.AddItem(folder, EmailDocument.Create().Subject("alias preflight"));
                writer.Complete();
            }
            try {
                Directory.CreateSymbolicLink(aliasDirectory, destinationDirectory);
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
                StoreConversion.ToPst(sourcePath, destinationPath,
                    conversionOptions: new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, VerificationManifestPath = manifestAlias }));

            Assert.Contains("different paths", exception.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(destinationPath));
        } finally {
            if (aliasCreated && Directory.Exists(aliasDirectory)) Directory.Delete(aliasDirectory);
            if (Directory.Exists(container)) Directory.Delete(container, recursive: true);
        }
    }
#endif

    [Fact]
    public void Verification_manifest_requires_post_write_verification() {
        using var source = new MemoryStream(Encoding.ASCII.GetBytes(CreateThreeMessageMbox()));
        using EmailStore session = EmailStore.Open(source, "source.mbox");
        string destination = TemporaryPstPath();

        Assert.Throws<ArgumentException>(() => session.SaveAsPst(destination,
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, VerifyAfterWrite = false, VerificationManifestPath = "verification.tsv" }));

        Assert.False(File.Exists(destination));
    }

    [Fact]
    public void Large_data_tree_rtf_embedded_message_and_associated_item_round_trip() {
        string path = TemporaryPstPath();
        try {
            byte[] payload = Enumerable.Range(0, 100_000)
                .Select(index => unchecked((byte)index)).ToArray();
            var embedded = EmailDocument.Create()
                .Subject("Embedded subject")
                .MessageClass("IPM.Note");
            embedded.Body.Text = "Embedded body";
            var document = EmailDocument.Create()
                .Subject("Parent subject")
                .MessageClass("IPM.Note");
            document.Body.Rtf = "{\\rtf1\\ansi Parent RTF body}";
            document.AddAttachment(new EmailAttachment {
                FileName = "large.bin",
                Content = payload,
                Length = payload.Length
            });
            document.AddAttachment(new EmailAttachment {
                FileName = "embedded.msg",
                EmbeddedDocument = embedded,
                MapiAttachMethod = 5
            });

            string folderId;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                folderId = writer.AddFolder("Mailbox").Value;
                writer.AddItem(new EmailStoreFolderId(folderId), document);
                writer.AddItem(new EmailStoreFolderId(folderId), EmailDocument.Create()
                    .Subject("Associated configuration")
                    .MessageClass("IPM.Configuration.Test"), isAssociated: true);
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(path);
            EmailStoreFolderInfo folder = Assert.Single(session.Folders, item => item.Name == "Mailbox");
            EmailStoreItemReference visible = Assert.Single(session.EnumerateItems(
                new EmailStoreScope { FolderId = folder.Id }));
            EmailStoreItem item = session.ReadItem(visible);
            Assert.Equal(document.Body.Rtf, item.Document.Body.Rtf);
            Assert.Equal(payload, item.Document.Attachments.Single(
                attachment => attachment.FileName == "large.bin").Content);
            Assert.Equal("Embedded subject", item.Document.Attachments.Single(
                attachment => attachment.FileName == "embedded.msg").EmbeddedDocument?.Subject);
            EmailStoreItemReference[] all = session.EnumerateItems(
                new EmailStoreScope {
                    FolderId = folder.Id,
                    IncludeAssociatedItems = true
                }).ToArray();
            Assert.Equal(2, all.Length);
            Assert.Single(all, reference => reference.IsAssociated);
        } finally {
            TryDelete(path);
        }
    }

    private static string TemporaryPstPath() => Path.Combine(Path.GetTempPath(),
        string.Concat("officeimo-email-store-", Guid.NewGuid().ToString("N"), ".pst"));

    private static string CreateThreeMessageMbox() {
        var builder = new StringBuilder();
        for (int index = 1; index <= 3; index++) {
            builder.Append("From sender@example.test Sat Jan 01 00:00:0")
                .Append(index).Append(" 2022\r\n")
                .Append("From: sender@example.test\r\n")
                .Append("To: recipient@example.test\r\n")
                .Append("Subject: Message ").Append(index).Append("\r\n")
                .Append("Content-Type: text/plain; charset=utf-8\r\n\r\n")
                .Append("Body ").Append(index).Append("\r\n");
        }
        return builder.ToString();
    }

    private static void DowngradeCheckpointToVersionOne(string checkpointPath) {
        byte[] checkpoint = File.ReadAllBytes(checkpointPath);
        byte[] payload;
        byte[] magic;
        using (var input = new MemoryStream(checkpoint, writable: false))
        using (var reader = new BinaryReader(input, Encoding.UTF8, leaveOpen: false)) {
            magic = reader.ReadBytes(8);
            Assert.Equal(5, reader.ReadInt32());
            long length = reader.ReadInt64();
            payload = reader.ReadBytes(checked((int)length));
            Assert.Equal(32, reader.ReadBytes(32).Length);
            Assert.Equal(input.Length, input.Position);
        }

        byte[] legacyPayload;
        using (var input = new MemoryStream(payload, writable: false))
        using (var reader = new BinaryReader(input, Encoding.UTF8, leaveOpen: false))
        using (var output = new MemoryStream())
        using (var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true)) {
            for (int index = 0; index < 3; index++) writer.Write(reader.ReadString());
            for (int index = 0; index < 2; index++) writer.Write(reader.ReadBoolean());
            for (int index = 0; index < 5; index++) writer.Write(reader.ReadInt32());
            writer.Write(reader.ReadBoolean());
            writer.Write(reader.ReadInt32());
            reader.ReadInt64(); // v5 output limit is absent from the v1 contract.
            writer.Write(reader.ReadBytes(16));
            for (int index = 0; index < 2; index++) writer.Write(reader.ReadUInt32());
            for (int index = 0; index < 2; index++) writer.Write(reader.ReadInt32());
            for (int index = 0; index < 2; index++) writer.Write(reader.ReadInt64());
            for (int index = 0; index < 2; index++) writer.Write(reader.ReadUInt64());
            writer.Write(reader.ReadInt64()); // Block count.
            Assert.Equal(32 * sizeof(uint), reader.ReadBytes(32 * sizeof(uint)).Length);
            for (int index = 0; index < 3; index++) writer.Write(reader.ReadInt64());
            writer.Write(reader.ReadBoolean());

            int namedPropertyCount = reader.ReadInt32();
            writer.Write(namedPropertyCount);
            for (int index = 0; index < namedPropertyCount; index++) {
                writer.Write(reader.ReadBytes(16));
                bool stringNamed = reader.ReadBoolean();
                writer.Write(stringNamed);
                if (stringNamed) writer.Write(reader.ReadString());
                else writer.Write(reader.ReadUInt32());
            }

            int folderCount = reader.ReadInt32();
            writer.Write(folderCount);
            for (int index = 0; index < folderCount; index++) {
                writer.Write(reader.ReadUInt32());
                writer.Write(reader.ReadUInt32());
                writer.Write(reader.ReadString());
                CopyNullableString(reader, writer);
                writer.Write(reader.ReadBoolean());
                reader.ReadInt32(); // v2 special-folder role is absent from the v1 contract.
                for (int countIndex = 0; countIndex < 3; countIndex++)
                    writer.Write(reader.ReadInt32());
            }

            int diagnosticCount = reader.ReadInt32();
            writer.Write(diagnosticCount);
            for (int index = 0; index < diagnosticCount; index++) {
                writer.Write(reader.ReadString());
                writer.Write(reader.ReadString());
                writer.Write(reader.ReadInt32());
                CopyNullableString(reader, writer);
            }
            int applicationStateLength = reader.ReadInt32();
            Assert.True(applicationStateLength >= -1);
            if (applicationStateLength >= 0) {
                Assert.Equal(applicationStateLength, reader.ReadBytes(applicationStateLength).Length);
            }
            Assert.Equal(input.Length, input.Position);
            writer.Flush();
            legacyPayload = output.ToArray();
        }

        byte[] digest;
        using (SHA256 sha = SHA256.Create()) digest = sha.ComputeHash(legacyPayload);
        using (var output = new MemoryStream())
        using (var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(magic);
            writer.Write(1);
            writer.Write((long)legacyPayload.Length);
            writer.Write(legacyPayload);
            writer.Write(digest);
            writer.Flush();
            File.WriteAllBytes(checkpointPath, output.ToArray());
        }
    }

    [Fact]
    public void CaseDistinctCheckpointAndDestinationPathsAreAllowedOnCaseSensitiveFileSystems() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-checkpoint-case-" + Guid.NewGuid().ToString("N"));
        string upper = Path.Combine(root, "CaseDir");
        string lower = Path.Combine(root, "casedir");
        try {
            Directory.CreateDirectory(upper);
            Directory.CreateDirectory(lower);
            if (EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root)) return;
            string destination = Path.Combine(upper, "archive.pst");
            string checkpoint = Path.Combine(lower, "archive.pst");

            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(destination,
                       new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                writer.Checkpoint();
            }

            Assert.True(File.Exists(checkpoint));
            EmailStorePstWriter.DeleteCheckpoint(checkpoint);
            Assert.False(File.Exists(checkpoint));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void CaseDistinctTamperedCheckpointCannotResumeOrDeleteAnotherDirectorysWorkingFiles() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-pst-checkpoint-ownership-" + Guid.NewGuid().ToString("N"));
        string upper = Path.Combine(root, "CaseDir");
        string lower = Path.Combine(root, "casedir");
        try {
            Directory.CreateDirectory(upper);
            Directory.CreateDirectory(lower);
            if (EmailStorePathIdentity.IsCaseInsensitiveFileSystem(root)) return;
            string destination = Path.Combine(upper, "archive.pst");
            string checkpoint = Path.Combine(root, "archive.checkpoint");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(destination,
                       new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                writer.Checkpoint();
            }
            string workingFile = Assert.Single(Directory.EnumerateFiles(upper), file =>
                Path.GetFileName(file).EndsWith(".tmp", StringComparison.Ordinal));
            RewriteCheckpointDestination(checkpoint, Path.Combine(lower, "archive.pst"));

            Assert.Throws<InvalidDataException>(() => EmailStorePstWriter.Resume(checkpoint));
            Assert.Throws<InvalidDataException>(() => EmailStorePstWriter.DeleteCheckpoint(checkpoint));
            Assert.True(File.Exists(workingFile));
            Assert.True(File.Exists(checkpoint));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    private static void RewriteCheckpointDestination(string checkpointPath, string destinationPath) {
        byte[] checkpoint = File.ReadAllBytes(checkpointPath);
        byte[] magic;
        int version;
        byte[] payload;
        using (var input = new MemoryStream(checkpoint, writable: false))
        using (var reader = new BinaryReader(input, Encoding.UTF8, leaveOpen: false)) {
            magic = reader.ReadBytes(8);
            version = reader.ReadInt32();
            long length = reader.ReadInt64();
            payload = reader.ReadBytes(checked((int)length));
            Assert.Equal(32, reader.ReadBytes(32).Length);
            Assert.Equal(input.Length, input.Position);
        }

        byte[] rewrittenPayload;
        using (var input = new MemoryStream(payload, writable: false))
        using (var reader = new BinaryReader(input, Encoding.UTF8, leaveOpen: true))
        using (var output = new MemoryStream())
        using (var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true)) {
            reader.ReadString();
            int remainingOffset = checked((int)input.Position);
            writer.Write(Path.GetFullPath(destinationPath));
            writer.Write(payload, remainingOffset, payload.Length - remainingOffset);
            writer.Flush();
            rewrittenPayload = output.ToArray();
        }

        byte[] digest;
        using (SHA256 sha = SHA256.Create()) digest = sha.ComputeHash(rewrittenPayload);
        using (var output = new MemoryStream())
        using (var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(magic);
            writer.Write(version);
            writer.Write((long)rewrittenPayload.Length);
            writer.Write(rewrittenPayload);
            writer.Write(digest);
            writer.Flush();
            File.WriteAllBytes(checkpointPath, output.ToArray());
        }
    }

    private static void CopyNullableString(BinaryReader reader, BinaryWriter writer) {
        bool hasValue = reader.ReadBoolean();
        writer.Write(hasValue);
        if (hasValue) writer.Write(reader.ReadString());
    }

    private static void AssertMaterializedNameToIdStreams(string path) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        PstHeader header = PstHeader.Read(stream, EmailStoreFormat.Pst);
        var ndb = new PstNdbReader(stream, header, EmailStoreReaderOptions.Defaults, default);
        Assert.True(ndb.TryGetNode(0x61, out PstNodeReference? node));
        Assert.NotNull(node);
        var heap = new PstHeap(ndb.OpenDataTree(node!.DataBid, 16 * 1024 * 1024),
            ndb.ReadSubnodes(node.SubnodeBid), ndb, EmailStoreReaderOptions.Defaults, default);
        MapiProperty[] properties = new PstPropertyContextReader(heap,
            EmailStoreReaderOptions.Defaults, default).ReadProperties().ToArray();
        foreach (ushort propertyId in new ushort[] { 0x0002, 0x0003, 0x0004 }) {
            Assert.NotEmpty(Assert.IsType<byte[]>(Assert.Single(properties,
                property => property.PropertyId == propertyId).Value));
        }
    }

    private static void TryDelete(string path) {
        try { if (File.Exists(path)) File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private sealed class InlineProgress<T> : IProgress<T> {
        private readonly Action<T> _report;
        internal InlineProgress(Action<T> report) { _report = report; }
        public void Report(T value) => _report(value);
    }
}
