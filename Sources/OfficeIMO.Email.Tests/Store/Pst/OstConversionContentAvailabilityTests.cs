namespace OfficeIMO.Email.Store.Tests;

public sealed class OstConversionContentAvailabilityTests {
    private const string HeaderOnlyCode = "EMAIL_STORE_OST_HEADER_ONLY";
    private const string PendingDownloadCode = "EMAIL_STORE_OST_DOWNLOAD_PENDING";

    [Fact]
    public void HeaderOnlyOstReportsOmissionEvenWhenTheWrittenPstVerifies() {
        string root = CreateRoot();
        try {
            string source = WriteOst(root, headerOnly: true);
            byte[] original = File.ReadAllBytes(source);
            string destination = Path.Combine(root, "accepted.pst");
            EmailStorePstConversionReport report = EmailStoreConverter.ConvertToPst(source, destination,
                conversionOptions: new EmailStorePstConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.Equal(EmailStoreFormat.Ost, report.SourceFormat);
            Assert.Equal(1, report.ConvertedItems);
            Assert.True(report.Verification?.IsSuccessful);
            Assert.Equal(OfficeConversionLossKind.Omission,
                Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == HeaderOnlyCode).LossKind);
            Assert.Equal(EmailStoreMigrationDisposition.CompletedWithAcceptedLoss, report.Disposition);

            string strictDestination = Path.Combine(root, "strict.pst");
            Assert.Throws<InvalidOperationException>(() => EmailStoreConverter.ConvertToPst(source,
                strictDestination, conversionOptions: new EmailStorePstConversionOptions { IncludeSearchFolders = false }));
            Assert.False(File.Exists(strictDestination));
            Assert.Equal(original, File.ReadAllBytes(source));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StrictPstConversionAcceptsAnEmptyOstBodyWithoutConfirmedLoss(bool markedForDownload) {
        string root = CreateRoot();
        try {
            string source = WriteOst(root, headerOnly: null, markedForDownload);
            EmailStorePstConversionReport report = EmailStoreConverter.ConvertToPst(source,
                Path.Combine(root, "strict.pst"),
                conversionOptions: new EmailStorePstConversionOptions { IncludeSearchFolders = false });

            Assert.Equal(EmailStoreMigrationDisposition.Completed, report.Disposition);
            Assert.True(report.Verification?.IsSuccessful);
            Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == HeaderOnlyCode);
            if (markedForDownload) {
                Assert.Equal(OfficeConversionLossKind.None,
                    Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == PendingDownloadCode).LossKind);
            } else {
                Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == PendingDownloadCode);
            }
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(EmailStoreMailboxFormat.Mbox)]
    [InlineData(EmailStoreMailboxFormat.Maildir)]
    public void MailboxConversionKeepsHeaderOnlyOmissionInBothLossPolicies(EmailStoreMailboxFormat format) {
        string root = CreateRoot();
        try {
            string source = WriteOst(root, headerOnly: true);
            string strictDestination = Path.Combine(root, "strict");
            var refused = Assert.Throws<OfficeConversionException>(() => EmailStoreConverter.ConvertMailbox(source,
                strictDestination, format, options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
            var strict = Assert.IsType<EmailStoreMailboxConversionReport>(refused.Report);

            Assert.Equal(OfficeConversionLossKind.Omission,
                Assert.Single(strict.Diagnostics, diagnostic => diagnostic.Code == HeaderOnlyCode).LossKind);
            Assert.False(strict.Committed);
            Assert.False(Directory.Exists(strictDestination));

            string permissiveDestination = Path.Combine(root, "accepted");
            EmailStoreMailboxConversionReport permissive = EmailStoreConverter.ConvertMailbox(source,
                permissiveDestination, format);

            Assert.True(permissive.Committed);
            Assert.Equal(OfficeConversionLossKind.Omission,
                Assert.Single(permissive.Diagnostics, diagnostic => diagnostic.Code == HeaderOnlyCode).LossKind);
            using EmailStoreSession reopened = EmailStoreSession.Open(permissiveDestination);
            Assert.Equal("Cached message", reopened.ReadSummary(Assert.Single(reopened.EnumerateItems())).Subject);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void AStrictMessageExportLeavesAHeaderOnlyItemOut() {
        string root = CreateRoot();
        try {
            string source = WriteOst(root, headerOnly: true);
            string destination = Path.Combine(root, "messages");
            using EmailStoreSession session = EmailStoreSession.Open(source);

            var refused = Assert.Throws<OfficeConversionException>(() => session.SaveAsMessages(destination,
                new EmailStoreExportOptions { LossPolicy = OfficeLossPolicy.Fail }));

            Assert.Contains(refused.Report!.Diagnostics, diagnostic => diagnostic.Code == HeaderOnlyCode);
            Assert.Empty(Directory.GetFiles(destination, "*.eml", SearchOption.AllDirectories));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static string WriteOst(string root, bool? headerOnly, bool markedForDownload = false) {
        string path = Path.Combine(root, "source.ost");
        var document = EmailDocument.Create().Subject("Cached message").MessageClass("IPM.Note");
        if (headerOnly.HasValue) {
            document.AddMapiProperty(new MapiProperty(0x8001, MapiPropertyType.Integer32,
                headerOnly.Value ? 1 : 0, name: new MapiNamedProperty(MapiPropertySets.Common, 0x8578)));
        }
        if (markedForDownload) {
            document.AddMapiProperty(new MapiProperty(0x0E17, MapiPropertyType.Integer32, 0x00001000));
        }
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
            writer.AddItem(writer.AddFolder("Inbox"), document);
            writer.Complete();
        }
        // The three tested conversions share the Unicode PST/OST node database layout.
        // Change just the client signature to exercise actual OST detection and decoding.
        using (FileStream stream = File.OpenWrite(path)) {
            stream.Position = 9;
            stream.WriteByte(0x4F);
        }
        return path;
    }

    private static string CreateRoot() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-ost-availability-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        return root;
    }
}
