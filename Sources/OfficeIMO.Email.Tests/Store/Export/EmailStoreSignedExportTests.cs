using OfficeIMO.Email.Tests;
using OfficeIMO.Security;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreSignedExportTests {
    private const string Bcc = "hidden@example.com";
    private static readonly string[] Outputs = { "messages", "maildir", "emlx", "mboxo", "mboxrd", "mboxcl", "mboxcl2", "mboxtree", "maildirtree", "zimbra" };

    [Theory]
    [InlineData("mbox")]
    [InlineData("maildir")]
    [InlineData("emlx")]
    public void PgpSignaturesVerifyAfterEveryExport(string source) => WithFolder(root => {
        byte[] message = WithHeaders(EmailPgpTests.MessageBytes("signed_ed25519_sha512"));
        using EmailStore store = CreateStore(root, source, message);

        foreach (string output in Outputs) {
            (byte[] exported, bool isRead) = Export(store, output, Path.Combine(root, output), PolicyFor(source, output));

            EmailDocument document = EmailDocument.Load(exported);
            Assert.True(document.Security.Verify(OfficeSecurityProvider.Default, EmailPgpTests.PublicKeys("bobPublic")).IsValid, output);
            // The Maildir message has no known read state, and a Zimbra archive can only say read or unread.
            Assert.Equal(source != "maildir" || output == "zimbra", isRead);
            bool includesBcc = output is "mboxtree" or "maildirtree" or "zimbra";
            Assert.Equal(includesBcc, Encoding.ASCII.GetString(exported).Contains(Bcc));
        }
    });

    [Theory]
    [InlineData("mbox")]
    [InlineData("maildir")]
    [InlineData("emlx")]
    public void SmimeSignaturesVerifyAfterEveryExportThatCanKeepTheirLines(string source) => WithFolder(root => {
        using var certificate = EmailSmimeTests.CreateCertificate("OfficeIMO Export Signer");
        byte[] entity = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nFrom the start\r\n>From a quotation\r\n");
        byte[] message = WithHeaders(EmailSmimeTests.CreateClearSignedMessage(entity,
            OfficeSecurityProvider.Default.SignCmsDetached(entity, certificate)));
        using EmailStore store = CreateStore(root, source, message);

        foreach (string output in Outputs) {
            string destination = Path.Combine(root, output);
            if (output is "mboxo" or "mboxcl") {
                OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() => Export(store, output, destination, OfficeLossPolicy.Fail));
                // The Apple Mail property list already stops the message before its lines are checked.
                string reason = source == "emlx" ? "EMAIL_EMLX_METADATA_NOT_REPRESENTED" : EmailDiagnosticCodes.ProtectedContentRewrite;
                Assert.Contains(refused.Report!.Diagnostics, diagnostic => diagnostic.Code == reason);
                continue;
            }

            EmailDocument document = EmailDocument.Load(Export(store, output, destination, PolicyFor(source, output)).Message);
            Assert.True(document.Security.Verify(OfficeSecurityProvider.Default, EmailSmimeTests.TrustSelfSigned()).IsValid, output);
        }
    });

    [Fact]
    public void AskingForBccKeepsEveryStoredByte() => WithFolder(root => {
        byte[] message = Encoding.ASCII.GetBytes("Status: RO\r\n" + Encoding.ASCII.GetString(WithHeaders(EmailPgpTests.MessageBytes("signed_rsa_sha256"))));
        CreateStore(root, "maildir", message).Dispose();
        // The setting keeps attachments out of memory. An export has them either way.
        using EmailStore store = EmailStore.Open(Path.Combine(root, "source"), new EmailStoreReaderOptions { RetainAttachmentContent = false });

        EmailStoreExportReport report = store.SaveAsMessages(Path.Combine(root, "out"),
            new EmailStoreExportOptions { MessageOptions = { IncludeBccHeader = true } });

        Assert.Equal(message, File.ReadAllBytes(Assert.Single(report.Entries).DestinationPath!));
    });

    [Theory]
    [InlineData(OfficeSignatureMutationPolicy.BlockSave)]
    [InlineData(OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures)]
    [InlineData(OfficeSignatureMutationPolicy.PreserveSignatureMarkup)]
    public void ATransportSignatureOverARemovedHeaderFollowsTheSignaturePolicy(OfficeSignatureMutationPolicy policy) => WithFolder(root => {
        const string arcSet = "ARC-Seal: i=1; cv=none; d=arc.example; b=AAAA\r\nARC-Message-Signature: i=1; d=arc.example; h=from : dkim-signature; bh=AAAA; b=AAAA\r\n" +
            "ARC-Authentication-Results: i=1; arc.example; none\r\n";
        byte[] message = Encoding.ASCII.GetBytes("DKIM-Signature: v=1; d=intact.example; h=From:Subject;\r\n bh=AAAA; b=AAAA\r\n" +
            "DKIM-Signature: v=1; d=broken.example; h=From:Subject:\r\n Bcc; bh=AAAA; b=AAAA\r\n" + arcSet)
            .Concat(WithHeaders(EmailPgpTests.MessageBytes("signed_rsa_sha256"))).ToArray();
        using EmailStore store = CreateStore(root, "maildir", message);
        var options = new EmailStoreExportOptions { MessageOptions = { SignatureMutationPolicy = policy } };

        if (policy == OfficeSignatureMutationPolicy.BlockSave) {
            EmailStoreExportReport blocked = store.SaveAsMessages(Path.Combine(root, "blocked"), options);
            Assert.Contains(blocked.Diagnostics, IsSignatureLoss);
            Assert.Null(Assert.Single(blocked.Entries).DestinationPath);

            options.MessageOptions.IncludeBccHeader = true;
            EmailStoreExportReport unchanged = store.SaveAsMessages(Path.Combine(root, "unchanged"), options);
            Assert.DoesNotContain(unchanged.Diagnostics, IsSignatureLoss);
            Assert.Equal(message, File.ReadAllBytes(Assert.Single(unchanged.Entries).DestinationPath!));
            return;
        }

        EmailStoreExportReport report = store.SaveAsMessages(Path.Combine(root, "out"), options);

        Assert.Contains(report.Diagnostics, IsSignatureLoss);
        string text = File.ReadAllText(Assert.Single(report.Entries).DestinationPath!);
        bool keeps = policy == OfficeSignatureMutationPolicy.PreserveSignatureMarkup;
        Assert.DoesNotContain(Bcc, text, StringComparison.Ordinal);
        Assert.Contains("DKIM-Signature: v=1; d=intact.example; h=From:Subject;\r\n bh=AAAA; b=AAAA\r\n", text, StringComparison.Ordinal);
        Assert.Equal(keeps, text.Contains("broken.example"));
        Assert.Equal(keeps, text.Contains(arcSet));
        Assert.Equal(keeps, text.Contains("ARC-"));
    });

    [Theory]
    [InlineData(OfficeSignatureMutationPolicy.BlockSave)]
    [InlineData(OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures)]
    [InlineData(OfficeSignatureMutationPolicy.PreserveSignatureMarkup)]
    public void AnMboxLengthThatATransportSignatureCoversFollowsTheSignaturePolicy(OfficeSignatureMutationPolicy policy) => WithFolder(root => {
        byte[] message = Encoding.ASCII.GetBytes("DKIM-Signature: v=1; d=intact.example; h=From; bh=AAAA; b=AAAA\r\n" +
            "DKIM-Signature: v=1; d=length.example; h=From:Content-Length; bh=AAAA; b=AAAA\r\n").Concat(EmailPgpTests.MessageBytes("signed_rsa_sha256")).ToArray();
        using EmailStore store = CreateStore(root, "maildir", message);

        EmailStoreExportReport Save(EmailStore source, string name, MboxVariant variant, OfficeSignatureMutationPolicy signatures) =>
            source.SaveAsMbox(Path.Combine(root, name), new EmailStoreMboxExportOptions {
                MboxVariant = variant,
                MessageOptions = { SignatureMutationPolicy = signatures }
            });

        // Mboxrd declares no length, so the signature stays valid under every policy.
        Assert.DoesNotContain(Save(store, "rd.mbox", MboxVariant.Mboxrd, policy).Diagnostics, IsSignatureLoss);
        if (policy == OfficeSignatureMutationPolicy.BlockSave) {
            OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() => Save(store, "cl2.mbox", MboxVariant.Mboxcl2, policy));
            Assert.Contains(refused.Report!.Diagnostics, IsSignatureLoss);
            Assert.False(File.Exists(Path.Combine(root, "cl2.mbox")));
            return;
        }

        Assert.Contains(Save(store, "cl2.mbox", MboxVariant.Mboxcl2, policy).Diagnostics, IsSignatureLoss);

        string text = File.ReadAllText(Path.Combine(root, "cl2.mbox"));
        Assert.Contains("d=intact.example", text, StringComparison.Ordinal);
        Assert.Equal(policy == OfficeSignatureMutationPolicy.PreserveSignatureMarkup, text.Contains("d=length.example"));
        // The declared length is the same the second time, so nothing changes.
        using EmailStore again = EmailStore.Open(Path.Combine(root, "cl2.mbox"), new EmailStoreReaderOptions { MboxVariant = MboxVariant.Mboxcl2 });
        Assert.DoesNotContain(Save(again, "again.mbox", MboxVariant.Mboxcl2, OfficeSignatureMutationPolicy.BlockSave).Diagnostics, IsSignatureLoss);
    });

    private static bool IsSignatureLoss(OfficeDiagnostic diagnostic) =>
        diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED" && diagnostic.LossKind != OfficeConversionLossKind.None;

    [Theory]
    [InlineData("maildir")]
    [InlineData("maildirtree")]
    [InlineData("emlx")]
    [InlineData("zimbra")]
    public void AStoreWithItsOwnReadStateLeavesTheMessageUnchanged(string output) => WithFolder(root => {
        byte[] message = Encoding.ASCII.GetBytes("DKIM-Signature: v=1; d=example.com; h=From:Status:X-Unsent; bh=AAAA; b=AAAA\r\n")
            .Concat(EmailPgpTests.MessageBytes("signed_rsa_sha256")).ToArray();
        using EmailStore store = CreateStore(root, "emlx", message);

        (byte[] exported, bool isRead) = Export(store, output, Path.Combine(root, output), OfficeLossPolicy.Report);

        Assert.Equal(message, exported);
        Assert.True(isRead);
    });

    [Fact]
    public void ASignedMessageReportsAppleMailValuesThatItsTargetCannotHold() => WithFolder(root => {
        using EmailStore store = CreateStore(root, "emlx", EmailPgpTests.MessageBytes("signed_rsa_sha256"));

        OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() =>
            Export(store, "messages", Path.Combine(root, "refused"), OfficeLossPolicy.Fail));
        EmailStoreExportReport mailbox = store.SaveAsMbox(Path.Combine(root, "mail.mbox"));
        EmailStoreExportReport appleMail = store.SaveAsMailDirectory(Path.Combine(root, "emlx"),
            new EmailStoreMailDirectoryExportOptions { Format = EmailStoreMailDirectoryFormat.Emlx });

        Assert.Contains(refused.Report!.Diagnostics, IsAppleMailLoss);
        Assert.Contains(mailbox.Diagnostics, IsAppleMailLoss);
        Assert.DoesNotContain(appleMail.Diagnostics, IsAppleMailLoss);

        static bool IsAppleMailLoss(OfficeDiagnostic diagnostic) =>
            diagnostic.Code == "EMAIL_EMLX_METADATA_NOT_REPRESENTED" && diagnostic.LossKind != OfficeConversionLossKind.None;
    });

    [Fact]
    public void ASignedMessageWithBccInAnEmbeddedMessageIsRebuiltInsteadOfShowingIt() => WithFolder(root => {
        byte[] message = Encoding.ASCII.GetBytes(SignedMultipart("Content-Type: message/rfc822\r\n\r\n" +
            "From: c@example.com\r\nTo: d@example.com\r\nBcc: " + Bcc + "\r\nSubject: Inner\r\n\r\nText\r\n"));
        using EmailStore store = CreateStore(root, "mbox", message);

        EmailStoreExportReport report = store.SaveAsMessages(Path.Combine(root, "out"),
            new EmailStoreExportOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(report.NativeDiagnostics, diagnostic => diagnostic.Code == EmailDiagnosticCodes.ProtectedContentRewrite);
        Assert.DoesNotContain(Bcc, File.ReadAllText(Assert.Single(report.Entries).DestinationPath!), StringComparison.Ordinal);
    });

    [Fact]
    public void PstExportOfASignedMessageNamesTheSignatureAsTheReason() => WithFolder(root => {
        using EmailStore store = CreateStore(root, "mbox", EmailPgpTests.MessageBytes("signed_rsa_sha256"));

        InvalidOperationException refused = Assert.ThrowsAny<InvalidOperationException>(() => store.SaveAsPst(Path.Combine(root, "refused.pst"),
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        EmailStorePstExportReport report = store.SaveAsPst(Path.Combine(root, "mail.pst"));

        Assert.Contains(EmailDiagnosticCodes.ProtectedContentRewrite, refused.Message, StringComparison.Ordinal);
        Assert.Equal(OfficeConversionLossKind.Omission, Assert.Single(report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.ProtectedContentRewrite).LossKind);
    });

    [Theory]
    [InlineData("Subject: a\r\nBcc: x@example.com,\r\n y@example.com\r\nTo: b@example.com\r\n\r\nBcc: body\r\n", "Subject: a\r\nTo: b@example.com\r\nStatus: O\r\n\r\nBcc: body\r\n")]
    [InlineData("\u00ef\u00bb\u00bfbcc : x@example.com\nSTATUS: RO\nTo: b@example.com\n\nText", "\u00ef\u00bb\u00bfTo: b@example.com\nStatus: O\n\nText")]
    [InlineData("Subject: a\rBcc: x@example.com\r\n\r\nText", null)]
    [InlineData("Subject: a\r\nBcc: x@example.com", null)]
    public void HeaderEditChangesOnlyTheNamedFields(string message, string? expected) {
        List<EmailHeader> stored = MimeHeaderEdit.Read(Latin1(message));
        var removed = new HashSet<EmailHeader>(stored.Where(static field => field.Name.Trim().ToUpperInvariant() is "BCC" or "STATUS"));

        byte[]? edited = MimeHeaderEdit.Apply(Latin1(message), stored, removed, new[] { new EmailHeader("Status", "O") });

        Assert.Equal(expected == null ? null : Latin1(expected), edited);

        static byte[] Latin1(string text) => text.Select(static character => (byte)character).ToArray();
    }

    private static string SignedMultipart(string entity) =>
        "From: a@example.com\r\nTo: b@example.com\r\nSubject: Signed\r\nMIME-Version: 1.0\r\n" +
        "Content-Type: multipart/signed; protocol=\"application/pgp-signature\"; micalg=pgp-sha256; boundary=sig\r\n\r\n--sig\r\n" + entity +
        "\r\n--sig\r\nContent-Type: application/pgp-signature\r\n\r\n-----BEGIN PGP SIGNATURE-----\r\n\r\nAAAA\r\n-----END PGP SIGNATURE-----\r\n--sig--\r\n";

    private static byte[] WithHeaders(byte[] message) => Encoding.ASCII.GetBytes("Bcc: Someone <" + Bcc + ">\r\nX-Odd:   kept\r\n").Concat(message).ToArray();

    /// <summary>Puts one read message in a store.</summary>
    private static EmailStore CreateStore(string root, string format, byte[] message) {
        string directory = Path.Combine(root, "source");
        Directory.CreateDirectory(directory);
        if (format == "mbox") {
            string path = Path.Combine(directory, "mail.mbox");
            string text = Encoding.ASCII.GetString(message).Replace("\r\n", "\n").Replace("\n>From ", "\n>>From ").Replace("\nFrom ", "\n>From ");
            File.WriteAllText(path, "From a@example.com Mon Mar  2 10:00:00 2026\nStatus: RO\nX-Status: A\n" + text);
            return EmailStore.Open(path);
        }
        if (format == "emlx") {
            string path = Path.Combine(directory, "1.emlx");
            File.WriteAllBytes(path, Encoding.ASCII.GetBytes(message.Length + "\n").Concat(message).Concat(Encoding.ASCII.GetBytes(
                "<plist version=\"1.0\"><dict><key>flags</key><integer>1</integer><key>vendor</key><string>kept</string></dict></plist>")).ToArray());
            return EmailStore.Open(path);
        }
        foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(directory, name));
        string stored = Path.Combine(directory, "cur", "1.host");
        File.WriteAllBytes(stored, message);
        File.SetLastWriteTimeUtc(stored, new DateTime(2026, 3, 2, 10, 0, 0, DateTimeKind.Utc));
        return EmailStore.Open(directory);
    }

    /// <summary>Only another EMLX file holds the Apple Mail property list.</summary>
    private static OfficeLossPolicy PolicyFor(string source, string output) =>
        source == "emlx" && output != "emlx" ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;

    /// <summary>Exports the only message and returns its bytes and read state as the new store holds them.</summary>
    private static (byte[] Message, bool IsRead) Export(EmailStore store, string output, string destination, OfficeLossPolicy policy) {
        var folders = new EmailStoreFolderExportOptions { LossPolicy = policy };
        switch (output) {
            case "messages": store.SaveAsMessages(destination, new EmailStoreExportOptions { LossPolicy = policy }); break;
            case "maildir": store.SaveAsMailDirectory(destination, new EmailStoreMailDirectoryExportOptions { LossPolicy = policy }); break;
            case "emlx": store.SaveAsMailDirectory(destination, new EmailStoreMailDirectoryExportOptions { Format = EmailStoreMailDirectoryFormat.Emlx, LossPolicy = policy }); break;
            case "mboxtree": store.SaveAsMboxTree(destination, folders); break;
            case "maildirtree": store.SaveAsMaildirTree(destination, folders); break;
            case "zimbra": store.SaveAsZimbraArchive(destination += ".tgz"); break;
            default:
                store.SaveAsMbox(destination += ".mbox", new EmailStoreMboxExportOptions {
                    LossPolicy = policy,
                    MboxVariant = (MboxVariant)Enum.Parse(typeof(MboxVariant), output, ignoreCase: true)
                });
                break;
        }
        var options = new EmailStoreReaderOptions();
        if (output.StartsWith("mbox", StringComparison.Ordinal) && output != "mboxtree")
            options.MboxVariant = (MboxVariant)Enum.Parse(typeof(MboxVariant), output, ignoreCase: true);
        using EmailStore exported = EmailStore.Open(destination, options);
        EmailStoreItemReference item = Assert.Single(exported.EnumerateItems());
        Assert.True(exported.TryReadOriginalMessage(item, out byte[]? message));
        return (message, exported.ReadItem(item).Document.MessageMetadata.IsRead == true);
    }

    private static void WithFolder(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-signed-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            test(root);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
