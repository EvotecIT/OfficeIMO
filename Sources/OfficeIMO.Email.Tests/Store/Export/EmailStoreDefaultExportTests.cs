using OfficeIMO.Email.Store.Tests.Olm;
using OfficeIMO.Email.Tests;
using OfficeIMO.Security;
using static OfficeIMO.Email.Tests.NsfTestDatabase;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>Ordinary received mail goes through every export without a single setting.</summary>
public sealed class EmailStoreDefaultExportTests {
    private const string SignatureCode = "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED";
    private static readonly string[] Kinds = { "plain", "dkim", "arc", "smime", "pgp" };
    private static readonly string[] Outputs = { "messages", "msg", "maildir", "emlx", "mbox", "mboxo", "mboxcl", "mboxcl2", "mboxtree", "maildirtree", "zimbra" };

    [Theory]
    [InlineData("mbox")]
    [InlineData("maildir")]
    [InlineData("emlx")]
    [InlineData("dbx")]
    [InlineData("zimbra")]
    public async Task AStoreWithTheOriginalsCopiesThem(string source) {
        TestDkimSigner signer = TestDkimSigner.Rsa(2048);
        EmailDkimStaticKeyResolver keys = new EmailDkimStaticKeyResolver().Add("s", "example.com", signer.KeyRecord);
        foreach (string kind in Kinds) {
            byte[] message = CreateMessage(kind, signer);
            foreach ((string output, byte[] exported, OfficeConversionReport report) in ExportAll(root => CreateStore(root, source, message))) {
                string name = kind + " to " + output;
                Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
                if (output == "msg") continue;
                Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code is SignatureCode or EmailDiagnosticCodes.ProtectedContentRewrite);
                Assert.True(Encoding.ASCII.GetString(message) == WithoutStateHeaders(exported), name);
                if (kind == "dkim") {
                    EmailDkimVerificationResult verified = await EmailDkim.VerifyAsync(exported, keys, EmailAuthenticationTestSupport.Verifier);
                    Assert.True(Assert.Single(verified.Signatures).Result == EmailDkimResult.Pass, name);
                } else if (kind == "smime") {
                    Assert.True(EmailDocument.Load(exported).Security.Verify(OfficeSecurityProvider.Default, EmailSmimeTests.TrustSelfSigned()).IsValid, name);
                } else if (kind == "pgp") {
                    Assert.True(EmailDocument.Load(exported).Security.Verify(OfficeSecurityProvider.Default, EmailPgpTests.PublicKeys("alicePublic", "bobPublic")).IsValid, name);
                }
            }
        }
    }

    [Theory]
    [InlineData("pst")]
    [InlineData("msg")]
    [InlineData("nsf")]
    [InlineData("olm")]
    public void AStoreWithoutTheOriginalsRemovesTransportSignaturesWithAWarning(string source) {
        // An OLM archive keeps no received header, and the NSF test database holds text messages.
        foreach (string kind in source is "pst" or "msg" ? Kinds : source == "nsf" ? new[] { "plain", "dkim", "arc" } : new[] { "plain" }) {
            byte[] message = CreateMessage(kind, TestDkimSigner.Rsa(1024));
            foreach ((string output, byte[] exported, OfficeConversionReport report) in ExportAll(root => CreateStore(root, source, message))) {
                string name = kind + " to " + output;
                bool isSigned = kind is "dkim" or "arc";
                bool warns = report.Diagnostics.Any(diagnostic => diagnostic.Code == SignatureCode && diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
                Assert.True(warns == (isSigned && output != "msg"), name);
                if (output == "msg") continue;
                string text = Encoding.ASCII.GetString(exported);
                Assert.False(text.Contains("DKIM-Signature:") || text.Contains("ARC-Seal:"), name);
                Assert.Equal(EmailDocument.Load(message).Subject, EmailDocument.Load(exported).Subject);
            }
        }
    }

    [Fact]
    public void AChosenPolicyCountsForMessagesWithoutTheirOriginal() => WithFolder(root => {
        using EmailStore store = CreateStore(root, "nsf", CreateMessage("dkim", TestDkimSigner.Rsa(1024)));
        foreach (string output in Outputs.Where(static output => output != "msg")) {
            OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() =>
                Export(store, output, Path.Combine(root, output), OfficeLossPolicy.Fail));
            Assert.Contains(refused.Report.Diagnostics, diagnostic => diagnostic.Code == SignatureCode);
        }
        string block = Path.Combine(root, "block.mbox");
        OfficeConversionException blocked = Assert.Throws<OfficeConversionException>(() => store.SaveAsMbox(block, new EmailStoreMboxExportOptions {
            MessageOptions = { SignatureMutationPolicy = OfficeSignatureMutationPolicy.BlockSave }
        }));
        Assert.Contains(blocked.Report.Diagnostics, diagnostic => diagnostic.Code == SignatureCode);

        var removes = new EmailSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures };
        Assert.Equal(1, store.SaveAsMessages(Path.Combine(root, "eml"), new EmailStoreExportOptions { LossPolicy = OfficeLossPolicy.Fail, MessageOptions = removes }).ItemsWritten);
        Assert.Equal(1, store.SaveAsMbox(Path.Combine(root, "removed.mbox"), new EmailStoreMboxExportOptions { LossPolicy = OfficeLossPolicy.Fail, MessageOptions = removes }).ItemsWritten);
    });

    /// <summary>
    /// An mbox file ends its lines with LF, so it cannot copy a message whose attachments are not base64. No attachment may
    /// change without a word: it stays the same, or the export refuses or reports it.
    /// </summary>
    [Theory]
    [InlineData("mbox")]
    [InlineData("maildir")]
    [InlineData("emlx")]
    [InlineData("dbx")]
    [InlineData("zimbra")]
    [InlineData("pst")]
    public void NoAttachmentChangesWithoutAReport(string source) {
        foreach (string signature in source == "pst" ? new[] { "none", "dkim" } : new[] { "none", "dkim", "smime" }) {
            foreach (string content in new[] { "bytes", "binary", "linefeed", "text" }) {
                foreach (OfficeLossPolicy? policy in new OfficeLossPolicy?[] { null, OfficeLossPolicy.Fail }) {
                    WithFolder(root => {
                        using EmailStore store = CreateStore(root, source, CreateMessageWithRawAttachments(signature, content));
                        EmailDocument original = store.ReadItem(store.EnumerateItems().Last()).Document;
                        string[] expected = AttachmentContents(original);
                        Assert.True(expected.Length >= 6);
                        foreach (string output in Outputs) {
                            string name = string.Join(" ", signature, content, "to", output, policy);
                            // A signature stays valid when only the line ends of text change, so those messages are copied.
                            bool keepsSignature = signature != "none" && content == "text" && source != "pst";
                            bool isMbox = output.StartsWith("mbox", StringComparison.Ordinal);
                            byte[] exported;
                            OfficeConversionReport report;
                            try {
                                (exported, report) = Export(store, output, Path.Combine(root, output), policy);
                            } catch (OfficeConversionException refused) {
                                Assert.True(policy != null && signature != "none" && !keepsSignature && (isMbox || source == "pst") || output == "msg" ||
                                    source == "dbx" && output == "zimbra", name + ": " + refused.Message);
                                continue;
                            }
                            if (signature == "dkim" && output != "msg") {
                                Assert.True(Text(exported).Contains("DKIM-Signature:") != report.Diagnostics.Any(static diagnostic => diagnostic.Code == SignatureCode), name);
                            }
                            bool isSame = expected.SequenceEqual(AttachmentContents(EmailDocument.Load(exported)));
                            if (keepsSignature && output != "msg") {
                                Assert.Contains(signature == "dkim" ? "DKIM-Signature:" : "multipart/signed", Text(exported));
                                Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MBOX_CONTENT_CHANGED" && diagnostic.Severity != OfficeDiagnosticSeverity.Information);
                                // An mbox file may change CRLF to LF in lines of text, and nothing else.
                                if (isMbox) Assert.Equal(AttachmentContents(original, asLines: true), AttachmentContents(EmailDocument.Load(exported), asLines: true));
                                else Assert.True(isSame, name);
                            } else if (signature == "smime" && isMbox && !(source == "mbox" && content != "bytes")) {
                                Assert.Null(policy);
                                Assert.False(isSame, name);
                                Assert.True(report.Diagnostics.Any(static diagnostic => diagnostic.Code is
                                    "EMAIL_MBOX_CONTENT_CHANGED" or EmailDiagnosticCodes.ProtectedContentRewrite), name);
                            } else {
                                Assert.True(isSame, name);
                            }
                        }
                    });
                }
            }
        }
    }

    /// <summary>An export copies the bytes it has parsed. Opening every file again takes longer than parsing it.</summary>
    [Theory]
    [InlineData("maildir")]
    [InlineData("emlx")]
    [InlineData("dbx")]
    [InlineData("zimbra")]
    public void AnExportGetsTheOriginalWithTheItem(string source) => WithFolder(root => {
        CreateStore(root, source, CreateMessageWithRawAttachments("dkim", "bytes")).Dispose();
        // A folder of EMLX files has its own reader.
        string file = Path.Combine(root, "mail." + (source == "zimbra" ? "tgz" : source));
        foreach (string path in source == "emlx" ? new[] { file, root } : new[] { file }) {
            using EmailStore store = EmailStore.Open(path);
            EmailStoreItemReference reference = store.EnumerateItems().Last();

            Assert.True(store.TryReadOriginalMessage(reference, out byte[]? original));
            Assert.Equal(original, store.ReadItem(reference, EmailStoreItemReadOptions.WithOriginal).OriginalMessage);
            Assert.Null(store.ReadItem(reference).OriginalMessage);
        }
    });

    [Theory]
    [InlineData("dkim-simple")]
    [InlineData("dkim-relaxed")]
    [InlineData("smime")]
    [InlineData("pgp")]
    public async Task ASignatureOverAnAttachedTextStaysValidInEveryMbox(string kind) {
        // One attachment has the line ends of its lines, the other one's are encoded.
        const string entity = "Content-Type: multipart/mixed; boundary=parts\r\n\r\n--parts\r\nContent-Type: text/plain\r\n\r\nText\r\n" +
            "--parts\r\nContent-Type: text/plain; name=a.txt\r\nContent-Disposition: attachment; filename=a.txt\r\n\r\none\r\nFrom two\r\n\r\n" +
            "--parts\r\nContent-Type: text/csv; name=b.csv\r\nContent-Disposition: attachment; filename=b.csv\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\na=3Bb\r\n1=3B2\r\n" +
            "--parts--\r\n";
        const string headers = "From: ada@example.com\r\nTo: bob@example.net\r\nSubject: Files\r\nDate: Mon, 02 Mar 2026 10:00:00 +0000\r\nMIME-Version: 1.0\r\n";
        TestDkimSigner signer = TestDkimSigner.Rsa(2048);
        EmailDkimStaticKeyResolver keys = new EmailDkimStaticKeyResolver().Add("s", "example.com", signer.KeyRecord);
        using var certificate = EmailSmimeTests.CreateCertificate("OfficeIMO Export Signer");
        EmailDkimCanonicalization mode = kind == "dkim-simple" ? EmailDkimCanonicalization.Simple : EmailDkimCanonicalization.Relaxed;
        byte[] message = kind switch {
            "smime" => EmailSmimeTests.CreateClearSignedMessage(Bytes(entity), OfficeSecurityProvider.Default.SignCmsDetached(Bytes(entity), certificate)),
            "pgp" => EmailPgpTests.CreateClearSignedMessage(headers, entity),
            _ => signer.Sign(Bytes(headers + entity), "v=1; a=rsa-sha256; d=example.com; s=s; h=from:to:subject:date", mode, mode)
        };
        var exports = new List<(string Name, byte[] Message, OfficeConversionReport Report)>();
        WithFolder(root => {
            using EmailStore store = CreateStore(root, "maildir", message);
            foreach (string output in Outputs.Where(static output => output.StartsWith("mbox", StringComparison.Ordinal))) {
                foreach (OfficeLossPolicy? policy in new OfficeLossPolicy?[] { null, OfficeLossPolicy.Fail }) {
                    (byte[] exported, OfficeConversionReport report) = Export(store, output, Path.Combine(root, output + policy), policy);
                    exports.Add((output + policy, exported, report));
                }
            }
        });

        foreach ((string name, byte[] exported, OfficeConversionReport report) in exports) {
            Assert.False(report.HasLoss, name);
            Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "EMAIL_MBOX_CONTENT_CHANGED");
            bool isValid = kind switch {
                "smime" => EmailDocument.Load(exported).Security.Verify(OfficeSecurityProvider.Default, EmailSmimeTests.TrustSelfSigned()).IsValid,
                "pgp" => EmailDocument.Load(exported).Security.Verify(OfficeSecurityProvider.Default, EmailPgpTests.PublicKeys("bobPublic")).IsValid,
                _ => Assert.Single((await EmailDkim.VerifyAsync(exported, keys, EmailAuthenticationTestSupport.Verifier)).Signatures).Result == EmailDkimResult.Pass
            };
            Assert.True(isValid, name);
        }
    }

    [Theory]
    [InlineData("mboxo", true)]
    [InlineData("mboxrd", false)]
    [InlineData("mboxcl", true)]
    [InlineData("mboxcl2", false)]
    public void AnMboxVariantThatCannotKeepALineBreaksTheTransportSignature(string output, bool breaks) => WithFolder(root => {
        byte[] message = Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(CreateMessage("dkim", TestDkimSigner.Rsa(1024))) + ">From a quotation\r\n");
        using EmailStore store = CreateStore(root, "maildir", message);

        (byte[] exported, OfficeConversionReport report) = Export(store, output, Path.Combine(root, output));

        Assert.Equal(breaks, report.Diagnostics.Any(diagnostic => diagnostic.Code == SignatureCode));
        Assert.Equal(!breaks, Encoding.ASCII.GetString(exported).Contains("DKIM-Signature:"));
        if (breaks) Assert.Throws<OfficeConversionException>(() => Export(store, output, Path.Combine(root, "refused"), OfficeLossPolicy.Fail));
    });

    [Theory]
    [InlineData(null)]
    [InlineData(OfficeLossPolicy.Fail)]
    public void AThunderbirdMigrationFollowsTheSameRule(OfficeLossPolicy? policy) => WithFolder(root => {
        CreateStore(root, "pst", CreateMessage("dkim", TestDkimSigner.Rsa(1024))).Dispose();
        var options = new EmailStoreThunderbirdMigrationOptions();
        if (policy != null) options.LossPolicy = policy.Value;

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(Path.Combine(root, "mail.pst"), Path.Combine(root, "profile"), options);

        Assert.Equal(policy == null, report.IsCommitted);
        Assert.True(report.HasLoss);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == SignatureCode);
    });

    [Fact]
    public void AResumedMigrationStillReportsTheSignaturesAnEarlierRunRemoved() => WithFolder(root => {
        string source = Path.Combine(root, "mail.pst"), profile = Path.Combine(root, "profile");
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(source)) {
            EmailStoreFolderId folder = writer.AddFolder("Mail");
            foreach (string kind in new[] { "dkim", "plain", "dkim" })
                writer.AddItem(folder, EmailDocument.Load(CreateMessage(kind, kind == "dkim" ? TestDkimSigner.Rsa(1024) : null)));
            writer.Complete();
        }
        using var cancellation = new CancellationTokenSource();
        EmailStoreThunderbirdMigrationOptions Options(bool resume) => new() { CheckpointInterval = 1, Resume = resume };
        EmailStoreThunderbirdMigrationOptions interrupted = Options(resume: false);
        interrupted.Progress = new EmailStoreThunderbirdMigrationTests.InlineProgress(status => {
            if (status.CompletedCount == 1) cancellation.Cancel();
        });
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(source, profile, interrupted, cancellation.Token));

        EmailStoreThunderbirdMigrationOptions strict = Options(resume: true);
        strict.LossPolicy = OfficeLossPolicy.Fail;
        Assert.Contains("LossPolicy", Assert.Throws<InvalidDataException>(() => EmailStore.MigrateToThunderbird(source, profile, strict)).Message);

        // The second run finds the published mailbox.
        for (int run = 0; run < 2; run++) {
            EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(source, profile, Options(resume: true));
            Assert.True(report.IsCommitted);
            Assert.True(report.HasLoss);
            Assert.Equal(3, report.ItemsWritten);
            Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == SignatureCode);
        }
    });

    [Fact]
    public void AnMboxExportWhereEveryMessageFailsNamesTheReasonInItsReport() => WithFolder(root => {
        using EmailStore store = CreateStore(root, "maildir", CreateMessage("plain", null));
        string destination = Path.Combine(root, "mail.mbox");

        OfficeConversionException failed = Assert.Throws<OfficeConversionException>(() => store.SaveAsMbox(destination,
            new EmailStoreMboxExportOptions { MessageOptions = { MaxOutputBytes = 10 } }));

        EmailStoreExportReport report = Assert.IsType<EmailStoreExportReport>(failed.Report);
        Assert.Contains(Assert.Single(report.Entries).Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_ITEM_LIMIT");
        Assert.Contains("EMAIL_STORE_EXPORT_ITEM_LIMIT", failed.Message, StringComparison.Ordinal);
        Assert.False(File.Exists(destination));
    });

    private static byte[] CreateMessage(string kind, TestDkimSigner? signer) {
        // Spacing, folding and a header order that a rebuilt message would not keep.
        const string headers = "Received: from mx.example.com by mail.example.net; Mon, 02 Mar 2026 10:00:00 +0000\r\n" +
            "From:  Ada <ada@example.com>\r\nTo: bob@example.net\r\nSubject: Monthly\r\n report\r\nDate: Mon, 02 Mar 2026 10:00:00 +0000\r\n" +
            "Message-ID: <1@example.com>\r\n";
        const string plain = headers + "MIME-Version: 1.0\r\nContent-Type: text/plain; charset=us-ascii\r\n\r\nFrom the start  \r\n\r\nSecond line\r\n";
        switch (kind) {
            case "dkim":
                return signer!.Sign(Encoding.ASCII.GetBytes(plain), "v=1; a=rsa-sha256; d=example.com; s=s; h=from:to:subject:date",
                    EmailDkimCanonicalization.Simple, EmailDkimCanonicalization.Simple);
            case "arc":
                return Encoding.ASCII.GetBytes("ARC-Seal: i=1; a=rsa-sha256; cv=none; d=example.com; s=s; b=AAAA\r\n" +
                    "ARC-Message-Signature: i=1; a=rsa-sha256; d=example.com; s=s; h=from:subject; bh=AAAA; b=AAAA\r\n" +
                    "ARC-Authentication-Results: i=1; example.com; none\r\n" + plain);
            case "smime":
                using (var certificate = EmailSmimeTests.CreateCertificate("OfficeIMO Export Signer")) {
                    byte[] entity = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nSigned text\r\n");
                    return EmailSmimeTests.CreateClearSignedMessage(entity, OfficeSecurityProvider.Default.SignCmsDetached(entity, certificate));
                }
            case "pgp":
                return EmailPgpTests.MessageBytes("signed_rsa_sha256");
            default:
                return Encoding.ASCII.GetBytes(plain);
        }
    }

    /// <summary>Creates a message with attachments in every encoding that leaves bytes for the target to change.</summary>
    private static byte[] CreateMessageWithRawAttachments(string signature, string kind) {
        string lines = "first\r\nFrom here\r\n" + new string('x', 2000) + "\r\n\u00e9 last";
        if (kind == "linefeed") lines = "zero\n" + lines;
        string binary = kind != "bytes" ? lines : "\0a\rb\nc\r\n\u0085\u00ff\r\n>From there\r\n" + new string('y', 3000) + "\r";
        static string Part(string name, string encoding, string content) => "--parts\r\nContent-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename=" + name + "\r\nContent-Transfer-Encoding: " + encoding + "\r\n\r\n" + content + "\r\n";
        string mixed = "Content-Type: multipart/mixed; boundary=parts\r\n\r\n--parts\r\nContent-Type: text/plain\r\n\r\nText\r\n" +
            Part("a.bin", kind is "text" or "linefeed" ? "8bit" : "binary", binary) + Part("b.txt", "8bit", lines) + Part("c.txt", "7bit", "one\r\ntwo") +
            Part("d.txt", "quoted-printable", "one=0D=0Atwo\r\nthree") + Part("f.bin", "base64", Convert.ToBase64String(Bytes("\0a\r\nb\rc\n"))) +
            "--parts\r\nContent-Type: message/rfc822\r\n\r\nSubject: Inner\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=inner\r\n\r\n" +
            Part("e.txt", "7bit", "inner\r\nlines").Replace("--parts", "--inner") + "--inner--\r\n\r\n--parts--\r\n";
        const string headers = "From: ada@example.com\r\nTo: bob@example.net\r\nSubject: Files\r\nDate: Mon, 02 Mar 2026 10:00:00 +0000\r\n" +
            "Message-ID: <2@example.com>\r\nMIME-Version: 1.0\r\n";
        return Bytes(signature switch {
            "dkim" => "DKIM-Signature: v=1; a=rsa-sha256; d=example.com; s=s; h=from:subject; bh=AAAA; b=AAAA\r\n" + headers + mixed,
            "smime" => headers + "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha-256; boundary=signed\r\n\r\n--signed\r\n" +
                mixed + "\r\n--signed\r\nContent-Type: application/pkcs7-signature; name=smime.p7s\r\nContent-Transfer-Encoding: base64\r\n\r\nAAAA\r\n--signed--\r\n",
            _ => headers + mixed
        });
    }

    // asLines ignores the difference between CRLF and LF in attachments that are stored as lines of text.
    private static string[] AttachmentContents(EmailDocument message, bool asLines = false) => message.Attachments.SelectMany(attachment => {
        if (attachment.EmbeddedDocument != null) return AttachmentContents(attachment.EmbeddedDocument, asLines);
        string content = Text(attachment.Content!);
        if (asLines && attachment.MimeTransferEncoding is null or "7bit" or "8bit" or "quoted-printable") content = content.Replace("\r\n", "\n");
        return new[] { attachment.FileName + " " + content };
    }).ToArray();

    private static byte[] Bytes(string text) => Encoding.GetEncoding("iso-8859-1").GetBytes(text);
    private static string Text(byte[] bytes) => Encoding.GetEncoding("iso-8859-1").GetString(bytes);

    /// <summary>Creates a store whose last item is the message.</summary>
    private static EmailStore CreateStore(string root, string format, byte[] message) {
        string path = Path.Combine(root, "mail." + format);
        switch (format) {
            case "mbox":
                File.WriteAllBytes(path, Bytes("From a@example.com Mon Mar  2 10:00:00 2026\n" +
                    Text(message).Replace("\r\n", "\n").Replace("\nFrom ", "\n>From ") + "\n"));
                break;
            case "maildir":
                foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(path, name));
                File.WriteAllBytes(Path.Combine(path, "cur", "1.host"), message);
                break;
            case "emlx":
                File.WriteAllBytes(path, Encoding.ASCII.GetBytes(message.Length + "\n").Concat(message).ToArray());
                break;
            case "dbx":
                File.WriteAllBytes(path, DbxStoreReaderTests.CreateDatabase(message));
                break;
            case "zimbra":
                path = Path.Combine(root, "mail.tgz");
                File.WriteAllBytes(path, new ZimbraExportBuilder().Folder(2, "Inbox", view: 5).Item(5, 257, "Inbox/0000000257-Mail.eml", message,
                    new Dictionary<string, object?> { ["folder_id"] = 2 }).ToTgz());
                break;
            case "olm":
                using (var builder = new OlmTestArchiveBuilder()) {
                    File.WriteAllBytes(path, builder.AddText("Local/Inbox/items.xml", "<emails><email><OPFMessageCopySubject>Monthly report</OPFMessageCopySubject>" +
                        "<OPFMessageCopyBody>Text</OPFMessageCopyBody></email></emails>").Build());
                }
                break;
            case "nsf":
                var database = new NsfTestDatabase();
                EmailDocument document = EmailDocument.Load(message);
                database.AddNote(document.Headers.Where(static header => !header.Name.StartsWith("Content-", StringComparison.Ordinal))
                    .Select(static header => Header(header.Name.Replace('-', '_'), header.Name, header.Value))
                    .Append(MimePart(1, string.Empty, "Content-Type: text/plain; charset=us-ascii\r\n\r\n", document.Body.Text!)));
                File.WriteAllBytes(path, database.ToArray());
                break;
            case "msg":
                using (EmailStore source = CreateStore(root, "maildir", message))
                    source.SaveAsMessages(path, new EmailStoreExportOptions { Format = EmailFileFormat.OutlookMsg });
                break;
            default:
                using (EmailStore source = CreateStore(root, "maildir", message))
                    source.SaveAsPst(path, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });
                break;
        }
        return EmailStore.Open(path);
    }

    private static List<(string Output, byte[] Message, OfficeConversionReport Report)> ExportAll(Func<string, EmailStore> create) {
        var results = new List<(string, byte[], OfficeConversionReport)>();
        WithFolder(root => {
            using EmailStore store = create(root);
            foreach (string output in Outputs) {
                (byte[] message, OfficeConversionReport report) = Export(store, output, Path.Combine(root, output));
                results.Add((output, message, report));
            }
        });
        return results;
    }

    /// <summary>Exports with the defaults, unless a policy is given, and returns the last message as the new store holds it.</summary>
    private static (byte[] Message, OfficeConversionReport Report) Export(EmailStore store, string output, string destination, OfficeLossPolicy? policy = null) {
        T With<T>(T options) where T : OfficeOutputOptions {
            if (policy != null) options.LossPolicy = policy.Value;
            return options;
        }
        OfficeConversionReport report;
        var reader = new EmailStoreReaderOptions();
        switch (output) {
            case "messages": report = policy == null ? store.SaveAsMessages(destination) : store.SaveAsMessages(destination, With(new EmailStoreExportOptions())); break;
            case "msg":
                EmailStoreExportReport files = store.SaveAsMessages(destination, With(new EmailStoreExportOptions { Format = EmailFileFormat.OutlookMsg }));
                return (File.ReadAllBytes(files.Entries.Last().DestinationPath!), files);
            case "maildir": report = store.SaveAsMailDirectory(destination, With(new EmailStoreMailDirectoryExportOptions())); break;
            case "emlx": report = store.SaveAsMailDirectory(destination, With(new EmailStoreMailDirectoryExportOptions { Format = EmailStoreMailDirectoryFormat.Emlx })); break;
            case "mboxtree": report = store.SaveAsMboxTree(destination, With(new EmailStoreFolderExportOptions())); break;
            case "maildirtree": report = store.SaveAsMaildirTree(destination, With(new EmailStoreFolderExportOptions())); break;
            case "zimbra": report = store.SaveAsZimbraArchive(destination += ".tgz", With(new EmailStoreFolderExportOptions())); break;
            default:
                var options = With(new EmailStoreMboxExportOptions());
                if (output != "mbox") options.MboxVariant = (MboxVariant)Enum.Parse(typeof(MboxVariant), output, ignoreCase: true);
                reader.MboxVariant = options.MboxVariant;
                report = store.SaveAsMbox(destination += ".mbox", options);
                break;
        }
        using EmailStore exported = EmailStore.Open(destination, reader);
        EmailStoreItemReference[] items = exported.EnumerateItems().ToArray();
        Assert.Equal(store.EnumerateItems().Count(), items.Length);
        byte[]? message = null;
        // A directory is read in the order of its file names, so the DBX message is found by its subject.
        foreach (EmailStoreItemReference item in items) {
            if (items.Length == 1 || exported.ReadItem(item).Document.Subject != "Archived receipt") exported.TryReadOriginalMessage(item, out message);
        }
        return (message ?? Array.Empty<byte>(), report);
    }

    /// <summary>The message with CRLF line ends and without the header fields that hold its state in the new store.</summary>
    private static string WithoutStateHeaders(byte[] message) {
        string text = Encoding.ASCII.GetString(message).Replace("\r\n", "\n");
        int end = text.IndexOf("\n\n", StringComparison.Ordinal);
        string[] state = { "Status:", "X-Status:", "X-Unsent:", "X-OfficeIMO-Received-Time:", "Content-Length:" };
        IEnumerable<string> header = text.Substring(0, end).Split('\n').Where(line => !state.Any(name => line.StartsWith(name, StringComparison.Ordinal)));
        return (string.Join("\n", header) + text.Substring(end)).Replace("\n", "\r\n");
    }

    private static void WithFolder(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-defaults-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            test(root);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
