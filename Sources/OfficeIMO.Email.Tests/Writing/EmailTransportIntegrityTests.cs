namespace OfficeIMO.Email.Tests;

public sealed class EmailTransportIntegrityTests {
    [Theory]
    [InlineData("Content-MD5")]
    [InlineData("Digest")]
    [InlineData("Content-Digest")]
    [InlineData("Repr-Digest")]
    [InlineData("Content-Length")]
    public void RegeneratedHtmlAndAttachmentPayloadHeadersHaveSeparateLossEvidence(string header) {
        string mime = "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=parts\r\n\r\n" +
            "--parts\r\nContent-Type: text/html\r\n" + header + ": original\r\n\r\n<p>body</p>\r\n" +
            "--parts\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename=file.bin\r\n" +
            header + ": original\r\n\r\nbytes\r\n--parts--\r\n";
        using var parsed = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(mime));
        var writer = new EmailDocumentWriter();
        byte[] output = writer.ToBytes(parsed.Document, EmailFileFormat.Eml, out var result);
        Assert.False(result.HasErrors);
        Assert.DoesNotContain(header + ": original", Encoding.ASCII.GetString(output));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_PAYLOAD_METADATA_REMOVED" && diagnostic.Location == "headers/html");
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_PAYLOAD_METADATA_REMOVED" && diagnostic.Location == "headers/attachment/0");
    }

    [Theory]
    [InlineData("DKIM-Signature")]
    [InlineData("DomainKey-Signature")]
    [InlineData("ARC-Message-Signature")]
    [InlineData("ARC-Seal")]
    public void RegenerationBlocksTransportSignaturesBeforeTouchingOutput(string header) {
        EmailDocument document = Message(header);
        using var output = new MemoryStream();
        output.WriteByte(42);
        EmailSaveReport result = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Fail }).Write(document, output);
        Assert.True(result.HasErrors);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
        Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
        Assert.Contains(result.NativeDiagnostics, item => item.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED");
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Theory]
    [InlineData(OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures, false)]
    [InlineData(OfficeSignatureMutationPolicy.PreserveSignatureMarkup, true)]
    public void ExplicitPoliciesReportInvalidationAndNeverCopyOldPayloadDigests(OfficeSignatureMutationPolicy policy, bool keep) {
        EmailDocument document = Message("DKIM-Signature");
        document.AddHeader(new EmailHeader("ARC-Seal", "i=1; b=BBBB"));
        document.AddHeader(new EmailHeader("ARC-Authentication-Results", "i=1; example.test; dkim=pass"));
        string[] payloadHeaders = { "Content-Length", "Content-MD5", "Content-Digest", "Repr-Digest", "Digest" };
        foreach (string name in payloadHeaders) document.AddHeader(new EmailHeader(name, "original"));
        int originalCount = document.Headers.Count;
        var writer = new EmailDocumentWriter(new EmailSaveOptions { SignatureMutationPolicy = policy });
        byte[] bytes = writer.ToBytes(document, EmailFileFormat.Eml, out EmailSaveReport result);
        using EmailReadResult parsed = new EmailDocumentReader().ReadDocument(bytes);
        Assert.False(result.HasErrors);
        Assert.Equal(EmailConversionLossDisposition.Accepted, result.LossDisposition);
        Assert.Equal(keep, parsed.Document.Headers.Any(item => item.Name == "DKIM-Signature"));
        Assert.Equal(keep, parsed.Document.Headers.Any(item => item.Name == "ARC-Authentication-Results"));
        Assert.DoesNotContain(parsed.Document.Headers, item => payloadHeaders.Contains(item.Name, StringComparer.OrdinalIgnoreCase));
        Assert.Contains(result.NativeDiagnostics, item => item.Code == "EMAIL_PAYLOAD_METADATA_REMOVED");
        Assert.Contains(result.NativeDiagnostics, item => item.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED");
        Assert.Equal(originalCount, document.Headers.Count);
    }

    [Fact]
    public void UnchangedRawSourceKeepsTransportEvidenceExactlyAndMutationBlocksReuse() {
        byte[] source = Encoding.ASCII.GetBytes("Subject: Original\r\nDKIM-Signature: v=1; bh=AAAA; b=BBBB\r\nContent-Length: 4\r\nContent-Type: text/plain\r\n\r\nbody");
        using EmailReadResult read = new EmailDocumentReader(new EmailLoadOptions { PreserveRawSource = true }).ReadDocument(source);
        var writer = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = true, LossPolicy = OfficeLossPolicy.Fail });
        Assert.True(writer.AnalyzeConversion(read.Document).CanWrite);
        Assert.Equal(source, writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailSaveReport result));
        Assert.Equal(EmailArtifactSourceSelection.PreservedSource, result.SourceSelection);
        Assert.Empty(result.NativeDiagnostics);
        read.Document.Subject = "Changed";
        Assert.Empty(writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailSaveReport blocked));
        Assert.True(blocked.HasErrors);
        Assert.Contains(blocked.NativeDiagnostics, item => item.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED");
    }

    [Fact]
    public async Task NestedSignedMessageIsCoveredByPreflightAndAsyncRemoval() {
        var document = EmailDocument.Create();
        document.AddAttachment(new EmailAttachment { FileName = "nested.eml", EmbeddedDocument = Message("DKIM-Signature") });
        using var output = new MemoryStream();
        Assert.True((await new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Fail }).WriteAsync(document, output)).HasErrors);
        Assert.Empty(output.ToArray());
        var writer = new EmailDocumentWriter(new EmailSaveOptions {
            SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
        });
        EmailSaveReport result = await writer.WriteAsync(document, output);
        Assert.False(result.HasErrors);
        Assert.Contains(result.NativeDiagnostics, item => item.Location == "headers/attachment/0");
        Assert.DoesNotContain("DKIM-Signature:", Encoding.ASCII.GetString(output.ToArray()), StringComparison.OrdinalIgnoreCase);
        Assert.Single(document.Attachments[0].EmbeddedDocument!.Headers);
    }

    private const string Received = "DKIM-Signature: v=1; a=rsa-sha256; d=example.test; s=a; h=from; bh=AAAA; b=BBBB\r\n" +
        "From: Ada <ada@example.test>\r\nTo: b@example.test\r\nSubject: Received\r\nDate: Mon, 02 Mar 2026 10:00:00 +0000\r\n" +
        "Message-ID: <1@example.test>\r\nMIME-Version: 1.0\r\nContent-Type: text/plain; charset=us-ascii\r\n\r\nBody\r\n";

    [Theory]
    [InlineData(EmailFileFormat.Eml, EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.Eml, EmailFileFormat.Emlx)]
    [InlineData(EmailFileFormat.Eml, EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Eml, EmailFileFormat.Tnef)]
    [InlineData(EmailFileFormat.OutlookMsg, EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.Emlx, EmailFileFormat.Emlx)]
    public void AReceivedMessageSavesUnderTheDefaults(EmailFileFormat from, EmailFileFormat to) {
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(Received));
        if (from != EmailFileFormat.Eml) document = Reload(document.ToBytes(new EmailSaveOptions {
            Format = from, SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
        }), from);
        bool isMime = to is EmailFileFormat.Eml or EmailFileFormat.Emlx;
        OfficeConversionReport? delivered = null;

        byte[] bytes = document.ToBytes(new EmailSaveOptions { Format = to, OnReport = report => delivered = report });

        EmailDocument saved = Reload(bytes, to);
        Assert.Equal("Received", saved.Subject);
        // An Outlook file keeps the received header as a record.
        Assert.Equal(!isMime, saved.Headers.Any(header => header.Name == "DKIM-Signature"));
        Assert.Contains(delivered!.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED" &&
            diagnostic.Severity == (isMime ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information));
        if (isMime) Assert.Throws<OfficeConversionException>(() => document.ToBytes(
            new EmailSaveOptions { Format = to, LossPolicy = OfficeLossPolicy.Fail }.Clone()));

        // Only the name of the source tells an EMLX file from an EML file.
        static EmailDocument Reload(byte[] bytes, EmailFileFormat format) {
            EmailDocument loaded = EmailDocument.Load(bytes, new EmailLoadOptions { SourceName = format == EmailFileFormat.Emlx ? "1.emlx" : null });
            Assert.Equal(format, loaded.Format);
            Assert.Equal("Body", loaded.Body.Text?.Trim());
            return loaded;
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ASignedMessageThatContainsItselfFailsWithoutEndingTheProcess(bool hasSource) {
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(Received), new EmailLoadOptions { PreserveRawSource = hasSource });
        document.AddAttachment(new EmailAttachment { FileName = "self.eml", EmbeddedDocument = document });

        Assert.ThrowsAny<Exception>(() => document.ToBytes());
        Assert.True(MimeSubjectEditSource.RequiresIncludingBcc(EmailCompositionTests.CreateCyclicOrDeepMessage(cycle: false), maxDepth: 16));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ArcResultsLeaveOnlyWithTheirSignature(bool hasSignature) {
        EmailDocument document = Message("ARC-Authentication-Results");
        if (hasSignature) document.AddHeader(new EmailHeader("ARC-Seal", "i=1; b=BBBB"));
        OfficeConversionReport? delivered = null;

        string text = Encoding.ASCII.GetString(document.ToBytes(new EmailSaveOptions { OnReport = report => delivered = report }));

        Assert.Equal(!hasSignature, text.Contains("ARC-Authentication-Results:"));
        Assert.Equal(hasSignature, delivered!.Diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED"));
    }

    [Fact]
    public void ProtectingAReceivedMessageReportsTheRemovedSignature() {
        using var certificate = EmailSmimeTests.CreateCertificate("OfficeIMO received message");
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(Received));
        var provider = OfficeIMO.Security.OfficeSecurityProvider.Default;

        foreach (Func<EmailSaveOptions?, EmailSmimeCreationResult> create in new Func<EmailSaveOptions?, EmailSmimeCreationResult>[] {
            options => document.Security.Sign(certificate, provider, saveOptions: options),
            options => document.Security.Encrypt(new[] { certificate }, provider, saveOptions: options),
            options => document.Security.SignAndEncrypt(certificate, new[] { certificate }, provider, saveOptions: options)
        }) {
            EmailSmimeCreationResult created = create(null);
            Assert.DoesNotContain("DKIM-Signature", Encoding.ASCII.GetString(created.Message), StringComparison.Ordinal);
            Assert.Contains(created.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED" &&
                diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
            Assert.Throws<OfficeConversionException>(() => create(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
        }
    }

    [Fact]
    public void AMailboxOfReceivedMessagesIsWrittenUnderTheDefaults() {
        var entry = new EmailMailboxEntry(EmailDocument.Load(Encoding.ASCII.GetBytes(Received)));
        using var output = new MemoryStream();

        EmailSaveReport report = EmailMailbox.WriteMessages(new[] { entry }, output);

        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED");
        Assert.DoesNotContain("DKIM-Signature", Encoding.ASCII.GetString(output.ToArray()), StringComparison.Ordinal);
        Assert.Throws<OfficeConversionException>(() => EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(),
            new EmailMailboxSaveOptions { LossPolicy = OfficeLossPolicy.Fail }.Clone()));
        // The policy for the mailbox counts, not the one for its messages.
        Assert.Throws<OfficeConversionException>(() => EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(),
            new EmailMailboxSaveOptions { MessageOptions = { SignatureMutationPolicy = OfficeSignatureMutationPolicy.BlockSave } }));
        // A chosen Fail stays chosen when the mailbox has the same policy by default.
        Assert.Throws<OfficeConversionException>(() => EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(),
            new EmailMailboxSaveOptions { MessageOptions = { LossPolicy = OfficeLossPolicy.Fail } }));
    }

    // The mailbox compares attachments up to 128 levels, and encodes them when the message is deeper.
    [Theory]
    [InlineData(70)]
    [InlineData(140)]
    public void AMailboxTakesAMessageThatWasReadWithAHigherDepthLimit(int depth) {
        byte[] source = Encoding.ASCII.GetBytes("From: ada@example.test\r\nSubject: Deep\r\nMIME-Version: 1.0\r\n" + NestedMultipart(depth));
        var limits = new EmailLoadOptions { PreserveRawSource = true, MaxMimeDepth = 150 };
        EmailDocument document = EmailDocument.Load(source, limits);
        using var output = new MemoryStream();

        EmailMailbox.WriteMessages(new[] { new EmailMailboxEntry(document) }, output, new EmailMailboxSaveOptions { MessageOptions = { PreserveRawSource = true } });

        output.Position = 0;
        EmailMailboxEntry stored = Assert.Single(EmailMailbox.Load(output, new EmailMailboxLoadOptions { LoadOptions = limits }).Messages);
        Assert.Equal("one\r\ntwo", Encoding.ASCII.GetString(Assert.Single(stored.Document.Attachments).Content!));
    }

    [Theory]
    [InlineData("7bit", OfficeDiagnosticSeverity.Information)]
    [InlineData("binary", OfficeDiagnosticSeverity.Warning)]
    public void AMailboxReportsWhatChangesInAnAttachedMessageThatWasNotParsed(string encoding, OfficeDiagnosticSeverity severity) {
        byte[] source = Encoding.ASCII.GetBytes("From: ada@example.test\r\nSubject: Outer\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: message/rfc822\r\n\r\nSubject: Attached\r\nMIME-Version: 1.0\r\n" +
            NestedMultipart(1).Replace("Content-Disposition", "Content-Transfer-Encoding: " + encoding + "\r\nContent-Disposition") + "\r\n--outer--\r\n");
        var entry = new EmailMailboxEntry(EmailDocument.Load(source, new EmailLoadOptions { IncludeEmbeddedMessages = false }));

        EmailSaveReport report = EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(), new EmailMailboxSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Equal(severity, Assert.Single(report.Diagnostics, static diagnostic => diagnostic.Code == "EMAIL_MBOX_CONTENT_CHANGED").Severity);
        Assert.Equal(severity == OfficeDiagnosticSeverity.Warning, report.HasLoss);
    }

    // Mboxo and Mboxcl readers remove the ">" of such a line, so an attached message is encoded there, and other parts are reported.
    [Theory]
    [InlineData("message/rfc822", "\r\n", false)]
    [InlineData("message/rfc822", "\n", false)]
    [InlineData("message/rfc822", "\r\n", true)]
    [InlineData("message/rfc822", "\n", true)]
    [InlineData("multipart/mixed; boundary=inner", "\r\n", false)]
    [InlineData("multipart/mixed; boundary=inner", "\n", false)]
    public void AMailboxKeepsOrReportsQuotedFromLinesInAnAttachment(string type, string lineEnd, bool isParsed) {
        string attached = (isParsed ? "" : ">From ada Mon Mar  2 10:00:00 2026\n") + "Subject: Attached\n\nText\n>From the start\nFrom here\n>>From there\n";
        byte[] source = Encoding.ASCII.GetBytes(("From: ada@example.test\nSubject: Outer\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=outer\n\n" +
            "--outer\nContent-Type: " + type + "\nContent-Disposition: attachment\n\n" + attached + "\n--outer--\n").Replace("\n", lineEnd));
        var limits = new EmailLoadOptions { PreserveRawSource = true, IncludeEmbeddedMessages = isParsed };
        foreach (MboxVariant variant in new[] { MboxVariant.Mboxo, MboxVariant.Mboxrd, MboxVariant.Mboxcl, MboxVariant.Mboxcl2 }) {
            foreach (bool usesSource in new[] { false, true }) {
                var entry = new EmailMailboxEntry(EmailDocument.Load(source, limits));
                var options = new EmailMailboxSaveOptions { MboxVariant = variant, LossPolicy = OfficeLossPolicy.Report, MessageOptions = { PreserveRawSource = usesSource } };
                using var output = new MemoryStream();

                EmailSaveReport report = EmailMailbox.WriteMessages(new[] { entry }, output, options);

                bool isReported = variant is MboxVariant.Mboxo or MboxVariant.Mboxcl && type[1] == 'u';
                Assert.Equal(isReported, report.HasLoss);
                Assert.Equal(isReported, report.Diagnostics.Any(static diagnostic => diagnostic is { Code: "EMAIL_MBOX_CONTENT_CHANGED", Severity: OfficeDiagnosticSeverity.Warning }));
                output.Position = 0;
                EmailDocument stored = Assert.Single(EmailMailbox.Load(output, new EmailMailboxLoadOptions { MboxVariant = variant, LoadOptions = limits }).Messages).Document;
                EmailAttachment attachment = Assert.Single(stored.Attachments);
                // A parsed message is written again, so its text counts and not its bytes.
                string content = attachment.EmbeddedDocument?.Body.Text ?? Encoding.ASCII.GetString(attachment.Content!);
                string expected = attachment.EmbeddedDocument == null ? attached : attached.Substring(attached.IndexOf("\n\n", StringComparison.Ordinal) + 2);
                Assert.Equal(!isReported, content.Replace("\r\n", "\n").TrimEnd('\n') == expected.TrimEnd('\n'));
                options.LossPolicy = OfficeLossPolicy.Fail;
                if (isReported) Assert.Throws<OfficeConversionException>(() => EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(), options));
                else EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(), options);
            }
        }
    }

    [Theory]
    [InlineData(20000, 0)]
    [InlineData(1, 200)]
    public void AMailboxRefusesAnAttachedMessageThatIsTooDeepToCheck(int multiparts, int messages) {
        string attached = NestedMultipart(multiparts);
        for (int index = 0; index <= messages; index++) attached = "Content-Type: message/rfc822\r\n\r\nSubject: Attached\r\nMIME-Version: 1.0\r\n" + attached;
        byte[] source = Encoding.ASCII.GetBytes("From: ada@example.test\r\nSubject: Outer\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "--outer\r\n" + attached + "\r\n--outer--\r\n");
        Exception? refused = null;
        EmailSaveReport? report = null;
        // A stack of 1 MB is what a request or a .NET Framework program has.
        var thread = new Thread(() => {
            var entry = new EmailMailboxEntry(EmailDocument.Load(source, new EmailLoadOptions { PreserveRawSource = true, IncludeEmbeddedMessages = false }));
            var options = new EmailMailboxSaveOptions { MessageOptions = { PreserveRawSource = true } };
            refused = Record.Exception(() => EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(), options));
            options.LossPolicy = OfficeLossPolicy.Report;
            Record.Exception(() => report = EmailMailbox.WriteMessages(new[] { entry }, new MemoryStream(), options));
        }, 1024 * 1024);
        thread.Start();
        thread.Join();

        Assert.IsType<OfficeConversionException>(refused);
        Assert.True(report!.HasLoss);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "EMAIL_MBOX_CONTENT_CHANGED");
    }

    private static string NestedMultipart(int depth) {
        var text = new StringBuilder();
        for (int level = 0; level < depth; level++) text.Append($"Content-Type: multipart/mixed; boundary=\"b{level}.\"\r\n\r\n--b{level}.\r\n");
        text.Append("Content-Type: text/csv\r\nContent-Disposition: attachment; filename=a.csv\r\n\r\none\r\ntwo");
        for (int level = depth - 1; level >= 0; level--) text.Append($"\r\n--b{level}.--\r\n");
        return text.ToString();
    }

    [Theory]
    [InlineData("from:x-mozilla-status", null, false)]
    [InlineData("from:x-mozilla-status", OfficeLossPolicy.Fail, false)]
    [InlineData("from:to", OfficeLossPolicy.Fail, true)]
    public void TheStatusHeadersOfAThunderbirdMailboxCountForTheSignature(string signed, OfficeLossPolicy? policy, bool staysValid) {
        byte[] source = Encoding.ASCII.GetBytes("DKIM-Signature: v=1; a=rsa-sha256; d=example.test; s=s; h=" + signed + "; bh=AAAA; b=AAAA\r\n" +
            "From: ada@example.test\r\nTo: bob@example.test\r\nSubject: Status\r\n\r\nText\r\n");
        var entry = new EmailMailboxEntry(EmailDocument.Load(source, new EmailLoadOptions { PreserveRawSource = true }));
        var options = new EmailMailboxSaveOptions();
        if (policy != null) options.LossPolicy = policy.Value;
        using var output = new MemoryStream();

        EmailSaveReport report = new EmailMailboxWriter(options).WriteThunderbirdEntry(entry, output, 1, CancellationToken.None, out _);

        Assert.Equal(!staysValid, report.NativeDiagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED"));
        Assert.Equal(!staysValid && policy != null, output.Length == 0);
        Assert.Equal(staysValid, Encoding.ASCII.GetString(output.ToArray()).Contains("DKIM-Signature", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnUnchangedMessageUsesItsRetainedSourceUnlessThatShowsBcc(bool hasBcc) {
        byte[] source = Encoding.ASCII.GetBytes((hasBcc ? "Bcc: hidden@example.test\r\n" : "") + Received);
        EmailDocument document = EmailDocument.Load(source, new EmailLoadOptions { PreserveRawSource = true });

        Assert.Equal(!hasBcc, source.SequenceEqual(document.ToBytes()));
        Assert.Equal(source, document.ToBytes(new EmailSaveOptions { IncludeBccHeader = true }));
        Assert.DoesNotContain("hidden@", hasBcc ? Encoding.ASCII.GetString(document.ToBytes()) : "", StringComparison.Ordinal);
    }

    [Fact]
    public void RepliesAndForwardsOfAReceivedMessageSaveUnderTheDefaults() {
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(Received));
        var me = new EmailAddress("me@example.test");

        foreach (EmailDocument answer in new[] { document.Reply(me, "Thanks").Document, document.Forward(me, "See below").Document }) {
            Assert.DoesNotContain("DKIM-Signature", Encoding.ASCII.GetString(answer.ToBytes()), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void AChangedMessageNeverLosesItsContentSignatureUnderTheDefaults() {
        EmailDocument document = EmailDocument.Load(EmailPgpTests.MessageBytes("signed_rsa_sha256"));
        document.ToBytes();
        document.Subject = "Changed";

        Assert.Contains(EmailDiagnosticCodes.ProtectedContentRewrite, Assert.Throws<OfficeConversionException>(() => document.ToBytes()).Message, StringComparison.Ordinal);
    }

    private static EmailDocument Message(string header) {
        var document = EmailDocument.Create().Subject("Changed");
        document.Body.Text = "Changed body";
        document.AddHeader(new EmailHeader(header, "v=1; bh=AAAA; b=BBBB"));
        return document;
    }

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    [InlineData(EmailFileFormat.Tnef)]
    public void RemovalPolicyAlsoFiltersOutlookTransportMessageHeaders(EmailFileFormat format) {
        var document = Message("DKIM-Signature");
        document.AddHeader(new EmailHeader("Content-MD5", "old-digest"));
        document.AddHeader(new EmailHeader("Received", "from original.example.test"));
        var writer = new EmailDocumentWriter(new EmailSaveOptions {
            SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
        });
        byte[] bytes = writer.ToBytes(document, format, out EmailSaveReport result);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(bytes);
        Assert.False(result.HasErrors);
        Assert.DoesNotContain(read.Document.Headers, header => header.Name == "DKIM-Signature" || header.Name == "Content-MD5");
        Assert.Contains(read.Document.Headers, header => header.Name == "Received");
    }
}
