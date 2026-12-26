namespace OfficeIMO.Email.Tests;

public sealed class EmailCompositionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepliesRetainSingleInReplyToAncestorWhenReferencesIsAbsent(bool retainedHeader) {
        var original = EmailDocument.Create().From(new EmailAddress("sender@example.test")).MessageId("<parent@example.test>");
        if (retainedHeader) original.AddHeader(new EmailHeader("In-Reply-To", "<root@example.test>"));
        else original.MessageMetadata.InReplyToId = "<root@example.test>";
        var reply = EmailComposer.Reply(original, new EmailAddress("me@example.test"), "Hi", new EmailCompositionOptions { QuoteOriginal = false });
        Assert.Equal("<root@example.test> <parent@example.test>", reply.Document.MessageMetadata.InternetReferences);
    }
    [Fact]
    public void ReplyAllUsesReplyToDeduplicatesAndExcludesOwnAliasesAndBcc() {
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test")).Subject("Topic").MessageId("<parent@example.test>");
        source.Body.Text = "Original body";
        source.AddHeader(new EmailHeader("DKIM-Signature", "old"));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.ReplyTo, new EmailAddress("reply@example.test", "Reply")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("ME@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("alias@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("reply@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("other@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("OTHER@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("cc@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("hidden@example.test")));
        source.MessageMetadata.InternetReferences = "<root@example.test> <root@example.test>";
        source.AddAttachment(new EmailAttachment { Content = new byte[] { 1 } });
        var policy = new EmailCompositionOptions { Date = DateTimeOffset.Parse("2026-09-30T12:00:00Z") };
        policy.OwnAddresses.Add("alias@example.test");
        EmailCompositionResult result = EmailComposer.ReplyAll(source, new EmailAddress("me@example.test"), "Thanks", policy);
        Assert.Equal(new[] { "reply@example.test", "other@example.test", "cc@example.test" }, result.Document.Recipients.Select(item => item.Address.Address));
        Assert.Equal(new[] { EmailRecipientKind.To, EmailRecipientKind.To, EmailRecipientKind.Cc }, result.Document.Recipients.Select(item => item.Kind));
        Assert.Equal("<parent@example.test>", result.Document.MessageMetadata.InReplyToId);
        Assert.Equal("<root@example.test> <parent@example.test>", result.Document.MessageMetadata.InternetReferences);
        Assert.Equal("Re: Topic", result.Document.Subject);
        Assert.True(result.Document.MessageMetadata.IsDraft);
        Assert.Empty(result.Document.Headers);
        Assert.Empty(result.Document.Attachments);
        Assert.Null(result.Document.MessageId);
        Assert.Empty(result.Diagnostics);
        using EmailReadResult reread = new EmailDocumentReader().ReadDocument(result.Document.ToBytes());
        Assert.Equal("<parent@example.test>", reread.Document.MessageMetadata.InReplyToId);
        Assert.DoesNotContain(reread.Document.Recipients, item => item.Kind == EmailRecipientKind.Bcc);
        result.Document.Recipients[0].Address.DisplayName = "Changed";
        Assert.Equal("Reply", source.Recipients[0].Address.DisplayName);
        Assert.Equal("Original body", source.Body.Text);
        Assert.Single(source.Headers);
    }

    [Fact]
    public void ReplyAndForwardKeepDistinctRecipientAndThreadingPolicies() {
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test")).Subject("Re: Topic").MessageId("<parent@example.test>");
        source.Body.Text = "Body";
        EmailDocument reply = EmailComposer.Reply(source, new EmailAddress("me@example.test"), "Reply").Document;
        Assert.Equal("Re: Topic", reply.Subject);
        Assert.Equal("author@example.test", Assert.Single(reply.Recipients).Address.Address);
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "Forward").Document;
        Assert.Equal("Fwd: Re: Topic", forward.Subject);
        Assert.Empty(forward.Recipients);
        Assert.Null(forward.MessageMetadata.InReplyToId);
        Assert.Contains("Forwarded message", forward.Body.Text);
    }

    [Fact]
    public void ForwardTakesReadableAttachmentsAlongAndNamesTheOnesItLeavesOut() {
        var nested = EmailDocument.Create().Subject("Attached message");
        nested.Body.Text = "Nested body";
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test")).Subject("Topic");
        source.Body.Text = "Body";
        source.AddAttachment(Encoding.UTF8.GetBytes("Zażółć"), "notes.txt", new EmailAttachmentOptions { ContentType = "text/plain" })
            .ContentTypeParameters["charset"] = "utf-8";
        source.AddAttachment(new EmailAttachment { FileName = "logo.png", ContentType = "image/png", Content = new byte[] { 1, 2 }, IsInline = true, IsHidden = true, ContentId = "logo" });
        source.AddAttachment(new EmailAttachment { FileName = "original.eml", EmbeddedDocument = nested });
        source.AddAttachment(new EmailAttachment { FileName = "hidden.bin", Content = new byte[] { 3 }, IsHidden = true });
        source.AddAttachment(new EmailAttachment { FileName = "linked.bin", LinkedPath = "C:/linked.bin" });
        var options = new EmailCompositionOptions { IncludeAttachments = true };

        EmailCompositionResult forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", options);

        Assert.Equal(new[] { "attachments/3", "attachments/4" },
            forward.Diagnostics.Where(item => item.Code == "EMAIL_COMPOSITION_ATTACHMENT_OMITTED").Select(item => item.Location));
        using EmailDocument sent = EmailDocument.Load(forward.Document.ToBytes());
        Assert.Equal(new[] { "notes.txt", "logo.png", "original.eml" }, sent.Attachments.Select(item => item.FileName));
        Assert.All(sent.Attachments, item => Assert.False(item.IsInline));
        Assert.Equal("Zażółć", EmailAttachmentTextReader.Read(sent.Attachments[0], 100).Text);
        Assert.Equal("utf-8", sent.Attachments[0].ContentTypeParameters["charset"]);
        Assert.Equal(new byte[] { 1, 2 }, sent.Attachments[1].Content);
        Assert.Equal("Attached message", sent.Attachments[2].EmbeddedDocument!.Subject);
        Assert.Empty(EmailComposer.ReplyAll(source, new EmailAddress("me@example.test"), "Thanks", options).Document.Attachments);
        Assert.Equal("logo", source.Attachments[1].ContentId);
    }

    [Fact]
    public void ForwardOfAClearSignedMessageLeavesTheSignatureOut() {
        byte[] signed = Encoding.ASCII.GetBytes("From: a@example.test\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha-256; boundary=s\r\n\r\n" +
            "--s\r\nContent-Type: multipart/mixed; boundary=m\r\n\r\n--m\r\nContent-Type: text/plain\r\n\r\nHello\r\n" +
            "--m\r\nContent-Type: application/pdf\r\nContent-Disposition: attachment; filename=report.pdf\r\n\r\nPDF\r\n--m--\r\n" +
            "--s\r\nContent-Type: application/pkcs7-signature; name=smime.p7s\r\nContent-Disposition: attachment; filename=smime.p7s\r\n\r\nSIG\r\n--s--\r\n");
        using EmailDocument source = EmailDocument.Load(signed);
        EmailCompositionResult forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true });
        Assert.Equal("report.pdf", Assert.Single(forward.Document.Attachments).FileName);
        Assert.Contains(forward.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_SIGNATURE_OMITTED");
        using EmailDocument sent = EmailDocument.Load(forward.Document.ToBytes());
        Assert.Equal("report.pdf", Assert.Single(sent.Attachments).FileName);
    }

    [Fact]
    public void ForwardOfAClearSignedMessageKeepsAFileThatLooksLikeASignature() {
        byte[] signed = Encoding.ASCII.GetBytes("From: a@example.test\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha-256; boundary=s\r\n\r\n" +
            "--s\r\nContent-Type: multipart/mixed; boundary=m\r\n\r\n--m\r\nContent-Type: text/plain\r\n\r\nHello\r\n" +
            "--m\r\nContent-Type: application/pkcs7-signature; name=contract.p7s\r\nContent-Disposition: attachment; filename=contract.p7s\r\n\r\nDOC\r\n--m--\r\n" +
            "--s\r\nContent-Type: application/pkcs7-signature; name=smime.p7s\r\nContent-Disposition: attachment; filename=smime.p7s\r\n\r\nSIG\r\n--s--\r\n");
        using EmailDocument source = EmailDocument.Load(signed);
        Assert.Equal("smime.p7s", source.Protection.PayloadAttachment!.FileName);
        EmailCompositionResult forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true });
        Assert.Equal("contract.p7s", Assert.Single(forward.Document.Attachments).FileName);
        Assert.Equal("attachments/1", Assert.Single(forward.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_SIGNATURE_OMITTED").Location);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ForwardKeepsTheBytesOfAnUneditedAttachedMessage(bool edited) {
        const string attached = "DKIM-Signature: v=1; a=rsa-sha256; d=example.test;\r\n\ts=x; h=from; bh=AAAA; b=AAAA\r\nfrom:  Carl <carl@example.test>\r\nSubject: Inner\r\n\r\nInner text  \r\n";
        using EmailDocument source = EmailDocument.Load(MessageWithAttachedMessage(attached));
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true }).Document;
        if (edited) {
            forward.Attachments[0].EmbeddedDocument!.Subject = "Changed";
            Assert.Throws<OfficeConversionException>(() => forward.ToBytes());
            return;
        }
        using EmailDocument sent = EmailDocument.Load(forward.ToBytes());
        EmailAttachment message = Assert.Single(sent.Attachments);
        Assert.Equal(attached, Encoding.ASCII.GetString(message.Content!));
        Assert.Equal("Inner", message.EmbeddedDocument!.Subject);
    }

    [Theory]
    [InlineData("\r\n", true)]
    [InlineData("\n", false)]
    public void ReplacedContentOfAForwardedMessageIsNoticedAlsoWhenItIsForwardedAgainOrWasNotRetained(string lineEnd, bool again) {
        using EmailDocument source = EmailDocument.Load(MessageWithAttachedMessage("From: carl@example.test\r\nSubject: Inner\r\n\r\nInner text\r\n".Replace("\r\n", lineEnd)));
        var options = new EmailCompositionOptions { IncludeAttachments = true };
        var me = new EmailAddress("me@example.test");
        EmailDocument forward = EmailComposer.Forward(source, me, "See below", options).Document;
        Assert.Equal("Inner", Assert.Single(EmailDocument.Load(forward.ToBytes()).Attachments).EmbeddedDocument!.Subject);

        forward.Attachments[0].Content = Encoding.ASCII.GetBytes("From: carl@example.test\r\nSubject: Other\r\n\r\nOther text\r\n");
        if (again) forward = EmailComposer.Forward(forward, me, "Once more", options).Document;

        Assert.Contains("EMAIL_ATTACHED_MESSAGE_CONTENT_CONFLICT", Assert.Throws<OfficeConversionException>(() => forward.ToBytes()).Message);
    }

    [Theory]
    [InlineData("replaced")]
    [InlineData("edited in place")]
    [InlineData("both edited")]
    public void ForwardRefusesToChooseWhenTheContentOfAnAttachedMessageChanged(string change) {
        using EmailDocument source = EmailDocument.Load(MessageWithAttachedMessage("From: carl@example.test\r\nSubject: Inner\r\n\r\nInner text\r\n"));
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true }).Document;
        EmailAttachment attachment = forward.Attachments[0];
        if (change == "edited in place") attachment.Content![6] = (byte)'k';
        else attachment.Content = Encoding.ASCII.GetBytes("From: carl@example.test\r\nSubject: Other\r\n\r\nOther text\r\n");
        if (change == "both edited") attachment.EmbeddedDocument!.Subject = "Third";

        Assert.Contains("EMAIL_ATTACHED_MESSAGE_CONTENT_CONFLICT", Assert.Throws<OfficeConversionException>(() => forward.ToBytes()).Message);
        byte[] content = attachment.Content!;
        EmailDocument message = attachment.EmbeddedDocument!;
        attachment.EmbeddedDocument = null;
        Assert.Equal(content, Assert.Single(EmailDocument.Load(forward.ToBytes()).Attachments).Content);
        attachment.EmbeddedDocument = message;
        attachment.Content = null;
        Assert.Equal(message.Subject, Assert.Single(EmailDocument.Load(forward.ToBytes()).Attachments).EmbeddedDocument!.Subject);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ForwardNeverChangesTheLineEndingsOfASignedMessage(bool signed) {
        string attached = (signed ? "DKIM-Signature: v=1; d=example.test; b=AAAA\n" : "") + "From: carl@example.test\nSubject: Inner\n\nInner text\n";
        using EmailDocument source = EmailDocument.Load(MessageWithAttachedMessage(attached));
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true }).Document;
        using EmailDocument sent = EmailDocument.Load(forward.ToBytes());
        EmailAttachment message = Assert.Single(sent.Attachments);
        if (signed) Assert.Equal(attached, Encoding.ASCII.GetString(message.Content!));
        else Assert.Equal("Inner", message.EmbeddedDocument!.Subject);
        Assert.Equal("inner.eml", message.FileName);
    }

    [Theory]
    [InlineData(true, "contains a cycle")]
    [InlineData(false, "MaxNestedMessageDepth")]
    public void ForwardOfACyclicOrVeryDeepMessageFailsWithoutEndingTheProcess(bool cycle, string expected) {
        var source = EmailDocument.Create().From(new EmailAddress("a@example.test"));
        source.AddAttachment(new EmailAttachment { FileName = "inner.eml", Content = new byte[] { 1 }, EmbeddedDocument = CreateCyclicOrDeepMessage(cycle) });
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true }).Document;
        Exception exception = Assert.ThrowsAny<Exception>(() => forward.ToBytes());
        Assert.Contains(expected, exception.Message);
    }

    internal static EmailDocument CreateCyclicOrDeepMessage(bool cycle) {
        var message = EmailDocument.Create().Subject("Innermost");
        if (cycle) {
            message.AddAttachment(new EmailAttachment { FileName = "self.eml", Content = new byte[] { 1 }, EmbeddedDocument = message });
            return message;
        }
        for (int depth = 0; depth < 20_000; depth++) {
            var outer = EmailDocument.Create();
            outer.AddAttachment(new EmailAttachment { FileName = "inner.eml", Content = new byte[] { 1 }, EmbeddedDocument = message });
            message = outer;
        }
        return message;
    }

    [Fact]
    public void ForwardDoesNotRevealTheBccFieldOfAnAttachedMessage() {
        using EmailDocument source = EmailDocument.Load(MessageWithAttachedMessage("From: carl@example.test\r\nBcc: secret@example.test\r\nSubject: Inner\r\n\r\nInner text\r\n"));
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true }).Document;
        string sent = Encoding.ASCII.GetString(forward.ToBytes());
        Assert.Contains("Subject: Inner", sent);
        Assert.DoesNotContain("secret@example.test", sent);
    }

    internal static byte[] MessageWithAttachedMessage(string attached) => Encoding.ASCII.GetBytes(
        "From: a@example.test\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: text/plain\r\n\r\nHello\r\n" +
        "--b\r\nContent-Type: message/rfc822\r\nContent-Disposition: attachment; filename=inner.eml\r\n\r\n" + attached + "\r\n--b--\r\n");

    [Fact]
    public void ForwardOfAnInvitationKeepsItAsACalendarFile() {
        byte[] invitation = Encoding.ASCII.GetBytes("From: a@example.test\r\nMIME-Version: 1.0\r\nContent-Type: multipart/alternative; boundary=b\r\n\r\n" +
            "--b\r\nContent-Type: text/plain\r\n\r\nPlanning\r\n--b\r\nContent-Type: text/calendar; method=REQUEST; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Example//EN\r\nMETHOD:REQUEST\r\nBEGIN:VEVENT\r\nUID:1@example.test\r\nDTSTAMP:20260105T080000Z\r\n" +
            "DTSTART:20260106T090000Z\r\nDTEND:20260106T100000Z\r\nSUMMARY:Planning\r\nORGANIZER:mailto:a@example.test\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n--b--\r\n");
        using EmailDocument source = EmailDocument.Load(invitation);
        EmailDocument forward = EmailComposer.Forward(source, new EmailAddress("me@example.test"), "See below", new EmailCompositionOptions { IncludeAttachments = true }).Document;
        using EmailDocument sent = EmailDocument.Load(forward.ToBytes());
        EmailAttachment calendar = Assert.Single(sent.Attachments);
        Assert.Equal("invite.ics", calendar.FileName);
        Assert.Contains("SUMMARY:Planning", Encoding.UTF8.GetString(calendar.Content!));
        Assert.Contains("See below", sent.Body.Text);
    }

    [Fact]
    public void QuoteAndReferencesAreBoundedAndHtmlOnlyContentIsReported() {
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test")).MessageId("<parent@example.test>");
        source.Body.Text = "A\U0001f600Z";
        source.MessageMetadata.InternetReferences = "<one@example.test> <two@example.test>";
        var result = EmailComposer.Reply(source, new EmailAddress("me@example.test"), "Hi", new EmailCompositionOptions { MaxQuoteChars = 2, MaxReferences = 1 });
        Assert.EndsWith("> A", result.Document.Body.Text);
        Assert.Equal("<parent@example.test>", result.Document.MessageMetadata.InternetReferences);
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_QUOTE_TRUNCATED");
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_REFERENCES_TRUNCATED");
        source.Body.Text = null;
        source.Body.Html = "<p>HTML</p>";
        Assert.Contains(EmailComposer.Reply(source, new EmailAddress("me@example.test"), "Hi").Diagnostics, item => item.Code == "EMAIL_COMPOSITION_PLAIN_BODY_UNAVAILABLE");
    }

    [Fact]
    public void UnresolvedExchangeReplyTargetRequiresExplicitResolutionAndNeverFallsBackSilently() {
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test"));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.ReplyTo, new EmailAddress("/o=organization/cn=user") { AddressType = "EX" }));
        var result = EmailComposer.Reply(source, new EmailAddress("me@example.test"), "Hi", new EmailCompositionOptions { QuoteOriginal = false });
        Assert.Empty(result.Document.Recipients);
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_UNRESOLVED_ADDRESS");
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_NO_RECIPIENTS");
        Assert.Throws<ArgumentException>(() => EmailComposer.Reply(source, new EmailAddress("me@example.test\r\nBcc: other@example.test"), "Hi"));
    }
}
