using static OfficeIMO.Email.Tests.EmailAuthenticationTestSupport;

namespace OfficeIMO.Email.Tests;

public sealed class EmailReportTests {
    private static EmailDocument Report(string reportType, string partType, string fields, string rest = "") => EmailDocument.Load(Ascii(
        "From: Mail Delivery System <mailer-daemon@mx.example.net>\n" +
        "To: alice@example.com\n" +
        "Subject: Report\n" +
        "MIME-Version: 1.0\n" +
        "Content-Type: multipart/report; report-type=" + reportType + "; boundary=\"frontier\"\n\n" +
        "--frontier\nContent-Type: text/plain; charset=us-ascii\n\nThis is a report about your message.\n" +
        "--frontier\nContent-Type: " + partType + "\n\n" + fields + "\n" + rest + "--frontier--\n"));

    [Fact]
    public void DeliveryStatusKeepsEveryRecipientWithItsOwnOutcome() {
        EmailDocument document = Report("delivery-status", "message/delivery-status",
            "Reporting-MTA: dns; mx.example.net\n" +
            "Original-Envelope-Id: QUEUE-17\n" +
            "Arrival-Date: Fri, 13 Nov 2026 10:00:00 +0100\n\n" +
            "Original-Recipient: rfc822;info@example.org\n" +
            "Final-Recipient: rfc822; bob@example.org\n" +
            "Action: failed\n" +
            "Status: 5.1.1 (bad destination mailbox)\n" +
            "Remote-MTA: dns; mail.example.org\n" +
            "Diagnostic-Code: smtp; 550 5.1.1 <bob@example.org>;\n unknown user\n" +
            "X-Queue: 42\n\n" +
            "Final-Recipient: RFC822; carol@example.org\n" +
            "Action: Delayed\n" +
            "Status: 4.4.1\n" +
            "Will-Retry-Until: Sun, 15 Nov 2026 10:00:00 +0000\n",
            "--frontier\nContent-Type: message/rfc822\n\nFrom: alice@example.com\nMessage-ID: <first@example.com>\nSubject: Offer\n\nHello\n");

        Assert.True(EmailReport.TryRead(document, out EmailReport? report));
        Assert.Equal(EmailReportKind.DeliveryStatus, report!.Kind);
        Assert.Contains("report about your message", report.Explanation);
        Assert.Empty(report.Diagnostics);
        EmailDeliveryStatusReport delivery = report.DeliveryStatus!;
        Assert.Equal("mx.example.net", delivery.ReportingMta!.Value);
        Assert.Equal("QUEUE-17", delivery.OriginalEnvelopeId);
        Assert.Equal(new DateTimeOffset(2026, 11, 13, 9, 0, 0, TimeSpan.Zero), delivery.ArrivalDate!.Value.ToUniversalTime());
        Assert.Collection(delivery.Recipients,
            bob => {
                Assert.Equal("info@example.org", bob.OriginalRecipient!.Value);
                Assert.Equal("rfc822", bob.FinalRecipient!.Type);
                Assert.Equal("bob@example.org", bob.FinalRecipient.Value);
                Assert.Equal(EmailDeliveryAction.Failed, bob.Action);
                Assert.Equal("5.1.1", bob.Status);
                Assert.Equal(EmailDeliveryStatusClass.PermanentFailure, bob.StatusClass);
                Assert.Equal("mail.example.org", bob.RemoteMta!.Value);
                Assert.Equal("smtp", bob.DiagnosticCode!.Type);
                Assert.Equal("550 5.1.1 <bob@example.org>; unknown user", bob.DiagnosticCode.Value);
                Assert.Contains(bob.Fields, field => field.Name == "X-Queue" && field.Value == "42");
            },
            carol => {
                Assert.Equal("carol@example.org", carol.FinalRecipient!.Value);
                Assert.Equal(EmailDeliveryAction.Delayed, carol.Action);
                Assert.Equal(EmailDeliveryStatusClass.TemporaryFailure, carol.StatusClass);
                Assert.NotNull(carol.WillRetryUntil);
            });
        Assert.Contains(report.OriginalHeaders, field => field.Name == "Message-ID" && field.Value.Contains("first@example.com"));
        Assert.NotNull(report.OriginalMessageAttachmentIndex);
    }

    [Fact]
    public void DeliveryStatusWithoutASeparateMessageGroupStillNamesItsRecipient() {
        EmailDocument document = Report("delivery-status", "message/delivery-status",
            "Reporting-MTA: dns; mx.example.net\nFinal-Recipient: rfc822; bob@example.org\nAction: failed\nStatus: five\n",
            "--frontier\nContent-Type: text/rfc822-headers\n\nSubject: Offer\nMessage-ID: <first@example.com>\n");

        Assert.True(EmailReport.TryRead(document, out EmailReport? report));
        Assert.Equal("mx.example.net", report!.DeliveryStatus!.ReportingMta!.Value);
        EmailDeliveryStatusRecipient recipient = Assert.Single(report.DeliveryStatus.Recipients);
        Assert.Equal("bob@example.org", recipient.FinalRecipient!.Value);
        Assert.Equal("five", recipient.Status);
        Assert.Equal(EmailDeliveryStatusClass.Unknown, recipient.StatusClass);
        Assert.Equal("Offer", report.OriginalHeaders.Single(field => field.Name == "Subject").Value);
    }

    [Fact]
    public void ReadReceiptTellsWhetherAPersonCausedIt() {
        EmailDocument document = Report("disposition-notification", "message/disposition-notification",
            "Reporting-UA: desk.example.net; ExampleMail 4\n" +
            "Final-Recipient: rfc822;bob@example.org\n" +
            "Original-Message-ID: <first@example.com>\n" +
            "Disposition: manual-action/MDN-sent-automatically; displayed/error,Expired\n" +
            "Error: The message could not be shown completely\n");

        Assert.True(EmailReport.TryRead(document, out EmailReport? report));
        EmailDispositionReport receipt = report!.Disposition!;
        Assert.Equal(EmailReportKind.Disposition, report.Kind);
        Assert.Equal(EmailDispositionType.Displayed, receipt.Disposition);
        Assert.Equal(EmailDispositionMode.Manual, receipt.ActionMode);
        Assert.Equal(EmailDispositionMode.Automatic, receipt.SendingMode);
        Assert.Equal(new[] { "error", "expired" }, receipt.Modifiers);
        Assert.Equal("first@example.com", receipt.OriginalMessageId);
        Assert.Equal("bob@example.org", receipt.FinalRecipient!.Value);
        Assert.Equal("The message could not be shown completely", Assert.Single(receipt.Errors));
    }

    [Fact]
    public void AbuseReportKeepsRepeatedFieldsAndTheReportedMessage() {
        EmailDocument document = Report("feedback-report", "message/feedback-report",
            "Feedback-Type: abuse\nUser-Agent: ExampleFilter/1.0\nVersion: 1\n" +
            "Original-Mail-From: (sender) <news@example.com>\n" +
            "Original-Rcpt-To: <bob@example.org> (first)\nOriginal-Rcpt-To: <carol@example.org>\n" +
            "Arrival-Date: Fri, 13 Nov 2026 10:00:00 +0000\nSource-IP: 192.0.2.7\nIncidents: 3 (today)\n" +
            "Reported-Domain: example.com\nReported-URI: http://example.com/offer\n" +
            "Authentication-Results: mx.example.net; spf=fail smtp.mailfrom=example.com\n",
            "--frontier\nContent-Type: message/rfc822\n\nFrom: news@example.com\nSubject: Offer\n\nBuy now\n");

        Assert.True(EmailReport.TryRead(document, out EmailReport? report));
        EmailFeedbackReport feedback = report!.Feedback!;
        Assert.Equal(EmailFeedbackType.Abuse, feedback.FeedbackType);
        Assert.Equal("news@example.com", feedback.OriginalMailFrom);
        Assert.Equal(new[] { "bob@example.org", "carol@example.org" }, feedback.OriginalRecipients);
        Assert.Equal("192.0.2.7", feedback.SourceIp);
        Assert.Equal(3, feedback.Incidents);
        Assert.Equal(new[] { "http://example.com/offer" }, feedback.ReportedUris);
        EmailAuthenticationClaimResult spf = Assert.Single(Assert.Single(feedback.AuthenticationResults).Results);
        Assert.Equal(("spf", "fail"), (spf.Method, spf.Result));
        Assert.Contains(report.OriginalHeaders, field => field.Name == "Subject" && field.Value == "Offer");
    }

    [Fact]
    public void ReportSurvivesSavingAsOutlookMessage() {
        EmailDocument source = Report("delivery-status", "message/delivery-status",
            "Reporting-MTA: dns; mx.example.net\n\nFinal-Recipient: rfc822; bob@example.org\nAction: failed\nStatus: 5.1.1\n");
        EmailDocument message = EmailDocument.Load(source.ToBytes(new EmailSaveOptions {
            Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Report
        }));

        Assert.Equal(EmailFileFormat.OutlookMsg, message.Format);
        Assert.True(EmailReport.TryRead(message, out EmailReport? report));
        Assert.Equal(EmailDeliveryAction.Failed, Assert.Single(report!.DeliveryStatus!.Recipients).Action);
    }

    [Fact]
    public void ReportStatesWhenRecipientsWereLeftOut() {
        var fields = new StringBuilder("Reporting-MTA: dns; mx.example.net\n\n");
        for (int index = 0; index < 10100; index++) fields.Append("Final-Recipient: rfc822; a@example.org\nAction: failed\n\n");

        Assert.True(EmailReport.TryRead(Report("delivery-status", "message/delivery-status", fields.ToString()), out EmailReport? report));
        Assert.Equal(10000, report!.DeliveryStatus!.Recipients.Count);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_REPORT_TRUNCATED");
    }

    [Theory]
    [InlineData("\r")]
    [InlineData("\n")]
    [InlineData("\r\n")]
    public void RecipientGroupsEndAtEveryKindOfBlankLine(string line) {
        string fields = string.Join(line, "Reporting-MTA: dns (a; b); mx.example.net", "", "Final-Recipient: rfc822; a@example.org", "Action: failed", "",
            "Final-Recipient: rfc822; b@example.org", "Action: delayed", "");
        EmailDocument document = Report("delivery-status", "message/delivery-status", "Action: failed\n");
        document.Attachments[0].Content = Encoding.ASCII.GetBytes(fields);

        Assert.True(EmailReport.TryRead(document, out EmailReport? report));
        Assert.Equal(("dns", "mx.example.net"), (report!.DeliveryStatus!.ReportingMta!.Type, report.DeliveryStatus.ReportingMta.Value));
        Assert.Equal(new[] { "a@example.org", "b@example.org" }, report.DeliveryStatus.Recipients.Select(recipient => recipient.FinalRecipient!.Value));
    }

    [Theory]
    [InlineData("<id@[host(tag)]> (sent earlier)", "id@[host(tag)]")]
    [InlineData("(<other@example.com>) <first@example.com>", "first@example.com")]
    [InlineData("first@example.com (no brackets)", "first@example.com")]
    public void MessageIdKeepsParenthesesThatBelongToIt(string field, string expected) {
        Assert.True(EmailReport.TryRead(Report("disposition-notification", "message/disposition-notification",
            "Original-Message-ID: " + field + "\nDisposition: manual-action/MDN-sent-manually; displayed\n"), out EmailReport? report));
        Assert.Equal(expected, report!.Disposition!.OriginalMessageId);
    }

    [Fact]
    public void ReportPartsThatAreNotReadAreStated() {
        const string fields = "Reporting-MTA: dns; mx.example.net\n\nFinal-Recipient: rfc822; a@example.org\nAction: failed\n";
        EmailDocument second = Report("delivery-status", "message/delivery-status", fields, "--frontier\nContent-Type: message/delivery-status\n\n" + fields + "\n");
        EmailDocument undecoded = Report("delivery-status", "message/delivery-status\nContent-Transfer-Encoding: x-unknown", fields);

        Assert.True(EmailReport.TryRead(second, out EmailReport? more));
        Assert.Contains(more!.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_REPORT_MORE_PARTS");
        EmailDocument original = Report("delivery-status", "message/delivery-status", fields,
            "--frontier\nContent-Type: message/rfc822\nContent-Transfer-Encoding: x-unknown\n\nFrom: a@example.com\n\nText\n");
        Assert.True(EmailReport.TryRead(original, out EmailReport? undecodedOriginal));
        Assert.Contains(undecodedOriginal!.Diagnostics, diagnostic => diagnostic.Location == "report/original");
        Assert.True(EmailReport.TryRead(undecoded, out EmailReport? unread));
        Assert.Contains(unread!.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_REPORT_CONTENT_NOT_LOADED");
    }

    [Fact]
    public void MessageOutsideTheReportIsNotTakenForTheOriginal() {
        EmailDocument document = EmailDocument.Load(Ascii(
            "From: a@example.net\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=outer\n\n" +
            "--outer\nContent-Type: multipart/report; report-type=delivery-status; boundary=inner\n\n" +
            "--inner\nContent-Type: message/delivery-status\n\nReporting-MTA: dns; mx.example.net\n\nFinal-Recipient: rfc822; b@example.org\nAction: failed\n\n--inner--\n" +
            "--outer\nContent-Type: message/rfc822\n\nFrom: other@example.com\nSubject: Unrelated\n\nText\n--outer--\n"));

        Assert.True(EmailReport.TryRead(document, out EmailReport? report));
        Assert.Null(report!.OriginalMessageAttachmentIndex);
        Assert.Empty(report.OriginalHeaders);
    }

    [Fact]
    public void LimitIsStatedEvenAfterManyDamagedLines() {
        string damaged = string.Concat(Enumerable.Repeat(": no name\n", 2000));
        var fields = new StringBuilder("Reporting-MTA: dns; mx.example.net\n").Append(damaged).Append('\n');
        for (int index = 0; index < 30000; index++) fields.Append("X-Field: a\n");

        Assert.True(EmailReport.TryRead(Report("delivery-status", "message/delivery-status", fields.ToString()), out EmailReport? report));
        Assert.Contains(report!.Diagnostics, diagnostic => diagnostic.Code.IndexOf("LIMIT", StringComparison.OrdinalIgnoreCase) >= 0);
    }

    [Fact]
    public void EmptyReportPartIsReportedInsteadOfFailing() {
        Assert.True(EmailReport.TryRead(Report("delivery-status", "message/delivery-status", "\n"), out EmailReport? report));
        Assert.Empty(report!.DeliveryStatus!.Recipients);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_REPORT_EMPTY");
    }

    [Fact]
    public void OrdinaryMessageIsNotAReport() {
        EmailDocument document = EmailDocument.Load(Ascii("From: a@example.com\nSubject: Delivery failed\n\nFinal-Recipient: rfc822; b@example.org\n"));
        Assert.False(EmailReport.TryRead(document, out EmailReport? report));
        Assert.Null(report);
    }

    [Fact]
    public async Task BounceThatNamesFailuresOnlyInItsHeaderSaysSo() {
        const string body = "\nThis message was created automatically by mail delivery software.\n";
        EmailDocument bounce = EmailDocument.Load(Ascii("Return-Path: <>\nFrom: Mail Delivery System <Mailer-Daemon@mx.example.com>\n" +
            "X-Failed-Recipients: nobody@example.net,\n other@example.net\nAuto-Submitted: auto-replied\n" + body));

        Assert.True(EmailReport.TryRead(bounce, out EmailReport? report));
        Assert.Equal(EmailReportSource.Header, report!.Source);
        Assert.Equal(new[] { "nobody@example.net", "other@example.net" }, report.DeliveryStatus!.Recipients.Select(item => item.FinalRecipient!.Value));
        Assert.All(report.DeliveryStatus.Recipients, item => Assert.Equal(EmailDeliveryAction.Failed, item.Action));
        Assert.Null(report.DeliveryStatus.ReportingMta);
        EmailFinding finding = Assert.Single((await EmailExplainer.ExplainAsync(bounce)).Findings, item => item.Area == EmailExplanationArea.Report);
        Assert.Equal("X-Failed-Recipients", finding.Evidence["source"]);

        Assert.Throws<OperationCanceledException>(() => EmailReport.TryRead(bounce, out _, new CancellationToken(canceled: true)));

        // An entry that cannot be read is reported, not dropped in silence.
        Assert.True(EmailReport.TryRead(EmailDocument.Load(Ascii(
            "Return-Path: <>\nX-Failed-Recipients: nobody@example.net, bad>\n\n" + body)), out EmailReport? partial));
        Assert.Equal("nobody@example.net", Assert.Single(partial!.DeliveryStatus!.Recipients).FinalRecipient!.Value);
        Assert.Equal("EMAIL_REPORT_RECIPIENT_INVALID", Assert.Single(partial.Diagnostics).Code);

        // A display name that had to be repaired says nothing about the address next to it.
        EmailDocument repaired = EmailDocument.Load(Ascii("Return-Path: <>\n\n" + body));
        repaired.AddHeader("X-Failed-Recipients", "=?utf-8?B?QQ?= <nobody@example.net>");
        Assert.True(EmailReport.TryRead(repaired, out EmailReport? named));
        Assert.Equal("nobody@example.net", Assert.Single(named!.DeliveryStatus!.Recipients).FinalRecipient!.Value);
        Assert.Empty(named.Diagnostics);
        Assert.Equal(EmailExplanationStatus.Completed,
            (await EmailExplainer.ExplainAsync(repaired)).Coverage.Single(item => item.Area == EmailExplanationArea.Report).Status);

        // Here the address itself is encoded, and a byte of it is lost.
        EmailDocument damaged = EmailDocument.Load(Ascii("Return-Path: <>\n\n" + body));
        damaged.AddHeader("X-Failed-Recipients", "=?utf-8?Q?a=FF=40example.net?=");
        Assert.True(EmailReport.TryRead(damaged, out EmailReport? changed));
        Assert.Single(changed!.DeliveryStatus!.Recipients);
        Assert.Equal("EMAIL_MIME_CHARSET_INVALID_BYTES", Assert.Single(changed.Diagnostics).Code);
        Assert.Equal(EmailExplanationStatus.Partial,
            (await EmailExplainer.ExplainAsync(damaged)).Coverage.Single(item => item.Area == EmailExplanationArea.Report).Status);

        // Local parts can differ by case alone, and only the domain is compared without it.
        Assert.True(EmailReport.TryRead(EmailDocument.Load(Ascii("Return-Path: <>\n" +
            "X-Failed-Recipients: Ann@example.net, ann@example.net, ann@EXAMPLE.NET\n\nx\n")), out EmailReport? cased));
        Assert.Equal(new[] { "Ann@example.net", "ann@example.net" }, cased!.DeliveryStatus!.Recipients.Select(item => item.FinalRecipient!.Value));

        // Neither an empty field nor "no" says that a mail system sent the message.
        foreach (string automatic in new[] { "", "(by hand) no", "No; x=1" }) {
            Assert.False(EmailReport.TryRead(EmailDocument.Load(Ascii("From: olga@example.com\nAuto-Submitted: " + automatic +
                "\nX-Failed-Recipients: nobody@example.net\n" + body)), out _));
        }

        // More recipients than are read must not look like the whole list.
        string many = string.Join(",\n ", Enumerable.Range(1, 10001).Select(index => "r" + index + "@example.net"));
        Assert.True(EmailReport.TryRead(EmailDocument.Load(Ascii("Return-Path: <>\nX-Failed-Recipients: " + many + "\n" + body)), out EmailReport? cut));
        Assert.Equal(10000, cut!.DeliveryStatus!.Recipients.Count);
        Assert.Equal("EMAIL_REPORT_TRUNCATED", Assert.Single(cut.Diagnostics).Code);
        // The header is kept once, so the result grows with the number of recipients and not with its square.
        Assert.True(System.Text.Json.JsonSerializer.Serialize(cut).Length < 10 * many.Length * 4);

        // The field on a message a person sent is not a bounce.
        Assert.False(EmailReport.TryRead(EmailDocument.Load(Ascii("From: olga@example.com\nX-Failed-Recipients: nobody@example.net\n" + body)), out _));
    }
}
