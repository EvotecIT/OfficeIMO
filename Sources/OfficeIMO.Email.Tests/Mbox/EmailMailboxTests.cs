using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMailboxTests {
    [Theory]
    [InlineData("From vendor@example.test Vendor-Date-Token", false)]
    [InlineData("From root 2026-03-02T10:00:00+01:00", true)]
    public void ReadWritePreservesAnUnusualRawEnvelopeLine(string rawFromLine, bool hasDate) {
        byte[] source = Encoding.ASCII.GetBytes(rawFromLine +
            "\nDate: Fri, 17 Jul 2026 09:00:00 +0000\nSubject: Vendor envelope\n\nBody\n");

        EmailMailbox mailbox = EmailMailbox.Load(source);
        EmailMailboxEntry entry = Assert.Single(mailbox.Messages);
        byte[] serialized = mailbox.ToBytes();
        EmailMailboxEntry reparsed = Assert.Single(EmailMailbox.Load(serialized).Messages);

        Assert.Equal(rawFromLine, entry.RawFromLine);
        Assert.Equal(hasDate, entry.EnvelopeDate.HasValue);
        Assert.StartsWith(rawFromLine + "\n", Encoding.ASCII.GetString(serialized),
            StringComparison.Ordinal);
        Assert.Equal(rawFromLine, reparsed.RawFromLine);
        Assert.Equal(hasDate, reparsed.EnvelopeDate.HasValue);
    }

    [Theory]
    [InlineData("From attacker@example.test\nFrom injected@example.test")]
    [InlineData("From attacker@example.test\u007Ftrailer")]
    [InlineData("From root Vendor-Date-Token")]
    public void WriterRegeneratesAnUnsafeRawEnvelopeLineWithoutInjectingASeparator(
        string unsafeRawFromLine) {
        var mailbox = EmailMailbox.Create();
        mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create()
            .From(new EmailAddress("sender@example.test"))
            .Date(new DateTimeOffset(2026, 7, 17, 9, 0, 0, TimeSpan.Zero))
            .Subject("Safe envelope")) {
            RawFromLine = unsafeRawFromLine
        });
        mailbox.AddMessage(mailbox.Messages[0]);
        using var output = new MemoryStream();

        EmailSaveReport result = new EmailMailboxWriter().Write(mailbox, output);
        string serialized = Encoding.ASCII.GetString(output.ToArray());

        Assert.Contains(result.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MBOX_RAW_ENVELOPE_INVALID" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
        Assert.StartsWith("From sender@example.test Fri Jul 17 09:00:00 2026\n",
            serialized, StringComparison.Ordinal);
        Assert.DoesNotContain(unsafeRawFromLine, serialized, StringComparison.Ordinal);
        Assert.Equal(2, EmailMailbox.Load(output.ToArray()).Messages.Count);
    }

    [Fact]
    public void MailboxToStreamMatchesToBytesAndStartsAtBeginning() {
        var mailbox = EmailMailbox.Create();

        using MemoryStream stream = new System.IO.MemoryStream(mailbox.ToBytes());

        Assert.Equal(0, stream.Position);
        Assert.Equal(mailbox.ToBytes(), stream.ToArray());
        Assert.True(stream.CanWrite);
    }

    [Fact]
    public void ReadsAndWritesMboxrdWithEnvelopeAndFromLineEscaping() {
        const string source = "From first@example.com Fri Jul 10 12:00:00 2026\n" +
            "From: first@example.com\nSubject: First\nContent-Type: text/plain; charset=utf-8\n\n" +
            ">From escaped separator\n>>From originally quoted\n" +
            "From second@example.com Fri Jul 10 13:00:00 2026\n" +
            "From: second@example.com\nSubject: Second\nContent-Type: text/plain; charset=utf-8\n\nsecond body\n";
        var messageOptions = new EmailLoadOptions { PreserveRawSource = true };
        var reader = new EmailMailboxReader(new EmailMailboxLoadOptions { LoadOptions = messageOptions });

        EmailMailboxReadResult result = reader.Read(Encoding.UTF8.GetBytes(source));

        Assert.Equal(2, result.Mailbox.Messages.Count);
        Assert.Equal("first@example.com", result.Mailbox.Messages[0].EnvelopeSender);
        Assert.Contains("From escaped separator", result.Mailbox.Messages[0].Document.Body.Text);
        Assert.Contains(">From originally quoted", result.Mailbox.Messages[0].Document.Body.Text);
        Assert.Equal("Second", result.Mailbox.Messages[1].Document.Subject);

        var writerOptions = new EmailMailboxSaveOptions {
            MessageOptions = new EmailSaveOptions { PreserveRawSource = true },
            MboxVariant = MboxVariant.Mboxrd
        };
        byte[] rewritten = new EmailMailboxWriter(writerOptions).ToBytes(result.Mailbox);
        EmailMailboxReadResult reparsed = reader.Read(rewritten);
        Assert.Equal(2, reparsed.Mailbox.Messages.Count);
        Assert.Contains("From escaped separator", reparsed.Mailbox.Messages[0].Document.Body.Text);
        Assert.Contains(">From originally quoted", reparsed.Mailbox.Messages[0].Document.Body.Text);
    }

    [Fact]
    public async Task AsyncMailboxReadLeavesStreamOpenAndEnforcesMessageLimit() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\nA\n" +
            "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: B\n\nB\n");
        MemoryStream stream = new MemoryStream(source);
        stream.Position = 7;

        EmailMailboxReadResult result = await new EmailMailboxReader().ReadAsync(stream);

        Assert.Equal(2, result.Mailbox.Messages.Count);
        Assert.True(stream.CanRead);
        Assert.Equal(7, stream.Position);
        Assert.Throws<OfficeLimitExceededException>(() => new EmailMailboxReader(
            new EmailMailboxLoadOptions { MaxItems = 1 }).Read(source));
        stream.Dispose();
    }

    [Fact]
    public void StopsEnvelopeDiscoveryAtTheFirstMessagePastTheConfiguredLimit() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\nA\n" +
            "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: B\n\nB\n" +
            "From c@example.com Fri Jul 10 14:00:00 2026\nSubject: C\n\nC\n");

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxReader(new EmailMailboxLoadOptions { MaxItems = 1 }).Read(source));

        Assert.Equal(nameof(EmailMailboxLoadOptions.MaxItems), exception.LimitName);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void BoundsAggregateMailboxOutputAcrossIndividuallyValidMessages() {
        var messageOptions = new EmailSaveOptions { MaxOutputBytes = 220 };
        var first = EmailDocument.Create().Subject("first");
        first.Body.Text = new string('a', 40);
        var second = EmailDocument.Create().Subject("second");
        second.Body.Text = new string('b', 40);
        Assert.True(new EmailDocumentWriter(messageOptions).ToBytes(first).Length < 220);
        Assert.True(new EmailDocumentWriter(messageOptions).ToBytes(second).Length < 220);
        var mailbox = EmailMailbox.Create();
        mailbox.AddMessage(new EmailMailboxEntry(first));
        mailbox.AddMessage(new EmailMailboxEntry(second));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxWriter(new EmailMailboxSaveOptions { MaxOutputBytes = 220 }).ToBytes(mailbox));

        Assert.Equal(nameof(EmailSaveOptions.MaxOutputBytes), exception.LimitName);
        Assert.Equal(220, exception.Limit);
    }

    [Fact]
    public void StreamsCumulativeMailboxOutputBeyondThePerMessageLimit() {
        var messageOptions = new EmailSaveOptions { MaxOutputBytes = 220 };
        var first = EmailDocument.Create().Subject("first");
        first.Body.Text = new string('a', 40);
        var second = EmailDocument.Create().Subject("second");
        second.Body.Text = new string('b', 40);
        var entries = new[] { new EmailMailboxEntry(first), new EmailMailboxEntry(second) };
        using var output = new MemoryStream();

        EmailSaveReport result = new EmailMailboxWriter(new EmailMailboxSaveOptions { MessageOptions = messageOptions })
            .WriteEntries(entries, output);

        Assert.True(result.BytesWritten > messageOptions.MaxOutputBytes);
        Assert.Equal(output.Length, result.BytesWritten);
    }

    [Theory]
    [InlineData("\nFrom b@example.com Fri Jul 10 13:00:00 2026\nSubject: B\n\nB\n")]
    // Not every program writes the blank line, the date or a header field.
    [InlineData("From b@example.com Fri Jul 10 13:00:00 2026\nSubject: B\n\nB\n")]
    [InlineData("From b@example.com Fri Jul 10 13:00:00 2026\n\nB\n")]
    [InlineData("From root Fri Jul 10 13:00:00 2026 remote from host\r\r\nSubject: B\n\nB\n")]
    [InlineData("\nFrom vendor@example.test Vendor-Date-Token\nDate: Fri, 10 Jul 2026 13:00:00 +0000\n\nB\n")]
    [InlineData("\nFrom {long}@example.com Fri Jul 10 13:00:00 2026\n\nB\n")]
    public void SingleDocumentReaderDirectsMboxToAggregateApi(string second) {
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\nA\n" +
            second.Replace("{long}", new string('b', 242)));

        foreach (EmailReadContentStorage storage in new[] { EmailReadContentStorage.Memory, EmailReadContentStorage.TemporaryFiles }) {
            using EmailReadResult result = new EmailDocumentReader().ReadDocument(new MemoryStream(source), storage, "mail.eml");

            Assert.Equal(EmailFileFormat.Mbox, result.Document.Format);
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MBOX_REQUIRES_MAILBOX_READER");
        }
    }

    [Theory]
    [InlineData("\r")]
    [InlineData("\r\r\n")]
    public void AQuotedSenderAndABlankLineDoNotStartASecondMessage(string lineEnding) {
        // The reader works in blocks of 81920 bytes, and the padding moves the line endings across the end of a block.
        string start = ("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\n").Replace("\n", lineEnding);
        const string Quotation = "From vendor@example.test";
        for (int shift = -1; shift < 2 * lineEnding.Length; shift++) {
            string padding = new string('x', 81920 - start.Length - lineEnding.Length - Quotation.Length - shift);
            string quoted = start + padding + (lineEnding + Quotation);

            Assert.Equal(EmailFileFormat.Eml, Read(quoted + lineEnding + lineEnding + "Subject: quotation" + lineEnding));
            Assert.Equal(EmailFileFormat.Mbox, Read(quoted + lineEnding + "Subject: B" + lineEnding + lineEnding + "B" + lineEnding));
        }

        static EmailFileFormat Read(string source) {
            var formats = new List<EmailFileFormat>();
            foreach (EmailReadContentStorage storage in new[] { EmailReadContentStorage.Memory, EmailReadContentStorage.TemporaryFiles }) {
                using EmailReadResult result = new EmailDocumentReader().ReadDocument(new MemoryStream(Encoding.ASCII.GetBytes(source)), storage, "mail.eml");
                formats.Add(result.Document.Format);
            }
            return Assert.Single(formats.Distinct());
        }
    }

    [Theory]
    [InlineData("Mon Mar  2 10:00:00 2026", "2026-03-02T10:00:00Z")]
    // Exporters often write a weekday that does not match the date.
    [InlineData("Tue Mar 12 10:00:00 2026", "2026-03-12T10:00:00Z")]
    [InlineData("Thu Mar 12 10:00 2026", "2026-03-12T10:00:00Z")]
    [InlineData("Thu Mar 12 10:00:00 +0100 2026", "2026-03-12T09:00:00Z")]
    [InlineData("Thu Mar 12 10:00:00 EST 2026", "2026-03-12T15:00:00Z")]
    [InlineData("Thu Mar 12 10:00:00 2026 +0100", "2026-03-12T09:00:00Z")]
    [InlineData("Mon Mar  2 10:00:00 +0100 2026 remote from host", "2026-03-02T09:00:00Z")]
    [InlineData("Mon Mar  2 10:00:00 GMT +0100 2026", "2026-03-02T09:00:00Z")]
    [InlineData("Mon Mar  2 10:00:00 GMT DST 2026", "2026-03-02T10:00:00Z")]
    [InlineData("Thu Jul  2 10:00:00 MET DST 2026", "2026-07-02T08:00:00Z")]
    [InlineData("2026-03-02T10:00:00+01:00", "2026-03-02T09:00:00Z")]
    [InlineData("2026-03-02 10:00 +01:00", "2026-03-02T09:00:00Z")]
    // Only one of the numbers can be the month.
    [InlineData("03/25/2026 10:00", "2026-03-25T10:00:00Z")]
    public void EnvelopeDatesOfOtherMailProgramsAreRead(string date, string expected) {
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com " + date + "\nSubject: A\n\nA\n");

        EmailMailboxEntry entry = Assert.Single(new EmailMailboxReader().Read(source).Mailbox.Messages);

        Assert.Equal(DateTimeOffset.Parse(expected, System.Globalization.CultureInfo.InvariantCulture), entry.EnvelopeDate);
    }

    [Theory]
    [InlineData("10:00")]
    [InlineData("Mar 2 10:00:00")]
    [InlineData("Mon Mar  2 10:00:00 +0100")]
    [InlineData("Mar 2026 10:00")]
    [InlineData("Mon Mar  2 2026")]
    // The colon belongs to the zone.
    [InlineData("2026-03-02 +01:00")]
    [InlineData("2 Mar 2026 +01:00")]
    // Either the second of March or the third of February.
    [InlineData("02/03/2026 10:00")]
    // A sentence that has a date.
    [InlineData("Mon Mar  2 10:00:00 2026 UTC was the deadline")]
    [InlineData("and Bob, 2 Mar 2026 10:00:00")]
    [InlineData("since 2 Mar 2026 10:00:00")]
    public void AnEnvelopeDateWithMissingPartsOrOtherTextStaysUnknown(string date) {
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com " + date + "\nSubject: A\n\nA\n");

        EmailMailboxEntry entry = Assert.Single(new EmailMailboxReader().Read(source).Mailbox.Messages);

        Assert.Null(entry.EnvelopeDate);
        Assert.Equal("a@example.com", entry.EnvelopeSender);
        Assert.Equal("From a@example.com " + date, entry.RawFromLine);
    }

    [Fact]
    public void ASecondSpaceBeforeTheSenderDoesNotHideIt() {
        byte[] source = Encoding.ASCII.GetBytes("From  alice@example.com 2 Mar 2026 10:00 +0000\nSubject: A\n\nA\n");

        EmailMailboxEntry entry = Assert.Single(new EmailMailboxReader().Read(source).Mailbox.Messages);

        Assert.Equal("alice@example.com", entry.EnvelopeSender);
        Assert.Equal(new DateTimeOffset(2026, 3, 2, 10, 0, 0, TimeSpan.Zero), entry.EnvelopeDate);
    }

    [Fact]
    public void AnEnvelopeWithoutASenderKeepsItsDate() {
        byte[] source = Encoding.ASCII.GetBytes("From  Mon Mar  2 10:00:00 2026\nSubject: A\n\nA\n");

        EmailMailboxEntry entry = Assert.Single(new EmailMailboxReader().Read(source).Mailbox.Messages);

        Assert.Null(entry.EnvelopeSender);
        Assert.Equal(new DateTimeOffset(2026, 3, 2, 10, 0, 0, TimeSpan.Zero), entry.EnvelopeDate);
    }

    [Theory]
    [InlineData(MboxVariant.Mboxo, "\n")]
    [InlineData(MboxVariant.Mboxrd, "\r\n")]
    public void TheBlankLineBetweenMessagesIsWrittenAndIsNotPartOfTheBody(MboxVariant variant, string lineEnding) {
        var mailbox = EmailMailbox.Create();
        foreach (string subject in new[] { "A", "B" }) {
            mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Load(
                Encoding.ASCII.GetBytes("Subject: " + subject + "\n\nbody\n\nend\n"), new EmailLoadOptions { PreserveRawSource = true })));
        }

        string written = Encoding.ASCII.GetString(new EmailMailboxWriter(new EmailMailboxSaveOptions {
            MboxVariant = variant, MessageOptions = new EmailSaveOptions { PreserveRawSource = true } }).ToBytes(mailbox));
        Assert.Contains("\nend\n\nFrom ", written, StringComparison.Ordinal);
        Assert.EndsWith("\nend\n\n", written, StringComparison.Ordinal);

        byte[] source = Encoding.ASCII.GetBytes(written.Replace("\n", lineEnding));
        byte[] first = Encoding.ASCII.GetBytes(written.Substring(0, written.IndexOf("\nFrom ", StringComparison.Ordinal) + 1)
            .Replace("\n", lineEnding));
        using EmailReadResult selected = MboxSelectedMessageReader.Read(new MemoryStream(first), new EmailMailboxLoadOptions(),
            CancellationToken.None, out EmailMailboxEntry entry);
        Assert.All(new EmailMailboxReader().Read(source).Mailbox.Messages
                .Concat(new EmailMailboxReader().ReadEntries(new MemoryStream(source)).Select(item => item.Entry)).Append(entry),
            item => Assert.Equal("body\n\nend\n".Replace("\n", lineEnding), item.Document.Body.Text));
    }

    [Fact]
    public void MailboxWriterReturnsPerMessageDiagnostics() {
        var document = EmailDocument.Create().Subject("lossy attachment");
        document.AddAttachment(new EmailAttachment { FileName = "missing.bin", Length = 12 });
        var mailbox = EmailMailbox.Create();
        mailbox.AddMessage(new EmailMailboxEntry(document));

        using var output = new MemoryStream();
        EmailSaveReport result = new EmailMailboxWriter().Write(mailbox, output);

        Assert.Contains(result.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_ATTACHMENT_CONTENT_UNAVAILABLE");
        Assert.Equal(EmailConversionLossDisposition.Accepted, result.LossDisposition);
    }

    [Fact]
    public void Mailbox_writer_preserves_structured_child_loss_evidence() {
        var document = EmailDocument.Create()
            .Subject("Journal item")
            .OutlookItemKind(OutlookItemKind.Journal);
        var mailbox = EmailMailbox.Create();
        mailbox.AddMessage(new EmailMailboxEntry(document));
        using var output = new MemoryStream();
        EmailSaveReport result = new EmailMailboxWriter(
            new EmailMailboxSaveOptions { LossPolicy = OfficeLossPolicy.Report }).Write(mailbox, output);

        EmailDiagnostic diagnostic = Assert.Single(result.NativeDiagnostics,
            item => item.Code == "EMAIL_OUTLOOK_ITEM_EML_REPRESENTATION_MISSING");
        Assert.Equal("artifact-conversion", diagnostic.Operation);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.StartsWith("message[0]/", diagnostic.Location, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(diagnostic.SuggestedAction));
        Assert.Equal(EmailConversionLossDisposition.Accepted, result.LossDisposition);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WriteEntriesReplacesASeekableStreamOnlyWhenEveryEntryIsWritten(bool blocked) {
        var message = EmailDocument.Create().Subject("New");
        var contact = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact).MessageClass("IPM.Contact").Subject("Contact");
        var entries = new List<EmailMailboxEntry> { new EmailMailboxEntry(message) };
        if (blocked) entries.Add(new EmailMailboxEntry(contact));
        byte[] old = new byte[20_000];
        using var output = new MemoryStream();
        output.Write(old, 0, old.Length);

        EmailSaveReport result = new EmailMailboxWriter(new EmailMailboxSaveOptions { LossPolicy = OfficeLossPolicy.Fail })
            .WriteEntries(entries, output);

        Assert.Equal(blocked, result.HasErrors);
        if (blocked) {
            Assert.Equal(0, result.BytesWritten);
            Assert.Equal(old, output.ToArray());
        } else {
            Assert.Equal(result.BytesWritten, output.Length);
            Assert.Equal("New", Assert.Single(new EmailMailboxReader().ReadEntries(output)).Entry.Document.Subject);
        }
    }

    [Fact]
    public void EnumeratesAndWritesMailboxEntriesWithoutAggregateMaterialization() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\nA\n" +
            "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: B\n\nB\n");
        using var input = new MemoryStream(source);
        input.Position = 3;
        var reader = new EmailMailboxReader();

        EmailMailboxEntryReadResult[] entries = reader.ReadEntries(input).ToArray();
        using var output = new MemoryStream();
        EmailSaveReport write = new EmailMailboxWriter().WriteEntries(entries.Select(item => item.Entry), output);
        EmailMailboxEntryReadResult[] roundTrip = reader.ReadEntries(new MemoryStream(output.ToArray())).ToArray();

        Assert.Equal(3, input.Position);
        Assert.Equal(new[] { "A", "B" }, entries.Select(item => item.Entry.Document.Subject));
        Assert.Equal(2, roundTrip.Length);
        Assert.Equal(output.Length, write.BytesWritten);
    }

    [Fact]
    public void StreamingReaderAppliesMailboxAndPerMessageLimitsSeparately() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\n1234567890\n" +
            "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: B\n\n1234567890\n");
        var options = new EmailMailboxLoadOptions {
            MaxInputBytes = 200,
            LoadOptions = new EmailLoadOptions { MaxInputBytes = 80 }
        };

        EmailMailboxEntryReadResult[] entries = new EmailMailboxReader(options)
            .ReadEntries(new MemoryStream(source)).ToArray();

        Assert.Equal(2, entries.Length);
    }

    [Fact]
    public async Task AggregateReadersReportTheAggregateMailboxLimit() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From a@example.com Fri Jul 10 12:00:00 2026\nSubject: A\n\n1234567890\n");
        var options = new EmailMailboxLoadOptions { MaxInputBytes = 20 };
        var reader = new EmailMailboxReader(options);

        OfficeLimitExceededException synchronous = Assert.Throws<OfficeLimitExceededException>(() =>
            reader.Read(new MemoryStream(source)));
        OfficeLimitExceededException asynchronous = await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
            reader.ReadAsync(new MemoryStream(source)));

        Assert.Equal(nameof(EmailMailboxLoadOptions.MaxInputBytes), synchronous.LimitName);
        Assert.Equal(nameof(EmailMailboxLoadOptions.MaxInputBytes), asynchronous.LimitName);
    }

    [Theory]
    [InlineData("From -\r\n1-Trace: value\r\nSubject: Second\r\n\r\nbody\r\n", 2)]
    [InlineData("From -\r\nX-{0}: value\r\nSubject: Second\r\n\r\nbody\r\n", 2)]
    [InlineData("From b@example.test 2026-03-02T10:00:00+01:00\r\n\r\nbody\r\n", 2)]
    [InlineData("From two o'clock\r\n2:30 at the latest\r\n", 1)]
    [InlineData("From Russia with love\r\nYear: 1963\r\n\r\nWhat happens now?\r\n", 1)]
    [InlineData("From - to Berlin\r\nDeparture: Monday\r\n", 1)]
    [InlineData("From root\r\nSubject: Second\r\n\r\nbody\r\n", 2)]
    [InlineData("From root Mon Mar 2 2026\r\nSubject: Second\r\n\r\nbody\r\n", 2)]
    public void BothReadersFindTheSameNextMessage(string next, int count) {
        byte[] source = Encoding.ASCII.GetBytes("From -\r\nSubject: First\r\n\r\nbody\r\n" + next.Replace("{0}", new string('X', 700)));
        var reader = new EmailMailboxReader();

        Assert.Equal(count, reader.Read(source).Mailbox.Messages.Count);
        Assert.Equal(count, reader.ReadEntries(new MemoryStream(source)).Count());
    }

    [Theory]
    [InlineData("", 20, int.MaxValue)]
    [InlineData("Content-Length: 6\r\n", 0, int.MaxValue)]
    [InlineData("", 5000, 64)]
    public void LookingForTheNextMessageReadsNoMoreThanItNeeds(string framing, int remaining, int messageLimit) {
        byte[] start = Encoding.ASCII.GetBytes("From -\r\nSubject: First\r\n" + framing + "\r\nbody\r\nFrom -\r\n");
        byte[] source = start.Concat(Enumerable.Repeat((byte)'X', 10_000)).ToArray();
        var input = new ForwardOnlyStream(source);
        var options = new EmailMailboxLoadOptions { MaxInputBytes = start.Length + remaining + 20, LoadOptions = new EmailLoadOptions { MaxInputBytes = messageLimit } };

        using IEnumerator<EmailMailboxEntryReadResult> entries = new EmailMailboxReader(options).ReadEntries(input).GetEnumerator();

        // The declared length ends the first message. Without one, the next line decides.
        if (framing.Length > 0) Assert.True(entries.MoveNext());
        else Assert.Throws<OfficeLimitExceededException>(() => { while (entries.MoveNext()) { } });
        Assert.InRange(input.BytesRead, start.Length, start.Length + Math.Min(remaining + 20, messageLimit) + 1);
    }

    [Fact]
    public void AcceptsUtf8BomAndKeepsAnUnescapedSentenceInItsMessage() {
        byte[] source = new byte[] { 0xEF, 0xBB, 0xBF }.Concat(Encoding.ASCII.GetBytes(
            "From -\r\nSubject: First\r\n\r\nFrom Russia with love\r\n" +
            "From -\r\nSubject: Second\r\n\r\nbody\r\n")).ToArray();
        var reader = new EmailMailboxReader();

        EmailMailboxReadResult aggregate = reader.Read(source);
        EmailMailboxEntryReadResult[] streamed = reader.ReadEntries(new MemoryStream(source)).ToArray();

        Assert.Equal(new[] { "First", "Second" }, aggregate.Mailbox.Messages.Select(entry => entry.Document.Subject));
        Assert.Equal(new[] { "First", "Second" }, streamed.Select(entry => entry.Entry.Document.Subject));
        Assert.StartsWith("From Russia with love", aggregate.Mailbox.Messages[0].Document.Body.Text, StringComparison.Ordinal);
        Assert.StartsWith("From Russia with love", streamed[0].Entry.Document.Body.Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(MboxVariant.Mboxcl, MboxVariant.Mboxcl)]
    [InlineData(MboxVariant.Mboxcl2, MboxVariant.Mboxcl2)]
    [InlineData(MboxVariant.Mboxcl2, MboxVariant.Auto)]
    public void ContentLengthVariantsRoundTripBodiesWithSeparatorLines(MboxVariant written, MboxVariant read) {
        // Auto treats a dated separator inside a body as a message, so only a stated mboxcl2 can carry one.
        string separatorLine = read == MboxVariant.Auto ? "From here on, nothing changes" : "From x@example.com Fri Jul 10 12:00:00 2026";
        string first = "Subject: First\nContent-Length:\n 999\nContent-Type: text/plain\n\nintro\n\n" + separatorLine + "\nend\n";
        const string second = "Subject: Second\nContent-Type: text/plain\n\nlast\n";
        var load = new EmailMailboxLoadOptions { MboxVariant = read, LoadOptions = new EmailLoadOptions { PreserveRawSource = true } };
        var mailbox = EmailMailbox.Create();
        foreach (string message in new[] { first, second }) {
            mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Load(Encoding.ASCII.GetBytes(message), load.LoadOptions)));
        }

        byte[] bytes = new EmailMailboxWriter(new EmailMailboxSaveOptions {
            MboxVariant = written, MessageOptions = new EmailSaveOptions { PreserveRawSource = true }
        }).ToBytes(mailbox);
        string text = Encoding.ASCII.GetString(bytes);
        EmailMailboxReadResult result = new EmailMailboxReader(load).Read(bytes);
        EmailMailboxEntryReadResult[] streamed = new EmailMailboxReader(load).ReadEntries(new ForwardOnlyStream(bytes)).ToArray();

        // The declared size covers the stored body, including any escaping, and replaces the one the message carried.
        string storedBody = "intro\n\n" + (written == MboxVariant.Mboxcl ? ">" : string.Empty) + separatorLine + "\nend\n";
        Assert.Contains("Content-Length: " + storedBody.Length + "\n\n" + storedBody + "\nFrom ", text, StringComparison.Ordinal);
        Assert.DoesNotContain("999", text, StringComparison.Ordinal);
        Assert.Equal(new[] { "First", "Second" }, result.Mailbox.Messages.Select(entry => entry.Document.Subject));
        Assert.Equal(new[] { "First", "Second" }, streamed.Select(entry => entry.Entry.Document.Subject));
        Assert.All(new[] { result.Mailbox.Messages[0], streamed[0].Entry }, entry =>
            Assert.Contains("\n" + separatorLine + "\nend", entry.Document.Body.Text!.Replace("\r\n", "\n"), StringComparison.Ordinal));
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MBOX_CONTENT_LENGTH_INVALID");
    }

    [Theory]
    [InlineData(MboxVariant.Mboxcl)]
    [InlineData(MboxVariant.Mboxcl2)]
    public void AStoredMessageReadUnderRaisedHeaderLimitsCanDeclareItsLength(MboxVariant variant) {
        // More fields, and more bytes, than the default limits accept.
        string fields = string.Concat(Enumerable.Range(0, EmailLoadOptions.Defaults.MaxHeaders + 1).Select(index => "X-" + index + ": a\n")) +
            "X-Long: " + new string('a', EmailLoadOptions.Defaults.MaxHeaderBytes) + "\n";
        var load = new EmailLoadOptions { PreserveRawSource = true, MaxHeaderBytes = int.MaxValue, MaxHeaders = int.MaxValue };
        var mailbox = EmailMailbox.Create();
        mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Load(Encoding.ASCII.GetBytes("Subject: A\n" + fields + "\ntext\n"), load)));

        byte[] bytes = new EmailMailboxWriter(new EmailMailboxSaveOptions {
            MboxVariant = variant, MessageOptions = new EmailSaveOptions { PreserveRawSource = true }
        }).ToBytes(mailbox);

        Assert.EndsWith(fields + "Content-Length: 5\n\ntext\n\n", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("Content-Length: 3\n")]
    [InlineData("Content-Length: 7\n")]
    [InlineData("Content-Length: 4096\n")]
    [InlineData("Content-Length: 99999999999999999999\n")]
    [InlineData("Content-Length: ten\n")]
    [InlineData("Content-Length: 11\nContent-Length: 12\n")]
    public void WrongContentLengthFallsBackToTheNextSeparator(string header) {
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: First\n" + header + "\nfirst body\n\n" +
            "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: Second\nContent-Length: 12\n\nsecond body\n");
        foreach (MboxVariant variant in new[] { MboxVariant.Auto, MboxVariant.Mboxcl, MboxVariant.Mboxcl2 }) {
            EmailMailboxEntryReadResult[] entries = new EmailMailboxReader(new EmailMailboxLoadOptions { MboxVariant = variant })
                .ReadEntries(new MemoryStream(source)).ToArray();

            Assert.Equal(new[] { "First", "Second" }, entries.Select(entry => entry.Entry.Document.Subject));
            Assert.Equal("first body", entries[0].Entry.Document.Body.Text!.Trim());
            Assert.Equal("second body", entries[1].Entry.Document.Body.Text!.Trim());
            // Only a caller that asked for a Content-Length convention hears about messages without a usable one.
            Assert.Equal(variant != MboxVariant.Auto, entries[0].Diagnostics.Any(IsLengthWarning));
            Assert.DoesNotContain(entries[1].Diagnostics, IsLengthWarning);
        }

        // Some writers leave out the empty line in front of a separator.
        byte[] tight = Encoding.ASCII.GetBytes("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: First\n" + header + "\nfirst body\n" +
            "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: Second\n\nsecond body\n");
        var mboxcl2 = new EmailMailboxLoadOptions { MboxVariant = MboxVariant.Mboxcl2 };
        Assert.Equal(2, EmailMailbox.Load(tight, mboxcl2).Messages.Count);
        Assert.Equal(2, new EmailMailboxReader(mboxcl2).ReadEntries(new MemoryStream(tight)).Count());

        static bool IsLengthWarning(EmailDiagnostic diagnostic) => diagnostic.Code == "EMAIL_MBOX_CONTENT_LENGTH_INVALID";
    }

    [Fact]
    public void AutoDetectionDoesNotLetAStaleContentLengthHideMessages() {
        const string hidden = "hidden body\n\n";
        string middle = "From b@example.com Fri Jul 10 13:00:00 2026\nSubject: Hidden\n\n" + hidden;
        // The first length was copied from another system and happens to end exactly at the third separator.
        const string body = "first\n>From escaped\n\n";
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: First\nContent-Length: " +
            (body.Length + middle.Length) + "\n\n" + body + middle +
            "From c@example.com Fri Jul 10 14:00:00 2026\nSubject: Third\n\nthird\n");

        EmailMailbox mailbox = EmailMailbox.Load(source);

        Assert.Equal(new[] { "First", "Hidden", "Third" }, mailbox.Messages.Select(entry => entry.Document.Subject));
        Assert.Contains("\nFrom escaped", mailbox.Messages[0].Document.Body.Text!.Replace("\r\n", "\n"), StringComparison.Ordinal);
    }

    [Fact]
    public void FramedMessageOverTheLimitIsReportedInsteadOfCut() {
        string body = new string('x', 400) + "\n\nFrom b@example.com Fri Jul 10 13:00:00 2026\nquoted\n";
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: First\nContent-Length: " + body.Length + "\n\n" + body);
        var options = new EmailMailboxLoadOptions { MboxVariant = MboxVariant.Mboxcl2, LoadOptions = new EmailLoadOptions { MaxInputBytes = 450 } };

        OfficeLimitExceededException aggregate = Assert.Throws<OfficeLimitExceededException>(() => EmailMailbox.Load(source, options));
        OfficeLimitExceededException streamed = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxReader(options).ReadEntries(new MemoryStream(source)).ToArray());

        OfficeLimitExceededException forwardOnly = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxReader(options).ReadEntries(new ForwardOnlyStream(source)).ToArray());

        Assert.All(new[] { aggregate, streamed, forwardOnly }, exception => Assert.Equal(nameof(EmailLoadOptions.MaxInputBytes), exception.LimitName));
        // A wrong length beyond the limit still recovers at the separator.
        byte[] wrong = Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(source).Replace("Content-Length: " + body.Length, "Content-Length: " + (body.Length - 5)));
        Assert.Equal(2, new EmailMailboxReader(options).ReadEntries(new ForwardOnlyStream(wrong)).Count());
    }

    private sealed class ForwardOnlyStream : MemoryStream {
        internal ForwardOnlyStream(byte[] bytes) : base(bytes) { }
        internal long BytesRead => base.Position;
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin loc) => throw new NotSupportedException();
    }

    [Fact]
    public void PreservesHeaderlessMboxEntryBody() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From sender@example.com Fri Jul 10 12:00:00 2026\nplain body\n");
        var reader = new EmailMailboxReader();

        EmailMailboxEntry aggregate = Assert.Single(reader.Read(source).Mailbox.Messages);
        EmailMailboxEntryReadResult streamed = Assert.Single(
            reader.ReadEntries(new MemoryStream(source)).ToArray());

        Assert.Equal("plain body", aggregate.Document.Body.Text!.Trim());
        Assert.Equal("plain body", streamed.Entry.Document.Body.Text!.Trim());
        Assert.Contains(streamed.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MBOX_MESSAGE_HEADERS_MISSING");
    }

    [Fact]
    public void HeaderlessMboxEntryReportsFallbackMimeBudgetUsage() {
        byte[] message = Encoding.ASCII.GetBytes("plain headerless body\n");
        var options = new EmailLoadOptions();
        EmailReadResult result = EmailMailboxReader.ReadEntryMessage(
            new EmailDocumentReader(options), message, options, CancellationToken.None);

        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MBOX_MESSAGE_HEADERS_MISSING");
        Assert.True(result.ProcessingBudget.PartCount >= 1);
        Assert.Equal(message.Length, result.ProcessingBudget.InputBytes);
    }

    [Fact]
    public async Task AggregateStreamReadersPreservePerMessageLimitFailures() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From sender@example.com Fri Jul 10 12:00:00 2026\nSubject: oversized\n\n" +
            new string('x', 100) + "\n");
        var options = new EmailMailboxLoadOptions {
            MaxInputBytes = source.Length + 10,
            LoadOptions = new EmailLoadOptions { MaxInputBytes = 64 }
        };
        var reader = new EmailMailboxReader(options);

        OfficeLimitExceededException synchronous = Assert.Throws<OfficeLimitExceededException>(() =>
            reader.Read(new MemoryStream(source)));
        OfficeLimitExceededException asynchronous = await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
            reader.ReadAsync(new MemoryStream(source)));

        Assert.Equal(nameof(EmailLoadOptions.MaxInputBytes), synchronous.LimitName);
        Assert.Equal(nameof(EmailLoadOptions.MaxInputBytes), asynchronous.LimitName);
    }

    [Fact]
    public void StopsReadingAnOversizedUnterminatedMboxLineAtTheMessageLimit() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From sender@example.com Fri Jul 10 12:00:00 2026\n" + new string('x', 10000));
        var options = new EmailMailboxLoadOptions {
            MaxInputBytes = source.Length + 10,
            LoadOptions = new EmailLoadOptions { MaxInputBytes = 64 }
        };
        using var stream = new GuardedMemoryStream(source, maximumReads: 200);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxReader(options).ReadEntries(stream).ToArray());

        Assert.Equal(nameof(EmailLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.True(stream.BytesRead < 200);
    }

    [Fact]
    public void StopsReadingAnOversizedFromPrefixedMboxLineAtTheMessageLimit() {
        byte[] source = Encoding.ASCII.GetBytes(
            "From sender@example.com Fri Jul 10 12:00:00 2026\nFrom " + new string('x', 10000));
        var options = new EmailMailboxLoadOptions {
            MaxInputBytes = source.Length + 10,
            LoadOptions = new EmailLoadOptions { MaxInputBytes = 64 }
        };
        using var stream = new GuardedMemoryStream(source, maximumReads: 200);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxReader(options).ReadEntries(stream).ToArray());

        Assert.Equal(nameof(EmailLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.True(stream.BytesRead < 200);
    }

    [Fact]
    public void StopsReadingAnOversizedUnterminatedMboxLineAtTheMailboxLimit() {
        byte[] source = Encoding.ASCII.GetBytes(new string('x', 10000));
        var options = new EmailMailboxLoadOptions { MaxInputBytes = 64 };
        using var stream = new GuardedMemoryStream(source, maximumReads: 200);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailMailboxReader(options).ReadEntries(stream).ToArray());

        Assert.Equal(nameof(EmailMailboxLoadOptions.MaxInputBytes), exception.LimitName);
        Assert.True(stream.BytesRead < 200);
    }

    private sealed class GuardedMemoryStream : MemoryStream {
        private readonly int _maximumReads;

        internal GuardedMemoryStream(byte[] source, int maximumReads) : base(source) {
            _maximumReads = maximumReads;
        }

        internal int BytesRead { get; private set; }

        public override int ReadByte() {
            if (BytesRead >= _maximumReads) throw new InvalidOperationException("The reader did not stop at its limit.");
            int value = base.ReadByte();
            if (value >= 0) BytesRead++;
            return value;
        }
    }
}
