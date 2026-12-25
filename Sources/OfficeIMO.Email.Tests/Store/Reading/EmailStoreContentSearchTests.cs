using OfficeIMO.Email;
using OfficeIMO.Rtf;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreContentSearchTests {
    [Fact]
    public void IndividualMatchCheckpointResumesWithoutLosingTheRestOfTheBatch() {
        string root = CreateCorpus();
        try {
            using var session = EmailStoreSession.Open(root);
            var first = session.SearchContent(new EmailStoreContentQuery(new[] { "common needle" }, maxResults: 10));
            Assert.True(first.Results.Count > 1);
            var resume = EmailStoreContentSearchCheckpoint.Parse(first.Results[0].ResumeAfter.Value);
            var remaining = session.SearchContent(new EmailStoreContentQuery(new[] { "common needle" }, maxResults: 10, resumeFrom: resume));
            Assert.Equal(first.Results.Skip(1).Select(match => match.Reference.Id.Value), remaining.Results.Select(match => match.Reference.Id.Value));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void MetadataSearchReportDistinguishesScanAndResultBoundsFromExhaustion() {
        string root = CreateCorpus();
        try {
            using var session = EmailStoreSession.Open(root);
            var scan = session.Search(new EmailStoreQuery(subjectContains: "Fourth", maxItemsScanned: 1));
            Assert.Empty(scan.Results);
            Assert.Equal(1, scan.ItemsScanned);
            Assert.True(scan.StoppedAtItemLimit);
            Assert.False(scan.IsComplete);
            var result = session.Search(new EmailStoreQuery(maxResults: 1));
            Assert.Single(result.Results);
            Assert.True(result.StoppedAtResultLimit);
            var complete = session.Search(new EmailStoreQuery(maxItemsScanned: 4));
            Assert.True(complete.IsComplete);
            Assert.Equal(session.Search(new EmailStoreQuery()).Results.Select(hit => hit.Reference.Id.Value), complete.Results.Select(hit => hit.Reference.Id.Value));
        } finally { Directory.Delete(root, recursive: true); }
    }
    [Fact]
    public void SearchesSemanticHtmlAndReportsMatchedFieldAndSnippet() {
        string root = CreateCorpus();
        try {
            using EmailStoreSession session = EmailStoreSession.Open(root);
            var progress = new CaptureProgress();
            EmailStoreItem htmlItem = session.EnumerateItems()
                .Select(reference => session.ReadItem(reference))
                .Single(item => item.Document.Subject == "Second");
            Assert.Contains("visible target", htmlItem.Document.Body.Html!, StringComparison.OrdinalIgnoreCase);

            EmailStoreContentSearchReport report = session.SearchContent(
                new EmailStoreContentQuery(
                    new[] { "visible target", "more" },
                    fields: EmailStoreContentSearchFields.HtmlBody,
                    maxItemsScanned: 10,
                    maxResults: 10,
                    progressInterval: 1),
                progress);

            EmailStoreContentSearchResult result = Assert.Single(report.Results);
            Assert.Equal(EmailStoreContentSearchFields.HtmlBody, result.MatchedFields);
            Assert.Contains("visible target", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("& more", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<p>", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("hidden script target", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.True(report.IsComplete);
            Assert.Equal(4, report.ItemsScanned);
            Assert.Equal(4, progress.Last!.ItemsScanned);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ResumesWithoutRepeatingProcessedItems() {
        string root = CreateCorpus();
        try {
            using EmailStoreSession session = EmailStoreSession.Open(root);
            var firstQuery = new EmailStoreContentQuery(
                new[] { "common needle" },
                fields: EmailStoreContentSearchFields.TextBody | EmailStoreContentSearchFields.HtmlBody,
                matchMode: EmailStoreContentMatchMode.AnyTerm,
                maxItemsScanned: 1,
                maxResults: 10);

            EmailStoreContentSearchReport first = session.SearchContent(firstQuery);
            EmailStoreContentSearchReport second = session.SearchContent(new EmailStoreContentQuery(
                new[] { "common needle" },
                fields: EmailStoreContentSearchFields.TextBody | EmailStoreContentSearchFields.HtmlBody,
                matchMode: EmailStoreContentMatchMode.AnyTerm,
                maxItemsScanned: 1,
                maxResults: 10,
                resumeFrom: first.NextCheckpoint));

            Assert.Single(first.Results);
            Assert.Single(second.Results);
            Assert.NotNull(first.NextCheckpoint);
            Assert.NotNull(second.NextCheckpoint);
            Assert.Equal(1, first.NextCheckpoint!.ItemOffset);
            Assert.Equal(2, second.NextCheckpoint!.ItemOffset);
            Assert.NotEqual(first.Results[0].Reference.Id, second.Results[0].Reference.Id);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ValidatesContentSearchBounds() {
        Assert.Throws<ArgumentException>(() => new EmailStoreContentQuery(Array.Empty<string>()));
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailStoreContentQuery(
            new[] { "value" }, maxItemsScanned: 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailStoreContentQuery(
            new[] { "value" }, fields: EmailStoreContentSearchFields.None));
        Assert.Throws<InvalidDataException>(() => EmailStoreContentSearchCheckpoint.Parse("invalid"));
    }

    [Fact]
    public void RejectsContentSearchCheckpointOffsetOutsideEnumerationRange() {
        EmailStoreContentSearchCheckpoint checkpoint = EmailStoreContentSearchCheckpoint.Create(
            0, new string('a', 64), new string('b', 64));
        string normalized = checkpoint.Value.Replace('-', '+').Replace('_', '/');
        if (normalized.Length % 4 == 2) normalized += "==";
        else if (normalized.Length % 4 == 3) normalized += "=";
        byte[] payload = Convert.FromBase64String(normalized);
        Array.Copy(BitConverter.GetBytes((long)int.MaxValue + 1), 0, payload, 5, sizeof(long));
        string invalid = Convert.ToBase64String(payload).TrimEnd('=').Replace('+', '-').Replace('/', '_');

        Assert.Throws<InvalidDataException>(() => EmailStoreContentSearchCheckpoint.Parse(invalid));
        Assert.Throws<ArgumentOutOfRangeException>(() => EmailStoreContentSearchCheckpoint.Create(
            (long)int.MaxValue + 1, new string('a', 64), new string('b', 64)));
    }

    [Fact]
    public void QuerySignatureUsesUnambiguousFieldBoundaries() {
        var first = new EmailStoreContentQuery(new[] { "needle" }, metadataFilter: new EmailStoreQuery(
            subjectContains: "a|b", senderContains: "c"));
        var second = new EmailStoreContentQuery(new[] { "needle" }, metadataFilter: new EmailStoreQuery(
            subjectContains: "a", senderContains: "b|c"));

        Assert.NotEqual(first.Signature, second.Signature);
    }

    [Fact]
    public void QueryTermsCannotBeReplacedAfterTheCheckpointSignatureIsCaptured() {
        var query = new EmailStoreContentQuery(new[] { "needle" });

        Assert.Throws<NotSupportedException>(() =>
            ((IList<string>)query.Terms)[0] = "different");
        Assert.Equal("needle", Assert.Single(query.Terms));
    }

    [Fact]
    public void SearchesSemanticRtfTextInsteadOfControlSource() {
        string root = CreateCorpus();
        try {
            using EmailStoreSession session = EmailStoreSession.Open(root);

            EmailStoreContentSearchReport report = session.SearchContent(
                new EmailStoreContentQuery(
                    new[] { "Unicode snowman ☃" },
                    fields: EmailStoreContentSearchFields.RtfBody,
                    maxItemsScanned: 10,
                    maxResults: 10));

            EmailStoreContentSearchResult result = Assert.Single(report.Results);
            Assert.Equal("Fourth", result.Summary.Subject);
            Assert.Contains("Unicode snowman ☃", result.Snippet!, StringComparison.Ordinal);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void DurableCheckpointResumesAfterReopenAndRejectsChangedSourceOrQuery() {
        string root = CreateCorpus();
        try {
            EmailStoreContentSearchCheckpoint checkpoint;
            EmailStoreContinuationToken tableCheckpoint;
            using (EmailStoreSession first = EmailStoreSession.Open(root)) {
                EmailStoreContentSearchReport page = first.SearchContent(new EmailStoreContentQuery(
                    new[] { "needle" }, matchMode: EmailStoreContentMatchMode.AnyTerm,
                    maxItemsScanned: 1, maxResults: 10));
                checkpoint = EmailStoreContentSearchCheckpoint.Parse(Assert.IsType<EmailStoreContentSearchCheckpoint>(page.NextCheckpoint).Value);
                tableCheckpoint = EmailStoreContinuationToken.Parse(Assert.IsType<EmailStoreContinuationToken>(
                    first.SearchPage(new EmailStoreTableQuery(pageSize: 1, maxItemsScanned: 10)).NextToken).Value);
            }

            using (EmailStoreSession reopened = EmailStoreSession.Open(root)) {
                EmailStoreContentSearchReport resumed = reopened.SearchContent(new EmailStoreContentQuery(
                    new[] { "needle" }, matchMode: EmailStoreContentMatchMode.AnyTerm,
                    maxItemsScanned: 1, maxResults: 10, resumeFrom: checkpoint));
                Assert.NotEmpty(resumed.Results);
                EmailStoreTablePage tablePage = reopened.SearchPage(new EmailStoreTableQuery(
                    continuationToken: tableCheckpoint, pageSize: 1, maxItemsScanned: 10));
                Assert.Single(tablePage.Rows);
                Assert.Throws<ArgumentException>(() => reopened.SearchContent(new EmailStoreContentQuery(
                    new[] { "different" }, matchMode: EmailStoreContentMatchMode.AnyTerm,
                    maxItemsScanned: 1, maxResults: 10, resumeFrom: checkpoint)));
            }

            File.AppendAllText(Directory.GetFiles(root, "*.eml", SearchOption.AllDirectories).First(), "\r\nchanged");
            using EmailStoreSession changed = EmailStoreSession.Open(root);
            Assert.Throws<ArgumentException>(() => changed.SearchContent(new EmailStoreContentQuery(
                new[] { "needle" }, matchMode: EmailStoreContentMatchMode.AnyTerm,
                maxItemsScanned: 1, maxResults: 10, resumeFrom: checkpoint)));
            Assert.Throws<ArgumentException>(() => changed.SearchPage(new EmailStoreTableQuery(
                continuationToken: tableCheckpoint, pageSize: 1, maxItemsScanned: 10)));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SearchesRejectSameLengthSourceMutationBeforePublishingResultsOrCheckpoints(bool tableSearch) {
        byte[] message = System.Text.Encoding.ASCII.GetBytes(
            "From sender@example.test Sat Jan 01 00:00:00 2022\n"
            + "From: a@example.test\nTo: b@example.test\nSubject: searchable needle\n\nbody x\n");
        using var source = new MutatingAfterFullReadStream(message);
        using EmailStoreSession session = EmailStoreSession.Open(source, "mailbox.mbox");
        source.Arm();

        // The content search checks the messages it reads as well as its checkpoint.
        Exception exception = tableSearch
            ? Assert.Throws<InvalidOperationException>(() => session.SearchPage(
                new EmailStoreTableQuery(pageSize: 1, maxItemsScanned: 10)))
            : Assert.Throws<InvalidDataException>(() => session.SearchContent(
                new EmailStoreContentQuery(new[] { "needle" },
                    fields: EmailStoreContentSearchFields.Subject,
                    maxItemsScanned: 10, maxResults: 1)));

        Assert.Contains("source changed", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    private static string CreateCorpus() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-content-search-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        File.WriteAllText(Path.Combine(root, "01.eml"),
            "From: first@example.test\r\nTo: recipient@example.test\r\n" +
            "Subject: First\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n" +
            "common needle in the first body\r\n");
        File.WriteAllText(Path.Combine(root, "02.eml"),
            "From: second@example.test\r\nSubject: Second\r\n" +
            "Content-Type: text/html; charset=utf-8\r\n\r\n" +
            "<style>.common-needle { color: red; }</style>" +
            "<script>hidden script target</script><p>common needle and visible target &amp; more</p>\r\n");
        File.WriteAllText(Path.Combine(root, "03.eml"),
            "From: third@example.test\r\nSubject: Third\r\n" +
            "Content-Type: text/plain; charset=utf-8\r\n\r\n" +
            "common needle in the third body\r\n");
        RtfDocument rtf = RtfDocument.Create();
        rtf.AddParagraph("Unicode snowman ☃ searchable RTF body");
        var rtfMessage = EmailDocument.Create().Subject("Fourth");
        rtfMessage.Body.Rtf = rtf.ToRtf();
        File.WriteAllBytes(Path.Combine(root, "04.eml"),
            new EmailDocumentWriter().ToBytes(rtfMessage, EmailFileFormat.Eml));
        return root;
    }

    private sealed class CaptureProgress : IProgress<EmailStoreContentSearchProgress> {
        internal EmailStoreContentSearchProgress? Last { get; private set; }
        public void Report(EmailStoreContentSearchProgress value) => Last = value;
    }

    private sealed class MutatingAfterFullReadStream : MemoryStream {
        private bool _armed;
        private bool _mutated;

        internal MutatingAfterFullReadStream(byte[] bytes)
            : base(bytes, 0, bytes.Length, writable: true, publiclyVisible: true) { }

        internal void Arm() => _armed = true;

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (_armed && !_mutated && read > 0 && Position == Length) {
                byte[] content = GetBuffer();
                int index = checked((int)Length - 2);
                content[index] = content[index] == (byte)'x' ? (byte)'y' : (byte)'x';
                _mutated = true;
            }
            return read;
        }
    }
}
