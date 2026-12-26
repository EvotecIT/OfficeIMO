using OfficeIMO.Email;
using OfficeIMO.Rtf;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreContentSearchTests {
    [Fact]
    public void IndividualMatchCheckpointResumesWithoutLosingTheRestOfTheBatch() {
        string root = CreateCorpus();
        try {
            using var session = EmailStore.Open(root);
            var first = session.Search(new EmailStoreQuery { Terms = { "common needle" }, MaxResults = 10, Resumable = true });
            Assert.True(first.Results.Count > 1);
            var resume = EmailStoreSearchCheckpoint.Parse(first.Results[0].ResumeAfter!.Value);
            var remaining = session.Search(new EmailStoreQuery { Terms = { "common needle" }, MaxResults = 10, ContinueFrom = resume });
            Assert.Equal(first.Results.Skip(1).Select(match => match.Reference.Id.Value), remaining.Results.Select(match => match.Reference.Id.Value));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void MetadataSearchReportDistinguishesScanAndResultBoundsFromExhaustion() {
        string root = CreateCorpus();
        try {
            using var session = EmailStore.Open(root);
            var scan = session.Search(new EmailStoreQuery { SubjectContains = "Fourth", MaxItemsScanned = 1 });
            Assert.Empty(scan.Results);
            Assert.Equal(1, scan.ItemsScanned);
            Assert.True(scan.StoppedAtItemLimit);
            Assert.False(scan.IsComplete);
            var result = session.Search(new EmailStoreQuery { MaxResults = 1 });
            Assert.Single(result.Results);
            Assert.True(result.StoppedAtResultLimit);
            var complete = session.Search(new EmailStoreQuery { MaxItemsScanned = 4 });
            Assert.True(complete.IsComplete);
            Assert.Equal(session.Search(new EmailStoreQuery()).Results.Select(hit => hit.Reference.Id.Value), complete.Results.Select(hit => hit.Reference.Id.Value));
        } finally { Directory.Delete(root, recursive: true); }
    }
    [Fact]
    public void SearchesSemanticHtmlAndReportsMatchedFieldAndSnippet() {
        string root = CreateCorpus();
        try {
            using EmailStore session = EmailStore.Open(root);
            var progress = new CaptureProgress();
            EmailStoreItem htmlItem = session.EnumerateItems()
                .Select(reference => session.ReadItem(reference))
                .Single(item => item.Document.Subject == "Second");
            Assert.Contains("visible target", htmlItem.Document.Body.Html!, StringComparison.OrdinalIgnoreCase);

            EmailStoreSearchReport report = session.Search(
                new EmailStoreQuery { Terms = { "visible target", "more" }, TextFields = EmailStoreTextFields.HtmlBody, MaxItemsScanned = 10, MaxResults = 10 },
                progress);

            EmailStoreSearchResult result = Assert.Single(report.Results);
            Assert.Equal(EmailStoreTextFields.HtmlBody, result.MatchedFields);
            Assert.Contains("visible target", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("& more", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<p>", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("hidden script target", result.Snippet!, StringComparison.OrdinalIgnoreCase);
            Assert.True(report.IsComplete);
            Assert.Equal(4, report.ItemsScanned);
            Assert.Equal(4, progress.Last!.CompletedCount);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ResumesWithoutRepeatingProcessedItems() {
        string root = CreateCorpus();
        try {
            using EmailStore session = EmailStore.Open(root);
            var firstQuery = new EmailStoreQuery { Resumable = true, Terms = { "common needle" }, TextFields = EmailStoreTextFields.TextBody | EmailStoreTextFields.HtmlBody, MatchMode = EmailSearchMatchMode.AnyTerm, MaxItemsScanned = 1, MaxResults = 10 };

            EmailStoreSearchReport first = session.Search(firstQuery);
            EmailStoreSearchReport second = session.Search(new EmailStoreQuery { Terms = { "common needle" }, TextFields = EmailStoreTextFields.TextBody | EmailStoreTextFields.HtmlBody, MatchMode = EmailSearchMatchMode.AnyTerm, MaxItemsScanned = 1, MaxResults = 10, ContinueFrom = first.NextCheckpoint });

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
        using var stream = new MemoryStream();
        using EmailStore session = EmailStore.Open(stream, "empty.mbox");
        Assert.Throws<ArgumentException>(() => session.Search(new EmailStoreQuery { Terms = { " " } }));
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailStoreQuery { Terms = { "value" }, MaxItemsScanned = 0 });
        Assert.Throws<ArgumentException>(() => session.Search(new EmailStoreQuery { Terms = { "value" }, TextFields = EmailStoreTextFields.None }));
        Assert.Throws<InvalidDataException>(() => EmailStoreSearchCheckpoint.Parse("invalid"));
    }

    [Fact]
    public void RejectsContentSearchCheckpointOffsetOutsideEnumerationRange() {
        EmailStoreSearchCheckpoint checkpoint = EmailStoreSearchCheckpoint.AfterItem(
            new EmailStoreSearchPlan(new EmailStoreQuery()), 0, new string('a', 64));
        string normalized = checkpoint.Value.Replace('-', '+').Replace('_', '/');
        if (normalized.Length % 4 == 2) normalized += "==";
        else if (normalized.Length % 4 == 3) normalized += "=";
        byte[] payload = Convert.FromBase64String(normalized);
        Array.Copy(BitConverter.GetBytes((long)int.MaxValue + 1), 0, payload, 5, sizeof(long));
        string invalid = Convert.ToBase64String(payload).TrimEnd('=').Replace('+', '-').Replace('/', '_');

        Assert.Throws<InvalidDataException>(() => EmailStoreSearchCheckpoint.Parse(invalid));
        Assert.Throws<ArgumentOutOfRangeException>(() => EmailStoreSearchCheckpoint.AfterItem(
            new EmailStoreSearchPlan(new EmailStoreQuery()), (long)int.MaxValue + 1, new string('a', 64)));
    }

    [Fact]
    public void QuerySignatureUsesUnambiguousFieldBoundaries() {
        var first = new EmailStoreQuery { Terms = { "needle" }, SubjectContains = "a|b", SenderContains = "c" };
        var second = new EmailStoreQuery { Terms = { "needle" }, SubjectContains = "a", SenderContains = "b|c" };

        Assert.NotEqual(new EmailStoreSearchPlan(first).Signature, new EmailStoreSearchPlan(second).Signature);
    }

    [Theory]
    [InlineData(0x314D494F, 2)]
    [InlineData(0x4353494F, 1)]
    public void CheckpointSavedBefore41IsRefusedWithTheReason(int format, byte version) {
        string value = Convert.ToBase64String(BitConverter.GetBytes(format).Concat(new[] { version }).Concat(new byte[90]).ToArray())
            .TrimEnd('=').Replace('+', '-').Replace('/', '_');

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() => EmailStoreSearchCheckpoint.Parse(value));

        Assert.Contains("before 4.1", exception.Message, StringComparison.Ordinal);
        Assert.False(EmailStoreSearchCheckpoint.TryParse(value, out _));
    }

    [Fact]
    public void SearchWithoutTermsOrSortContinuesInStoreOrder() {
        string root = CreateCorpus();
        try {
            using EmailStore session = EmailStore.Open(root);
            var query = new EmailStoreQuery { MaxResults = 3, Resumable = true };
            EmailStoreSearchReport first = session.Search(query);
            query.ContinueFrom = EmailStoreSearchCheckpoint.Parse(first.NextCheckpoint!.Value);
            EmailStoreSearchReport second = session.Search(query);

            Assert.Equal(new[] { "First", "Second", "Third", "Fourth" },
                first.Results.Concat(second.Results).Select(match => match.Summary.Subject));
            Assert.True(second.IsComplete);
            Assert.Null(second.NextCheckpoint);

            // A checkpoint costs a complete read of the source, so a query has to ask for it.
            EmailStoreSearchReport page = session.Search(new EmailStoreQuery { MaxResults = 3 });
            Assert.Null(page.NextCheckpoint);
            Assert.False(page.IsComplete);
            Assert.Equal("EMAIL_STORE_SEARCH_NOT_RESUMABLE", Assert.Single(page.Diagnostics).Code);
            Assert.Empty(session.Search(new EmailStoreQuery { MaxResults = 4 }).Diagnostics);
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void TextMatchesAreSortedAndPaged() {
        string root = CreateCorpus();
        try {
            using EmailStore session = EmailStore.Open(root);
            var query = new EmailStoreQuery {
                Terms = { "needle" }, Sort = { new EmailStoreSort(EmailStoreFields.Subject, descending: true) }, MaxResults = 2, Resumable = true
            };
            EmailStoreSearchReport first = session.Search(query);
            query.ContinueFrom = first.NextCheckpoint;
            EmailStoreSearchReport second = session.Search(query);

            Assert.Equal(new[] { "Third", "Second", "First" },
                first.Results.Concat(second.Results).Select(match => match.Summary.Subject));
            Assert.Equal(3, first.TotalMatches);
            Assert.Contains("needle", second.Results[0].Snippet!, StringComparison.Ordinal);
            Assert.True(second.IsComplete);
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void StreamedMatchesCarryTextMatchesAndRejectASortOrder() {
        string root = CreateCorpus();
        try {
            using EmailStore session = EmailStore.Open(root);
            EmailStoreSearchResult match = Assert.Single(session.EnumerateMatches(new EmailStoreQuery { Terms = { "third body" } }));
            Assert.Equal(EmailStoreTextFields.TextBody, match.MatchedFields);
            Assert.Throws<ArgumentException>(() => session.EnumerateMatches(
                new EmailStoreQuery { Sort = { new EmailStoreSort(EmailStoreFields.Subject) } }));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void SearchesSemanticRtfTextInsteadOfControlSource() {
        string root = CreateCorpus();
        try {
            using EmailStore session = EmailStore.Open(root);

            EmailStoreSearchReport report = session.Search(
                new EmailStoreQuery { Terms = { "Unicode snowman ☃" }, TextFields = EmailStoreTextFields.RtfBody, MaxItemsScanned = 10, MaxResults = 10 });

            EmailStoreSearchResult result = Assert.Single(report.Results);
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
            EmailStoreSearchCheckpoint checkpoint;
            EmailStoreSearchCheckpoint sortedCheckpoint;
            using (EmailStore first = EmailStore.Open(root)) {
                EmailStoreSearchReport page = first.Search(new EmailStoreQuery { Resumable = true, Terms = { "needle" }, MatchMode = EmailSearchMatchMode.AnyTerm, MaxItemsScanned = 1, MaxResults = 10 });
                checkpoint = EmailStoreSearchCheckpoint.Parse(Assert.IsType<EmailStoreSearchCheckpoint>(page.NextCheckpoint).Value);
                sortedCheckpoint = EmailStoreSearchCheckpoint.Parse(Assert.IsType<EmailStoreSearchCheckpoint>(
                    first.Search(new EmailStoreQuery { Resumable = true, Sort = { new EmailStoreSort(EmailStoreFields.Subject) }, MaxResults = 1, MaxItemsScanned = 10 }).NextCheckpoint).Value);
            }

            using (EmailStore reopened = EmailStore.Open(root)) {
                EmailStoreSearchReport resumed = reopened.Search(new EmailStoreQuery { Terms = { "needle" }, MatchMode = EmailSearchMatchMode.AnyTerm, MaxItemsScanned = 1, MaxResults = 10, ContinueFrom = checkpoint });
                Assert.NotEmpty(resumed.Results);
                EmailStoreSearchReport sortedPage = reopened.Search(new EmailStoreQuery { Sort = { new EmailStoreSort(EmailStoreFields.Subject) }, ContinueFrom = sortedCheckpoint, MaxResults = 1, MaxItemsScanned = 10 });
                Assert.Single(sortedPage.Results);
                Assert.Throws<ArgumentException>(() => reopened.Search(new EmailStoreQuery { Terms = { "different" }, MatchMode = EmailSearchMatchMode.AnyTerm, MaxItemsScanned = 1, MaxResults = 10, ContinueFrom = checkpoint }));
            }

            File.AppendAllText(Directory.GetFiles(root, "*.eml", SearchOption.AllDirectories).First(), "\r\nchanged");
            using EmailStore changed = EmailStore.Open(root);
            Assert.Throws<ArgumentException>(() => changed.Search(new EmailStoreQuery { Terms = { "needle" }, MatchMode = EmailSearchMatchMode.AnyTerm, MaxItemsScanned = 1, MaxResults = 10, ContinueFrom = checkpoint }));
            Assert.Throws<ArgumentException>(() => changed.Search(new EmailStoreQuery { Sort = { new EmailStoreSort(EmailStoreFields.Subject) }, ContinueFrom = sortedCheckpoint, MaxResults = 1, MaxItemsScanned = 10 }));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SearchesRejectSameLengthSourceMutationBeforePublishingResultsOrCheckpoints(bool sortedSearch) {
        byte[] message = System.Text.Encoding.ASCII.GetBytes(
            "From sender@example.test Sat Jan 01 00:00:00 2022\n"
            + "From: a@example.test\nTo: b@example.test\nSubject: searchable needle\n\nbody x\n");
        using var source = new MutatingAfterFullReadStream(message);
        using EmailStore session = EmailStore.Open(source, "mailbox.mbox");
        source.Arm();

        // The content search checks the messages it reads as well as its checkpoint.
        Exception exception = sortedSearch
            ? Assert.Throws<InvalidOperationException>(() => session.Search(
                new EmailStoreQuery { Sort = { new EmailStoreSort(EmailStoreFields.Subject) }, MaxResults = 1, MaxItemsScanned = 10, Resumable = true }))
            : Assert.Throws<InvalidDataException>(() => session.Search(
                new EmailStoreQuery { Terms = { "needle" }, TextFields = EmailStoreTextFields.Subject, MaxItemsScanned = 10, MaxResults = 1 }));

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

    private sealed class CaptureProgress : IProgress<OfficeProgress> {
        internal OfficeProgress? Last { get; private set; }
        public void Report(OfficeProgress value) => Last = value;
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
