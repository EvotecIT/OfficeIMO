namespace OfficeIMO.Email.AddressBook.Tests;

public sealed class OfflineAddressBookSearchTests {
    [Fact]
    public void QuerySignatureDistinguishesTermsContainingLegacyDelimiter() {
        var singleTerm = new OfflineAddressBookSearchQuery { Terms = { "alpha\u001fbeta" } };
        var separateTerms = new OfflineAddressBookSearchQuery { Terms = { "alpha", "beta" } };

        Assert.NotEqual(singleTerm.Validated().Signature, separateTerms.Validated().Signature);
    }

    [Fact]
    public void CheckpointSavedBefore41IsRefusedWithTheReason() {
        // Written by 4.0 for the first of two entries in address list "list".
        using var saved = new MemoryStream();
        using (var writer = new BinaryWriter(saved, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(0x4241494F); writer.Write((byte)1);
            foreach (string text in new[] { "list" }) { writer.Write(text.Length); writer.Write(Encoding.UTF8.GetBytes(text)); }
            writer.Write(0); writer.Write(1L); writer.Write(64L);
            foreach (char digit in "ab") { writer.Write(64); writer.Write(Encoding.UTF8.GetBytes(new string(digit, 64))); }
        }
        string value = Convert.ToBase64String(saved.ToArray()).TrimEnd('=').Replace('+', '-').Replace('/', '_');

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() => OfflineAddressBookSearchCheckpoint.Parse(value));

        Assert.Contains("before 4.1", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void FindsNamesAcrossIrregularWhitespace() {
        var fixture = new OabV4Fixture();
        fixture.AddPerson("Rosa \t  Weiss\n", "rosa@example.test", "rosa", "Rosa", "Weiss", "Sales");
        using var stream = new MemoryStream(fixture.Build(), writable: false);
        using OfflineAddressBook session = OfflineAddressBook.Open(stream, "synthetic.oab");

        OfflineAddressBookSearchReport report = session.Search(new OfflineAddressBookSearchQuery {
            Terms = { "rosa weiss" }, Fields = OfflineAddressBookSearchFields.Names
        });

        Assert.Equal("Rosa Weiss", Assert.Single(report.Results).Snippet);
    }

    [Fact]
    public void SearchesSemanticFieldsAndReturnsBoundedSummaries() {
        using (var stream = new MemoryStream(new OabV4Fixture().Build(), writable: false))
        using (OfflineAddressBook session = OfflineAddressBook.Open(stream, "synthetic.oab")) {
            var query = new OfflineAddressBookSearchQuery { Terms = { "Grace", "Engineering" }, Fields = OfflineAddressBookSearchFields.Names | OfflineAddressBookSearchFields.Organization };

            OfflineAddressBookSearchReport report = session.Search(query);

            OfflineAddressBookSearchResult result = Assert.Single(report.Results);
            Assert.Equal("Grace Hopper", result.Summary.DisplayName);
            Assert.Equal(
                OfflineAddressBookSearchFields.Names | OfflineAddressBookSearchFields.Organization,
                result.MatchedFields);
            Assert.Contains("Grace", result.Snippet, StringComparison.OrdinalIgnoreCase);
            Assert.True(report.IsComplete);
            Assert.Equal(3, report.EntriesScanned);
        }
    }

    [Fact]
    public void ResumesAtExactRecordOffsetsWithoutDuplicatingMatches() {
        using (var stream = new MemoryStream(new OabV4Fixture().Build(), writable: false))
        using (OfflineAddressBook session = OfflineAddressBook.Open(stream, "synthetic.oab")) {
            var names = new List<string>();
            OfflineAddressBookSearchCheckpoint? checkpoint = null;
            do {
                var query = new OfflineAddressBookSearchQuery { Terms = { "example" }, MatchMode = EmailSearchMatchMode.AnyTerm, MaxEntriesScanned = 1, MaxResults = 1, ContinueFrom = checkpoint };
                OfflineAddressBookSearchReport report = session.Search(query);
                names.AddRange(report.Results.Select(result => result.Summary.DisplayName!));
                checkpoint = report.NextCheckpoint;
            } while (checkpoint != null);

            Assert.Equal(new[] { "Ada Lovelace", "Grace Hopper", "All Example" }, names);
        }
    }

    [Fact]
    public void ResumesCheckpointsAcrossSessionsForTheSameSource() {
        byte[] oab = new OabV4Fixture().Build();
        using (var firstStream = new MemoryStream(oab, writable: false))
        using (var secondStream = new MemoryStream(oab, writable: false))
        using (OfflineAddressBook first = OfflineAddressBook.Open(firstStream, "synthetic.oab"))
        using (OfflineAddressBook second = OfflineAddressBook.Open(secondStream, "synthetic.oab")) {
            OfflineAddressBookSearchReport firstPage = first.Search(new OfflineAddressBookSearchQuery { Terms = { "example" }, MaxEntriesScanned = 1 });
            Assert.NotNull(firstPage.NextCheckpoint);
            var resumed = new OfflineAddressBookSearchQuery { Terms = { "example" }, MaxEntriesScanned = 1, ContinueFrom = firstPage.NextCheckpoint };

            OfflineAddressBookSearchReport secondPage = second.Search(resumed);
            Assert.NotEmpty(secondPage.Results);
        }
    }

    [Fact]
    public void AppliesObjectFilterProgressAndCancellation() {
        using (var stream = new MemoryStream(new OabV4Fixture().Build(), writable: false))
        using (OfflineAddressBook session = OfflineAddressBook.Open(stream, "synthetic.oab")) {
            var progress = new CapturingProgress();
            var query = new OfflineAddressBookSearchQuery { Terms = { "example" }, ObjectType = OfflineAddressBookObjectType.DistributionList };

            OfflineAddressBookSearchReport report = session.Search(query, progress);

            Assert.Single(report.Results);
            Assert.True(report.Results[0].Summary.IsDistributionList);
            Assert.Equal(3, progress.Reports.Last().CompletedCount);

            using (var source = new CancellationTokenSource()) {
                source.Cancel();
                Assert.Throws<OperationCanceledException>(() => {
                    session.Search(query, cancellationToken: source.Token);
                });
            }
        }
    }

    [Fact]
    public void SearchRejectsSameLengthSourceMutationBeforePublishingCheckpoint() {
        using var stream = new MutatingAfterFullReadStream(new OabV4Fixture().Build());
        using OfflineAddressBook session = OfflineAddressBook.Open(stream, "synthetic.oab");
        stream.Arm();

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            session.Search(new OfflineAddressBookSearchQuery { Terms = { "example" }, MaxEntriesScanned = 1, MaxResults = 1 }));

        Assert.Contains("source changed", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    private sealed class CapturingProgress : IProgress<OfficeProgress> {
        internal List<OfficeProgress> Reports { get; } =
            new List<OfficeProgress>();

        public void Report(OfficeProgress value) => Reports.Add(value);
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
                int index = checked((int)Length - 1);
                content[index] ^= 1;
                _mutated = true;
            }
            return read;
        }
    }
}
