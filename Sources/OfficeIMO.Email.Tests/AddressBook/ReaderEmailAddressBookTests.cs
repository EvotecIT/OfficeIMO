using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;

namespace OfficeIMO.Email.AddressBook.Tests;

public sealed class ReaderEmailAddressBookTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ItemReaderEnforcesAggregateChunkBudgets(bool hashes) {
        using var source = new MemoryStream(new OabV4Fixture().Build(), writable: false);
        using var iterator = EmailAddressBookEntryReader.Read(source, "bounded.oab",
            new ReaderOptions { ComputeHashes = hashes, ResourceLimits = new ReaderResourceLimits { MaxChunks = 1 } }).GetEnumerator();
        Assert.True(iterator.MoveNext());
        Assert.Throws<OfficeLimitExceededException>(() => iterator.MoveNext());
    }

    [Fact]
    public void ItemReaderProjectsOneBoundedTypedChunkPerEntry() {
        using (var stream = new MemoryStream(new OabV4Fixture().Build(), writable: false)) {
            ReaderEmailAddressBookEntryResult[] results = EmailAddressBookEntryReader.Read(
                stream,
                "synthetic.oab",
                new ReaderOptions { ComputeHashes = true },
                new ReaderEmailAddressBookOptions { MaxEntries = 2 }).ToArray();

            Assert.Equal(2, results.Length);
            Assert.All(results, result => Assert.True(result.Succeeded));
            ReaderChunk chunk = Assert.Single(results[0].Chunks);
            Assert.Equal(ReaderInputKind.Email, chunk.Kind);
            Assert.Equal("oab:0000:0000000000", chunk.Id);
            Assert.Contains("Ada Lovelace", chunk.Text, StringComparison.Ordinal);
            Assert.Contains("ada@example.test", chunk.Markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("Binary", chunk.Text, StringComparison.OrdinalIgnoreCase);
            Assert.False(string.IsNullOrWhiteSpace(chunk.ChunkHash));
        }
    }

    [Fact]
    public void SeekableItemReaderDoesNotSnapshotLogicallyHugeOabStreams() {
        byte[] oab = new OabV4Fixture().Build();
        const long reportedLength = 32L * 1024 * 1024 * 1024;
        using var stream = new OfflineAddressBookSessionTests
            .ReportedLengthStream(oab, reportedLength);

        ReaderEmailAddressBookEntryResult result = Assert.Single(
            EmailAddressBookEntryReader.Read(stream, "huge.oab",
                addressBookOptions: new ReaderEmailAddressBookOptions {
                    MaxEntries = 1
                }));

        Assert.True(result.Succeeded);
        Assert.Equal("Ada Lovelace", result.Summary!.DisplayName);
        Assert.True(stream.BytesRead < oab.Length * 2L);
        Assert.True(stream.MaximumReadRequest < 1024 * 1024);
    }

    [Fact]
    public void SeekableItemReaderParsesFromStartAndRestoresCallerPosition() {
        byte[] oab = new OabV4Fixture().Build();
        using var stream = new MemoryStream(oab, writable: false);
        stream.Position = 17;

        ReaderEmailAddressBookEntryResult result = Assert.Single(
            EmailAddressBookEntryReader.Read(stream, "positioned.oab",
                addressBookOptions: new ReaderEmailAddressBookOptions {
                    MaxEntries = 1
                }));

        Assert.True(result.Succeeded);
        Assert.Equal("Ada Lovelace", result.Summary!.DisplayName);
        Assert.Equal(17, stream.Position);
    }

    [Fact]
    public void StreamSourceHashAndLengthCoverTheWholeFileFromAnyCallerPosition() {
        byte[] oab = new OabV4Fixture().Build();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddEmailAddressBookHandler(new ReaderEmailAddressBookOptions { ComputeSourceHash = true })
            .Build();
        using var stream = new MemoryStream(oab, writable: false);
        stream.Position = 17;

        OfficeDocumentReadResult result = reader.ReadDocument(stream, "positioned.oab");

        using var sha256 = System.Security.Cryptography.SHA256.Create();
        string expected = BitConverter.ToString(sha256.ComputeHash(oab)).Replace("-", string.Empty).ToLowerInvariant();
        Assert.Equal(expected, result.Source.SourceHash);
        Assert.Equal(oab.Length, result.Source.Length);
        Assert.Equal(17, stream.Position);
    }

    [Fact]
    public void MembershipValuesAreExplicitlyOptIn() {
        byte[] oab = new OabV4Fixture().Build();
        var query = new OfflineAddressBookSearchQuery { Terms = { "All Example" }, Fields = OfflineAddressBookSearchFields.Names, ObjectType = OfflineAddressBookObjectType.DistributionList };

        using (var stream = new MemoryStream(oab, writable: false)) {
            ReaderChunk chunk = Assert.Single(Assert.Single(EmailAddressBookEntryReader.Read(
                stream,
                "synthetic.oab",
                addressBookOptions: new ReaderEmailAddressBookOptions { Query = query })).Chunks);
            Assert.Contains("Distribution-list member count: 2", chunk.Text, StringComparison.Ordinal);
            Assert.DoesNotContain("cn=ada", chunk.Text, StringComparison.Ordinal);
        }

        using (var stream = new MemoryStream(oab, writable: false)) {
            ReaderChunk chunk = Assert.Single(Assert.Single(EmailAddressBookEntryReader.Read(
                stream,
                "synthetic.oab",
                addressBookOptions: new ReaderEmailAddressBookOptions {
                    Query = query,
                    IncludeMembershipValues = true
                })).Chunks);
            Assert.Contains("cn=ada", chunk.Text, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void RegisteredHandlerProvidesChunksAndNativeDocumentEnvelope() {
        byte[] oab = new OabV4Fixture().Build();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddEmailAddressBookHandler(new ReaderEmailAddressBookOptions { MaxEntries = 1 })
            .Build();
        ReaderHandlerCapability capability = Assert.Single(reader.Capabilities, item =>
            item.Id == OfficeDocumentReaderBuilderEmailAddressBookExtensions.HandlerId);
        Assert.Equal(new[] { ".oab" }, capability.Extensions);
        Assert.True(capability.SupportsDocumentPath);
        Assert.True(capability.SupportsDocumentStream);

        using (var stream = new MemoryStream(oab, writable: false)) {
            OfficeDocumentReadResult result = reader.ReadDocument(
                stream, "synthetic.oab", new ReaderOptions { ComputeHashes = true });

            Assert.Equal(ReaderInputKind.Email, result.Kind);
            Assert.Single(result.Chunks);
            Assert.Contains(OfficeDocumentReaderBuilderEmailAddressBookExtensions.HandlerId,
                result.CapabilitiesUsed);
            Assert.Contains(result.Metadata, item =>
                item.Name == "ProjectedEntryCount" && item.Value == "1");
            Assert.Null(result.Source.SourceHash);
            Assert.False(string.IsNullOrWhiteSpace(result.Chunks[0].ChunkHash));
            Assert.Equal(0, stream.Position);
        }
    }
}
