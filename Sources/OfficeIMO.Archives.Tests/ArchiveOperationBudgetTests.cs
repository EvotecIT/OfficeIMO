namespace OfficeIMO.Archives.Tests {

    public sealed class ArchiveOperationBudgetTests {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CabinetExtractionRejectsTheEntireSelectionBeforeDecoding(bool msi) {
            byte[] bytes = msi ? ArchiveFixtures.Msi() : ArchiveFixtures.StoredCab(("a", new byte[3]), ("b", new byte[3]));
            var budget = new ArchiveOperationBudget(new() { MaxSelectedBytes = 4 });
            using var fixture = new ArchiveFixtures();
            var error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Extract(
                fixture.Package(bytes), fixture.Destination, new() { OperationBudget = budget }));
            Assert.Equal("Operation.MaxSelectedBytes", error.LimitName);
            Assert.Equal(0, budget.Usage.SelectedBytes);
            Assert.Equal(0, budget.Usage.ExpandedBytes);
            Assert.Equal(0, budget.Usage.DecompressionWorkBytes);
            Assert.False(Directory.Exists(fixture.Destination));
            Assert.Empty(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
        }

        [Theory]
        [InlineData("MaxSelectedBytes")]
        [InlineData("MaxExpandedBytes")]
        [InlineData("MaxDecompressionWorkBytes")]
        public void RawMsiReadRefusalDoesNotChargeAnyReadCounterOrPreventASmallerRead(string limit) {
            byte[] bytes = ArchiveFixtures.Msi();
            using var inventory = ArchiveReader.Open(new MemoryStream(bytes));
            var large = inventory.StorageStreams.Single(stream => stream.RawName == MsiPackageReader.EncodeStreamName("payload.cab", false));
            var small = inventory.StorageStreams.Where(stream => stream.Length > 0 && stream.Length < large.Length)
                .OrderBy(stream => stream.Length).First();
            var limits = new ArchiveOperationLimits();
            if (limit == "MaxSelectedBytes") limits.MaxSelectedBytes = large.Length - 1;
            if (limit == "MaxExpandedBytes") limits.MaxExpandedBytes = large.Length - 1;
            if (limit == "MaxDecompressionWorkBytes") limits.MaxDecompressionWorkBytes = large.Length - 1;
            var budget = new ArchiveOperationBudget(limits);
            using var inspection = ArchiveReader.Open(new MemoryStream(bytes),
                new() { OperationBudget = budget, MaxExpandedBytes = large.Length });
            for (int attempt = 0; attempt < 2; attempt++) {
                var error = Assert.Throws<OfficeLimitExceededException>(() => inspection.OpenStorageStream(large.Ordinal));
                Assert.Equal("Operation." + limit, error.LimitName);
                Assert.Equal(0, inspection.ReadBytes);
                Assert.Equal(0, budget.Usage.SelectedBytes);
                Assert.Equal(0, budget.Usage.ExpandedBytes);
                Assert.Equal(0, budget.Usage.DecompressionWorkBytes);
            }
            using var payload = inspection.OpenStorageStream(small.Ordinal);
            Assert.Equal(small.Length, payload.Length);
            Assert.Equal(small.Length, inspection.ReadBytes);
            Assert.Equal(small.Length, budget.Usage.SelectedBytes);
            Assert.Equal(small.Length, budget.Usage.ExpandedBytes);
            Assert.Equal(small.Length, budget.Usage.DecompressionWorkBytes);
        }

        [Fact]
        public void GroupedZipAdmissionRefusesTheWholeSelectionBeforeAnyPayloadDecode() {
            var budget = new ArchiveOperationBudget(new() { MaxSelectedBytes = 4 });
            using var inspection = ArchiveReader.Open(new MemoryStream(ArchiveZipInspectionTests.Zip(("a", "abc"), ("b", "def"))),
                new() { OperationBudget = budget });
            Assert.Throws<OfficeLimitExceededException>(() => inspection.ReadMembers(new[] { 0, 1 }, 6));
            Assert.Equal(0, inspection.ReadBytes);
            Assert.Equal(0, budget.Usage.SelectedBytes);
            Assert.Equal(0, budget.Usage.ExpandedBytes);
        }
        [Fact]
        public void InputAndEntryAdmissionAreCumulativeAcrossMixedContainersAndDepth() {
            byte[] zip = ArchiveZipInspectionTests.Zip(("a.txt", "abc"));
            byte[] cab = ArchiveFixtures.StoredCab("b.txt", Encoding.UTF8.GetBytes("def"));
            var budget = new ArchiveOperationBudget(new() { MaxInputBytes = zip.Length + cab.Length, MaxEntryCount = 2, MaxDepth = 1 });
            using var first = ArchiveReader.Open(new MemoryStream(zip), new() { OperationBudget = budget });
            using var second = ArchiveReader.Open(new MemoryStream(cab), new() { OperationBudget = budget.CreateNested() });
            Assert.Equal(zip.Length + cab.Length, budget.Usage.InputBytes);
            Assert.Equal(2, budget.Usage.EntryCount);
            Assert.Equal(1, budget.Usage.MaxDepth);
            var error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(new MemoryStream(zip),
                new() { OperationBudget = budget.CreateNested().CreateNested() }));
            Assert.Equal("Operation.MaxDepth", error.LimitName);
            Assert.Equal(1, error.Limit);
            Assert.Equal(2, budget.Usage.EntryCount);
        }

        [Fact]
        public void SolidCabinetGapsAndUnselectedMembersConsumeTheSharedExpansionBudget() {
            byte[] cab = ArchiveFixtures.StoredCab(("one", new byte[3]), ("two", new byte[5]));
            var budget = new ArchiveOperationBudget(new() { MaxExpandedBytes = 8 });
            using var inspection = ArchiveReader.Open(new MemoryStream(cab), new() { OperationBudget = budget });
            using var selected = inspection.ReadMembers(new[] { 0 }, 3);
            Assert.Equal(8, budget.Usage.ExpandedBytes);
            Assert.Equal(3, budget.Usage.SelectedBytes);
            Assert.Equal(32768, budget.Usage.DecompressionWorkBytes);
            Assert.Throws<OfficeLimitExceededException>(() => inspection.OpenRead(1));
            Assert.Equal(8, budget.Usage.ExpandedBytes);
        }

        [Fact]
        public void FailedZipReadsKeepTheirChargesAndVerificationDoesNotSwallowQuotas() {
            byte[] zip = ArchiveZipInspectionTests.Zip(("bad", "abc"));
            zip[ArchiveZipInspectionTests.Payload(zip)] ^= 1;
            var budget = new ArchiveOperationBudget(new() { MaxExpandedBytes = 3 });
            using var inspection = ArchiveReader.Open(new MemoryStream(zip), new() { OperationBudget = budget });
            Assert.Equal(ArchiveVerificationStatus.Invalid, Assert.Single(inspection.Verify().Members).Status);
            Assert.Equal(3, budget.Usage.ExpandedBytes);
            Assert.Throws<OfficeLimitExceededException>(() => inspection.Verify());
            Assert.Equal(3, budget.Usage.ExpandedBytes);
        }

        /// <summary>A stream that fails after most of it was decoded counts that work, whoever reads it next.</summary>
        [Theory]
        [InlineData("gzip", "damaged")]
        [InlineData("gzip", "work")]
        [InlineData("gzip", "output")]
        [InlineData("lz4", "damaged")]
        [InlineData("lz4", "work")]
        [InlineData("bzip2", "damaged")]
        [InlineData("bzip2", "work")]
        public void ARefusedStreamCountsWhatItDecoded(string format, string cause) {
            // Zeros compress well, so the compressed size alone would say little about the work.
            var content = new byte[1_000_000];
            for (int index = 0; index < 1_000; index++) content[index * 1_000] = (byte)index;
            using var packed = new MemoryStream();
            ArchiveCodec.Compress(new MemoryStream(content), packed, format switch {
                "gzip" => ArchiveCompression.GZip, "lz4" => ArchiveCompression.Lz4, _ => ArchiveCompression.BZip2
            });
            byte[] bytes = packed.ToArray();
            // The end of the compressed data is cut off.
            if (cause == "damaged") Array.Resize(ref bytes, bytes.Length - 30);
            foreach (bool single in new[] { false, true }) {
                var budget = new ArchiveOperationBudget();
                var options = new ArchiveReaderOptions { OperationBudget = budget };
                var decompression = new ArchiveDecompressionOptions { OperationBudget = budget };
                if (cause == "work") options.MaxDecompressionWorkBytes = decompression.MaxDecompressionWorkBytes = 200_000;
                if (cause == "output") options.MaxExpandedBytes = decompression.MaxExpandedBytes = 900_000;
                long previous = 0;
                for (int round = 0; round < 3; round++) {
                    Exception error = Assert.ThrowsAny<Exception>(() => {
                        if (single) ArchiveCodec.Decompress(new MemoryStream(bytes), new MemoryStream(), decompression);
                        else ArchiveReader.Open(new MemoryStream(bytes), options).Dispose();
                    });
                    Assert.IsType(cause == "damaged" ? typeof(OfficeInvalidFileException) : typeof(OfficeLimitExceededException), error);
                    long work = budget.Usage.DecompressionWorkBytes - previous;
                    Assert.True(work >= (cause == "work" ? 190_000 : cause == "output" ? 890_000 : 700_000), $"{format}, single {single}: {work}");
                    previous += work;
                }
            }
        }

        [Fact]
        public void ARefusedBZip2BlockKeepsTheWorkOfItsAcceptedRun() {
            // The block sorts to two long runs. The first fits the limit, the memory for it doesn't.
            byte[] content = Enumerable.Range(0, 100_000).Select(index => (byte)(index % 2 == 0 ? 'a' : 'b')).ToArray();
            using var packed = new MemoryStream();
            ArchiveCodec.Compress(new MemoryStream(content), packed, ArchiveCompression.BZip2);
            var budget = new ArchiveOperationBudget();
            for (int round = 1; round <= 3; round++) {
                Assert.Throws<OfficeLimitExceededException>(() => ArchiveCodec.Decompress(new MemoryStream(packed.ToArray()), new MemoryStream(),
                    new ArchiveDecompressionOptions { OperationBudget = budget, MaxDecompressionWorkBytes = 60_000 }));
                Assert.InRange(budget.Usage.DecompressionWorkBytes, round * 49_000, round * 60_000);
            }
        }

        [Fact]
        public void ARefusedZipRecoveryCountsWhatItDecoded() {
            using var zip = new MemoryStream();
            using (ArchiveWriter writer = ArchiveWriter.Create(zip, ArchiveFormat.Zip)) writer.Add(ArchiveWriteEntry.File("a.txt", new byte[1_000_000]));
            var budget = new ArchiveOperationBudget();
            for (int round = 1; round <= 3; round++) {
                Assert.Throws<OfficeLimitExceededException>(() => ArchiveRecovery.Recover(new MemoryStream(zip.ToArray()), new MemoryStream(),
                    options: new ArchiveExtractionOptions { OperationBudget = budget, MaxDecompressionWorkBytes = 200_000 }));
                // The match that crosses the limit counts in full.
                Assert.InRange(budget.Usage.DecompressionWorkBytes, round * 199_000, round * 200_258);
            }
        }

        [Fact]
        public void MemoryReadAndExtractionUseTheSameBudgetAndRollbackOnFailure() {
            byte[] zip = ArchiveZipInspectionTests.Zip(("a.txt", "abc"));
            var budget = new ArchiveOperationBudget(new() { MaxSelectedBytes = 3 });
            Assert.Single(ArchiveFormatReader.ReadZip(zip, new() { OperationBudget = budget }));
            using var fixture = new ArchiveFixtures();
            var error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Extract(
                fixture.Package(zip), fixture.Destination, new() { OperationBudget = budget }));
            Assert.Equal("Operation.MaxSelectedBytes", error.LimitName);
            Assert.False(Directory.Exists(fixture.Destination));
            Assert.Empty(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
            Assert.Equal(2, budget.Usage.EntryCount);
        }
    }
}
