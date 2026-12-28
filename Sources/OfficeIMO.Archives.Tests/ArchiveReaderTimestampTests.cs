using System.Globalization;
using System.IO.Compression;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests {

    public sealed class ArchiveReaderTimestampTests {
        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void MemberMetadataMatchesPlatformZipTimeForContentAndReadWarnings(bool nested, bool corrupt) {
            byte[] bytes = CreateZip("test.txt", Encoding.UTF8.GetBytes("content"), out DateTime expected);
            if (corrupt) bytes[ArchiveZipInspectionTests.Payload(bytes)] ^= 1;
            if (nested) bytes = CreateZip("nested.zip", bytes, out _);
            var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
            using var input = new MemoryStream(bytes);
            var chunk = Assert.Single(reader.Enumerate(input, "input.zip", new() { ComputeHashes = false }));
            Assert.Equal(expected, chunk.SourceLastWriteUtc);
            Assert.EndsWith("::test.txt", chunk.Location.Path);
            Assert.Equal(corrupt, chunk.Warnings?.Any() ?? false);
        }

        [Fact]
        public void DisabledNestedArchiveWarningUsesTheContainingEntryPlatformTime() {
            byte[] bytes = CreateZip("nested.zip", CreateZip("test.txt", Encoding.UTF8.GetBytes("content"), out _), out DateTime expected);
            var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
                .AddArchiveHandler(options: new() { ReadNestedArchives = false }).Build();
            using var input = new MemoryStream(bytes);
            var chunk = Assert.Single(reader.Enumerate(input, "input.zip", new() { ComputeHashes = false }));
            Assert.Equal(expected, chunk.SourceLastWriteUtc);
            Assert.NotEmpty(chunk.Warnings!);
            Assert.EndsWith("::nested.zip", chunk.Location.Path);
        }

        // Central European time in every host zone, with the clock going back at 03:00 on the last Sunday of October.
        private static readonly TimeZoneInfo Warsaw = TimeZoneInfo.CreateCustomTimeZone("test", TimeSpan.FromHours(1), "test", "test", "test", new[] {
            TimeZoneInfo.AdjustmentRule.CreateAdjustmentRule(DateTime.MinValue.Date, DateTime.MaxValue.Date, TimeSpan.FromHours(1),
                TimeZoneInfo.TransitionTime.CreateFloatingDateRule(new DateTime(1, 1, 1, 2, 0, 0), 3, 5, DayOfWeek.Sunday),
                TimeZoneInfo.TransitionTime.CreateFloatingDateRule(new DateTime(1, 1, 1, 3, 0, 0), 10, 5, DayOfWeek.Sunday))
        });

        private static ushort Date(int year, int month, int day) => (ushort)((year - 1980) << 9 | month << 5 | day);
        private static ushort Time(int hour, int minute) => (ushort)(hour << 11 | minute << 5);

        [Theory]
        [InlineData(7, 27, 12, 0, 10, false)] // summer
        [InlineData(1, 27, 12, 0, 11, false)] // winter
        [InlineData(10, 27, 2, 30, 1, true)] // happens twice: read as standard time, compared as the earlier one
        [InlineData(3, 31, 2, 30, 1, true)] // skipped by the clock: read as standard time, compared as daylight time
        public void ADosTimeIsLocalAndComparesFromItsEarliestInstant(int month, int day, int hour, int minute, int utcHour, bool doubtful) {
            ArchiveMemberTime time = ArchiveTimestamp.ReadZip(Date(2024, month, day), Time(hour, minute), Array.Empty<byte>(), Warsaw);

            var expected = new DateTime(2024, month, day, utcHour, minute, 0, DateTimeKind.Utc);
            Assert.Equal(expected, time.Value!.Value.UtcDateTime);
            Assert.Equal(expected.AddHours(doubtful ? -1 : 0).AddSeconds(-2), time.EarliestUtc);
        }

        [Theory]
        [InlineData(1, 12, 11, 1)] // may be a winter file that makecab packed in summer
        [InlineData(7, 12, 10, 0)]
        public void ACabinetTimeAllowsForTheOffsetOfTheDayItWasWritten(int month, int hour, int utcHour, int hoursEarlier) {
            ArchiveMemberTime time = ArchiveTimestamp.ReadCabinet((uint)Time(hour, 0) << 16 | Date(2024, month, 27), Warsaw);

            var expected = new DateTime(2024, month, 27, utcHour, 0, 0, DateTimeKind.Utc);
            Assert.Equal(expected, time.Value!.Value.UtcDateTime);
            Assert.Equal(expected.AddHours(-hoursEarlier).AddSeconds(-2), time.EarliestUtc);
        }

        [Fact]
        public void ACabinetTimeAllowsForDaylightTimeInAnyMonth() {
            var spring = TimeZoneInfo.CreateCustomTimeZone("spring", TimeSpan.Zero, "spring", "spring", "spring", new[] {
                TimeZoneInfo.AdjustmentRule.CreateAdjustmentRule(DateTime.MinValue.Date, DateTime.MaxValue.Date, TimeSpan.FromHours(1),
                    TimeZoneInfo.TransitionTime.CreateFixedDateRule(new DateTime(1, 1, 1, 2, 0, 0), 3, 5),
                    TimeZoneInfo.TransitionTime.CreateFixedDateRule(new DateTime(1, 1, 1, 3, 0, 0), 3, 20))
            });

            ArchiveMemberTime time = ArchiveTimestamp.ReadCabinet((uint)Time(13, 0) << 16 | Date(2024, 1, 27), spring);

            Assert.Equal(new DateTime(2024, 1, 27, 13, 0, 0), time.Value!.Value.UtcDateTime);
            Assert.Equal(new DateTime(2024, 1, 27, 11, 59, 58), time.EarliestUtc);
        }

        [Theory]
        [InlineData("", "2023-11-14T21:00:00")]
        [InlineData("555405000101f15365", "2023-11-14T22:13:21")]
        [InlineData("555405000001f15365", "2023-11-14T21:00:00")] // no modification time in the field
        [InlineData("5554050001ffffffff", "1969-12-31T23:59:59")]
        // NTFS keeps fractions of a second and wins over the extended timestamp.
        [InlineData("555405000101f153650a0020000000000001001800@", "2023-11-14T22:13:21.5")]
        [InlineData("0a00200000000000010018000000000000000000", "2023-11-14T21:00:00")] // cut short
        public void AUtcFieldReplacesTheDosTime(string extra, string expected) {
            var time = DateTime.Parse(expected, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal);
            string ntfs = string.Concat(Enumerable.Repeat(BitConverter.ToString(BitConverter.GetBytes(time.ToFileTimeUtc())).Replace("-", ""), 3));
            string hex = extra.Replace("@", ntfs);
            byte[] field = Enumerable.Range(0, hex.Length / 2).Select(index => Convert.ToByte(hex.Substring(index * 2, 2), 16)).ToArray();

            ArchiveMemberTime read = ArchiveTimestamp.ReadZip(Date(2023, 11, 14), Time(22, 0), field, Warsaw);

            Assert.Equal(time, read.Value!.Value.UtcDateTime);
            Assert.Equal(extra.Contains("01f15365") && !extra.Contains("0001f15365") || extra.Contains("ff") ? time : time.AddSeconds(-2), read.EarliestUtc);
        }

        [Theory]
        [InlineData(true)] // as 7-Zip writes it
        [InlineData(false)]
        public void AUtcTimeInOneHeaderGivesListingExtractionAndRecoveryTheSameTime(bool central) {
            byte[] utc = { 0x55, 0x54, 5, 0, 1, 1, 0xf1, 0x53, 0x65 }, none = Array.Empty<byte>();
            byte[] zip = ArchiveZipUnicodePathTests.StoredZip(Encoding.ASCII.GetBytes("a.txt"), central ? utc : none, central ? none : utc);
            using var fixture = new ArchiveFixtures();
            using var recovered = new MemoryStream();

            using var listed = ArchiveReader.Open(new MemoryStream(zip));
            ArchiveReader.Extract(fixture.Package(zip), fixture.Destination);
            ArchiveRecovery.Recover(new MemoryStream(zip), recovered);
            using var repaired = ArchiveReader.Open(recovered);

            DateTime expected = central ? new DateTime(2023, 11, 14, 22, 13, 21, DateTimeKind.Utc) : new DateTime(1980, 1, 1).ToUniversalTime();
            Assert.Equal(expected, Assert.Single(listed.Entries).LastWriteTime!.Value.UtcDateTime);
            Assert.Equal(expected, File.GetLastWriteTimeUtc(Path.Combine(fixture.Destination, "a.txt")));
            Assert.Equal(expected, Assert.Single(repaired.Entries).LastWriteTime!.Value.UtcDateTime);
        }

        [Fact]
        public void PreservedTimesKeepTheirInstantAndClockThroughEveryRoute() {
            var written = new DateTimeOffset(2024, 7, 1, 12, 0, 1, TimeSpan.FromHours(9));
            using var fixture = new ArchiveFixtures();
            string path = fixture.Package(ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("a.txt", new byte[] { 1 }, written) }));
            byte[] zip = File.ReadAllBytes(path);
            // Programs that only know the DOS fields show the writer's clock.
            Assert.Equal(Time(12, 0), BitConverter.ToUInt16(zip, 10));
            Assert.Equal(Date(2024, 7, 1), BitConverter.ToUInt16(zip, 12));

            ArchiveEditor.Update(path, edit => edit.Rename(0, "b.txt"));
            var recovered = new MemoryStream();
            ArchiveRecovery.Recover(new MemoryStream(File.ReadAllBytes(path)), recovered);
            foreach (byte[] archive in new[] { zip, File.ReadAllBytes(path), recovered.ToArray() }) {
                using var reader = ArchiveReader.Open(new MemoryStream(archive));
                Assert.Equal(written.UtcDateTime, Assert.Single(reader.Entries).LastWriteTime!.Value.UtcDateTime);
                Assert.Equal(written.UtcDateTime, Assert.Single(reader.Traverse().Entries).LastWriteTime!.Value.UtcDateTime);
            }
            ExtractedArchiveFile file = Assert.Single(ArchiveReader.Extract(path, fixture.Destination).Files);
            Assert.Equal(written.UtcDateTime, File.GetLastWriteTimeUtc(Path.Combine(fixture.Destination, file.RelativePath)));
        }

        private static byte[] CreateZip(string name, byte[] content, out DateTime platformTime) {
            using var output = new MemoryStream();
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, true)) {
                var entry = zip.CreateEntry(name, CompressionLevel.NoCompression);
                entry.LastWriteTime = new DateTimeOffset(name.EndsWith(".zip") ? 2032 : 2024, 1, 2, 3, 4, 6, TimeSpan.Zero);
                using var member = entry.Open(); member.Write(content, 0, content.Length);
            }
            output.Position = 0;
            using var oracle = new ZipArchive(output, ZipArchiveMode.Read, true);
            platformTime = oracle.Entries[0].LastWriteTime.UtcDateTime;
            return output.ToArray();
        }
    }
}
