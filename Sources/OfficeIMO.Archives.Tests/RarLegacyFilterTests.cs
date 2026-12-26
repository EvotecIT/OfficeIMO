using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyFilterTests {
    private const string Calls = "calls.bin:06ae4de7442b", CallsAndJumps = "calls-jumps.bin:274c9f918928",
        Table = "table.bin:dee2e29c43ca", Tone = "tone.wav:a829a88bede1", Mixed = "mixed.bin:950d1a3f13b9";

    [Theory]
    [InlineData("forced-delta-e8.rar", 1, Tone + " " + Table)]
    [InlineData("solid-m3.rar", 1, Calls + " " + CallsAndJumps + " " + Table + " " + Tone + " " + Mixed)]
    [InlineData("password.rar", 1, Mixed)]
    [InlineData("split-solid-hp.part0", 3, Calls + " " + Table + " " + CallsAndJumps)]
    [InlineData("position-17m.rar", 1, "calls-at-17m.bin:2a9c79e6fd10")]
    public void ReadsFilteredMembersThroughEveryPath(string name, int volumes, string expected) {
        string[] paths = volumes == 1 ? new[] { Fixture(name) }
            : Enumerable.Range(1, volumes).Select(part => Fixture(name + part + ".rar")).ToArray();
        using var archive = ArchiveReader.Open(paths, new ArchiveReaderOptions { Password = "secret" });
        Assert.Equal(expected, string.Join(" ", archive.Entries.Select(entry => Digest(archive, entry.Ordinal))));
        Assert.All(archive.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        using (var batch = archive.ReadMembers(archive.Entries.Select(entry => entry.Ordinal).ToArray(), long.MaxValue, ArchiveMemberStorage.TemporaryFile))
            Assert.Equal(expected, string.Join(" ", batch.Members.Select(member => member.Entry.Path + ":" + Digest(member.Content))));

        using var fixtures = new ArchiveFixtures();
        var result = ArchiveReader.Extract(paths, fixtures.Destination, new ArchiveExtractionOptions { Password = "secret" });
        Assert.Equal(archive.Entries.Count, result.Files.Count);
    }

    [Theory]
    [InlineData("refuse-unknown-program.rar", ArchiveVerificationStatus.Unsupported, "6 bytes and CRC-32 FBB71CEF")]
    [InlineData("refuse-bad-check-byte.rar", ArchiveVerificationStatus.Invalid, "check byte")]
    [InlineData("refuse-number-gap.rar", ArchiveVerificationStatus.Invalid, "program number")]
    [InlineData("refuse-empty-program.rar", ArchiveVerificationStatus.Invalid, "invalid size")]
    public void RefusesProgramsItCannotRecognise(string fixture, ArchiveVerificationStatus status, string reason) {
        using var archive = ArchiveReader.Open(Fixture(fixture));
        var member = Assert.Single(archive.Verify().Members);
        Assert.Equal(status, member.Status);
        Assert.Contains(reason, member.Message ?? "", StringComparison.Ordinal);
    }

    [Fact]
    public void AnUnknownProgramStopsOnlyTheSolidMembersThatUseIt() {
        // The first member brings the program for calls here. Changing the same bit in its check byte and another byte
        // keeps the program valid but unknown. The second member uses it too.
        const int programBit = 1678;
        byte[] bytes = File.ReadAllBytes(Fixture("solid-m3.rar"));
        foreach (int bit in new[] { programBit, programBit + 80 }) bytes[bit / 8] ^= (byte)(0x80 >> bit % 8);

        using var archive = ArchiveReader.Open(new MemoryStream(bytes));
        Assert.ThrowsAny<NotSupportedException>(() => archive.CopyTo(0, Stream.Null));
        Assert.Equal(Table, Digest(archive, 2));
        var unsupported = ArchiveVerificationStatus.Unsupported;
        var verified = ArchiveVerificationStatus.Verified;
        Assert.Equal(new[] { unsupported, unsupported, verified, verified, verified }, archive.Verify().Members.Select(member => member.Status));
        using var batch = archive.ReadDiscoveredLegacyRarMembersToTemporaryStorage(new[] { 0, 1, 2, 3, 4 }, long.MaxValue, default);
        Assert.Equal(new[] { Table, Tone, Mixed }, batch.Members.Select(member => member.Entry.Path + ":" + Digest(member.Content)));
    }

    [Fact]
    public void AppliesEveryTransformAtItsPositionInTheMember() {
        using var document = JsonDocument.Parse(File.ReadAllText(Fixture("transforms.json")));
        foreach (JsonElement vector in document.RootElement.GetProperty("vectors").EnumerateArray()) {
            byte[] input = Hex(vector.GetProperty("input").GetString()!);
            long position = vector.GetProperty("position").GetInt64();
            using var output = new MemoryStream();
            var stage = Stage(position, position + input.Length + 1, output);
            stage.Add(new Rar29Decoder.FilterProgram(vector.GetProperty("kind").GetString() switch {
                "e8" => Rar29Decoder.FilterKind.X86Calls,
                "e8e9" => Rar29Decoder.FilterKind.X86CallsAndJumps,
                "rgb" => Rar29Decoder.FilterKind.Rgb,
                "audio" => Rar29Decoder.FilterKind.Audio,
                _ => Rar29Decoder.FilterKind.Delta
            }), 0, (uint)input.Length, vector.GetProperty("r0").GetUInt32(), vector.GetProperty("r1").GetUInt32());
            // The range arrives in two pieces, followed by a byte outside it.
            stage.Append(input, 0, 2);
            stage.Append(input.Skip(2).Concat(new byte[] { 0x71 }).ToArray(), 0, input.Length - 1);
            Assert.True(Hex(vector.GetProperty("output").GetString()! + "71").SequenceEqual(output.ToArray()), vector.GetProperty("name").GetString());
        }
    }

    [Theory]
    [InlineData(100, 50, 1)] // The same range again.
    [InlineData(149, 50, 1)]
    [InlineData(20, 50, 1)]
    [InlineData(950, 51, 1)] // One byte past the member.
    [InlineData(4194304, 50, 1)]
    [InlineData(150, 50, 0)]
    [InlineData(150, 50, 1025)]
    public void RefusesRangesThatRarNeverWrites(uint start, uint length, uint channels) {
        var delta = new Rar29Decoder.FilterProgram(Rar29Decoder.FilterKind.Delta);
        var stage = Stage(0, 1000, Stream.Null);
        stage.Add(delta, 100, 50, 1, 0);
        Assert.Throws<OfficeInvalidFileException>(() => stage.Add(delta, start, length, channels, 0));
        stage.Add(delta, 150, 50, 1, 0);
    }

    [Fact]
    public void RefusesACommandThatSetsAnUnusedRegister() {
        // Start 0, length 8 and register 2 for the current program.
        byte[] command = { 0x33, 0x00, 0x80, 0x80, 0x80 };
        var programs = new Rar29Decoder.FilterPrograms();
        programs.Add(new Rar29Decoder.FilterProgram(Rar29Decoder.FilterKind.X86Calls));
        Assert.Throws<OfficeInvalidFileException>(() =>
            Stage(0, 1000, Stream.Null).ReadCommand(new Rar29Decoder.PackedBits(new MemoryStream(command), default).NextByte, programs));
    }

    [Fact]
    public void ChargesBuffersAndWorkAndHonoursCancellation() {
        using (var limited = ArchiveReader.Open(Fixture("forced-delta-e8.rar"), new ArchiveReaderOptions { MaxWindowBytes = 12100 })) {
            // The member needs 11,200 bytes of history and two buffers for its delta ranges.
            var window = Assert.Throws<OfficeLimitExceededException>(() => limited.CopyTo(1, Stream.Null));
            Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), window.LimitName);
        }

        var audio = new Rar29Decoder.FilterProgram(Rar29Decoder.FilterKind.Audio);
        var work = Assert.Throws<OfficeLimitExceededException>(() =>
            Stage(0, 1 << 20, Stream.Null, new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 300_000 }).Add(audio, 0, 131072, 1, 0));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), work.LimitName);

        using var cancellation = new CancellationTokenSource();
        var stage = Stage(0, 1 << 20, Stream.Null, token: cancellation.Token);
        stage.Add(audio, 0, 131072, 1, 0);
        stage.Append(new byte[131071], 0, 131071);
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => stage.Append(new byte[1], 0, 1));
    }

    private static Rar29Decoder.FilterStage Stage(long position, long length, Stream output, ArchiveDecompressionOptions? options = null,
        CancellationToken token = default) =>
        new(position, length, 65536, new ArchiveBlockBudget((options ?? new ArchiveDecompressionOptions()).Limits()), output.Write, token);

    private static string Digest(ArchiveReader archive, int ordinal) {
        using var output = new MemoryStream();
        archive.CopyTo(ordinal, output);
        output.Position = 0;
        return archive.Entries[ordinal].Path + ":" + Digest(output);
    }

    private static string Digest(Stream content) {
        using var sha = SHA256.Create();
        return string.Concat(sha.ComputeHash(content).Take(6).Select(value => value.ToString("x2")));
    }

    private static byte[] Hex(string text) =>
        Enumerable.Range(0, text.Length / 2).Select(index => Convert.ToByte(text.Substring(2 * index, 2), 16)).ToArray();

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "filters", name);
}
