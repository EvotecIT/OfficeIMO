using System.Text;

namespace OfficeIMO.Archives.Tests;

/// <summary>Training Zstandard dictionaries and compressing with them.</summary>
public sealed class ZstandardDictionaryTrainingTests {
    [Fact]
    public void TrainedDictionaryShrinksSmallRecordsAndTheyReadBack() {
        List<byte[]> records = Records(600, seed: 1);
        ZstandardDictionary dictionary = ZstandardDictionary.Train(records.Take(500), maxSize: 16 * 1024);

        Assert.True(dictionary.HasEntropyTables);
        Assert.True(dictionary.Id >= 32768);
        Assert.True(dictionary.ToArray().Length <= 16 * 1024);
        long plain = 0, trained = 0;
        foreach (byte[] record in records.Skip(500)) {
            plain += Compress(record, null).Length;
            byte[] compressed = Compress(record, dictionary);
            trained += compressed.Length;
            Assert.Equal(record, Decompress(compressed, dictionary));
        }
        // Records this small share almost nothing within themselves, so most of the saving comes from the dictionary.
        Assert.True(trained * 3 < plain, $"{trained} bytes with the dictionary, {plain} without");
    }

    [Fact]
    public void TrainingGivesTheSameDictionaryForTheSameSamples() {
        List<byte[]> records = Records(300, seed: 2);
        byte[] first = ZstandardDictionary.Train(records, maxSize: 4096).ToArray();
        byte[] second = ZstandardDictionary.Train(records, maxSize: 4096).ToArray();
        Assert.Equal(first, second);

        ZstandardDictionary loaded = ZstandardDictionary.Load(first);
        Assert.True(loaded.HasEntropyTables);
        Assert.Equal(first, loaded.ToArray());
    }

    [Fact]
    public void ACallerSuppliedIdIsWrittenToTheDictionaryAndEveryFrame() {
        ZstandardDictionary dictionary = ZstandardDictionary.Train(Records(200, seed: 3), maxSize: 2048, id: 0x01020304);
        Assert.Equal(0x01020304u, dictionary.Id);
        byte[] compressed = Compress(Records(1, seed: 4)[0], dictionary);
        // The frame header descriptor flags a 4-byte dictionary ID after the window descriptor.
        Assert.Equal(3, compressed[4] & 3);
        Assert.Equal(0x01020304u, BitConverter.ToUInt32(compressed, 6));
    }

    [Fact]
    public void FramesNamingTheDictionaryNeedItToBeRead() {
        ZstandardDictionary dictionary = ZstandardDictionary.Train(Records(200, seed: 5), maxSize: 2048);
        byte[] compressed = Compress(Records(1, seed: 6)[0], dictionary);
        Assert.Throws<ArchiveCorruptionException>(() => Decompress(compressed, null));
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompressionLevel.Fast)]
    [InlineData(ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompressionLevel.Best)]
    [InlineData(ArchiveCompressionLevel.Smallest)]
    public void EveryLevelUsesAZstdTrainedDictionary(ArchiveCompressionLevel level) {
        ZstandardDictionary dictionary = ZstandardDictionary.Load(ReadFixture("trained.dict"));
        byte[] message = ReadFixture("inputs/message.json");
        byte[] compressed = Compress(message, dictionary, level);
        Assert.Equal(message, Decompress(compressed, dictionary));
        Assert.True(compressed.Length < Compress(message, null, level).Length);
    }

    [Fact]
    public void RawContentDictionariesAddNoIdToTheFrame() {
        byte[] message = ReadFixture("inputs/message.json");
        ZstandardDictionary dictionary = ZstandardDictionary.LoadRaw(message);
        byte[] compressed = Compress(message, dictionary);
        Assert.Equal(0, compressed[4] & 3);
        Assert.Equal(message, Decompress(compressed, dictionary));
        // The whole message repeats the dictionary, so the frame holds little more than one match.
        Assert.True(compressed.Length < 32, $"{compressed.Length} bytes");
    }

    [Fact]
    public void ADictionaryAppliesToZstandardOutputWithoutParts() {
        ZstandardDictionary dictionary = ZstandardDictionary.LoadRaw(new byte[64]);
        Assert.Throws<ArgumentException>(() => ArchiveCodec.CreateCompressionStream(new MemoryStream(), ArchiveCompression.Xz,
            new ArchiveCompressionOptions { ZstandardDictionary = dictionary }));
        Assert.Throws<ArgumentException>(() => ArchiveCodec.CreateCompressionStream(new MemoryStream(), ArchiveCompression.Zstandard,
            new ArchiveCompressionOptions { ZstandardDictionary = dictionary, PartSize = 1024 * 1024 }));
    }

    [Fact]
    public void SamplesWithNothingToTrainOnAreRejected() {
        Assert.Throws<ArgumentException>(() => ZstandardDictionary.Train(new[] { new byte[3], new byte[4] }));
        Assert.Throws<ArgumentOutOfRangeException>(() => ZstandardDictionary.Train(Records(10, seed: 7), maxSize: 512));
        Assert.Throws<ArgumentOutOfRangeException>(() => ZstandardDictionary.Train(Records(10, seed: 7), id: 0));
    }

    /// <summary>JSON records with a shared shape and varying values, like log lines or API responses.</summary>
    internal static List<byte[]> Records(int count, int seed) {
        var random = new Random(seed);
        string[] names = { "alice", "bob", "carol", "dave", "erin", "frank", "grace", "heidi" };
        string[] states = { "active", "suspended", "pending", "closed" };
        var records = new List<byte[]>(count);
        for (int index = 0; index < count; index++) {
            string name = names[random.Next(names.Length)];
            string record = "{\"id\":" + random.Next(100000) + ",\"user\":{\"name\":\"" + name + "\",\"email\":\"" + name +
                random.Next(1000) + "@example.com\",\"roles\":[\"reader\",\"" + (random.Next(2) == 0 ? "writer" : "admin") +
                "\"]},\"status\":\"" + states[random.Next(states.Length)] + "\",\"created\":\"2026-" +
                (1 + random.Next(12)).ToString("00") + "-" + (1 + random.Next(28)).ToString("00") + "T" +
                random.Next(24).ToString("00") + ":" + random.Next(60).ToString("00") + ":00Z\",\"tags\":[\"billing\",\"region-" +
                random.Next(5) + "\"],\"notes\":\"customer requested an invoice copy for the quarterly report\"}";
            records.Add(Encoding.UTF8.GetBytes(record));
        }
        return records;
    }

    internal static byte[] Compress(byte[] data, ZstandardDictionary? dictionary,
        ArchiveCompressionLevel level = ArchiveCompressionLevel.Default) {
        var output = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(data), output, ArchiveCompression.Zstandard,
            new ArchiveCompressionOptions { CompressionLevel = level, ZstandardDictionary = dictionary });
        return output.ToArray();
    }

    internal static byte[] Decompress(byte[] compressed, ZstandardDictionary? dictionary) {
        var output = new MemoryStream();
        ArchiveCodec.Decompress(new MemoryStream(compressed), output, new ArchiveDecompressionOptions { ZstandardDictionary = dictionary });
        return output.ToArray();
    }

    private static byte[] ReadFixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZstandard", name));
}
