using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Archives.Tests;

public sealed class RarDictionaryTests {
    [Fact]
    public void ReadsAllFiveProducerLevelsWithTheirOriginalChecksums() {
        byte[] expected = Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat("abcXYZ1234567890", 128)));
        for (int level = 1; level <= 5; level++) {
            using var archive = ArchiveReader.Open(Path.Combine(AppContext.BaseDirectory, "Fixtures",
                "IndependentRarLegacy", "levels", $"level{level}.rar"));
            Assert.Equal((ushort)(0x30 + level), Assert.Single(archive.Entries).RawCompression);
            Assert.Equal(expected, Assert.Single(archive.ReadFiles()).Bytes.ToArray());
        }
    }

    [Theory]
    [InlineData("IndependentRarLegacy/levels/distance.rar", 128 * 1024, "7f5e6462e711b578b11a418ff5a248b51c2782eea8f7d22165c759c48b6b03eb")]
    [InlineData("IndependentRar5/producer-128m.rar", 128 * 1024 * 1024, "534bbdb97b9ef8fa9c77e8b8a4dc71a42bbf8cba6970a31127ee0264a916f7ac")]
    public void RetainsDistantProducerMatchesAcrossHistoryGrowth(string name, int dictionary, string digest) {
        using var archive = ArchiveReader.Open(Path.Combine(AppContext.BaseDirectory, "Fixtures", name),
            new ArchiveReaderOptions { MaxWindowBytes = dictionary, MaxRar5DictionaryBytes = dictionary });
        using var data = archive.OpenRead(0);
        using var sha = SHA256.Create();
        Assert.Equal(digest, BitConverter.ToString(sha.ComputeHash(data)).Replace("-", string.Empty).ToLowerInvariant());
    }
}
