using System.Text;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed partial class ProvenanceCoreContracts {
    [Theory]
    [InlineData("-----BEGIN C2PA MANIFEST-----\n")]
    [InlineData("-----END C2PA MANIFEST-----\n")]
    public void OrphanStructuredManifestDelimitersMakeRemovalAmbiguous(string orphanDelimiter) {
        string validBlock = "-----BEGIN C2PA MANIFEST-----\n" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\n" +
            "-----END C2PA MANIFEST-----\n";
        byte[] input = Encoding.UTF8.GetBytes(validBlock + orphanDelimiter);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(input, "fixture.txt");

        Assert.Equal(2, result.Before.Evidence.Count);
        Assert.All(result.Before.Evidence, evidence => Assert.False(evidence.IsStructurallyValid));
        Assert.False(result.WasChanged);
        Assert.Equal(input, result.ToBytes());

    }

    [Fact]
    public void TiffRejectsCyclicIfdGraphs() {
        byte[] manifest = CreateManifestStore();
        const int ifdOffset = 8;
        const int payloadOffset = 26;
        byte[] tiff = new byte[payloadOffset + manifest.Length];
        tiff[0] = tiff[1] = (byte)'I';
        tiff[2] = 42;
        tiff[4] = ifdOffset;
        tiff[ifdOffset] = 1;
        WriteLittleEndianEntry(tiff, ifdOffset + 2, 0xCD41, 7, manifest.Length, payloadOffset);
        BitConverter.GetBytes(ifdOffset).CopyTo(tiff, ifdOffset + 14);
        Buffer.BlockCopy(manifest, 0, tiff, payloadOffset, manifest.Length);

        Assert.Throws<InvalidDataException>(() =>
            OfficeProvenanceInspector.Inspect(tiff, "fixture.tif"));
    }

    [Fact]
    public void SecondaryIfdC2paTagsInvalidateThePrimaryCarrier() {
        byte[] manifest = CreateManifestStore();
        const int primaryIfdOffset = 8;
        const int subIfdOffset = 38;
        const int payloadOffset = 56;
        byte[] tiff = new byte[payloadOffset + (manifest.Length * 2)];
        tiff[0] = tiff[1] = (byte)'I';
        tiff[2] = 42;
        tiff[4] = primaryIfdOffset;
        tiff[primaryIfdOffset] = 2;
        WriteLittleEndianEntry(tiff, primaryIfdOffset + 2, 330, 4, 1, subIfdOffset);
        WriteLittleEndianEntry(tiff, primaryIfdOffset + 14, 0xCD41, 7, manifest.Length, payloadOffset);
        tiff[subIfdOffset] = 1;
        WriteLittleEndianEntry(tiff, subIfdOffset + 2, 0xCD41, 7, manifest.Length, payloadOffset + manifest.Length);
        Buffer.BlockCopy(manifest, 0, tiff, payloadOffset, manifest.Length);
        Buffer.BlockCopy(manifest, 0, tiff, payloadOffset + manifest.Length, manifest.Length);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(tiff, "fixture.tif");

        Assert.Equal(2, result.Before.Evidence.Count);
        Assert.All(result.Before.Evidence, evidence => Assert.False(evidence.IsStructurallyValid));
        Assert.False(result.WasChanged);
    }

    [Theory]
    [InlineData("last", true)]
    [InlineData("middle", false)]
    [InlineData("shared", false)]
    [InlineData("twice", false)]
    public void TiffCredentialsCountOnlyAloneInTheLastDirectory(string place, bool accepted) {
        byte[] manifest = CreateManifestStore(), page = CreateLittleEndianTiff(manifest);
        const int firstNext = 70, storeOffset = 74;
        if (place != "twice") {
            // The first page keeps its picture and loses the credential entry.
            page[8] = 4;
            Array.Clear(page, 58, 12);
        }
        // Two more directories: a second page without a picture of its own, and the one with the credential.
        int start = page.Length + page.Length % 2, entries = place == "shared" ? 2 : 1, credential = start + 18, last = credential + 2 + entries * 12;
        byte[] tiff = new byte[last + 4 + (place == "middle" ? 18 : 0)];
        page.CopyTo(tiff, 0);
        BitConverter.GetBytes(start).CopyTo(tiff, place == "twice" ? firstNext : firstNext - 12);
        tiff[start] = 1;
        WriteLittleEndianEntry(tiff, start + 2, 256, 4, 1, 1);
        BitConverter.GetBytes(credential).CopyTo(tiff, start + 14);
        tiff[credential] = (byte)entries;
        if (entries == 2) WriteLittleEndianEntry(tiff, credential + 2, 256, 4, 1, 1);
        WriteLittleEndianEntry(tiff, last - 12, 0xCD41, 7, manifest.Length, storeOffset);
        if (place == "middle") {
            BitConverter.GetBytes(last + 4).CopyTo(tiff, last);
            tiff[last + 4] = 1;
            WriteLittleEndianEntry(tiff, last + 6, 256, 4, 1, 1);
        }

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(tiff, "fixture.tif");

        Assert.All(result.Before.Evidence, evidence => Assert.Equal(accepted, evidence.IsStructurallyValid));
        Assert.Equal(place == "twice" ? 2 : 1, result.Before.Evidence.Count);
        Assert.Equal(accepted, result.WasChanged);
        if (!accepted) return;
        Assert.Empty(result.After.Evidence);
        // The second page is the last one now, and nothing else about the pages changed.
        byte[] cleaned = result.ToBytes();
        Assert.Equal(0, BitConverter.ToInt32(cleaned, start + 14));
        Assert.Equal(tiff.Take(storeOffset), cleaned.Take(storeOffset));
        Assert.Equal(tiff.Skip(start).Take(14), cleaned.Skip(start).Take(14));

        // A picture that shares its bytes with the link that has to change would change with it.
        WriteLittleEndianEntry(tiff, 34, 273, 4, 1, start + 14);
        Assert.Throws<InvalidDataException>(() => OfficeProvenanceRemover.Remove(tiff, "fixture.tif"));
    }
}
