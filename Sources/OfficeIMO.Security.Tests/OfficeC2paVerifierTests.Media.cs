using OfficeIMO.Provenance;
using OfficeIMO.Security;
using static OfficeIMO.Tests.C2paTestCredential;

namespace OfficeIMO.Tests;

public sealed partial class OfficeC2paVerifierTests {
    private const string OffsetTable = "/moov/trak/stco";
    private static readonly byte[] MediaData = Enumerable.Range(0, 100).Select(value => (byte)(value + 1)).ToArray();
    private static readonly byte[] Movie = PlainBox("moov", PlainBox("trak", Join(PlainBox("tkhd", new byte[] { 9, 9 }), PlainBox("stco", new byte[] { 0, 0, 0, 0, 7 }))));

    /// <summary>Describes a picture with one item.</summary>
    private static readonly byte[] PictureInfo = PlainBox("meta", Join(new byte[4],
        PlainBox("hdlr", Join(new byte[8], Encoding.ASCII.GetBytes("pict"), new byte[13])),
        PlainBox("pitm", new byte[] { 0, 0, 0, 0, 0, 1 }),
        PlainBox("iinf", Join(new byte[] { 0, 0, 0, 0, 0, 1 }, PlainBox("infe", Join(new byte[] { 2, 0, 0, 0, 0, 1, 0, 0 }, Encoding.ASCII.GetBytes("av01\0")))))));

    private static Dictionary<object, object> Exclusion(string path, params (string Key, object Value)[] more) =>
        Map(new[] { ("xpath", (object)path) }.Concat(more).ToArray());

    /// <summary>The exclusions every producer writes.</summary>
    private static readonly object[] UsualExclusions = {
        Exclusion("/uuid", ("data", new object[] { Map(("offset", 8L), ("value", new byte[] { 0xD8, 0xFE, 0xC3, 0xD6, 0x1B, 0x0E, 0x48, 0x3C, 0x92, 0x97, 0x58, 0x28, 0x87, 0x7E, 0xC4, 0x81 })) })),
        Exclusion("/ftyp"), Exclusion("/free")
    };

    /// <summary>Position and length of each top-level box.</summary>
    private static List<(string Type, int Offset, int Length)> TopBoxes(byte[] file) {
        var boxes = new List<(string, int, int)>();
        for (int offset = 0; offset < file.Length;) {
            int length = file[offset] << 24 | file[offset + 1] << 16 | file[offset + 2] << 8 | file[offset + 3];
            boxes.Add((Encoding.ASCII.GetString(file, offset + 4, 4), offset, length));
            offset += length;
        }
        return boxes;
    }

    /// <summary>The hash of the boxes that describe and hold the content, each after its position in the file.</summary>
    private static byte[] MediaHash(byte[] file, Func<string, byte[], byte[]>? cut = null) => Sha256(Join(TopBoxes(file)
        .Where(box => box.Type is "moov" or "meta" or "mdat")
        .Select(box => {
            byte[] content = file.Skip(box.Offset).Take(box.Length).ToArray();
            return Join(new byte[4], new[] { (byte)(box.Offset >> 24), (byte)(box.Offset >> 16), (byte)(box.Offset >> 8), (byte)box.Offset }, cut == null ? content : cut(box.Type, content));
        }).ToArray()));

    private static object MediaBinding(byte[] file, object[]? exclusions = null, Func<string, byte[], byte[]>? cut = null, params (string Key, object Value)[] more) =>
        Map(new[] { ("alg", (object)"sha256"), ("exclusions", exclusions ?? UsualExclusions), ("hash", MediaHash(file, cut)) }.Concat(more).ToArray());

    private static byte[] FlipLast(byte[] data) {
        byte[] changed = (byte[])data.Clone();
        changed[changed.Length - 1] ^= 1;
        return changed;
    }

    [Theory]
    [InlineData("avif", ".avif", OfficeProvenanceAssetFormat.Avif)]
    [InlineData("heic", ".heic", OfficeProvenanceAssetFormat.Heic)]
    [InlineData("isom", ".mp4", OfficeProvenanceAssetFormat.Mp4)]
    public void Verify_MediaFile_IsBoundToItsContent(string brand, string extension, OfficeProvenanceAssetFormat format) {
        byte[] content = Join(format == OfficeProvenanceAssetFormat.Mp4 ? Movie : PictureInfo, PlainBox("free", new byte[4]), PlainBox("mdat", MediaData));
        byte[] file = new C2paTestCredential(Authority.CreateSigner()).SignMedia(brand, content, data => MediaBinding(data));

        Assert.Equal(format, OfficeProvenanceInspector.Inspect(file, null).Format);
        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.bmffHash.match", Verify(file, Authority, extension));
        Assert.Contains(Verify(file, Authority, extension).Findings, finding => finding.EndsWith("Not protected, but not shown or played either: /free, /ftyp.", StringComparison.Ordinal));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.mismatch", Verify(FlipLast(file), Authority, extension));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.mismatch", Verify(Join(file, PlainBox("mdat", new byte[4])), Authority, extension));
    }

    [Fact]
    public void Verify_MediaBindingThatLeavesPartsOut_NeverHidesContent() {
        var credential = new C2paTestCredential(Authority.CreateSigner());
        byte[] WithoutTable(string type, byte[] box) => type == "moov" ? box.Take(box.Length - 13).ToArray() : box;
        byte[] Sign(byte[] free) => credential.SignMedia("isom", Join(Movie, PlainBox("free", free), PlainBox("mdat", MediaData)),
            data => MediaBinding(data, UsualExclusions.Append(Exclusion(OffsetTable)).ToArray(), WithoutTable));

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.bmffHash.additionalExclusionsPresent", Verify(Sign(new byte[4]), Authority, ".mp4"));
        // The unprotected table could point to the unprotected data.
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "assertion.bmffHash.unsupported", Verify(Sign(new byte[] { 1, 2, 3, 4 }), Authority, ".mp4"));

        byte[] withoutMedia = credential.SignMedia("isom", Join(Movie, PlainBox("mdat", MediaData)),
            data => MediaBinding(data, UsualExclusions.Append(Exclusion("/mdat", ("subset", new object[] { Map(("offset", 16L), ("length", 0L)) }))).ToArray(),
                (type, box) => type == "mdat" ? box.Take(16).ToArray() : box));
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "assertion.bmffHash.unsupported", Verify(withoutMedia, Authority, ".mp4"));

        byte[] withdrawn = credential.SignMedia("isom", Join(Movie, PlainBox("mdat", MediaData)), data => MediaBinding(data), "c2pa.hash.bmff");
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "assertion.bmffHash.unsupported", Verify(withdrawn, Authority, ".mp4"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Verify_MediaInBlocks_ChecksEveryBlockAgainstTheTree(bool hashesInFile) {
        // The blocks start 16 bytes into the box: 92 bytes in five blocks, so the last one has no neighbor on two levels.
        byte[][] leaves = Enumerable.Range(0, 5).Select(index => Sha256(MediaData.Skip(8 + index * 20).Take(20).ToArray())).ToArray();
        byte[] Parent(byte[] left, byte[] right) => Sha256(Join(left, right));
        byte[] left = Parent(leaves[0], leaves[1]), right = Parent(leaves[2], leaves[3]), four = Parent(left, right);
        byte[][][] proofs = {
            new[] { leaves[1], right, leaves[4] }, new[] { leaves[0], right, leaves[4] }, new[] { leaves[3], left, leaves[4] }, new[] { leaves[2], left, leaves[4] }, new[] { four }
        };
        byte[] Proof(int index, byte padding = 0) => MediaCredential("merkle",
            Cbor(Map(("uniqueId", 3L), ("localId", 0L), ("location", (long)index), ("hashes", proofs[index]))), new byte[] { 0, padding });
        object[] exclusions = UsualExclusions.Append(Exclusion("/mdat", ("subset", new object[] { Map(("offset", 16L), ("length", 0L)) }))).ToArray();
        byte[] mediaBox = PlainBox("mdat", MediaData);
        byte[] Sign(byte[] tail) => new C2paTestCredential(Authority.CreateSigner()).SignMedia("isom", Join(Movie, mediaBox, tail), data => MediaBinding(
            data, exclusions, (type, box) => type == "mdat" ? box.Take(16).ToArray() : box, ("merkle", new object[] {
                Map(("uniqueId", 3L), ("localId", 0L), ("count", 5L), ("fixedBlockSize", 20L), ("alg", "sha256"),
                    ("hashes", hashesInFile ? new object[] { Parent(four, leaves[4]) } : leaves))
            })));
        byte[] tail = hashesInFile ? Join(Enumerable.Range(0, 5).Select(index => Proof(index)).ToArray()) : Array.Empty<byte>();
        byte[] file = Sign(tail);

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.bmffHash.match", Verify(file, Authority, ".mp4"));
        int media = TopBoxes(file).Single(box => box.Type == "mdat").Offset;
        foreach (int position in new[] { 16, 60, mediaBox.Length - 1 }) {
            byte[] changed = (byte[])file.Clone();
            changed[media + position] ^= 1;
            AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.mismatch", Verify(changed, Authority, ".mp4"));
        }
        if (!hashesInFile) return;
        byte[] shorter = file.Take(file.Length - Proof(4).Length).ToArray();
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.malformed", Verify(shorter, Authority, ".mp4"));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.malformed", Verify(Join(shorter, Proof(4, padding: 1)), Authority, ".mp4"));
    }

    [Fact]
    public void Verify_MediaBindingThatAsksForTooMuchWork_Ends() {
        var credential = new C2paTestCredential(Authority.CreateSigner());
        byte[] proof = MediaCredential("merkle", Cbor(Map(("uniqueId", 1L), ("localId", 0L), ("location", 0L))), Array.Empty<byte>());
        byte[] emptyRow = credential.SignMedia("isom", Join(Movie, PlainBox("mdat", MediaData), proof), data => MediaBinding(data, more:
            ("merkle", new object[] { Map(("uniqueId", 1L), ("localId", 0L), ("count", 1L), ("hashes", Array.Empty<object>())) })));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.malformed", Verify(emptyRow, Authority, ".mp4"));

        byte[] manyHoles = credential.SignMedia("isom", Join(Enumerable.Repeat(PlainBox("free", Array.Empty<byte>()), 2_000).Append(Movie).ToArray()),
            data => MediaBinding(data, Enumerable.Repeat((object)Exclusion("/free"), 1_000).ToArray()));
        OfficeProvenanceVerificationResult result = Verify(manyHoles, Authority, ".mp4");
        Assert.Equal(OfficeProvenanceVerificationStatus.Indeterminate, result.Status);
        Assert.Contains("leaves out too many parts", result.Findings[0], StringComparison.Ordinal);
    }

    [Fact]
    public void Verify_VideoSignedInFragments_IsNotCalledIntact() {
        byte[] file = new C2paTestCredential(Authority.CreateSigner()).SignMedia("isom", Movie, data => Map(("alg", "sha256"), ("exclusions", UsualExclusions),
            ("merkle", new object[] { Map(("uniqueId", 1L), ("localId", 1L), ("count", 1L), ("initHash", MediaHash(data)), ("hashes", new object[] { new byte[32] })) })));

        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "assertion.bmffHash.fragmented", Verify(file, Authority, ".mp4"));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.mismatch", Verify(FlipLast(file), Authority, ".mp4"));
        byte[] part = Join(PlainBox("styp", new byte[8]), MediaCredential("merkle", new byte[4]), PlainBox("mdat", MediaData));
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "manifest.malformed", Verify(part, Authority, ".m4s"));
    }
}
