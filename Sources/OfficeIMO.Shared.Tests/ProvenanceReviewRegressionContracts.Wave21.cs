using System.Text;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed partial class ProvenanceReviewRegressionContracts {
    [Fact]
    public void GifProcessesXmpPacketSplitAcrossDataSubBlocks() {
        byte[] xmp = Encoding.UTF8.GetBytes(
            "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">" +
            "<rdf:Description xmlns:iptc=\"http://iptc.org/std/Iptc4xmpExt/2008-02-29/\" " +
            "iptc:DigitalSourceType=\"http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia\"/>" +
            "</rdf:RDF></x:xmpmeta>");
        byte[] gif = CreateGifWithSubBlockedXmp(xmp);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(gif, "fixture.gif");

        Assert.Single(result.Before.Evidence);
        Assert.True(result.WasChanged);
        Assert.True(result.WasReserialized);
        Assert.Empty(result.After.Evidence);
        byte[] output = result.ToArray();
        Assert.Equal((byte)0x3B, output[output.Length - 1]);
        // The cleaned packet is written in the standard raw layout, not in the source's sub-blocks.
        int identifier = IndexOf(output, Encoding.ASCII.GetBytes("XMP DataXMP"));
        Assert.True(identifier > 0);
        Assert.Equal((byte)'<', output[identifier + 11]);
    }

    [Fact]
    public void GifRawXmpFallbackDoesNotSwallowLaterExtensions() {
        byte[] xmp = Encoding.UTF8.GetBytes(
            "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">" +
            "<rdf:Description xmlns:iptc=\"http://iptc.org/std/Iptc4xmpExt/2008-02-29/\" " +
            "iptc:DigitalSourceType=\"http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia\"/>" +
            "</rdf:RDF></x:xmpmeta>");
        // A sub-blocked packet without a magic trailer whose first block is 60 bytes ('<') of BOM-led data looks raw.
        byte[] firstBlock = new byte[60]; firstBlock[0] = 0xEF; firstBlock[1] = 0xBB; firstBlock[2] = 0xBF;
        for (int index = 3; index < firstBlock.Length; index++) firstBlock[index] = (byte)' ';
        byte[] trailer = new byte[258];
        trailer[0] = 0x01;
        for (int index = 1; index <= 255; index++) trailer[index] = checked((byte)(256 - index));
        byte[] gif = Join(
            Encoding.ASCII.GetBytes("GIF89a"), new byte[] { 1, 0, 1, 0, 0, 0, 0 },
            new byte[] { 0x21, 0xFF, 0x0B }, Encoding.ASCII.GetBytes("XMP DataXMP"), new byte[] { 60 }, firstBlock, new byte[] { 0 },
            new byte[] { 0x21, 0xFF, 0x0B }, Encoding.ASCII.GetBytes("XMP DataXMP"), xmp, trailer,
            CreateMinimalGifImage(), new byte[] { 0x3B });

        int secondExtension = 6 + 7 + 3 + 11 + 1 + firstBlock.Length + 1;

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(gif, "fixture.gif");

        // The second, raw packet is still found at its own offset instead of being read as the tail of the first.
        Assert.Contains(result.Before.Evidence, evidence => evidence.Location.Contains("GIF/XMP@" + secondExtension));
    }

    private static int IndexOf(byte[] data, byte[] pattern) {
        for (int index = 0; index <= data.Length - pattern.Length; index++) {
            if (data.AsSpan(index, pattern.Length).SequenceEqual(pattern)) return index;
        }
        return -1;
    }

    private static byte[] CreateGifWithSubBlockedXmp(byte[] packet) {
        using var payload = new MemoryStream();
        for (int offset = 0; offset < packet.Length;) {
            int length = Math.Min(127, packet.Length - offset);
            payload.WriteByte((byte)length);
            payload.Write(packet, offset, length);
            offset += length;
        }
        byte[] trailer = new byte[258];
        trailer[0] = 0x01;
        for (int index = 1; index <= 255; index++) trailer[index] = checked((byte)(256 - index));
        return Join(
            Encoding.ASCII.GetBytes("GIF89a"),
            new byte[] { 1, 0, 1, 0, 0, 0, 0 },
            new byte[] { 0x21, 0xFF, 0x0B },
            Encoding.ASCII.GetBytes("XMP DataXMP"),
            payload.ToArray(),
            trailer,
            CreateMinimalGifImage(),
            new byte[] { 0x3B });
    }
}
