using System.IO.Compression;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Publisher.Internal;

namespace OfficeIMO.Publisher.Tests;

/// <summary>Small streams that repeat one definition many times must not repeat the work or the memory behind it.</summary>
public sealed class PublisherRepeatedWorkTests {
    [Fact]
    public void Repeated_kerning_fields_in_one_large_character_style_are_resolved_once() {
        const int fields = 100_000;
        byte[] style = Style(new byte[][] { Scalar(0x18, 14 * 12700) }
            .Concat(Enumerable.Repeat(Scalar(0x7F, 0), fields)).Concat(Enumerable.Repeat(Scalar(0x18, 14 * 12700), fields)));

        PublisherParseContext context = Context();
        PublisherQuillText text = Read(Quill("a\r", style, Style(Array.Empty<byte[]>())), context);

        Assert.Equal("a", text.Stories[1].Paragraphs[0].Runs[0].Text);
        Assert.Contains(context.Diagnostics, item => item.Code == "PUB_TEXT_KERNING_UNASSESSED");
    }

    [Fact]
    public void Paragraphs_of_one_style_share_its_tab_stops() {
        byte[] tabs = Block(0x32, 0x88, new[] { Block(0x28, 0x88, Enumerable.Range(0, 256)
            .Select(index => Block((byte)index, 0x88, new[] { Scalar(0, (uint)(index + 1) * 12700) }))) });

        PublisherQuillText text = Read(Quill(new string('\r', 1000), Style(Array.Empty<byte[]>()), Style(new[] { tabs })), Context());

        IReadOnlyList<OfficeRichTextParagraph> paragraphs = text.Stories[1].Paragraphs;
        Assert.Equal(1000, paragraphs.Count);
        Assert.Equal(256, paragraphs[0].TabStops!.Stops.Count);
        Assert.All(paragraphs, paragraph => Assert.Same(paragraphs[0].TabStops, paragraph.TabStops));
    }

    [Fact]
    public void Line_height_below_one_unit_is_ignored() {
        PublisherQuillText text = Read(Quill("a\r", Style(Array.Empty<byte[]>()), Style(new[] { Scalar(0x34, 3) })), Context());

        Assert.Null(text.Stories[1].Paragraphs[0].LineSpacing);
    }

    [Fact]
    public void Unknown_value_encoding_is_reported_as_damaged_data() {
        byte[] quill = Quill("a\r", Style(new[] { new byte[] { 0x02, 0xFF } }), Style(Array.Empty<byte[]>()));

        Assert.Throws<InvalidDataException>(() => Read(quill, Context()));
    }

    [Fact]
    public void Discarded_images_count_with_their_expanded_size() {
        const int slots = 64, expanded = 4 * 1024 * 1024;
        byte[] input = PublisherImageWorkTests.WithRepeatedDelayedImages(slots, 16 * 1024);
        Assert.True(OfficeCompoundFileReader.TryRead(input, out OfficeCompoundFile? source, out string? error), error);
        byte[] escher = (byte[])source!.Streams["Escher/EscherStm"].Clone();
        for (int index = 0; index < slots; index++) {
            int record = 16 + index * 44;
            escher[record + 8] = escher[record + 9] = 2; // EMF
            escher[record + 10] = 1; // The stored identifier no longer matches the reused bytes.
            PublisherInputContractTests.WriteUInt32(escher, record + 32, 0);
        }
        byte[] delayed = (byte[])source.Streams["Escher/EscherDelayStm"].Clone();
        delayed[0] = 0x40; delayed[1] = 0x3D; delayed[2] = 0x1A; // EMF record with one identifier.
        byte[] stored = Zlib(new byte[expanded]);
        PublisherInputContractTests.WriteUInt32(delayed, 8 + 16, expanded);
        PublisherInputContractTests.WriteUInt32(delayed, 8 + 16 + 28, (uint)stored.Length);
        stored.CopyTo(delayed, 8 + 16 + 34);

        byte[] retired = OfficeCompoundFileWriter.Rewrite(source, new Dictionary<string, byte[]> {
            ["Escher/EscherStm"] = escher, ["Escher/EscherDelayStm"] = delayed
        });

        var exception = PublisherLimitAssert.Throws("MaxInputBytes", () => PublisherDocument.Load(retired));
        Assert.Contains("image processing byte limit", exception.Message);
    }

    private static PublisherParseContext Context() => new(new PublisherLoadOptions(), default);

    private static PublisherQuillText Read(byte[] quill, PublisherParseContext context) =>
        new PublisherQuillTextReader(new PublisherBinaryData(quill, "Quill"), context).Read(Array.Empty<OfficeColor?>());

    private static byte[] Quill(string text, byte[] characterStyle, byte[] paragraphStyle) {
        const int directory = 0x18, header = 0x18 + 8 + 5 * 24;
        byte[] content = Encoding.Unicode.GetBytes(text);
        // One formatting range that ends with the text, followed by its style.
        byte[] Ranges(byte[] style) => UInt16(1).Concat(new byte[6]).Concat(UInt32((uint)(header + content.Length)))
            .Concat(UInt16(14)).Concat(style).ToArray();
        var chunks = new (string Tag, byte[] Bytes)[] {
            ("TEXT", content),
            ("SYID", UInt32(0).Concat(UInt32(1)).Concat(UInt32(1)).ToArray()),
            ("STRS", UInt32(1).Concat(UInt32(4)).Concat(UInt32((uint)text.Length)).ToArray()),
            ("FDPC", Ranges(characterStyle)), ("FDPP", Ranges(paragraphStyle))
        };
        var result = new List<byte>(Encoding.ASCII.GetBytes("CHNKINK "));
        result.AddRange(new byte[directory - result.Count]);
        result.AddRange(new byte[2]); result.AddRange(UInt16((ushort)chunks.Length)); result.AddRange(UInt32(uint.MaxValue));
        int offset = header;
        foreach ((string tag, byte[] bytes) in chunks) {
            result.AddRange(UInt16(24)); result.AddRange(Encoding.ASCII.GetBytes(tag)); result.AddRange(new byte[10]);
            result.AddRange(UInt32((uint)offset)); result.AddRange(UInt32((uint)bytes.Length));
            offset += bytes.Length;
        }
        foreach ((_, byte[] bytes) in chunks) result.AddRange(bytes);
        return result.ToArray();
    }

    private static byte[] Style(IEnumerable<byte[]> fields) => WithLength(fields);
    private static byte[] Block(byte id, byte type, IEnumerable<byte[]> children) =>
        new[] { id, type }.Concat(WithLength(children)).ToArray();
    private static byte[] Scalar(byte id, uint value) => new byte[] { id, 0x22 }.Concat(UInt32(value)).ToArray();
    private static byte[] WithLength(IEnumerable<byte[]> parts) {
        byte[] content = parts.SelectMany(part => part).ToArray();
        return UInt32((uint)content.Length + 4).Concat(content).ToArray();
    }
    private static byte[] UInt16(ushort value) => new[] { (byte)value, (byte)(value >> 8) };
    private static byte[] UInt32(uint value) => new[] { (byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24) };

    private static byte[] Zlib(byte[] content) {
        using var output = new MemoryStream();
        output.WriteByte(0x78); output.WriteByte(0x9C);
        using (var deflate = new DeflateStream(output, CompressionLevel.Optimal, leaveOpen: true)) deflate.Write(content, 0, content.Length);
        uint a = 1, b = 0;
        foreach (byte value in content) { a = (a + value) % 65521; b = (b + a) % 65521; }
        uint checksum = (b << 16) | a;
        output.Write(new[] { (byte)(checksum >> 24), (byte)(checksum >> 16), (byte)(checksum >> 8), (byte)checksum }, 0, 4);
        return output.ToArray();
    }
}
