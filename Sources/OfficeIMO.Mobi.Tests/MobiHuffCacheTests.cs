using System.Xml.Linq;


namespace OfficeIMO.Mobi.Tests;

public sealed class MobiHuffCacheTests {
    [Fact]
    public void ReadsValidTextAfterTheHuffPhraseCacheFills() {
        // Each record expands through 32 distinct phrases to the same 4 KiB
        // literal. All expansions occupy more than 16 MiB if cached separately.
        const int depth = 32;
        const int textRecords = 129;
        const int textRecordSize = 4096;
        const int phraseCount = depth * textRecords + 1;
        const int textLength = textRecordSize * textRecords;
        using var source = new MemoryStream();
        Kf8Binary.WriteDatabase(source, "Cache pressure", BookRecords(), MobiReader.MaximumInputBytes, CancellationToken.None);
        source.Position = 0;

        var imported = MobiReader.Import(source);
        var chapter = imported.Value.GetContentXml(Assert.Single(imported.Value.Spine).ManifestId);
        string text = chapter.Root!.Element(XName.Get("body", "http://www.w3.org/1999/xhtml"))!.Value;
        Assert.Equal(textLength, text.Length);
        Assert.Equal(new string('Q', textLength), text);

        static IReadOnlyList<byte[]> BookRecords() {
            const int mobiHeaderLength = 104;
            var header = new byte[16 + mobiHeaderLength];
            Kf8Binary.Word(header, 0, 17480);
            Kf8Binary.Number(header, 4, textLength);
            Kf8Binary.Word(header, 8, textRecords);
            Kf8Binary.Word(header, 10, textRecordSize);
            "MOBI"u8.CopyTo(header.AsSpan(16));
            Kf8Binary.Number(header, 20, mobiHeaderLength);
            Kf8Binary.Number(header, 28, 65001);
            Kf8Binary.Number(header, 36, 6);
            Kf8Binary.Number(header, 108, -1);
            Kf8Binary.Number(header, 112, textRecords + 1);
            Kf8Binary.Number(header, 116, 3);

            var records = new List<byte[]> { header };
            for (int i = 0; i < textRecords; i++) records.Add(Code(i * depth));
            records.Add(HuffmanTable());
            records.Add(PhraseTable(0, 4096));
            records.Add(PhraseTable(4096, phraseCount));
            return records;
        }

        static byte[] HuffmanTable() {
            const int prefixTable = 24;
            const int boundsTable = prefixTable + 256 * 4;
            byte[] record = Kf8Binary.Header("HUFF", boundsTable + 32 * 8);
            Kf8Binary.Number(record, 4, prefixTable);
            Kf8Binary.Number(record, 8, prefixTable);
            Kf8Binary.Number(record, 12, boundsTable);
            // These fixed-width, 16-bit codes use the range table for lookup.
            for (int i = 0; i < 256; i++) Kf8Binary.Number(record, prefixTable + i * 4, 16);
            Kf8Binary.Number(record, boundsTable + (16 - 1) * 8 + 4, phraseCount - 1);
            return record;
        }

        static byte[] PhraseTable(int start, int end) {
            const int headerSize = 16;
            int phraseData = (end - start) * 2;
            int literalSize = end == phraseCount ? textRecordSize - 2 : 0;
            byte[] record = Kf8Binary.Header("CDIC", headerSize + (end - start) * 6 + literalSize);
            Kf8Binary.Number(record, 4, headerSize);
            Kf8Binary.Number(record, 8, phraseCount);
            Kf8Binary.Number(record, 12, 12);
            for (int i = start; i < end; i++, phraseData += 4) {
                Kf8Binary.Word(record, headerSize + (i - start) * 2, phraseData);
                int offset = headerSize + phraseData;
                if (i == phraseCount - 1) {
                    Kf8Binary.Word(record, offset, 0x8000 | textRecordSize);
                    record.AsSpan(offset + 2, textRecordSize).Fill((byte)'Q');
                } else {
                    Kf8Binary.Word(record, offset, 2);
                    Code((i + 1) % depth == 0 ? phraseCount - 1 : i + 1).CopyTo(record, offset + 2);
                }
            }
            return record;
        }

        static byte[] Code(int phrase) {
            var bytes = new byte[2];
            Kf8Binary.Word(bytes, 0, phraseCount - 1 - phrase);
            return bytes;
        }
    }
}
