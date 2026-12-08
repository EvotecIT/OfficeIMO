using System.Buffers.Binary;
using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

// PowerPoint for Mac asks to repair packages whose entries use data descriptors with ZIP64 local headers, so every
// entry of a saved document carries its CRC and sizes in a plain local header, on first save and after an edit.
public class OfficePackageZipStructureTests {
    [Fact]
    public void Word_documents_save_every_entry_with_sizes_in_its_local_header() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("One");
            document.Save();
        }
        AssertPlainEntries(stream.ToArray());

        stream.Position = 0;
        using var edited = new MemoryStream();
        using (WordDocument document = WordDocument.Load(stream)) {
            document.AddParagraph("Two");
            document.Save(edited);
        }
        AssertPlainEntries(edited.ToArray());
    }

    [Fact]
    public void Excel_workbooks_save_every_entry_with_sizes_in_its_local_header() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(stream)) {
            document.AddSheet("Data").Cell(1, 1).Value(42.25d);
            document.Save();
        }
        AssertPlainEntries(stream.ToArray());

        stream.Position = 0;
        using var edited = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Load(stream)) {
            document.Sheets[0].Cell(2, 1).Value("Two");
            document.Save(edited);
        }
        AssertPlainEntries(edited.ToArray());
    }

    [Fact]
    public void PowerPoint_presentations_save_every_entry_with_sizes_in_its_local_header() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide().AddTextBox("One");
            presentation.Save();
        }
        AssertPlainEntries(stream.ToArray());

        stream.Position = 0;
        using (PowerPointDocument presentation = PowerPointDocument.Load(stream)) {
            presentation.Slides[0].AddTextBox("Two");
            presentation.Save();
        }
        AssertPlainEntries(stream.ToArray());
    }

    private static void AssertPlainEntries(byte[] package) {
        int end = package.Length - 22;
        while (end > 0 && BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(end)) != 0x06054B50U) end--;
        Assert.True(end > 0, "The package has no end of central directory record.");
        int count = BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(end + 10));
        int entry = checked((int)BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(end + 16)));
        Assert.True(count > 3);
        for (int index = 0; index < count; index++) {
            Assert.Equal(0x02014B50U, BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(entry)));
            ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(entry + 8));
            uint crc = BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(entry + 16));
            uint compressed = BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(entry + 20));
            uint size = BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(entry + 24));
            int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(entry + 28));
            int extraLength = BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(entry + 30));
            int commentLength = BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(entry + 32));
            int local = checked((int)BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(entry + 42)));
            string name = Encoding.UTF8.GetString(package, entry + 46, nameLength);

            Assert.True((flags & 0x8) == 0, name + " uses a data descriptor.");
            Assert.Equal(0x04034B50U, BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(local)));
            Assert.True(BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(local + 4)) == 20, name + " needs a newer ZIP version than 2.0.");
            Assert.True((BinaryPrimitives.ReadUInt16LittleEndian(package.AsSpan(local + 6)) & 0x8) == 0, name + " uses a data descriptor.");
            Assert.Equal(crc, BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(local + 14)));
            Assert.Equal(compressed, BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(local + 18)));
            Assert.Equal(size, BinaryPrimitives.ReadUInt32LittleEndian(package.AsSpan(local + 22)));
            entry += 46 + nameLength + extraLength + commentLength;
        }
    }
}
