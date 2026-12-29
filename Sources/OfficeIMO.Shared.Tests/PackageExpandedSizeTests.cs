using System.IO.Compression;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class PackageExpandedSizeTests {
    private const uint Stated = 1_200_000_000;

    [Fact]
    public void AMemberCannotStateMoreThanItsDataCanHold() {
        byte[] package = Pack(archive => Write(archive, "part.bin", new byte[4096]));
        StateLength(package, "part.bin", 100_000_000);

        using OfficeZipPackageReader reader = OfficeZipPackageReader.Open(new MemoryStream(package));
        var error = Assert.Throws<InvalidDataException>(() => reader.TryRead("part.bin", out _));
        Assert.Contains("cannot reach", error.Message);
    }

    [Theory]
    [InlineData("docx", false)]
    [InlineData("docx", true)]
    [InlineData("xlsx", false)]
    [InlineData("pptx", false)]
    [InlineData("pptx", true)]
    public void AnOrdinaryLoadRefusesAPackageThatUnpacksFarBeyondItsSize(string format, bool readOnly) {
        byte[] package = Oversized(format);

        var error = Assert.Throws<OfficeLimitExceededException>(() => Load(format, package, readOnly, null));
        Assert.Equal("MaxTotalUncompressedBytes", error.LimitName);
        Assert.Contains("PackageSecurity", error.Message);

        // Limits of the caller take the place of the default one.
        Load(format, package, readOnly, new OfficePackageSecurityOptions {
            MaxTotalUncompressedBytes = 2L * Stated, MaxPartUncompressedBytes = 2L * Stated, MaxCompressionRatio = 2000D
        });
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("pptx")]
    public void DataBeforeThePackageDoesNotHideItsSize(string format) =>
        Assert.Throws<OfficeLimitExceededException>(() => Load(format, MoveBehindOtherData(Oversized(format)), readOnly: false, null));

    [Fact]
    public void ASmallPackageHasTheSameLimit() {
        var error = Assert.Throws<OfficeLimitExceededException>(() => Load("docx", Oversized("docx", extraBytes: 1000), readOnly: false, null));
        Assert.Equal("MaxTotalUncompressedBytes", error.LimitName);
    }

    [Fact]
    public void AFileBackedWorkbookHasNoDefaultLimit() {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".xlsx");
        File.WriteAllBytes(path, Oversized("xlsx"));
        try {
            using ExcelDocument workbook = ExcelDocument.Load(path, new ExcelLoadOptions { FileBacked = true });
            Assert.Single(workbook.Sheets);
        } finally {
            File.Delete(path);
        }
    }

    private static void Load(string format, byte[] package, bool readOnly, OfficePackageSecurityOptions? limits) {
        OfficeDocumentAccessMode access = readOnly ? OfficeDocumentAccessMode.ReadOnly : OfficeDocumentAccessMode.ReadWrite;
        using var stream = new MemoryStream(package);
        using IDisposable document = format switch {
            "docx" => WordDocument.Load(stream, new WordLoadOptions { AccessMode = access, PackageSecurity = limits }),
            "xlsx" => ExcelDocument.Load(stream, new ExcelLoadOptions { AccessMode = access, PackageSecurity = limits }),
            _ => PowerPointDocument.Load(stream, new PowerPointLoadOptions { AccessMode = access, PackageSecurity = limits })
        };
    }

    // The extra part stays unread, so only the directory says how large it is.
    private static byte[] Oversized(string format, int extraBytes = 1_250_000) {
        using var source = new MemoryStream();
        if (format == "docx") {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Harbour log");
            document.Save(source);
        } else if (format == "xlsx") {
            using ExcelDocument workbook = ExcelDocument.Create();
            workbook.AddSheet("Log").CellValue(1, 1, "Harbour log");
            workbook.Save(source);
        } else {
            using PowerPointDocument deck = PowerPointDocument.Create();
            deck.AddSlide().AddTextBox("Harbour log");
            deck.Save(source);
        }
        var noise = new byte[extraBytes];
        new Random(5).NextBytes(noise);
        using var package = new MemoryStream();
        source.Position = 0;
        source.CopyTo(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) Write(archive, "docProps/extra.xml", noise);
        byte[] bytes = package.ToArray();
        StateLength(bytes, "docProps/extra.xml", Stated);
        return bytes;
    }

    private static byte[] Pack(Action<ZipArchive> write) {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) write(archive);
        return stream.ToArray();
    }

    private static void Write(ZipArchive archive, string name, byte[] content) {
        using Stream entry = archive.CreateEntry(name, CompressionLevel.Fastest).Open();
        entry.Write(content, 0, content.Length);
    }

    /// <summary>Puts four bytes before the package and corrects the positions its directory states.</summary>
    private static byte[] MoveBehindOtherData(byte[] package) {
        byte[] moved = new byte[4].Concat(package).ToArray();
        int end = moved.Length - 22, header = Move(end + 16);
        for (int left = BitConverter.ToUInt16(moved, end + 10); left > 0; left--) {
            Move(header + 42);
            header += 46 + BitConverter.ToUInt16(moved, header + 28) + BitConverter.ToUInt16(moved, header + 30) + BitConverter.ToUInt16(moved, header + 32);
        }
        return moved;

        int Move(int field) {
            int position = BitConverter.ToInt32(moved, field) + 4;
            BitConverter.GetBytes(position).CopyTo(moved, field);
            return position;
        }
    }

    /// <summary>Changes the uncompressed length of a member in its local and its central header.</summary>
    private static void StateLength(byte[] package, string name, uint length) {
        byte[] text = System.Text.Encoding.ASCII.GetBytes(name);
        int changed = 0;
        for (int index = 46; index + text.Length <= package.Length; index++) {
            if (!package.AsSpan(index, text.Length).SequenceEqual(text)) continue;
            int field = Signature(index - 30, 0x04034b50) ? index - 8 : Signature(index - 46, 0x02014b50) ? index - 22 : -1;
            if (field < 0) continue;
            BitConverter.GetBytes(length).CopyTo(package, field);
            changed++;
        }
        // The first member of an archive starts before the search does.
        if (changed == 1 && Signature(0, 0x04034b50) && package.AsSpan(30, text.Length).SequenceEqual(text)) {
            BitConverter.GetBytes(length).CopyTo(package, 22);
            changed++;
        }
        Assert.Equal(2, changed);

        bool Signature(int position, uint value) => position >= 0 && BitConverter.ToUInt32(package, position) == value;
    }
}
