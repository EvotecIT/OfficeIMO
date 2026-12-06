using System.Buffers.Binary;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfCffSeacSubsettingTests {
    [Fact]
    public void WritesACompactCidFontAndExtractsBothAccentWidthForms() {
        const string text = "Á A Ă Á";
        byte[] source = ReadFixture();
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false, CompressEmbeddedFonts = false }
            .ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
            .EmbedStandardFont(PdfStandardFont.Helvetica, source, "OfficeIMO Accent Proof");
        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText(text);

        byte[] bytes = document.ToBytes();
        string content = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/Subtype /CIDFontType0C", content, StringComparison.Ordinal);
        Assert.Contains(text, PdfDocument.Load(bytes).ExtractText(), StringComparison.Ordinal);
        PdfPrintProductionStructureEvidence evidence = PdfReadDocument.Open(bytes).InspectPrintProductionStructure();
        Assert.Equal(1, evidence.FontResourceCount);
        Assert.Equal(0, evidence.UninspectableFontResourceCount);
        Assert.False(report.HasLoss);
    }

    [Fact]
    public void AccentComponentsConsumeSharedExecutionAllowance() {
        byte[] cff = ReadCff(ReadFixture(), out int glyphCount);
        OfficeCffFontData font = OfficeCffFontData.ParseNameKeyedCff1(cff, glyphCount);
        // GID 3 is Aacute. The allowance can reach its endchar but cannot draw both component paths.
        Assert.Throws<InvalidDataException>(() => PdfCffSeacOutline.Flatten(font, 3, new OfficeCffOperationBudget(10)));
    }

    [Fact]
    public void RejectsAnUnknownStandardEncodingAccentWithoutWritingACompactProgram() {
        byte[] cff = ReadCff(ReadFixture(), out int glyphCount);
        OfficeCffFontData font = OfficeCffFontData.ParseNameKeyedCff1(cff, glyphCount);
        OfficeCffFontData.CffSlice program = font.GetCharString(3);
        Assert.Equal(new byte[] { 247, 86, 14 }, cff.Skip(program.Offset + program.Length - 3).Take(3));
        cff[program.Offset + program.Length - 2] = 90; // 198 (breve), absent from the source charset.
        Assert.Null(PdfCffCidSubsetter.TryCreate(cff, new[] { 3 }, glyphCount));
    }

    private static byte[] ReadFixture() => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources",
        "OfficeIMO.TestAssets", "Fonts", "OfficeIMOAccentProof-Regular.otf"));

    private static byte[] ReadCff(byte[] font, out int glyphCount) {
        int tableCount = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4, 2));
        int[] directory = Enumerable.Range(0, tableCount).Select(index => 12 + index * 16).ToArray();
        int maxp = directory.Single(offset => font.AsSpan(offset, 4).SequenceEqual("maxp"u8));
        int maxpStart = checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(maxp + 8, 4)));
        glyphCount = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(maxpStart + 4, 2));
        int cff = directory.Single(offset => font.AsSpan(offset, 4).SequenceEqual("CFF "u8));
        int cffStart = checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(cff + 8, 4)));
        int cffLength = checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(cff + 12, 4)));
        return font.AsSpan(cffStart, cffLength).ToArray();
    }
}
