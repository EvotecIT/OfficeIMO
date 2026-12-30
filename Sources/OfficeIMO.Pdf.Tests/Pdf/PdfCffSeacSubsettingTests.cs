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
        Assert.Throws<InvalidDataException>(() => OfficeCffSeacOutline.Flatten(font, 3, new OfficeCffOperationBudget(10)));
    }

    [Fact]
    public void RejectsAnUnknownStandardEncodingAccentWithoutWritingACompactProgram() {
        byte[] cff = ReadCff(ReadFixture(), out int glyphCount);
        OfficeCffFontData font = OfficeCffFontData.ParseNameKeyedCff1(cff, glyphCount);
        OfficeCffFontData.CffSlice program = font.GetCharString(3);
        Assert.Equal(new byte[] { 247, 86, 14 }, cff.Skip(program.Offset + program.Length - 3).Take(3));
        cff[program.Offset + program.Length - 2] = 90; // 198 (breve), absent from the source charset.
        Assert.Null(OfficeCffCidSubsetter.TryCreate(cff, new[] { 3 }, glyphCount));
    }

    [Theory]
    [InlineData("random")]
    [InlineData("computed")]
    [InlineData("nested")]
    public void KeepsTheSourceCffWhenAnAccentComponentCannotBeFlattened(string component) {
        byte[] source = ReadFixture();
        byte[] cff = ReadCff(source, out int glyphCount, out int cffStart);
        OfficeCffFontData font = OfficeCffFontData.ParseNameKeyedCff1(cff, glyphCount);
        OfficeCffFontData.CffSlice program = font.GetCharString(1); // A, the base of GID 3 (Aacute).
        byte[] operators = component switch {
            "random" => new byte[] { 12, 23, 12, 18, 139, 139, 21, 159, 139, 5 }, // random drop 0 0 rmoveto 20 0 rlineto
            // Choose the horizontal start from a comparison involving (1 / 3) * 3.
            "computed" => new byte[] { 239, 248, 36, 140, 140, 142, 12, 12, 142, 12, 24, 12, 22, 22, 159, 6 },
            "nested" => new byte[] { 139, 139, 247, 86, 247, 86 }, // Compose A from two acute glyphs.
            _ => throw new ArgumentOutOfRangeException(nameof(component))
        };
        int padding = program.Length - operators.Length - 1;
        Assert.True(padding >= 0 && padding % 2 == 0);
        for (int offset = 0; offset < padding; offset += 2) {
            cff[program.Offset + offset] = 12; // dotsection, a two-byte no-op.
            cff[program.Offset + offset + 1] = 0;
        }
        operators.CopyTo(cff, program.Offset + padding);
        cff[program.Offset + program.Length - 1] = 14;
        cff.CopyTo(source, cffStart);

        Assert.Null(OfficeCffCidSubsetter.TryCreate(cff, new[] { 3 }, glyphCount));
        PdfOpenTypeCffFontProgram embedding = PdfOpenTypeCffFontProgram.Parse(source, "OfficeIMO Accent Proof");
        embedding.EncodeTextAsGlyphHex("Á");
        PdfOpenTypeCffCompactFontFile fallback = embedding.BuildCompactOpenTypeFontFilePlan(allowCidKeyedCff: true);
        Assert.Equal("OpenType", fallback.FontFileSubtype);
        Assert.Equal(cff, ReadCff(fallback.Data, out int embeddedGlyphCount));
        Assert.Equal(glyphCount, embeddedGlyphCount);

        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressEmbeddedFonts = false }
            .ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
            .EmbedStandardFont(PdfStandardFont.Helvetica, source, "OfficeIMO Accent Proof");
        byte[] pdf = PdfDocument.Create(options).Paragraph(p => p.AddText("Á")).ToBytes();
        Assert.Contains("/Subtype /OpenType", Encoding.ASCII.GetString(pdf), StringComparison.Ordinal);
        Assert.Contains("Á", PdfDocument.Load(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.Contains(report.Warnings, warning => warning.Code == "opentype-cff-charstrings-not-subset"
            && warning.Severity == OfficeDiagnosticSeverity.Information);
        Assert.False(report.HasLoss);
    }

    private static byte[] ReadFixture() => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources",
        "OfficeIMO.TestAssets", "Fonts", "OfficeIMOAccentProof-Regular.otf"));

    private static byte[] ReadCff(byte[] font, out int glyphCount) => ReadCff(font, out glyphCount, out _);

    private static byte[] ReadCff(byte[] font, out int glyphCount, out int cffStart) {
        int tableCount = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4, 2));
        int[] directory = Enumerable.Range(0, tableCount).Select(index => 12 + index * 16).ToArray();
        int maxp = directory.Single(offset => font.AsSpan(offset, 4).SequenceEqual("maxp"u8));
        int maxpStart = checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(maxp + 8, 4)));
        glyphCount = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(maxpStart + 4, 2));
        int cff = directory.Single(offset => font.AsSpan(offset, 4).SequenceEqual("CFF "u8));
        cffStart = checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(cff + 8, 4)));
        int cffLength = checked((int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(cff + 12, 4)));
        return font.AsSpan(cffStart, cffLength).ToArray();
    }
}
