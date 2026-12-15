using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(24480U, 15840U)]
    [InlineData(12240U, 10000U)]
    public void PageSize_NativeLandscapePreservesElidedDefaultDimensions(uint width, uint height) {
        using WordDocument document = WordDocument.Create();
        WordPageSize settings = document.Sections[0].PageSetup.Size;
        settings.Orientation = OfficePageOrientation.Landscape;
        settings.Width = global::OfficeIMO.OfficeLength.Points((width) / 20D); settings.Height = global::OfficeIMO.OfficeLength.Points((height) / 20D);
        document.AddParagraph("Landscape default dimension");
        using var source = new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument loaded = WordDocument.Load(source);
        Assert.Equal(width, checked((uint?)(loaded.Sections[0].PageSetup.Size.Width?.ToTwips())));
        Assert.Equal(height, checked((uint?)(loaded.Sections[0].PageSetup.Size.Height?.ToTwips())));
        Assert.Equal(OfficePageOrientation.Landscape, loaded.Sections[0].PageSetup.Size.Orientation);
        PdfCore.PdfPageInfo page = Assert.Single(PdfCore.PdfInspector.Inspect(loaded.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report })).Pages);
        Assert.Equal(width / 20D, page.Width);
        Assert.Equal(height / 20D, page.Height);
    }

    public static IEnumerable<object[]> AdditionalWordPaperPresets() {
        object[][] presets = {
            new object[] { WordPaperSize.Tabloid, 15840U, 24480U, (ushort)3 },
            new object[] { WordPaperSize.B4Jis, 14570U, 20636U, (ushort)12 },
            new object[] { WordPaperSize.Envelope9, 5580U, 12780U, (ushort)19 },
            new object[] { WordPaperSize.Envelope10, 5940U, 13680U, (ushort)20 },
            new object[] { WordPaperSize.CSheet, 24480U, 31680U, (ushort)24 },
            new object[] { WordPaperSize.EnvelopeDl, 6236U, 12472U, (ushort)27 },
            new object[] { WordPaperSize.EnvelopeC5, 9184U, 12983U, (ushort)28 },
            new object[] { WordPaperSize.EnvelopeC4, 12983U, 18369U, (ushort)30 },
            new object[] { WordPaperSize.EnvelopeB5, 9978U, 14173U, (ushort)34 },
            new object[] { WordPaperSize.EnvelopeMonarch, 5580U, 10800U, (ushort)37 }
        };
        foreach (object[] preset in presets) {
            foreach (bool landscape in new[] { false, true }) {
                foreach (WordFileFormat format in new[] { WordFileFormat.Docx, WordFileFormat.Doc }) {
                    yield return preset.Concat(new object[] { landscape, format }).ToArray();
                }
            }
        }
    }

    [Theory]
    [MemberData(nameof(AdditionalWordPaperPresets))]
    public void PageSize_AdditionalPresetsSurviveNativeFormatsAndPdf(WordPaperSize preset, uint width, uint height,
        ushort paperCode, bool landscape, WordFileFormat format) {
        using WordDocument document = WordDocument.Create();
        WordPageSize settings = document.Sections[0].PageSetup.Size;
        settings.Orientation = landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
        settings.PaperSize = preset;
        document.AddParagraph("Preset marker");
        Assert.Equal(preset, settings.PaperSize);
        Assert.Equal(paperCode, settings.Code);
        WordPageSizeDefinition definition = WordPageSize.GetDefinition(preset)!;
        Assert.Equal(width, checked((uint)(definition.Width.ToTwips())));
        Assert.Equal(height, checked((uint)(definition.Height.ToTwips())));
        Assert.Equal(paperCode, definition.PaperCode);
        Assert.Empty(new OpenXmlValidator().Validate(WordPartXml.SectionProperties(document.Sections[0])));
        using var source = new MemoryStream(document.ToBytes(format));
        using WordDocument loaded = WordDocument.Load(source);
        WordPageSize reopened = loaded.Sections[0].PageSetup.Size;
        Assert.Empty(new OpenXmlValidator().Validate(WordPartXml.SectionProperties(loaded.Sections[0])));
        Assert.Equal(preset, reopened.PaperSize);
        Assert.Equal(landscape ? height : width, checked((uint?)(reopened.Width?.ToTwips())));
        Assert.Equal(landscape ? width : height, checked((uint?)(reopened.Height?.ToTwips())));
        Assert.Equal(settings.Orientation, reopened.Orientation);
        Assert.Equal("Preset marker", loaded.Paragraphs[0].Text);
        PdfCore.PdfPageInfo page = Assert.Single(PdfCore.PdfInspector.Inspect(loaded.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report })).Pages);
        Assert.Equal((landscape ? height : width) / 20D, page.Width, 3);
        Assert.Equal((landscape ? width : height) / 20D, page.Height, 3);
    }

    [Theory]
    [InlineData(297D, 684D, "missing")]
    [InlineData(515.9D, 728.5D, "missing")]
    [InlineData(123D, 456D, "missing")]
    [InlineData(700D, 400D, "missing")]
    [InlineData(123D, 456D, "empty")]
    [InlineData(123D, 456D, "zero")]
    public void SaveAsPdf_FallbackPageSizeUsesPhysicalDimensions(double width, double height, string sourceGeometry) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditSectionProperties(document.Sections[0], section => {
            section.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.PageSize>()!.Remove();
            if (sourceGeometry == "empty") section.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.PageSize());
            if (sourceGeometry == "zero") section.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.PageSize { Width = 0U, Height = 1000U });
        });
        document.AddParagraph("Default preset");
        PdfCore.PdfPageInfo page = Assert.Single(PdfCore.PdfInspector.Inspect(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            FallbackPageSize = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height)),
            Margins = new global::OfficeIMO.OfficeInsets(OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(10))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report })).Pages);
        Assert.Equal(width, page.Width, 3);
        Assert.Equal(height, page.Height, 3);
    }

    [Theory]
    [InlineData(WordPaperSize.A4, false)]
    [InlineData(WordPaperSize.A5, true)]
    public void PageSize_PhysicalEditsClearPrinterIdentityAndPreserveOrientation(WordPaperSize preset, bool landscape) {
        using var source = new MemoryStream();
        using (var document = WordDocument.Create()) {
            var settings = document.Sections[0].PageSetup.Size;
            settings.PaperSize = WordPaperSize.Letter;
            settings.Orientation = landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
            document.Save(source);
        }
        source.Position = 0;
        using var edited = WordDocument.Load(source);
        var size = edited.Sections[0].PageSetup.Size;
        Assert.Equal((ushort)1, size.Code);
        Assert.Equal(WordPaperSize.Letter, size.PaperSize);
        var beforeInvalid = WordPartXml.SectionProperties(edited.Sections[0]).OuterXml;
        Assert.Throws<ArgumentOutOfRangeException>(() => size.Width = OfficeLength.Emus(-1));
        Assert.Throws<ArgumentOutOfRangeException>(() => size.Height = OfficeLength.Emus(-1));
        Assert.Equal(beforeInvalid, WordPartXml.SectionProperties(edited.Sections[0]).OuterXml);
        var definition = WordPageSize.GetDefinition(preset)!;
        size.Width = landscape ? definition.Height : definition.Width;
        Assert.Null(size.Code);
        // Each axis independently invalidates an explicitly supplied source printer code.
        size.Code = 1;
        size.Height = landscape ? definition.Width : definition.Height;
        Assert.Null(size.Code);
        Assert.Equal(preset, size.PaperSize);
        size.Code = 1;
        Assert.Equal(WordPaperSize.Unknown, size.PaperSize);
        size.Code = null;
        using var output = new MemoryStream();
        edited.Save(output);
        output.Position = 0;
        using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(output, false)) {
            var xml = Assert.Single(package.MainDocumentPart!.Document.Descendants<DocumentFormat.OpenXml.Wordprocessing.PageSize>());
            Assert.Null(xml.Code);
            Assert.Equal((landscape ? definition.Height : definition.Width).ToTwips(), xml.Width!.Value);
            Assert.Equal((landscape ? definition.Width : definition.Height).ToTwips(), xml.Height!.Value);
        }
        output.Position = 0;
        using var loaded = WordDocument.Load(output);
        Assert.Equal(preset, loaded.Sections[0].PageSetup.Size.PaperSize);
        Assert.Equal(landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait,
            loaded.Sections[0].PageSetup.Size.Orientation);
        Assert.Null(loaded.Sections[0].PageSetup.Size.Code);
    }

    [Theory]
    [InlineData(0U)]
    [InlineData(1U)]
    public void PageSize_RecognizesProducerDimensionsWithoutPrinterCode(uint roundingDifference) {
        using WordDocument document = WordDocument.Create();
        WordPageSize settings = document.Sections[0].PageSetup.Size;
        settings.PaperSize = WordPaperSize.A4;
        settings.Code = null;
        settings.Width = global::OfficeIMO.OfficeLength.Points((checked((uint)(WordPageSize.A4.Width.ToTwips())) + roundingDifference) / 20D);
        settings.Height = global::OfficeIMO.OfficeLength.Points((checked((uint)(WordPageSize.A4.Height.ToTwips())) + roundingDifference) / 20D);
        Assert.Equal(WordPaperSize.A4, settings.PaperSize);
    }

    [Fact]
    public void PageSize_ReplacementRetainsSectionSchemaOrder() {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        var validator = new OpenXmlValidator();
        Assert.Empty(validator.Validate(WordPartXml.SectionProperties(section)));
        section.PageSetup.Size.PaperSize = WordPaperSize.Legal;
        Assert.Empty(validator.Validate(WordPartXml.SectionProperties(section)));
    }

    [Fact]
    public void SaveAsPdf_AuthoredWideDimensionsWithoutOrientationRemainWide() {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(700D);
        section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(400D);
        WordPartXml.EditSectionProperties(section, properties => properties.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.PageSize>()!.Orient = null);
        document.AddParagraph("Wide page");
        PdfCore.PdfPageInfo page = Assert.Single(PdfCore.PdfInspector.Inspect(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report })).Pages);
        Assert.Equal(700D, page.Width);
        Assert.Equal(400D, page.Height);
    }
}
