using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentParagraphAlignmentConversionTests {
    [Theory]
    [InlineData(OfficeAlignment.Left, "Left")]
    [InlineData(OfficeAlignment.Right, "Right")]
    public void OdtPhysicalAlignmentRemainsPhysicalInRightToLeftParagraphs(
        OfficeAlignment alignment,
        string expectedWordAlignment) {
        OdtDocument source = OdtDocument.Create();
        OdtParagraph paragraph = source.AddParagraph("Physical alignment");
        paragraph.Alignment = alignment;
        paragraph.WritingMode = "rl-tb";

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        WordParagraphInfo converted = Assert.Single(target.Inspect().Sections
            .SelectMany(section => section.Elements).OfType<WordParagraphInfo>());

        Assert.Equal(expectedWordAlignment, converted.Alignment);
        Assert.True(converted.IsRightToLeft);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping =>
            mapping.Feature == "paragraph-formatting" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);

        OdtParagraph roundTrip = Assert.Single(target.ConvertToOpenDocumentWithEvidence().Value.Paragraphs);
        Assert.Equal(alignment, roundTrip.Alignment);
        Assert.True(roundTrip.IsRightToLeft);
    }
}
