using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentParagraphAlignmentConversionTests {
    [Theory]
    [InlineData(OfficeAlignment.Left)]
    [InlineData(OfficeAlignment.Right)]
    public void OdtPhysicalAlignmentRemainsPhysicalInRightToLeftParagraphs(
        OfficeAlignment alignment) {
        OdtDocument source = OdtDocument.Create();
        OdtParagraph paragraph = source.AddParagraph("Physical alignment");
        paragraph.Alignment = alignment;
        paragraph.WritingMode = "rl-tb";

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        WordParagraphInfo converted = Assert.Single(target.Inspect().Sections
            .SelectMany(section => section.Elements).OfType<WordParagraphInfo>());

        // Word shows a right-to-left paragraph that is stored as left aligned at the right.
        Assert.Equal(alignment == OfficeAlignment.Left ? OfficeAlignment.Right : OfficeAlignment.Left, converted.Alignment);
        Assert.True(converted.IsRightToLeft);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping =>
            mapping.Feature == "paragraph-formatting" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);

        OdtParagraph roundTrip = Assert.Single(target.ConvertToOdtWithEvidence().Value.Paragraphs);
        Assert.Equal(alignment, roundTrip.Alignment);
        Assert.True(roundTrip.RightToLeft);
    }
}
