using OfficeIMO.Word;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(false, false, OfficeLineSpacingRule.Multiple)]
        [InlineData(false, true, OfficeLineSpacingRule.Multiple)]
        [InlineData(true, false, OfficeLineSpacingRule.Multiple)]
        [InlineData(true, true, OfficeLineSpacingRule.Multiple)]
        [InlineData(false, false, OfficeLineSpacingRule.AtLeast)]
        [InlineData(false, true, OfficeLineSpacingRule.AtLeast)]
        [InlineData(true, false, OfficeLineSpacingRule.AtLeast)]
        [InlineData(true, true, OfficeLineSpacingRule.AtLeast)]
        public void SaveAsPdf_NaturalAndMinimumLineAlignmentRetainsMixedRunMetrics(bool nativeDoc, bool table,
            OfficeLineSpacingRule rule) {
            using PdfPigDocument pdf = PdfPigDocument.Open(CreateLineAlignmentPdf("direct", "top", nativeDoc, table, rule));
            AssertLineAlignmentDifference(pdf, 7.08D);
        }
    }
}
