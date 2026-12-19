using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class OfficePageSelectorTests {
    [Fact]
    public void BoundedResolutionRejectsRepeatsAndLargeRangesBeforeRetainingUnboundedPages() {
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficePageSelector.Parse("all").Resolve(int.MaxValue, 2));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficePageSelector.Parse("last,last,last").Resolve(5, 2));
        Assert.Equal([5, 1], OfficePageSelector.Parse("last,1").Resolve(5, 2));
    }
    [Theory]
    [InlineData("last", new[] { 6 })]
    [InlineData("end-2", new[] { 4 })]
    [InlineData("z-1", new[] { 5 })]
    [InlineData("5-2", new[] { 5, 4, 3, 2 })]
    [InlineData("last..last-3", new[] { 6, 5, 4, 3 })]
    [InlineData("odd", new[] { 1, 3, 5 })]
    [InlineData("even", new[] { 2, 4, 6 })]
    [InlineData("all,!1,!last", new[] { 2, 3, 4, 5 })]
    [InlineData("!odd", new[] { 2, 4, 6 })]
    [InlineData("last,1..3,!2", new[] { 6, 1, 3 })]
    public void Resolve_SupportsRelativeReverseParityAndExclusionTerms(string expression, int[] expected) {
        OfficePageSelector selector = OfficePageSelector.Parse(expression);

        Assert.Equal(expected, selector.Resolve(6));
        Assert.Equal(expected, selector.ResolveSelection(6).ToString().Split(',').Select(int.Parse));
    }

    [Fact]
    public void Parse_PreservesOrderedDuplicatesUntilAnOperationChoosesToDeduplicate() {
        OfficePageSelector selector = OfficePageSelector.Parse("3,1..2,2");

        Assert.Equal(new[] { 3, 1, 2, 2 }, selector.Resolve(4));
    }

    [Theory]
    [InlineData("")]
    [InlineData("1,,2")]
    [InlineData("!")]
    [InlineData("last+")]
    [InlineData("0")]
    public void TryParse_RejectsMalformedSelectors(string expression) {
        Assert.False(OfficePageSelector.TryParse(expression, out _));
    }

    [Fact]
    public void Resolve_SelectsNamedPartsInCallerOrder() {
        string[] sheets = { "Summary", "Data", "2024", "Q1; Q2" };

        Assert.Equal(new[] { 2, 1 }, OfficePageSelector.Parse("data,Summary").Resolve(sheets, 10));
        Assert.Equal(new[] { 3, 4 }, OfficePageSelector.Parse("\"2024\", \"Q1; Q2\"").Resolve(sheets, 10));
        Assert.Equal(new[] { 1, 3, 4 }, OfficePageSelector.Parse("all,!Data").Resolve(sheets, 10));
        Assert.Throws<ArgumentException>(() => OfficePageSelector.Parse("Archive").Resolve(sheets, 10));
        Assert.Throws<ArgumentException>(() => OfficePageSelector.Parse("Summary").Resolve(4));
        // Quotes keep a name exactly as written, spaces included.
        Assert.Equal(new[] { 2 }, OfficePageSelector.Parse("\" Data \"").Resolve(new[] { "Data", " Data " }, 10));
        Assert.Equal(new[] { 2 }, OfficePageSelector.Parse("\"Data\"\"2024\"").Resolve(new[] { "Data", "Data\"2024" }, 10));
    }

    [Fact]
    public void Resolve_RejectsOutOfRangeAndEmptySelections() {
        Assert.Throws<ArgumentOutOfRangeException>(() => OfficePageSelector.Parse("last-6").Resolve(6));
        Assert.Throws<InvalidOperationException>(() => OfficePageSelector.Parse("all,!all").Resolve(6));
    }

    [Fact]
    public void DocumentOperations_ResolveSelectorsAgainstTheActualDocument() {
        byte[] source = CreateSixPageDocument();
        OfficePageSelector reverseWithoutFourth = OfficePageSelector.Parse("last..2,!4");

        IReadOnlyList<string> selectedText = PdfDocument.Load(source).Reader.TextByPage(reverseWithoutFourth);
        PdfDocument extracted = PdfDocument.Load(source).Pages.Extract(reverseWithoutFourth);
        PdfDocument deleted = PdfDocument.Load(source).Edited(copy => copy.Pages.Remove(OfficePageSelector.Parse("odd")));
        PdfOperationResult<PdfDocument> reordered = PdfDocument.Load(source).Pages.ReorderResult(OfficePageSelector.Parse("last..1"));

        Assert.Equal(new[] { "Page 6", "Page 5", "Page 3", "Page 2" }, selectedText.Select(static text => text.Trim()));
        Assert.Equal(4, extracted.Inspect().PageCount);
        Assert.Equal(new[] { "Page 6", "Page 5", "Page 3", "Page 2" }, extracted.Reader.TextByPage().Select(static text => text.Trim()));
        Assert.Equal(3, deleted.Inspect().PageCount);
        Assert.True(reordered.Succeeded, string.Join(Environment.NewLine, reordered.Diagnostics));
        Assert.Equal(new[] { "Page 6", "Page 5", "Page 4", "Page 3", "Page 2", "Page 1" }, reordered.RequireValue().Reader.TextByPage().Select(static text => text.Trim()));
    }

    private static byte[] CreateSixPageDocument() {
        PdfDocument document = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Page 1"));
        for (int page = 2; page <= 6; page++) {
            document.PageBreak().Paragraph(paragraph => paragraph.AddText("Page " + page));
        }

        return document.ToBytes();
    }
}
