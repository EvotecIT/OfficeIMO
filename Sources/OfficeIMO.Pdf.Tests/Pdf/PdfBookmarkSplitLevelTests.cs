using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfBookmarkSplitLevelTests {
    [Fact]
    public void LevelSectionsRetainNestedPagesAndStopAtOuterSections() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions { CreateOutlineFromHeadings = true })
            .H1("Chapter One").Paragraph(p => p.AddText("Opening body"))
            .PageBreak().H2("Nested section").Paragraph(p => p.AddText("Nested body"))
            .PageBreak().H1("Chapter Two").Paragraph(p => p.AddText("Next chapter body"))
            .ToBytes();
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(source));
        Assert.Equal(3, document.Pages.BookmarkPageRanges().Count);
        var chapters = document.Pages.BookmarkPageRanges(1);
        Assert.Equal(2, chapters.Count);
        Assert.Equal((1, 2), (chapters[0].FirstPage, chapters[0].LastPage));
        Assert.Equal((3, 3), (chapters[1].FirstPage, chapters[1].LastPage));
        var nested = Assert.Single(document.Pages.BookmarkPageRanges(2, new[] { "Nested section" }, CancellationToken.None));
        Assert.Equal((2, 2), (nested.FirstPage, nested.LastPage));
        using PdfDocument extracted = document.Pages.Extract(OfficePageSelector.FromRange(chapters[0].FirstPage, chapters[0].LastPage));
        Assert.Contains("Nested body", extracted.Read().Text, System.StringComparison.Ordinal);
        Assert.DoesNotContain("Next chapter body", extracted.Read().Text, System.StringComparison.Ordinal);
        Assert.Throws<System.ArgumentException>(() => document.Pages.BookmarkPageRanges(1, "Nested section"));
        Assert.Throws<System.OperationCanceledException>(() => document.Pages.BookmarkPageRanges(1, System.Array.Empty<string>(), new CancellationToken(true)));
    }
}
