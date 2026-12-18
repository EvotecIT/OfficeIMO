using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfHeadingHierarchyTests {
    [Theory]
    [InlineData(4, true)]
    [InlineData(7, true)]
    [InlineData(9, true)]
    [InlineData(4, false)]
    [InlineData(7, false)]
    [InlineData(9, false)]
    public void SparseHeadingLevels_KeepTaggedDepthAndUseOutlinesAsFallback(int level, bool tagged) {
        var document = PdfDocument.Create(new PdfCreateOptions { CreateOutlineFromHeadings = true });
        if (tagged) document.TaggedPdfCatalogMarkers();
        document.Content.Heading("ParentHeading", 1).Heading("SparseHeading", level);
        byte[] bytes = document.ToBytes();
        Assert.Equal(2, Assert.Single(Assert.Single(PdfInspector.Inspect(bytes).Bookmarks).Children).Level);
        var heading = Assert.Single(PdfDocumentReadResult.Load(bytes).Headings, item => item.Text == "SparseHeading");
        Assert.Equal(tagged ? level : 2, heading.Level);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AdapterHeading_RetainsStyledRunsWithoutChangingOutlineTitle(bool columns) {
        var document = PdfDocument.Create(new PdfCreateOptions { CreateOutlineFromHeadings = true });
        document.TaggedPdfCatalogMarkers();
        PdfParagraph captured = null!;
        const string uri = "https://example.com/inline-heading";
        void AddHeading(PdfContentBuilder content) => content.Heading(9, "Outline title", builder => {
            captured = builder;
            builder.AddText("PlainMarker ");
            builder.RunDefaults.Italic = true;
            builder.AddText("ItalicMarker ");
            builder.RunDefaults.Italic = false;
            builder.AddHyperlink("LinkedMarker", uri);
            builder.RunDefaults.Baseline = OfficeTextBaseline.Superscript;
            builder.AddText("2");
        }, OfficeAlignment.Left, null, new PdfHeadingStyle { FontSize = global::OfficeIMO.OfficeLength.Points(12) });
        if (columns) document.Content.Columns(AddHeading);
        else AddHeading(document.Content);
        captured.AddText("Late mutation");

        byte[] bytes = document.ToBytes();
        var spans = PdfReadDocument.Open(bytes).Pages.SelectMany(page => page.GetTextSpans()).ToArray();
        Assert.Contains(spans, span => span.Text.Contains("ItalicMarker") && span.Italic);
        Assert.DoesNotContain(spans, span => span.Text.Contains("Late mutation"));
        var logical = PdfDocumentReadResult.Load(bytes);
        Assert.Single(logical.GetLinksByUri(uri));
        Assert.Equal(9, Assert.Single(logical.Headings, heading => heading.Text.Contains("PlainMarker")).Level);
        Assert.Equal("Outline title", Assert.Single(PdfInspector.Inspect(bytes).Bookmarks).Title);
    }

    [Fact]
    public void Heading_PreservesNineAuthoredLevelsWithEqualFontSizes() {
        var document = PdfDocument.Create(new PdfCreateOptions { CreateOutlineFromHeadings = true });
        document.TaggedPdfCatalogMarkers();
        for (int level = 1; level <= 9; level++) {
            document.Content.Heading("HeadingLevel" + level, level, style: new PdfHeadingStyle { FontSize = global::OfficeIMO.OfficeLength.Points(12) });
        }

        byte[] bytes = document.ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes);
        PdfDocumentInfo logicalInfo = PdfDocument.Load(bytes).Inspect();
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(logicalInfo.TaggedContent);
        for (int level = 1; level <= 9; level++) {
            var heading = Assert.Single(logical.Headings, h => h.Text == "HeadingLevel" + level);
            Assert.Equal(level, heading.Level);
            Assert.Contains("H" + level, tagged.StructureTypes);
        }
        Assert.Equal(3, tagged.RoleMap.Count);
        foreach (string role in new[] { "H7", "H8", "H9" }) Assert.Equal("H6", tagged.RoleMap[role]);

        PdfBookmarkItem outline = Assert.Single(PdfInspector.Inspect(bytes).Bookmarks);
        for (int level = 1; level <= 9; level++) {
            Assert.Equal("HeadingLevel" + level, outline.Title);
            Assert.Equal(level, outline.Level);
            if (level < 9) outline = Assert.Single(outline.Children);
            else Assert.Empty(outline.Children);
        }
    }

    [Fact]
    public void DeepSectionHeading_UsesTheSameRoleMappingAndSemanticDepth() {
        var document = PdfDocument.Create().TaggedPdfCatalogMarkers();
        document.Content.Section("DeepSectionHeading", _ => { }, new PdfSectionOptions { Level = 9 });
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(document.ToBytes());
        PdfDocumentInfo logicalInfo = PdfDocument.Load(document.ToBytes()).Inspect();
        Assert.Equal(9, Assert.Single(logical.Headings, h => h.Text == "DeepSectionHeading").Level);
        Assert.Equal("H6", Assert.IsType<PdfTaggedContentInfo>(logicalInfo.TaggedContent).RoleMap["H9"]);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(10)]
    public void Heading_RejectsUnsupportedHierarchyLevels(int level) {
        var document = PdfDocument.Create();
        Assert.Throws<ArgumentOutOfRangeException>(() => document.Content.Heading("InvalidHeading", level));
    }
}
