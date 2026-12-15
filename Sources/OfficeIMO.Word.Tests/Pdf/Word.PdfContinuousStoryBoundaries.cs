using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, 0)]
    [InlineData(false, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public void SaveAsPdf_RequiredSiblingPreservesImplicitVariantFrame(bool footer, int emptyVariant) {
        using WordDocument document = CreateEmptyRunningStoryDocument("absent", footer);
        WordHeaderFooter[] stories = footer
            ? new WordHeaderFooter[] { document.PageSetup.FirstPageFooter, document.PageSetup.EvenPageFooter, document.PageSetup.Footer }
            : new WordHeaderFooter[] { document.PageSetup.FirstPageHeader, document.PageSetup.EvenPageHeader, document.PageSetup.Header };
        ClearRunningStory(stories[emptyVariant]);
        for (int index = 0; index < stories.Length; index++) {
            if (index != emptyVariant) stories[index].AddParagraph("STORY" + index);
            WordParagraph body = document.AddParagraph(index == emptyVariant
                ? string.Join("\n", Enumerable.Repeat("A", 60)) : "A");
            SetInheritedRunningControlStyle(body);
            if (index < 2) body.AddBreak(WordBreakType.Page);
        }
        WordPdfExportOptions options = EmptyRunningOptions();
        options.PdfOptions = (new OfficeIMO.Pdf.PdfCreateOptions()).KeepingResourcesOf(options.PdfOptions);
        if (footer) options.PdfOptions.PageSetup.Footer.Offset = global::OfficeIMO.OfficeLength.Points(24D);
        else options.PdfOptions.PageSetup.Header.Offset = global::OfficeIMO.OfficeLength.Points(24D);
        using var ordinary = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        for (int index = 0; index < stories.Length; index++)
            if (index != emptyVariant) stories[index].Paragraphs.Last().AddText(" ").AddField(WordFieldType.SectionPages);
        using var required = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(ordinary.GetPage(emptyVariant + 1).Letters.Where(letter => letter.Value == "A").Select(letter => letter.StartBaseLine),
            required.GetPage(emptyVariant + 1).Letters.Where(letter => letter.Value == "A").Select(letter => letter.StartBaseLine));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void SaveAsPdf_ContinuousBodyIgnoresUnusedStoryEdgeDistance(bool footerDistance, bool oppositeStory) {
        using WordDocument source = WordDocument.Create();
        if (oppositeStory) {
            WordHeaderFooter story = footerDistance ? source.PageSetup.Header : source.PageSetup.Footer;
            SetInheritedRunningControlStyle(story.AddParagraph("MARK"));
        }
        SetInheritedRunningControlStyle(source.AddParagraph("S1"));
        WordSection later = source.AddSection(WordSectionBreakType.Continuous);
        if (footerDistance) later.PageSetup.Margins.FooterDistance+= global::OfficeIMO.OfficeLength.Points(36D);
        else later.PageSetup.Margins.HeaderDistance+= global::OfficeIMO.OfficeLength.Points(36D);
        SetInheritedRunningControlStyle(source.AddParagraph("S2"));
        // The public story convenience API can create an empty opposite part.
        // This control specifically has no authored story on the changed edge.
        foreach (WordSection section in source.Sections)
            WordPartXml.EditSectionProperties(section, properties => {
                foreach (var reference in properties.ChildElements.Where(element =>
                    footerDistance ? element is W.FooterReference : element is W.HeaderReference).ToArray()) reference.Remove();
            });
        using var pdf = PdfPigDocument.Open(source.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("S1", pdf.GetPage(1).Text);
        Assert.Contains("S2", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ContinuousInheritedStoryPreservesChangedEdgeDistance(bool footer) {
        using WordDocument source = CreateInheritedRunningStoryControl(footer, "default", "continuous");
        source.Sections[0].PageSetup.Margins.HeaderDistance = source.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(18D);
        source.Sections[1].PageSetup.Margins.HeaderDistance = source.Sections[1].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(54D);
        source.Paragraphs.Single(p => p.Text == "S2A").PageBreakBefore = true;
        using var pdf = PdfPigDocument.Open(source.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        double first = pdf.GetPage(1).GetWords().Single(word => word.Text == "MARK").Letters[0].StartBaseLine.Y;
        double second = pdf.GetPage(2).GetWords().Single(word => word.Text == "MARK").Letters[0].StartBaseLine.Y;
        Assert.Equal(footer ? 36D : -36D, second - first, 3);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void SaveAsPdf_ContinuousInheritedFirstStoryUsesLogicalSectionPage(bool footer, bool sharedBoundaryPage) {
        using WordDocument source = CreateInheritedRunningStoryControl(footer, "first", "continuous");
        WordParagraph later = source.Paragraphs.Single(p => p.Text == "S2A");
        later.PageBreakBefore = !sharedBoundaryPage;
        later.AddBreak(WordBreakType.Page);
        SetInheritedRunningControlStyle(source.AddParagraph("S2B"));
        using var pdf = PdfPigDocument.Open(source.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(sharedBoundaryPage ? 2 : 3, pdf.NumberOfPages);
        for (int page = 1; page <= pdf.NumberOfPages; page++)
            Assert.Equal(page == 1 || (!sharedBoundaryPage && page == 2), pdf.GetPage(page).Text.Contains("MARK"));
        Assert.Contains("S2A", pdf.GetPage(sharedBoundaryPage ? 1 : 2).Text);
        Assert.Contains("S2B", pdf.GetPage(pdf.NumberOfPages).Text);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(true, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, true, true)]
    public void SaveAsPdf_InheritedRequiredStoryPreservesMixedAnchoredTextBox(bool footer, bool even, bool table) {
        using WordDocument source = WordDocument.Create();
        WordHeaderFooter required = footer ? source.PageSetup.Footer : source.PageSetup.Header;
        if (table) required.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "TABLE";
        else required.AddParagraph("COUNT ").AddField(WordFieldType.SectionPages);
        SetInheritedRunningControlStyle(source.AddParagraph("S1"));
        WordSection later = source.AddSection();
        _ = later.PageSetup.Header;
        later.PageSetup.DifferentFirstPage = !even;
        later.PageSetup.DifferentOddAndEvenPages = even;
        WordHeaderFooter mixed = footer ? even ? later.PageSetup.EvenPageFooter : later.PageSetup.FirstPageFooter
            : even ? later.PageSetup.EvenPageHeader : later.PageSetup.FirstPageHeader;
        ClearRunningStory(mixed);
        WordParagraph paragraph = mixed.AddParagraph("PREFIX");
        paragraph.AddText(string.Empty).AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        paragraph.AddText("SUFFIX");
        WordPartXml.EditSectionProperties(later, properties => {
            foreach (var reference in properties.ChildElements
                .Where(element => element is W.HeaderReference header && header.Type?.Value == W.HeaderFooterValues.Default ||
                    element is W.FooterReference foot && foot.Type?.Value == W.HeaderFooterValues.Default).ToArray()) reference.Remove();
        });
        SetInheritedRunningControlStyle(source.AddParagraph("S2"));
        source.Paragraphs.Last().AddBreak(WordBreakType.Page);
        SetInheritedRunningControlStyle(source.AddParagraph("S3"));
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string[] before = AnchoredRunningStoryXml(document);
        using var pdf = PdfPigDocument.Open(document.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(3, pdf.NumberOfPages);
        var page = pdf.GetPage(2);
        var prefix = AnchoredRunningLetters(page, "PREFIX");
        var suffix = AnchoredRunningLetters(page, "SUFFIX");
        AnchoredRunningLetters(page, "BOX");
        Assert.Equal(prefix[0].StartBaseLine.Y, suffix[0].StartBaseLine.Y, 3);
        Assert.Equal(prefix.Last().EndBaseLine.X, suffix[0].StartBaseLine.X, 3);
        Assert.DoesNotContain(page.Paths, path => path.IsStroked);
        Assert.Contains(table ? "TABLE" : "COUNT 2", pdf.GetPage(3).Text);
        Assert.DoesNotContain("{sectionpages}", pdf.GetPage(3).Text);
        Assert.Equal(before, AnchoredRunningStoryXml(document));
    }
}
