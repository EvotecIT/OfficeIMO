using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, "color")]
    [InlineData(false, "alignment")]
    [InlineData(false, "font")]
    [InlineData(false, "family")]
    [InlineData(false, "size")]
    [InlineData(false, "offset")]
    [InlineData(true, "color")]
    [InlineData(true, "alignment")]
    [InlineData(true, "font")]
    [InlineData(true, "family")]
    [InlineData(true, "size")]
    [InlineData(true, "offset")]
    public void SaveAsPdf_EmptyRunningStoryRetainsFrameWithPresentationOverrides(bool footer, string setting) {
        Assert.Equal(Render(false), Render(true));

        (double Baseline, int Lines) Render(bool configure) {
            using WordDocument document = CreateEmptyRunningStoryDocument("implicit", footer);
            WordParagraph body = document.AddParagraph("A");
            body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(footer ? 364 : 240) * 635)));
            body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            body.KeepLinesTogether = false; body.AvoidWidowAndOrphan = false;
            if (footer) for (int index = 1; index < 40; index++) body.AddBreak().AddText("A");
            WordPdfExportOptions options = EmptyRunningOptions();
            if (configure) {
                options.PdfOptions = (new PdfCreateOptions()).KeepingResourcesOf(options.PdfOptions);
                if (footer) {
                    if (setting == "alignment") options.PdfOptions.PageSetup.Footer.Alignment = OfficeAlignment.Right;
                    else if (setting == "font") options.PdfOptions.PageSetup.Footer.StandardFont = PdfStandardFont.Courier;
                    else if (setting == "family") options.PdfOptions.PageSetup.Footer.FontFamily = "Arial";
                    else if (setting == "size") options.PdfOptions.PageSetup.Footer.FontSize = global::OfficeIMO.OfficeLength.Points(24D);
                    else if (setting == "offset") options.PdfOptions.PageSetup.Footer.Offset = global::OfficeIMO.OfficeLength.Points(45D);
                    else options.PdfOptions.PageSetup.Footer.Color = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0);
                } else {
                    if (setting == "alignment") options.PdfOptions.PageSetup.Header.Alignment = OfficeAlignment.Right;
                    else if (setting == "font") options.PdfOptions.PageSetup.Header.StandardFont = PdfStandardFont.Courier;
                    else if (setting == "family") options.PdfOptions.PageSetup.Header.FontFamily = "Arial";
                    else if (setting == "size") options.PdfOptions.PageSetup.Header.FontSize = global::OfficeIMO.OfficeLength.Points(24D);
                    else if (setting == "offset") options.PdfOptions.PageSetup.Header.Offset = global::OfficeIMO.OfficeLength.Points(45D);
                    else options.PdfOptions.PageSetup.Header.Color = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0);
                }
            }
            using var pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
            return (letters[0].StartBaseLine.Y, letters.Length);
        }
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(false, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public void SaveAsPdf_ImplicitRunningVariantPreservesOtherStoryPresentation(bool footer, int emptyVariant) {
        using WordDocument document = CreateEmptyRunningStoryDocument("absent", footer);
        WordHeaderFooter[] stories = footer
            ? new WordHeaderFooter[] { document.PageSetup.FirstPageFooter, document.PageSetup.EvenPageFooter, document.PageSetup.Footer }
            : new WordHeaderFooter[] { document.PageSetup.FirstPageHeader, document.PageSetup.EvenPageHeader, document.PageSetup.Header };
        ClearRunningStory(stories[emptyVariant]);
        for (int index = 0; index < stories.Length; index++) {
            if (index != emptyVariant) stories[index].AddParagraph("STORY" + index);
            WordParagraph body = document.AddParagraph("A");
            body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(240) * 635)));
            body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            if (index < 2) body.AddBreak(WordBreakType.Page);
        }
        WordPdfExportOptions options = EmptyRunningOptions();
        options.PdfOptions = (new PdfCreateOptions()).KeepingResourcesOf(options.PdfOptions);
        if (footer) options.PdfOptions.PageSetup.Footer.Offset = global::OfficeIMO.OfficeLength.Points(24D);
        else options.PdfOptions.PageSetup.Header.Offset = global::OfficeIMO.OfficeLength.Points(24D);
        using var withImplicit = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(3, withImplicit.NumberOfPages);
        for (int index = 0; index < 3; index++) {
            if (index == emptyVariant) Assert.DoesNotContain("STORY", withImplicit.GetPage(index + 1).Text);
            else Assert.Contains("STORY" + index, withImplicit.GetPage(index + 1).Text);
        }
        // Remove only the implicit part's reference. Other variants must retain
        // their existing projected text and caller-configured positioning.
        W.HeaderFooterValues kind = emptyVariant == 0 ? W.HeaderFooterValues.First
            : emptyVariant == 1 ? W.HeaderFooterValues.Even : W.HeaderFooterValues.Default;
        WordPartXml.EditSectionProperties(document.Sections[0], properties => {
            foreach (var reference in properties.ChildElements.Where(element =>
                footer ? element is W.FooterReference f && f.Type?.Value == kind
                    : element is W.HeaderReference h && h.Type?.Value == kind).ToArray()) reference.Remove();
        });
        using WordDocument withoutDocument = WordDocument.Load(new MemoryStream(document.ToBytes()));
        using var withoutImplicit = PdfPigDocument.Open(withoutDocument.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(3, withoutImplicit.NumberOfPages);
        for (int index = 0; index < 3; index++) {
            if (index == emptyVariant) {
                if (!footer) Assert.Equal(36D,
                    withoutImplicit.GetPage(index + 1).Letters.Single(letter => letter.Value == "A").StartBaseLine.Y -
                    withImplicit.GetPage(index + 1).Letters.Single(letter => letter.Value == "A").StartBaseLine.Y, 3);
                continue;
            }
            Assert.Equal(withoutImplicit.GetPage(index + 1).Letters.Select(letter => (letter.Value, letter.StartBaseLine)),
                withImplicit.GetPage(index + 1).Letters.Select(letter => (letter.Value, letter.StartBaseLine)));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_EmptyRunningStoryRegistersItsExclusiveDefaultStyleFont(bool footer) {
        (double Baseline, int Lines) absent = Render("absent");
        (double Baseline, int Lines) implicitStory = Render("implicit");
        (double Baseline, int Lines) explicitStory = Render("explicit");
        Assert.Equal(explicitStory, implicitStory);
        if (footer) {
            Assert.Equal(40, absent.Lines);
            Assert.Equal(37, implicitStory.Lines);
        } else {
            Assert.Equal(42D, absent.Baseline - implicitStory.Baseline, 3);
        }

        (double Baseline, int Lines) Render(string kind) {
            const string family = "OfficeIMO Tall Implicit Story";
            using WordDocument document = CreateEmptyRunningStoryDocument(kind, footer);
            WordPartXml.EditStyles(document, styles => {
                W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
                normal.StyleRunProperties = new W.StyleRunProperties(
                    new W.RunFonts { Ascii = family, HighAnsi = family }, new W.FontSize { Val = "48" });
                normal.StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines {
                    Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto
                });
                styles.AppendChild(new W.Style(new W.StyleName { Val = "Independent Body" },
                    new W.BasedOn { Val = "Normal" }, new W.StyleRunProperties(
                        new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new W.FontSize { Val = "22" })) {
                    Type = W.StyleValues.Paragraph, StyleId = "IndependentBody"
                });
            });
            WordParagraph body = document.AddParagraph("A");
            body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(footer ? 364 : 240) * 635)));
            body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            body.KeepLinesTogether = false; body.AvoidWidowAndOrphan = false;
            body.Edit(p => p.ParagraphProperties!.ParagraphStyleId = new W.ParagraphStyleId { Val = "IndependentBody" });
            if (footer) for (int index = 1; index < 40; index++) body.AddBreak().AddText("A");
            WordPdfExportOptions options = EmptyRunningOptions();
            options.PdfOptions = (new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                family, CreateFontWithLineMetrics(1200, -300, ' ')))).KeepingResourcesOf(options.PdfOptions);
            using var pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "A").ToArray();
            return (letters[0].StartBaseLine.Y, letters.Length);
        }
    }

    [Theory]
    [InlineData("implicit", 720, 36D)]
    [InlineData("implicit", 0, 0D)]
    [InlineData("explicit", 720, 56D)]
    [InlineData("hidden", 720, 6D)]
    public void SaveAsPdf_EmptyRunningHeaderPreservesItsLineAndDistance(string kind, int distance, double expectedShift) {
        double withoutHeader = EmptyRunningHeaderBaseline("absent", distance);
        double withHeader = EmptyRunningHeaderBaseline(kind, distance);
        Assert.Equal(expectedShift, withoutHeader - withHeader, 3);
    }

    [Theory]
    [InlineData(false, 6D)]
    [InlineData(true, 36D)]
    public void SaveAsPdf_EmptyRunningHeaderInheritsDocumentMarkVisibility(bool visibleNormal, double expectedShift) {
        using WordDocument document = CreateEmptyRunningStoryDocument("implicit", footer: false);
        WordPartXml.EditStyles(document, styles => {
            styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.AddChild(new W.Vanish(), true);
            if (visibleNormal) {
                W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
                normal.StyleRunProperties ??= new W.StyleRunProperties();
                normal.StyleRunProperties.AddChild(new W.Vanish { Val = false }, true);
            }
        });
        WordParagraph body = document.AddParagraph("A");
        body.Hidden = false;
        body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(240) * 635)));
        body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        body.Edit(p => p.ParagraphProperties!.ParagraphMarkRunProperties =
            new W.ParagraphMarkRunProperties(new W.Vanish { Val = false }));

        using var pdf = PdfPigDocument.Open(document.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        double baseline = Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == "A").StartBaseLine.Y;
        Assert.Equal(expectedShift, EmptyRunningHeaderBaseline("absent", 720) - baseline, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_EmptyRunningHeaderRetainsSpacingBefore(bool documentDefault) {
        using WordDocument document = CreateEmptyRunningStoryDocument("implicit", footer: false);
        WordPartXml.EditStyles(document, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
            W.SpacingBetweenLines spacing = normal.StyleParagraphProperties!.GetFirstChild<W.SpacingBetweenLines>()!;
            if (documentDefault) {
                spacing.Before = null;
                W.ParagraphPropertiesBaseStyle defaults = styles.DocDefaults!.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!;
                if (defaults.GetFirstChild<W.SpacingBetweenLines>() == null) defaults.AddChild(new W.SpacingBetweenLines(), true);
                spacing = defaults.GetFirstChild<W.SpacingBetweenLines>()!;
            }
            spacing.Before = "400";
        });
        WordParagraph body = document.AddParagraph("A");
        body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(240) * 635)));
        body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;

        using var pdf = PdfPigDocument.Open(document.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        double baseline = Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == "A").StartBaseLine.Y;
        Assert.Equal(56D, EmptyRunningHeaderBaseline("absent", 720) - baseline, 3);
    }

    [Theory]
    [InlineData("absent", 40)]
    [InlineData("implicit", 38)]
    [InlineData("explicit", 37)]
    [InlineData("hidden", 39)]
    public void SaveAsPdf_EmptyRunningFooterReservesItsBodyFrame(string kind, int expectedFirstPageLines) {
        using WordDocument document = CreateEmptyRunningStoryDocument(kind, footer: true);
        WordParagraph body = document.AddParagraph("A");
        body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(364) * 635)));
        body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        body.KeepLinesTogether = false; body.AvoidWidowAndOrphan = false;
        for (int index = 1; index < 40; index++) body.AddBreak().AddText("A");
        using var pdf = PdfPigDocument.Open(document.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(expectedFirstPageLines, pdf.GetPage(1).Letters.Count(letter => letter.Value == "A"));
        Assert.Equal(40, pdf.GetPages().Sum(page => page.Letters.Count(letter => letter.Value == "A")));
    }

    [Fact]
    public void SaveAsPdf_MissingRunningHeaderVariantDoesNotReserveAnEmptyStory() {
        using WordDocument source = CreateEmptyRunningStoryDocument("absent", footer: false);
        WordPartXml.EditSectionProperties(source.Sections[0], properties => {
            properties.RemoveAllChildren<W.TitlePage>();
            properties.AddChild(new W.TitlePage(), true);
        });
        WordPartXml.EditSettings(source, settings => {
            settings.RemoveAllChildren<W.EvenAndOddHeaders>();
            settings.AddChild(new W.EvenAndOddHeaders(), true);
        });
        foreach (W.HeaderFooterValues variant in new[] { W.HeaderFooterValues.First, W.HeaderFooterValues.Even }) {
            string id = WordPartXml.AddHeader(source);
            WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.PrependChild(new W.HeaderReference {
                Type = variant, Id = id
            }));
        }
        for (int index = 0; index < 3; index++) {
            WordParagraph body = source.AddParagraph("A");
            body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(240) * 635)));
            body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            if (index < 2) body.AddBreak(WordBreakType.Page);
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.True(document.Sections[0].PageSetup.DifferentFirstPage);
        Assert.True(document.Sections[0].DocumentOddEvenSettingEnabled);
        Assert.Null(document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
        Assert.NotNull(document.PageSetup.GetHeader(OfficeHeaderFooterKind.First));
        Assert.NotNull(document.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));
        using var pdf = PdfPigDocument.Open(document.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(3, pdf.NumberOfPages);
        double[] baselines = pdf.GetPages().Select(page =>
            Assert.Single(page.Letters, letter => letter.Value == "A").StartBaseLine.Y).ToArray();
        Assert.Equal(36D, baselines[2] - baselines[0], 3);
        Assert.Equal(baselines[0], baselines[1], 3);
    }

    private static double EmptyRunningHeaderBaseline(string kind, int distance) {
        using WordDocument document = CreateEmptyRunningStoryDocument(kind, footer: false);
        document.Sections[0].PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(((uint)distance) / 20D);
        WordParagraph body = document.AddParagraph("A");
        body.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(240) * 635)));
        body.LineSpacingBefore = body.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        string before = WordPartXml.Headers(document).FirstOrDefault()?.OuterXml ?? "";
        using var pdf = PdfPigDocument.Open(document.ToPdf(EmptyRunningOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(before, WordPartXml.Headers(document).FirstOrDefault()?.OuterXml ?? "");
        Assert.Equal(1, pdf.NumberOfPages);
        return Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == "A").StartBaseLine.Y;
    }

    /// <summary>The <c>w:hdr</c> or <c>w:ftr</c> root of a running story, read as a detached copy.</summary>
    private static DocumentFormat.OpenXml.OpenXmlCompositeElement RunningStoryXml(WordHeaderFooter story) =>
        story is WordHeader header ? header.Xml() : ((WordFooter)story).Xml();

    /// <summary>Applies <paramref name="edit"/> to the <c>w:hdr</c> or <c>w:ftr</c> root of a running story.</summary>
    private static void EditRunningStory(WordHeaderFooter story, Action<DocumentFormat.OpenXml.OpenXmlCompositeElement> edit) {
        if (story is WordHeader header) header.Edit(story.Document, root => edit(root));
        else ((WordFooter)story).Edit(story.Document, root => edit(root));
    }

    private static void ClearRunningStory(WordHeaderFooter story) => EditRunningStory(story, root => root.RemoveAllChildren());

    private static WordDocument CreateEmptyRunningStoryDocument(string kind, bool footer) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].PageSetup.Size.PageSize = WordPageSize.Letter;
        source.Sections[0].PageSetup.Margins.Top = source.Sections[0].PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(30D);
        source.Sections[0].PageSetup.Margins.HeaderDistance = source.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(36D);
        WordPartXml.EditStyles(source, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
            normal.StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "400", Line = "600", LineRule = W.LineSpacingRuleValues.Exact
            });
        });
        if (kind != "absent") {
            W.Paragraph? paragraph = kind == "implicit" ? null : new W.Paragraph();
            if (kind == "hidden") paragraph!.ParagraphProperties = new W.ParagraphProperties(
                new W.ParagraphMarkRunProperties(new W.Vanish()));
            if (footer) {
                string id = WordPartXml.AddFooter(source, paragraph == null ? new W.Footer() : new W.Footer(paragraph));
                WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.AddChild(new W.FooterReference {
                    Type = W.HeaderFooterValues.Default, Id = id
                }, true));
            } else {
                string id = WordPartXml.AddHeader(source, paragraph == null ? new W.Header() : new W.Header(paragraph));
                WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.AddChild(new W.HeaderReference {
                    Type = W.HeaderFooterValues.Default, Id = id
                }, true));
            }
        }
        return WordDocument.Load(new MemoryStream(source.ToBytes()));
    }

    private static WordPdfExportOptions EmptyRunningOptions() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
    };
}
