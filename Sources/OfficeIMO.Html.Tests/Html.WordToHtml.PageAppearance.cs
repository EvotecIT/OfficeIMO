using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        private static WordDocument CreateBorderedPage() {
            WordDocument document = WordDocument.Create();
            WordSection section = document.Sections[0];
            section.PageSetup.Size.PaperSize = WordPaperSize.Letter;
            section.PageSetup.Margins.Top = OfficeLength.Points(72D);
            section.PageSetup.Margins.Right = OfficeLength.Points(72D);
            section.PageSetup.Margins.Bottom = OfficeLength.Points(72D);
            section.PageSetup.Margins.Left = OfficeLength.Points(72D);
            WordBorders borders = section.Borders;
            borders.TopStyle = WordBorderStyle.Single;
            borders.TopSize = OfficeLength.Points(1D);
            borders.TopColor = OfficeColor.Parse("#FF0000");
            borders.TopSpace = OfficeLength.Points(24D);
            borders.BottomStyle = WordBorderStyle.Dotted;
            borders.BottomSize = OfficeLength.Points(1D);
            borders.BottomColor = OfficeColor.Parse("#0000FF");
            borders.BottomSpace = OfficeLength.Points(12D);
            document.AddParagraph("Bordered page");
            return document;
        }

        private static IElement ExportedSection(string html) =>
            new HtmlParser().ParseDocument(html).QuerySelector("section.word-section")!;

        private static string[] Declarations(IElement element) =>
            element.GetAttribute("style")!.Split(';');

        // A border measured from the text sits its space outside the margin: a 72pt margin, 24pt space
        // and 1pt line put the top border 47pt below the page edge.
        [Fact]
        public void Test_WordToHtml_PageBorders_DrawnOutsideTheTextByTheirSpace() {
            using WordDocument document = CreateBorderedPage();

            IElement section = ExportedSection(document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true }));

            Assert.Contains("position:relative", Declarations(section));
            IElement borders = Assert.Single(section.QuerySelectorAll("div.word-page-border"));
            string[] declarations = Declarations(borders);
            Assert.Contains("position:absolute", declarations);
            Assert.Contains("border-top:1pt solid #ff0000", declarations, StringComparer.OrdinalIgnoreCase);
            Assert.Contains("border-bottom:1pt dotted #0000ff", declarations, StringComparer.OrdinalIgnoreCase);
            Assert.DoesNotContain(declarations, _ => _.StartsWith("border-left", StringComparison.Ordinal));
            Assert.Contains("top:47pt", declarations);
            Assert.Contains("bottom:59pt", declarations);
            Assert.Equal("text", borders.GetAttribute("data-word-page-border-offset"));
        }

        [Fact]
        public void Test_WordToHtml_PageBorders_MeasuredFromThePageEdge() {
            using WordDocument document = CreateBorderedPage();
            WordPartXml.EditSectionProperties(document.Sections[0], xml =>
                xml.GetFirstChild<PageBorders>()!.OffsetFrom = PageBorderOffsetValues.Page);

            IElement borders = ExportedSection(document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true })).QuerySelector("div.word-page-border")!;

            string[] declarations = Declarations(borders);
            Assert.Contains("top:24pt", declarations);
            Assert.Contains("bottom:12pt", declarations);
            Assert.Equal("page", borders.GetAttribute("data-word-page-border-offset"));
        }

        [Fact]
        public void Test_WordToHtml_PageWithoutBorders_HasNoBorderBox() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Plain page");

            IElement section = ExportedSection(document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true }));

            Assert.Empty(section.QuerySelectorAll("div.word-page-border"));
            Assert.DoesNotContain("position:relative", Declarations(section));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_PageBorders_RoundTrip(bool fromPage) {
            using WordDocument document = CreateBorderedPage();
            if (fromPage) {
                WordPartXml.EditSectionProperties(document.Sections[0], xml =>
                    xml.GetFirstChild<PageBorders>()!.OffsetFrom = PageBorderOffsetValues.Page);
            }

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            });
            using WordDocument roundTrip = conversion.Value;

            WordSection section = Assert.Single(roundTrip.Sections);
            WordBorders borders = section.Borders;
            Assert.Equal(WordBorderStyle.Single, borders.TopStyle);
            Assert.Equal(OfficeLength.Points(1D), borders.TopSize);
            Assert.Equal(OfficeColor.Parse("#FF0000"), borders.TopColor);
            Assert.Equal(OfficeLength.Points(24D), borders.TopSpace);
            Assert.Equal(WordBorderStyle.Dotted, borders.BottomStyle);
            Assert.Equal(OfficeLength.Points(12D), borders.BottomSpace);
            Assert.Null(borders.LeftStyle);
            Assert.Null(borders.RightStyle);
            PageBorders pageBorders = WordPartXml.SectionProperties(section).GetFirstChild<PageBorders>()!;
            Assert.Equal(fromPage ? PageBorderOffsetValues.Page : null, pageBorders.OffsetFrom?.Value);
            Assert.Contains(section.Paragraphs, _ => _.Text == "Bordered page");
        }

        // A theme colour wins over the stored RGB, which Word keeps only as its fallback.
        [Fact]
        public void Test_WordToHtml_PageBorders_UseTheThemeColor() {
            using WordDocument document = CreateBorderedPage();
            WordPartXml.EditSectionProperties(document.Sections[0], xml =>
                xml.GetFirstChild<PageBorders>()!.TopBorder!.ThemeColor = ThemeColorValues.Accent1);
            string accent = WordPartXml.Theme(document)!.ThemeElements!.ColorScheme!.Accent1Color!.RgbColorModelHex!.Val!.Value!;

            IElement borders = ExportedSection(document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true })).QuerySelector("div.word-page-border")!;

            Assert.Contains("border-top:1pt solid #" + accent.ToLowerInvariant(), Declarations(borders), StringComparer.OrdinalIgnoreCase);
        }

        private static string ExportedBorderedPage(string spaces, string extraStyle = "") {
            using WordDocument document = CreateBorderedPage();
            string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            var page = new HtmlParser().ParseDocument(html);
            IElement borders = page.QuerySelector("div.word-page-border")!;
            borders.SetAttribute("data-word-page-border-space", spaces);
            borders.SetAttribute("style", borders.GetAttribute("style") + extraStyle);
            return page.DocumentElement.OuterHtml;
        }

        // A space Word cannot store keeps Word's default instead of stopping the import.
        [Theory]
        [InlineData("-1 0 12 0")]
        [InlineData("NaN 0 12 0")]
        [InlineData("40 0 12 0")]
        public void Test_HtmlToWord_PageBorderSpaceOutOfRange_IsIgnored(string spaces) {
            string html = ExportedBorderedPage(spaces);

            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection
            }).Value;

            WordBorders borders = Assert.Single(roundTrip.Sections).Borders;
            Assert.Equal(WordBorderStyle.Single, borders.TopStyle);
            Assert.Null(borders.TopSpace);
            Assert.Equal(OfficeLength.Points(12D), borders.BottomSpace);
        }

        // Each side follows the CSS cascade: an important declaration beats a later normal one, and width,
        // style and colour longhands override the shorthand before them.
        [Theory]
        [InlineData(";border-top:1pt solid #ff0000!important;border-top:2pt solid #0000ff", "FF0000", 1D, WordBorderStyle.Single)]
        [InlineData(";border-top:2pt dashed #00ff00", "00FF00", 2D, WordBorderStyle.Dashed)]
        [InlineData(";border-top-color:#0000ff", "0000FF", 1D, WordBorderStyle.Single)]
        [InlineData(";border-top-width:3pt;border-top-style:dotted", "FF0000", 3D, WordBorderStyle.Dotted)]
        public void Test_HtmlToWord_PageBorders_FollowTheCascade(string extraStyle, string color, double points, WordBorderStyle style) {
            string html = ExportedBorderedPage("24 0 12 0", extraStyle);

            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            }).Value;

            WordBorders borders = Assert.Single(roundTrip.Sections).Borders;
            Assert.Equal(style, borders.TopStyle);
            Assert.Equal(OfficeLength.Points(points), borders.TopSize);
            Assert.Equal(OfficeColor.Parse("#" + color), borders.TopColor);
            Assert.Equal(WordBorderStyle.Dotted, borders.BottomStyle);
        }

        // A side without a colour of its own draws in the text colour, as a CSS border does, not in black.
        [Fact]
        public void Test_HtmlToWord_PageBorderWithoutAColor_TakesTheTextColor() {
            string html = ExportedBorderedPage("24 0 12 0", ";color:#0000ff;border-top:1pt solid");

            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection
            }).Value;

            Assert.Equal(OfficeColor.Parse("#0000FF"), Assert.Single(roundTrip.Sections).Borders.TopColor);
        }

        // A page border pattern CSS has no style for is drawn in the nearest one, and the export says so once.
        [Fact]
        public void Test_WordToHtml_PageBorderPatterns_ReportTheirApproximation() {
            using WordDocument document = CreateBorderedPage();
            document.Sections[0].Borders.TopStyle = WordBorderStyle.Triple;
            document.Sections[0].Borders.BottomStyle = WordBorderStyle.Wave;
            var diagnostics = new List<string>();

            document.ToHtml(new WordHtmlExportOptions {
                IncludeSectionMetadata = true,
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            Assert.Single(diagnostics, "word-page-border-pattern-approximated");
        }

        // Styles CSS draws as they are need no report: a thick border is one solid line of its own width.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_PlainPageBorders_ReportNoApproximation(bool thick) {
            using WordDocument document = CreateBorderedPage();
            if (thick) document.Sections[0].Borders.TopStyle = WordBorderStyle.Thick;
            var diagnostics = new List<string>();

            document.ToHtml(new WordHtmlExportOptions {
                IncludeSectionMetadata = true,
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            Assert.DoesNotContain("word-page-border-pattern-approximated", diagnostics);
        }

        // Only the box's borders and placement are exempt from strict CSS; other declarations still count.
        [Fact]
        public void Test_HtmlToWord_PageBorderBox_ChecksOtherDeclarations() {
            string html = ExportedBorderedPage("24 0 12 0", ";transform:rotate(10deg)");

            Assert.Throws<HtmlUnsupportedCssException>(() => HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            }));
        }

        [Fact]
        public void Test_WordToHtml_PageColor_PaintsTheBodyAndRoundTrips() {
            using WordDocument document = WordDocument.Create();
            document.Background.Color = OfficeColor.Parse("#FFF2CC");
            document.AddParagraph("Coloured page");

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });

            IElement body = new HtmlParser().ParseDocument(html).Body!;
            Assert.Contains("background-color:#fff2cc", Declarations(body));
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord();
            Assert.Equal(OfficeColor.Parse("#FFF2CC"), roundTrip.Background.Color);
        }

        [Fact]
        public void Test_WordToHtml_PageWithoutColor_LeavesTheBodyUnpainted() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("White page");

            IElement body = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true })).Body!;

            Assert.DoesNotContain("background-color", body.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal);
        }

        // Print uses each section's own paper: the first section's size for every page, and a named page
        // for a later section on other paper.
        [Fact]
        public void Test_WordToHtml_PrintPages_TakeEachSectionsPaperSize() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.Letter;
            document.AddParagraph("Letter");
            WordSection sameSize = document.AddSection(WordSectionBreakType.NextPage);
            sameSize.PageSetup.Size.PaperSize = WordPaperSize.Letter;
            sameSize.AddParagraph("Letter again");
            WordSection landscape = document.AddSection(WordSectionBreakType.NextPage);
            landscape.PageSetup.Size.PaperSize = WordPaperSize.Letter;
            landscape.PageSetup.Orientation = OfficePageOrientation.Landscape;
            landscape.AddParagraph("Landscape");

            var page = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true }));
            string css = string.Concat(page.QuerySelectorAll("style").Select(_ => _.TextContent));

            Assert.Contains("@page{size:612pt 792pt;margin:0}", css, StringComparison.Ordinal);
            Assert.Contains("@page word-section-3{size:792pt 612pt;margin:0}", css, StringComparison.Ordinal);
            IElement[] sections = page.QuerySelectorAll("section.word-section").ToArray();
            Assert.DoesNotContain(Declarations(sections[0]), _ => _.StartsWith("page:", StringComparison.Ordinal));
            Assert.DoesNotContain(Declarations(sections[1]), _ => _.StartsWith("page:", StringComparison.Ordinal));
            Assert.Contains("page:word-section-3", Declarations(sections[2]));
        }

        // The print rules belong to the default styles: a caller that brings its own styles gets no stylesheet,
        // and a stylesheet written beside the page carries them.
        [Fact]
        public void Test_WordToHtml_PrintPages_FollowTheDefaultStylesDelivery() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Page");

            string withoutStyles = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });

            Assert.DoesNotContain("<style", withoutStyles, StringComparison.Ordinal);
            Assert.Contains("word-section", withoutStyles, StringComparison.Ordinal);

            string folder = Path.Combine(Path.GetTempPath(), "officeimo-page-rules-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try {
                string path = Path.Combine(folder, "Page.html");
                document.SaveAsHtml(path, new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile } });

                Assert.DoesNotContain("<style", File.ReadAllText(path), StringComparison.Ordinal);
                Assert.Contains("@page{size:", File.ReadAllText(Path.ChangeExtension(path, ".css")), StringComparison.Ordinal);
            } finally {
                Directory.Delete(folder, recursive: true);
            }
        }

        // A section restored from HTML takes only its own page borders, not the ones of the section before it.
        [Fact]
        public void Test_HtmlToWord_PageBorders_AreNotInheritedFromThePreviousSection() {
            using WordDocument document = CreateBorderedPage();
            WordPartXml.EditSectionProperties(document.Sections[0], xml =>
                xml.GetFirstChild<PageBorders>()!.OffsetFrom = PageBorderOffsetValues.Page);
            WordSection second = document.AddSection(WordSectionBreakType.NextPage);
            second.Borders.Type = WordBorder.None;
            second.AddParagraph("Plain page");
            WordSection third = document.AddSection(WordSectionBreakType.NextPage);
            third.Borders.Type = WordBorder.None;
            third.Borders.LeftStyle = WordBorderStyle.Single;
            third.Borders.LeftSize = OfficeLength.Points(1D);
            third.AddParagraph("Left border");

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true });
            HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection
            });
            using WordDocument roundTrip = conversion.Value;

            Assert.Equal(3, roundTrip.Sections.Count);
            Assert.Equal(WordBorderStyle.Single, roundTrip.Sections[0].Borders.TopStyle);
            Assert.Equal(WordBorder.None, roundTrip.Sections[1].Borders.Type);
            WordBorders thirdBorders = roundTrip.Sections[2].Borders;
            Assert.Equal(WordBorderStyle.Single, thirdBorders.LeftStyle);
            Assert.Null(thirdBorders.TopStyle);
            Assert.Null(thirdBorders.BottomStyle);
            Assert.Null(WordPartXml.SectionProperties(roundTrip.Sections[2]).GetFirstChild<PageBorders>()!.OffsetFrom);
        }

        // A section read as a generic block starts no Word section, so it has no page of its own to border.
        [Fact]
        public void Test_HtmlToWord_BlockSections_LeaveThePageBordersAlone() {
            using WordDocument document = CreateBorderedPage();
            WordPartXml.EditSectionProperties(document.Sections[0], xml =>
                xml.GetFirstChild<PageBorders>()!.OffsetFrom = PageBorderOffsetValues.Page);
            WordSection second = document.AddSection(WordSectionBreakType.NextPage);
            second.Borders.Type = WordBorder.None;
            second.Borders.LeftStyle = WordBorderStyle.Single;
            second.Borders.LeftSize = OfficeLength.Points(1D);
            second.AddParagraph("Left border");

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true });
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.Block
            }).Value;

            WordSection section = Assert.Single(roundTrip.Sections);
            Assert.Equal(WordBorder.None, section.Borders.Type);
            Assert.Contains(section.Paragraphs, _ => _.Text == "Left border");
        }
    }
}
