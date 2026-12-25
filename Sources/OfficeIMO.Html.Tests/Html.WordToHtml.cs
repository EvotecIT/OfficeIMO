using AngleSharp.Html.Parser;
using OfficeIMO.Word.OpenXml;
using AngleSharp.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_ExposesSharedTextResultContract() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Result contract");

            HtmlTextConversionResult result = doc.ConvertToHtmlWithEvidence();

            Assert.True(result.Succeeded);
            Assert.False(result.HasLoss);
            Assert.Contains("Result contract", result.RequireValue(), StringComparison.Ordinal);
            result.Report.ThrowIfLoss();
            Assert.Equal(result.Value, result.Value);
        }

        [Fact]
        public void Test_WordToHtml_ResultReportsProjectedAndOmittedWordSemantics() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Tracked ").AddInsertedText("text", "Reviewer");
            doc.AddParagraph("Comment target").AddComment("Review note", "Reviewer", "R");
            doc.AddParagraph("Author: ").AddField(WordFieldType.Author);

            // The final view projects revisions into plain text; markup is the default.
            HtmlTextConversionResult result = doc.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Final
            });

            Assert.True(result.Succeeded);
            Assert.True(result.HasLoss);
            Assert.Contains("Tracked text", result.RequireValue(), StringComparison.Ordinal);
            Assert.Contains(result.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "tracked-revisions-projected" &&
                diagnostic.LossKind == OfficeConversionLossKind.Approximation);
            Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "comments-omitted");
            Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "field-instructions-flattened");
        }

        [Fact]
        public void Test_WordToHtml_RevisionDiagnosticsDescribeOnlyExportedStories() {
            using var document = WordDocument.Create();
            document.AddParagraph("Visible body");
            document.Sections[0]
                .PageSetup.Header
                .AddParagraph("Tracked header ")
                .AddInsertedText("revision", "Reviewer");

            HtmlTextConversionResult excluded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeHeadersAndFooters = false,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Final
            });
            HtmlTextConversionResult included = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeHeadersAndFooters = true,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Final
            });

            Assert.DoesNotContain(excluded.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "tracked-revisions-projected");
            Assert.Contains(included.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "tracked-revisions-projected");
            Assert.Contains("Tracked header revision", included.RequireValue(), StringComparison.Ordinal);
        }

        [Fact]
        public async Task Test_WordToHtml_ReusedOptionsKeepConcurrentDiagnosticsIsolated() {
            using var documentWithHeader = WordDocument.Create();
            documentWithHeader.AddParagraph("Header document body");
            documentWithHeader.Sections[0].PageSetup.Header.AddParagraph("Omitted header");
            using var plainDocument = WordDocument.Create();
            plainDocument.AddParagraph("Plain document body");
            var options = new WordHtmlExportOptions();

            for (int i = 0; i < 20; i++) {
                Task<HtmlTextConversionResult> withHeader = Task.Run(() => documentWithHeader.ConvertToHtmlWithEvidence(options));
                Task<HtmlTextConversionResult> plain = Task.Run(() => plainDocument.ConvertToHtmlWithEvidence(options));
                HtmlTextConversionResult[] results = await Task.WhenAll(withHeader, plain);

                Assert.Contains(results[0].Report.Diagnostics, diagnostic => diagnostic.Code == "headers-footers-omitted");
                Assert.DoesNotContain(results[1].Report.Diagnostics, diagnostic => diagnostic.Code == "headers-footers-omitted");
                Assert.False(results[1].HasLoss);
            }
        }

        [Fact]
        public void Test_WordToHtml_EnforcesOutputCharacterBudget() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Budgeted output");
            var options = new WordHtmlExportOptions { MaxOutputCharacters = 10 };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal(10, exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_EnforcesImageBudgetBeforeMaterializingImage() {
            using var doc = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            var options = new WordHtmlExportOptions { MaxEmbeddedImageBytes = 1 };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-image-size-limit-exceeded", exception.Code);
            Assert.Equal(1, exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_RejectsBase64ImageBeforeBuildingAnOversizedDataUri() {
            using var doc = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            var options = new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }, MaxOutputCharacters = 4096 };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Contains("OfficeIMO.png", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_Base64ImageBudgetIncludesExistingMarkup() {
            using var doc = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            doc.AddParagraph(new string('x', 2048));
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            long imageBytes = new FileInfo(assetPath).Length;
            long imageDataUriCharacters = "data:image/png;base64,".Length + ((imageBytes + 2L) / 3L) * 4L;
            var options = new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }, MaxOutputCharacters = imageDataUriCharacters + 100L };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Contains("OfficeIMO.png", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
            Assert.True(exception.Actual > imageDataUriCharacters);
        }

        [Fact]
        public void Test_WordToHtml_Base64ImageBudgetAccumulatesWithoutReserializingTheDocument() {
            using var doc = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            long imageBytes = new FileInfo(assetPath).Length;
            long imageDataUriCharacters = "data:image/png;base64,".Length + ((imageBytes + 2L) / 3L) * 4L;
            var options = new WordHtmlExportOptions { MaxOutputCharacters = imageDataUriCharacters * 2L };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Contains("OfficeIMO.png", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
            Assert.True(exception.Actual > imageDataUriCharacters * 2L);
        }

        [Theory]
        [InlineData("OfficeIMO Contract Font", "sans-serif")]
        [InlineData("Times New Roman", "serif")]
        [InlineData("Consolas", "monospace")]
        public void Test_WordToHtml_PlainParagraphHonorsRequestedRunFontStyles(string family, string generic) {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Plain font contract");

            string html = doc.ToHtml(new WordHtmlExportOptions {
                FontFamily = family,
                IncludeFontStyles = true
            });

            Assert.Contains("font-family:&quot;" + family + "&quot;, " + generic, html, StringComparison.Ordinal);
            Assert.Contains("Plain font contract", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_RejectsLargeTextBeforeConstructingHtmlDom() {
            using var doc = WordDocument.Create();
            doc.AddParagraph(new string('x', 8192));
            var options = new WordHtmlExportOptions { MaxOutputCharacters = 256 };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Contains("document.xml", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_DocumentElementBudgetIncludesCommentsPart() {
            using var created = WordDocument.Create();
            created.AddParagraph("Small visible body");
            using WordDocument doc = WordPackageXml.EditSavedAndLoad(created, package => {
                MainDocumentPart mainPart = package.MainDocumentPart!;
                WordprocessingCommentsPart commentsPart = mainPart.WordprocessingCommentsPart
                    ?? mainPart.AddNewPart<WordprocessingCommentsPart>();
                commentsPart.Comments = new Comments();
                for (int i = 0; i < 32; i++) {
                    commentsPart.Comments.Append(new Comment(
                        new Paragraph(new Run(new Text("Budget comment " + i)))) {
                        Id = i.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        Author = "Reviewer"
                    });
                }
            });
            var options = new WordHtmlExportOptions { MaxDocumentElements = 100 };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => doc.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-element-limit-exceeded", exception.Code);
            Assert.Contains("comments.xml", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_DocumentElementBudgetIncludesExportedCustomProperties() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Small visible body");
            byte[] edited = WordPackageXml.EditSaved(doc.ToBytes(), package => {
                CustomFilePropertiesPart sourceCustomPart = package.CustomFilePropertiesPart ?? package.AddCustomFilePropertiesPart();
                sourceCustomPart.Properties = new DocumentFormat.OpenXml.CustomProperties.Properties();
                for (int i = 0; i < 200; i++) {
                    sourceCustomPart.Properties.Append(new DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty(
                        new DocumentFormat.OpenXml.VariantTypes.VTLPWSTR("Value" + i)) {
                        FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
                        PropertyId = i + 2,
                        Name = "BudgetProperty" + i
                    });
                }
                sourceCustomPart.Properties.Save();
            });
            var options = new WordHtmlExportOptions {
                IncludeCustomProperties = true,
                MaxDocumentElements = 100
            };
            using MemoryStream package = new System.IO.MemoryStream(edited);
            using WordDocument loaded = WordDocument.Load(package);
            CustomFilePropertiesPart customPart = Assert.IsType<CustomFilePropertiesPart>(WordPackageXml.OpenSaved(loaded).CustomFilePropertiesPart);
            Assert.True(customPart.Properties!.Descendants().Count() > 100);

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => loaded.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-element-limit-exceeded", exception.Code);
            Assert.Contains("custom.xml", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ReportsSingleLandscapeSectionGeometryWhenMetadataIsDisabled() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Landscape content");
            doc.Sections[0].PageSetup.Orientation = OfficePageOrientation.Landscape;

            HtmlTextConversionResult result = doc.ConvertToHtmlWithEvidence();

            Assert.Contains(result.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "section-layout-flattened" &&
                diagnostic.LossKind == OfficeConversionLossKind.Approximation);
            Assert.Throws<HtmlConversionException>(() => result.Report.ThrowIfLoss());
        }

        [Fact]
        public void Test_WordToHtml_ReportsApplicationOnlySignatureMetadataAsOmitted() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Application signature metadata only");
            doc.ApplicationProperties.HasDigitalSignatureMetadata = true;

            HtmlTextConversionResult result = doc.ConvertToHtmlWithEvidence();

            Assert.Contains(result.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "package-signatures-omitted" &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Throws<HtmlConversionException>(() => result.Report.ThrowIfLoss());
        }

        [Fact]
        public void Test_WordToHtml_HeadingsAndFormatting() {
            using var doc = WordDocument.Create();
            doc.Properties.Title = "Test Document";

            var h1 = doc.AddParagraph("Heading 1");
            h1.Style = WordParagraphStyle.Heading1;

            var p = doc.AddParagraph();
            p.AddText("bold").Bold = true;
            p.AddText(" and ");
            p.AddText("italic").Italic = true;
            p.AddText(" and ");
            p.AddText("underline").UnderlineStyle = OfficeTextDecorationStyle.Single;

            var link = doc.AddParagraph();
            link.AddHyperlink("GitHub", new Uri("https://github.com"));

            string html = doc.ToHtml();

            Assert.Contains("<h1>Heading 1</h1>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<strong>bold</strong>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<em>italic</em>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<u>underline</u>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("https://github.com", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<title>Test Document</title>", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_AnchorLinks() {
            using var doc = WordDocument.Create();
            var target = doc.AddParagraph("Target");
            WordBookmark.AddBookmark(target, "anchor");
            var link = doc.AddParagraph();
            link.AddBookmarkLink("Go", "anchor");

            string html = doc.ToHtml();

            Assert.Contains("href=\"#anchor\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<p id=\"anchor\">Target</p>", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_RunLanguage_RoundTripsLangAttributes() {
            const string sourceHtml = "<html lang=\"en-US\"><body><p>Hello <span lang=\"pl-PL\">Czesc</span></p></body></html>";

            using var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(sourceHtml).ToWord();

            Assert.Equal("en-US", doc.Settings.Language);
            Assert.Contains(doc.Paragraphs[0].GetRuns(), run => string.Equals(run.Text, "Czesc", StringComparison.Ordinal) && string.Equals(run.Language, "pl-PL", StringComparison.OrdinalIgnoreCase));

            string html = doc.ToHtml();

            Assert.Contains("<html lang=\"en-US\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<span lang=\"pl-PL\">Czesc</span>", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("lang=\"en-US\">Hello", html, StringComparison.OrdinalIgnoreCase);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Contains(roundTrip.Paragraphs[0].GetRuns(), run => string.Equals(run.Text, "Czesc", StringComparison.Ordinal) && string.Equals(run.Language, "pl-PL", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void Test_WordToHtml_BookmarkedHeading_ExportsId() {
            using var doc = WordDocument.Create();
            var heading = doc.AddParagraph("Bookmarked heading");
            heading.Style = WordParagraphStyle.Heading2;
            heading.AddBookmark("heading-anchor");

            string html = doc.ToHtml();

            Assert.Contains("<h2 id=\"heading-anchor\">Bookmarked heading</h2>", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_BookmarkedListItem_ExportsId() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Bulleted);
            var item = list.AddItem("Bookmarked item");
            item.AddBookmark("item-anchor");

            string html = doc.ToHtml();

            Assert.Contains("<li id=\"item-anchor\">Bookmarked item</li>", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_StructuralBookmark_StillExportsStructuralElement() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Article content");
            paragraph.AddBookmark("article:article-anchor");

            string html = doc.ToHtml();

            Assert.Contains("<article id=\"article-anchor\"><p>Article content</p></article>", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<p id=\"article:article-anchor\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ListsAndTable() {
            using var doc = WordDocument.Create();

            var list = doc.AddList(WordListStyle.Bulleted);
            list.AddItem("Item 1");
            list.AddItem("Sub 1", 1);
            list.AddItem("Item 2");

            var ordered = doc.AddList(WordListStyle.ArticleSections);
            ordered.AddItem("First");
            ordered.AddItem("Second");

            var table = doc.AddTable(2, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "A";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "B";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "C";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "D";

            string html = doc.ToHtml();

            Assert.Contains("<ul", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<ol", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Sub 1", html, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(2, html.Split(new[] { "<ul" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(1, html.Split(new[] { "<ol" }, StringSplitOptions.None).Length - 1);
            Assert.Contains("Item 1<ul", html, StringComparison.OrdinalIgnoreCase);
            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            var exportedTable = Assert.Single(parsed.QuerySelectorAll("table"));
            var rows = exportedTable.QuerySelectorAll("tr");
            Assert.Equal(2, rows.Length);
            Assert.Equal(new[] { "td", "td" }, rows[0].Children.Select(cell => cell.LocalName));
            Assert.Equal(new[] { "td", "td" }, rows[1].Children.Select(cell => cell.LocalName));
            Assert.Equal(new[] { "A", "B", "C", "D" }, exportedTable.QuerySelectorAll("th, td").Select(cell => cell.TextContent.Trim()));
        }

        [Fact]
        public void Test_WordToHtml_ListsInsideTable_PreserveStructureAndNesting() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 2);
            table.RepeatHeaderRow = false;

            var bulletCell = table.Rows[0].Cells[0];
            bulletCell.Paragraphs[0].Remove();
            var bullets = bulletCell.AddList(WordListStyle.Bulleted);
            bullets.AddItem("Bullet root");
            bullets.AddItem("Nested bullet", 1);
            bullets.AddItem("Bullet next");

            var orderedCell = table.Rows[0].Cells[1];
            orderedCell.Paragraphs[0].Remove();
            var numbers = orderedCell.AddList(WordListStyle.Numbered);
            numbers.StartNumberingValue(4);
            numbers.AddItem("Number four");
            numbers.AddItem("Number five");

            string html = doc.ToHtml();
            var parsed = HtmlDocumentParser.ParseDocument(html);
            var cells = parsed.QuerySelectorAll("td");
            Assert.Equal(2, cells.Length);

            IElement bulletList = Assert.IsAssignableFrom<IElement>(cells[0].QuerySelector("ul"));
            var bulletItems = bulletList.Children.Where(element => element.LocalName == "li").ToArray();
            Assert.Equal(2, bulletItems.Length);
            Assert.Equal("Bullet rootNested bullet", bulletItems[0].TextContent);
            Assert.Equal("Nested bullet", bulletItems[0].QuerySelector("ul > li")!.TextContent);
            Assert.Equal("Bullet next", bulletItems[1].TextContent);

            IElement orderedList = Assert.IsAssignableFrom<IElement>(cells[1].QuerySelector("ol"));
            Assert.Equal("4", orderedList.GetAttribute("start"));
            Assert.Equal(
                new[] { "Number four", "Number five" },
                orderedList.Children.Where(element => element.LocalName == "li").Select(element => element.TextContent).ToArray());
        }

        [Fact]
        public void Test_WordToHtml_ExplicitModernTable_ExportsTheadAndTh() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(2, 2, WordTableStyle.OfficeIMOModern);
            Assert.True(table.Rows[0].RepeatHeaderRow);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Score";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Ada";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "42";

            string html = doc.ToHtml();

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            Assert.Equal(new[] { "Name", "Score" }, parsed.QuerySelectorAll("thead th[scope=col]").Select(cell => cell.TextContent));
            Assert.Empty(parsed.QuerySelectorAll("td[scope=col]"));
            Assert.Equal(new[] { "Ada", "42" }, parsed.QuerySelectorAll("tbody td").Select(cell => cell.TextContent));
        }

        [Fact]
        public void Test_WordToHtml_TableHeaderRows_RoundTripMultipleRepeatedRows() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(3, 1);
            table.Rows[0].RepeatHeaderRow = true;
            table.Rows[1].RepeatHeaderRow = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Header 1";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Header 2";
            table.Rows[2].Cells[0].Paragraphs[0].Text = "Body";

            string html = doc.ToHtml();

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var roundTripTable = roundTrip.Tables[0];
            Assert.True(roundTripTable.Rows[0].RepeatHeaderRow);
            Assert.True(roundTripTable.Rows[1].RepeatHeaderRow);
            Assert.False(roundTripTable.Rows[2].RepeatHeaderRow);
        }

        [Fact]
        public void Test_WordToHtml_TableFooterRow_ExportsTfootAndRoundTrips() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(3, 1);
            table.ConditionalFormattingLastRow = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Header";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Body";
            table.Rows[2].Cells[0].Paragraphs[0].Text = "Total";

            string html = doc.ToHtml();

            Assert.Contains("<tbody><tr><td", html, StringComparison.OrdinalIgnoreCase);
            // A table style can space its paragraphs, so the cell text is matched without the paragraph tag.
            Assert.Contains(">Body</p>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<tfoot><tr><td", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(">Total</p>", html, StringComparison.OrdinalIgnoreCase);
            Assert.True(html.IndexOf("<tbody>", StringComparison.OrdinalIgnoreCase) < html.IndexOf("<tfoot>", StringComparison.OrdinalIgnoreCase));

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.True(roundTrip.Tables[0].ConditionalFormattingLastRow);
        }

        [Fact]
        public void Test_WordToHtml_TableCaption_ExportsCaptionElementAndRoundTrips() {
            const string sourceHtml = "<table><caption>Score summary</caption><tr><td>Ada</td><td>42</td></tr></table>";

            using var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(sourceHtml).ToWord();

            Assert.Contains(doc.Paragraphs, paragraph =>
                string.Equals(paragraph.StyleId, "Caption", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(paragraph.Text, "Score summary", StringComparison.Ordinal));

            string html = doc.ToHtml();

            Assert.Contains("<caption>Score summary</caption>", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<p>Score summary</p><table", html, StringComparison.OrdinalIgnoreCase);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Single(roundTrip.Tables);
            Assert.Contains(roundTrip.Paragraphs, paragraph =>
                string.Equals(paragraph.StyleId, "Caption", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(paragraph.Text, "Score summary", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_WordToHtml_TableCaptionBelow_ExportsCaptionElementWithoutDuplicateParagraph() {
            const string sourceHtml = "<table><caption>Totals</caption><tr><td>42</td></tr></table>";
            var options = new HtmlWordExportOptions {
                TableCaptionPosition = WordCaptionPosition.Below
            };

            using var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(sourceHtml).ToWord(options);

            string html = doc.ToHtml();

            Assert.Contains("<caption>Totals</caption>", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("</table><p>Totals</p>", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_TopLevelTable_DoesNotExportPlaceholderParagraph() {
            const string sourceHtml = "<table><tr><td>42</td></tr></table>";

            using var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(sourceHtml).ToWord();

            string html = doc.ToHtml();

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            var body = Assert.Single(parsed.QuerySelectorAll("body"));
            var exportedTable = Assert.Single(body.Children);
            Assert.Equal("table", exportedTable.LocalName);
            Assert.Single(body.QuerySelectorAll("table"));
            var row = Assert.Single(exportedTable.QuerySelectorAll("tr"));
            var cell = Assert.Single(row.Children);
            Assert.Equal("td", cell.LocalName);
            Assert.Equal("42", cell.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_TableWithoutHeaderRows_KeepsFlatRows() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 1);
            table.RepeatHeaderRow = false;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell";

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = false });

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            var exportedTable = Assert.Single(parsed.QuerySelectorAll("table"));
            Assert.Empty(exportedTable.QuerySelectorAll("thead, colgroup"));
            // HTML parsing inserts tbody for flat rows; the export must not emit it explicitly.
            Assert.DoesNotContain("<tbody", html, StringComparison.OrdinalIgnoreCase);
            var body = Assert.Single(exportedTable.Children);
            Assert.Equal("tbody", body.LocalName);
            var row = Assert.Single(body.Children);
            Assert.Equal("tr", row.LocalName);
            var cell = Assert.Single(row.Children);
            Assert.Equal("td", cell.LocalName);
            Assert.Equal("Cell", Assert.Single(cell.QuerySelectorAll("p")).TextContent.Trim());
            Assert.Equal("Cell", cell.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_TableColumnGroups_ExportWhenEnabled() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 2);
            table.RepeatHeaderRow = false;
            table.Width = WordTableWidth.Percent(100);
            table.Rows[0].Cells[0].Width = WordTableWidth.Percent(13.5);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "A";
            table.Rows[0].Cells[1].Width = WordTableWidth.Percent((4325) / 50d);
            table.Rows[0].Cells[1].Paragraphs[0].Text = "B";

            string plainHtml = doc.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = false });
            Assert.DoesNotContain("<colgroup>", plainHtml, StringComparison.OrdinalIgnoreCase);

            string html = doc.ToHtml();

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            var exportedTable = Assert.Single(parsed.QuerySelectorAll("table"));
            Assert.Contains("width:100%", exportedTable.GetAttribute("style"));
            var columns = exportedTable.QuerySelectorAll("colgroup > col").ToArray();
            Assert.Equal(2, columns.Length);
            Assert.Equal("width:13.5%", columns[0].GetAttribute("style"));
            Assert.Equal("width:86.5%", columns[1].GetAttribute("style"));
            var cells = exportedTable.QuerySelectorAll("td").ToArray();
            Assert.Equal(2, cells.Length);
            Assert.Contains("width:13.5%", cells[0].GetAttribute("style"));
            Assert.Contains("width:86.5%", cells[1].GetAttribute("style"));
            Assert.Equal("A", cells[0].TextContent);
            Assert.Equal("B", cells[1].TextContent);
        }

        [Fact]
        public void Test_WordToHtml_TableColumnGroups_FallBackToGridWidths() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 2);
            table.GridColumnWidths = new List<int> { 2400, 4800 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            table.Rows[0].Cells[0].Width = null;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "A";
            table.Rows[0].Cells[1].Width = null;
            table.Rows[0].Cells[1].Paragraphs[0].Text = "B";

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = true });

            Assert.Contains("<colgroup>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<col style=\"width:160px\">", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<col style=\"width:320px\">", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<td style=\"width:", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_HeadersFooters_AreOptIn() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Body text");
            var section = doc.Sections[0];
            section.PageSetup.Header.AddParagraph("Header text");
            section.PageSetup.Footer.AddParagraph("Footer text");

            string defaultHtml = doc.ToHtml();

            Assert.DoesNotContain("word-header", defaultHtml, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("word-footer", defaultHtml, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Header text", defaultHtml, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Footer text", defaultHtml, StringComparison.OrdinalIgnoreCase);

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });

            Assert.Contains("<header class=\"word-header word-header-default\" data-section-index=\"0\" data-type=\"default\"><p>Header text</p></header>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<p>Body text</p>", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<footer class=\"word-footer word-footer-default\" data-section-index=\"0\" data-type=\"default\"><p>Footer text</p></footer>", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_HeadersFooters_RoundTripToNativeSections() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Body text");
            var section = doc.Sections[0];
            section.PageSetup.Header.AddParagraph("Header text");
            section.PageSetup.Footer.AddParagraph("Footer text");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Contains(roundTrip.Paragraphs, paragraph => string.Equals(paragraph.Text, "Body text", StringComparison.Ordinal));
            Assert.DoesNotContain(roundTrip.Paragraphs, paragraph => string.Equals(paragraph.Text, "Header text", StringComparison.Ordinal));
            Assert.DoesNotContain(roundTrip.Paragraphs, paragraph => string.Equals(paragraph.Text, "Footer text", StringComparison.Ordinal));

            var roundTripSection = roundTrip.Sections[0];
            Assert.NotNull(roundTripSection.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
            Assert.NotNull(roundTripSection.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
            var header = roundTripSection.PageSetup.Header;
            var footer = roundTripSection.PageSetup.Footer;
            Assert.Contains(header.Paragraphs, paragraph => string.Equals(paragraph.Text, "Header text", StringComparison.Ordinal));
            Assert.Contains(footer.Paragraphs, paragraph => string.Equals(paragraph.Text, "Footer text", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_WordToHtml_HeadersFooters_RoundTripToExportedSectionIndex() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("First body");
            var second = doc.AddSection(WordSectionBreakType.NextPage);
            second.AddParagraph("Second body");
            second.PageSetup.Header.AddParagraph("Second header");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.True(roundTrip.Sections.Count >= 2);
            Assert.DoesNotContain(roundTrip.Sections[0].PageSetup.GetHeader(OfficeHeaderFooterKind.Default)?.Paragraphs ?? new List<WordParagraph>(),
                paragraph => string.Equals(paragraph.Text, "Second header", StringComparison.Ordinal));
            var header = Assert.IsAssignableFrom<WordHeader>(roundTrip.Sections[1].PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
            Assert.Contains(header.Paragraphs, paragraph => string.Equals(paragraph.Text, "Second header", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_WordToHtml_ImageAndMetadata() {
            using var doc = WordDocument.Create();
            doc.Properties.Title = "With Image";
            doc.Properties.Author = "Tester";

            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            var paragraph = doc.AddParagraph();
            paragraph.AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40), options: new OfficeIMO.Word.WordImageOptions { AltText = "Company logo" });

            Assert.NotNull(paragraph.Image);
            Assert.Equal("Company logo", paragraph.Image!.AltText);

            string html = doc.ToHtml();

            Assert.Contains("data:image/png", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("content=\"Tester\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("alt=\"Company logo\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("width=\"40\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("height=\"40\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_SavesImageFilesBesideTheHtmlFile() {
            using var doc = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(30), OfficeIMO.OfficeLength.Pixels(30));
            string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try {
                var options = new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files };
                doc.SaveAsHtml(Path.Combine(folder, "two words.html"), options);

                string html = File.ReadAllText(Path.Combine(folder, "two words.html"));
                string[] sources = new HtmlParser().ParseDocument(html).QuerySelectorAll("img").Select(image => image.GetAttribute("src")!).ToArray();
                Assert.Equal(new[] { "two%20words.assets/image1.png", "two%20words.assets/image2.png" }, sources);
                Assert.All(sources, source => Assert.Equal(File.ReadAllBytes(assetPath), File.ReadAllBytes(Path.Combine(folder, Uri.UnescapeDataString(source)))));

                // A shared folder keeps the images of two documents apart.
                options.ImageDirectory = Path.Combine(folder, "shared");
                doc.SaveAsHtml(Path.Combine(folder, "first.html"), options);
                doc.SaveAsHtml(Path.Combine(folder, "second.html"), options);
                Assert.Equal(new[] { "first-image1.png", "first-image2.png", "second-image1.png", "second-image2.png" },
                    Directory.GetFiles(options.ImageDirectory).Select(file => Path.GetFileName(file)).OrderBy(name => name, StringComparer.Ordinal));

                Assert.Throws<ArgumentException>(() => doc.ToHtml(new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files }));
            } finally {
                Directory.Delete(folder, recursive: true);
            }
        }

        [Theory]
        [InlineData("page.html", false)]
        [InlineData("page.html", true)]
        [InlineData("page.assets/image2.png", false)]
        [InlineData("page.assets/image2.png", true)]
        public async Task Test_WordToHtml_FailedSaveKeepsTheOldPageAndItsImages(string locked, bool async) {
            using var doc = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            for (int image = 0; image < 3; image++) doc.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path.Combine(folder, "page.assets"));
            string[] old = { "page.assets/image1.png", "page.assets/image2.png", "page.html" };
            locked = Path.Combine(folder, locked);
            try {
                foreach (string name in old) File.WriteAllText(Path.Combine(folder, name), "old " + name);
                File.SetAttributes(locked, FileAttributes.ReadOnly);
                var options = new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files };
                string path = Path.Combine(folder, "page.html");

                await Assert.ThrowsAnyAsync<Exception>(async () => {
                    if (async) await doc.SaveAsHtmlAsync(path, options);
                    else doc.SaveAsHtml(path, options);
                });

                Assert.Equal(old, Directory.GetFiles(folder, "*", SearchOption.AllDirectories)
                    .Select(file => file.Substring(folder.Length + 1).Replace('\\', '/')).OrderBy(name => name, StringComparer.Ordinal));
                Assert.All(old, name => Assert.Equal("old " + name, File.ReadAllText(Path.Combine(folder, name))));
            } finally {
                File.SetAttributes(locked, FileAttributes.Normal);
                Directory.Delete(folder, recursive: true);
            }
        }

        [Fact]
        public void Test_WordToHtml_ListStartAttribute() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Numbered);
            list.Numbering.Levels[0].StartNumberingValue(4);
            list.AddItem("Four");
            list.AddItem("Five");

            string html = doc.ToHtml();

            Assert.Contains("<ol start=\"4\" type=\"1\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_RomanNumerals() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.HeadingIA1);
            list.AddItem("Intro");
            list.AddItem("Body");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("<ol start=\"1\" type=\"I\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:upper-roman", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ListDefinitions_ExportReusableCssWhenEnabled() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.HeadingIA1);
            list.AddItem("Intro");
            list.AddItem("Body");

            string defaultHtml = doc.ToHtml();

            Assert.DoesNotContain("data-word-list-definitions", defaultHtml, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("word-list-l0-ol-upper-roman", defaultHtml, StringComparison.OrdinalIgnoreCase);

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListDefinitions = true, IncludeListStyles = false, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });

            Assert.Contains("data-word-list-definitions=\"true\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<ol start=\"1\" type=\"I\" class=\"word-list-l0-ol-upper-roman", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-word-list-level=\"0\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(".word-list-l0-ol-upper-roman", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:upper-roman", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("list-style-position", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("--word-list-hanging", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("style=\"list-style-type:upper-roman\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ListDefinitions_RoundTripUnderStrictCss() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.HeadingIA1);
            list.AddItem("Intro");
            list.AddItem("Body");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListDefinitions = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            var options = new HtmlWordExportOptions {
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            };

            HtmlToWordResult conversion = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);

            using var roundTrip = conversion.Value;

            Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic => diagnostic.Code.StartsWith("unsupported-css-", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(roundTrip.Paragraphs, paragraph => string.Equals(paragraph.Text, "Intro", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_WordToHtml_DefaultCss_RoundTripUnderStrictCss() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Normal paragraph");

            string html = doc.ToHtml();
            var options = new HtmlWordExportOptions {
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            };

            HtmlToWordResult conversion = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);

            using var roundTrip = conversion.Value;

            Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic => diagnostic.Code.StartsWith("unsupported-css-", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(roundTrip.Paragraphs, paragraph => string.Equals(paragraph.Text, "Normal paragraph", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_WordToHtml_NamedProfiles_UseSharedPremiumDocumentShell() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Premium review");

            WordHtmlExportOptions options = WordHtmlExportOptions.CreatePrintReviewProfile(OfficeHtmlStyle.Report);
            string html = doc.ToHtml(options);

            Assert.Contains("class=\"officeimo-html officeimo-word-html\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-officeimo-profile=\"WordPrintReview\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("--officeimo-accent:#1D4ED8", html, StringComparison.Ordinal);
            Assert.Contains("@media print", html, StringComparison.Ordinal);
            Assert.Contains("@page officeimo-word", html, StringComparison.Ordinal);
            Assert.Matches(@"(?s)@page officeimo-word\s*\{\s*margin:\s*0;.*?body\.officeimo-html \.word-section\s*\{\s*page:\s*officeimo-word;.*?width:\s*100%\s*!important;.*?height:\s*auto\s*!important;", html);
            Assert.Contains("@media screen and (max-width: 700px)", html, StringComparison.Ordinal);
            Assert.DoesNotContain("@media (max-width: 700px)", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_BulletType() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Bulleted);
            list.Numbering.Levels[0].LevelText = "o";
            // These are literal text markers, not character codes in a symbol font.
            list.Numbering.Levels[0].Node.WChild("rPr").Remove();
            list.AddItem("One");
            list.AddItem("Two");

            string html = doc.ToHtml();

            Assert.Contains("<ul type=\"circle\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_LowerLetter() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.ArticleSections);
            list.Numbering.Levels[0].NumberFormat = WordNumberFormat.LowerLetter;
            list.AddItem("alpha");
            list.AddItem("beta");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("<ol start=\"1\" type=\"a\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:lower-alpha", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_DecimalLeadingZero() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.ArticleSections);
            list.Numbering.Levels[0].NumberFormat = WordNumberFormat.DecimalZero;
            list.Numbering.Levels[0].StartNumberingValue(3);
            list.AddItem("three");
            list.AddItem("four");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("<ol", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("start=\"3\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:decimal-leading-zero", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_InternationalListStyle() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Numbered);
            list.Numbering.Levels[0].NumberFormat = WordNumberFormat.RussianLower;
            list.AddItem("alpha");
            list.AddItem("beta");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("<ol", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:lower-russian", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_DashBulletListStyle() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Bulleted);
            list.Numbering.Levels[0].LevelText = "-";
            list.Numbering.Levels[0].Node.WChild("rPr").Remove();
            list.AddItem("One");
            list.AddItem("Two");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("<ul", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("type=\"disc\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:'-\\a0\\a0 '", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_EditorMarkerBulletListStyles() {
            using var doc = WordDocument.Create();
            var starList = doc.AddList(WordListStyle.Bulleted);
            starList.Numbering.Levels[0].LevelText = "*";
            starList.Numbering.Levels[0].Node.WChild("rPr").Remove();
            starList.AddItem("Star");
            var plusList = doc.AddList(WordListStyle.Bulleted);
            plusList.Numbering.Levels[0].LevelText = "+";
            plusList.Numbering.Levels[0].Node.WChild("rPr").Remove();
            plusList.AddItem("Plus");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("list-style-type:'*\\a0\\a0 '", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:'+\\a0\\a0 '", html, StringComparison.OrdinalIgnoreCase);
        }

        // Word leaves no gap behind a label or bullet whose level says so.
        [Theory]
        [InlineData(true, "Note:", "'Note:'")]
        [InlineData(false, "\u2713", "'\u2713'")]
        [InlineData(false, "\u2013", "'\\2013'")]
        public void Test_WordToHtml_MarkerWithoutASuffixHasNoGap(bool label, string marker, string expected) {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Bulleted);
            if (label) list.Numbering.Levels[0].NumberFormat = WordNumberFormat.None;
            list.Numbering.Levels[0].LevelText = marker;
            list.Numbering.Levels[0].Node.WChild("rPr").Remove();
            list.Numbering.Levels[0].LevelSuffix = WordListLevelSuffix.Nothing;
            list.AddItem("Item");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true, IncludeListDefinitions = true });

            Assert.Contains("list-style-type:" + expected, html, StringComparison.Ordinal);
            Assert.DoesNotContain("\\a0", html, StringComparison.Ordinal);
            using var imported = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            WordParagraph item = imported.Paragraphs.First(paragraph => paragraph.IsListItem);
            Assert.Equal(marker, WordDocumentTraversal.GetListInfo(item)!.Value.LevelText);
        }

        // Two labels that differ only in characters a class name leaves out still need a rule each.
        [Theory]
        [InlineData(true, "Tip:", "Tip!")]
        [InlineData(false, "\u2713", "\u25C6")]
        public void Test_WordToHtml_ListDefinitions_SimilarLabelsKeepTheirOwnRules(bool label, string first, string second) {
            using var doc = WordDocument.Create();
            foreach (string text in new[] { first, second, first }) {
                var list = doc.AddList(WordListStyle.Bulleted);
                if (label) list.Numbering.Levels[0].NumberFormat = WordNumberFormat.None;
                list.Numbering.Levels[0].LevelText = text;
                list.AddItem("Item");
                doc.AddParagraph("Between");
            }

            var parsed = new HtmlParser().ParseDocument(doc.ToHtml(new WordHtmlExportOptions { IncludeListDefinitions = true, IncludeListStyles = false }));

            string[] rules = parsed.QuerySelector("style[data-word-list-definitions]")!.TextContent.Split('\n');
            string[] classes = parsed.QuerySelectorAll("[data-word-list-level]").Select(list => list.ClassName!).ToArray();
            // The first label keeps the name it has alone.
            Assert.Equal(new[] { classes[0], classes[0] + "-2", classes[0] }, classes);
            string Rule(string name) => Assert.Single(rules, rule => rule.StartsWith("." + name + " ", StringComparison.Ordinal));
            Assert.Contains("'" + first, Rule(classes[0]), StringComparison.Ordinal);
            Assert.Contains("'" + second, Rule(classes[1]), StringComparison.Ordinal);
        }

        // The style element that holds list markers is raw text, which "</style" ends even inside a CSS string.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_ListMarkerTextStaysInsideTheStyleElement(bool label) {
            const string marker = "</style><script>x</script>";
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Bulleted);
            if (label) list.Numbering.Levels[0].NumberFormat = WordNumberFormat.None;
            list.Numbering.Levels[0].LevelText = marker;
            list.AddItem("One");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListDefinitions = true });

            var parsed = new HtmlParser().ParseDocument(html);
            Assert.Empty(parsed.Scripts);
            Assert.Contains(parsed.QuerySelectorAll("style"), style => style.TextContent.Contains("script>x", StringComparison.Ordinal));
            using var imported = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            WordParagraph item = imported.Paragraphs.First(paragraph => paragraph.IsListItem);
            Assert.StartsWith(marker, WordDocumentTraversal.GetListInfo(item)!.Value.LevelText, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_CustomBulletListStyle() {
            using var doc = WordDocument.Create();
            var checkList = doc.AddList(WordListStyle.Bulleted);
            checkList.Numbering.Levels[0].LevelText = "✓";
            checkList.AddItem("Done");
            var diamondList = doc.AddList(WordListStyle.Bulleted);
            diamondList.Numbering.Levels[0].LevelText = "◆";
            diamondList.AddItem("Diamond");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true });

            Assert.Contains("list-style-type:'✓\\a0\\a0 '", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list-style-type:'◆\\a0\\a0 '", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("type=\"disc\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_CheckBoxControl() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("");
            paragraph.AddCheckBox(true, "Accept terms", "accept-terms");
            paragraph.AddText(" Accept terms");

            string html = doc.ToHtml();

            Assert.Contains("<input", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("type=\"checkbox\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("checked", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("aria-label=\"Accept terms\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-tag=\"accept-terms\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Accept terms", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("\u2611", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_TaskListCheckBoxControl() {
            using var doc = WordDocument.Create();
            var list = doc.AddList(WordListStyle.Bulleted);
            var item = list.AddItem("", 0);
            item.AddCheckBox(false, "Open task", "open-task");
            item.AddText(" Open task");

            string html = doc.ToHtml();

            Assert.Contains("<ul", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<li><input", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("type=\"checkbox\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("disabled", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("checked", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Open task", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("\u2610", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_StructuredDocumentTag_ExportsTextInput() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Client: ");
            paragraph.AddStructuredDocumentTag("Contoso", "Client name", "client-name");

            string html = doc.ToHtml();

            Assert.Contains("<input", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("type=\"text\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("disabled", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("value=\"Contoso\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("aria-label=\"Client name\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-tag=\"client-name\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_MultilineStructuredDocumentTag_ExportsTextArea() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Notes: ");
            paragraph.AddStructuredDocumentTag("Line one\nLine two", "Review notes", "notes");

            string html = doc.ToHtml();

            Assert.Contains("<textarea", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("disabled", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("aria-label=\"Review notes\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-tag=\"notes\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Line one", html, StringComparison.Ordinal);
            Assert.Contains("Line two", html, StringComparison.Ordinal);
            Assert.DoesNotContain("value=\"Line one", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_MultilineStructuredDocumentTag_RoundTripsThroughTextArea() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Notes: ");
            paragraph.AddStructuredDocumentTag("Line one\nLine two", "Review notes", "notes");

            string html = doc.ToHtml();
            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var control = Assert.Single(roundTrip.StructuredDocumentTags);
            Assert.Equal("Line one\nLine two", control.Text);
            Assert.Equal("Review notes", control.Alias);
            Assert.Equal("notes", control.Tag);
        }

        [Fact]
        public void Test_WordToHtml_DropDownList_ExportsSelect() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Priority: ");
            var dropDownList = paragraph.AddDropDownList(new[] { "Low", "Medium", "High" }, "Priority", "priority");
            dropDownList.SelectedValue = "High";

            string html = doc.ToHtml();

            Assert.Contains("<select", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("disabled", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("aria-label=\"Priority\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-tag=\"priority\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<option value=\"Low\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<option value=\"Medium\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<option value=\"High\" selected", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_DropDownList_PreservesDistinctValuesAndDisplayTextOnRoundTrip() {
            using var doc = WordDocument.Create();
            WordDropDownList dropDown = doc.AddParagraph().AddDropDownList(new[] { "placeholder" });
            var item = dropDown.Node.WChild("sdtPr").WChild("dropDownList")
                .WElements("listItem")
                .Single();
            item.SetAttribute(WordXml.W, "value", "internal-id");
            item.SetAttribute(WordXml.W, "displayText", "Visible label");
            dropDown.SelectedValue = "Visible label";

            string html = doc.ToHtml();
            using WordDocument roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            WordDropDownList imported = Assert.Single(roundTrip.DropDownLists);
            Assert.Equal(new[] { "Visible label" }, imported.Items.ToArray());
            Assert.Equal("internal-id", imported.SelectedValue);
            var importedItem = imported.Node.WChild("sdtPr").WChild("dropDownList")
                .WElements("listItem")
                .Single();
            Assert.Equal("internal-id", importedItem.WAttr("value"));
            Assert.Equal("Visible label", importedItem.WAttr("displayText"));
        }

        [Fact]
        public void Test_WordToHtml_ComboBox_ExportsInputWithDatalist() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Contact: ");
            paragraph.AddComboBox(new[] { "Email", "Phone" }, "Contact method", "contact-method", defaultValue: "Phone");

            string html = doc.ToHtml();

            Assert.Contains("type=\"text\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("list=\"word-combo-1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("value=\"Phone\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("aria-label=\"Contact method\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-tag=\"contact-method\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<datalist id=\"word-combo-1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<option value=\"Email\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<option value=\"Phone\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ComboBox_UsesSelectedDisplayTextForDistinctInternalValue() {
            using var doc = WordDocument.Create();
            WordComboBox comboBox = doc.AddParagraph().AddComboBox(new[] { "placeholder" });
            var properties = comboBox.Node.WChild("sdtPr").WChild("comboBox");
            var item = Assert.Single(properties.WElements("listItem"));
            item.SetAttribute(WordXml.W, "value", "internal-id");
            item.SetAttribute(WordXml.W, "displayText", "Visible label");
            properties.SetAttribute(WordXml.W, "lastValue", "internal-id");

            string html = doc.ToHtml();

            Assert.Contains("<input type=\"text\" disabled=\"\" list=\"word-combo-1\" value=\"Visible label\"", html,
                StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<option value=\"Visible label\" label=\"Visible label\" data-word-value=\"internal-id\"", html,
                StringComparison.OrdinalIgnoreCase);

            using WordDocument roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();
            WordComboBox imported = Assert.Single(roundTrip.ComboBoxes);
            var importedItem = Assert.Single(imported.Node.WChild("sdtPr").WChild("comboBox")
                .WElements("listItem"));
            Assert.Equal("internal-id", importedItem.WAttr("value"));
            Assert.Equal("Visible label", importedItem.WAttr("displayText"));
            Assert.Equal("internal-id", imported.SelectedValue);
        }

        [Fact]
        public void Test_WordToHtml_DatePicker_ExportsDateInput() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Due: ");
            paragraph.AddDatePicker(new DateTime(2026, 7, 14), "Due date", "due-date");

            string html = doc.ToHtml();

            Assert.Contains("type=\"date\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("value=\"2026-07-14\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("aria-label=\"Due date\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-tag=\"due-date\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_TableCellStyles() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 1);
            table.RepeatHeaderRow = false;
            table.Width = WordTableWidth.Percent(100);

            var cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Percent((2500) / 50d);
            cell.Paragraphs[0].Alignment = OfficeAlignment.Center;
            cell.Borders.LeftStyle = WordBorderStyle.Single;
            cell.Borders.RightStyle = WordBorderStyle.Single;
            cell.Borders.TopStyle = WordBorderStyle.Single;
            cell.Borders.BottomStyle = WordBorderStyle.Single;

            string html = doc.ToHtml();

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            string tableCss = parsed.QuerySelector("table")!.GetAttribute("style")!;
            string cellCss = parsed.QuerySelector("td")!.GetAttribute("style")!;
            Assert.Contains("width:100%", tableCss, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border-spacing:0", tableCss, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border-collapse:collapse", tableCss, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("width:50%", cellCss, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("text-align:center", cellCss, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border:1pt solid black", cellCss, StringComparison.OrdinalIgnoreCase);
        }

        [Theory]
        [InlineData(WordBorderStyle.Nil, "hidden")]
        [InlineData(WordBorderStyle.None, "none")]
        public void Test_WordToHtml_CellBorderConflictRespectsNilAndNone(WordBorderStyle borderStyle, string expectedCss) {
            using var document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Left";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Right";
            table.Rows[0].Cells[0].Borders.RightStyle = borderStyle;
            table.Rows[0].Cells[1].Borders.LeftStyle = WordBorderStyle.Single;

            string html = document.ToHtml();

            Assert.Contains("border-right:" + expectedCss, html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border-left:1pt solid black", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border-collapse:collapse", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<table style=\"border:1pt solid black", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_PreservesCachedSimpleDateFieldWithItalicText() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Due ");
            paragraph.Edit(xml => xml.Append(new SimpleField(new Run(new Text("2020-01-02"))) {
                Instruction = " DATE \\@ \"yyyy-MM-dd\" "
            }));
            paragraph.AddText(" confirmed").Italic();

            string html = document.ToHtml();

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            Assert.Contains("Due 2020-01-02", parsed.Body!.TextContent, StringComparison.Ordinal);
            Assert.Contains(parsed.QuerySelectorAll("em"), element => element.TextContent.Trim() == "confirmed");
        }

        [Fact]
        public void Test_WordToHtml_TableCellSpacing_ExportsBorderSpacingAndRoundTrips() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 1);
            table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points(12);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Spaced";
            table.Rows[0].Cells[0].Borders.LeftStyle = WordBorderStyle.Single;
            table.Rows[0].Cells[0].Borders.RightStyle = WordBorderStyle.Single;
            table.Rows[0].Cells[0].Borders.TopStyle = WordBorderStyle.Single;
            table.Rows[0].Cells[0].Borders.BottomStyle = WordBorderStyle.Single;

            string html = doc.ToHtml();

            Assert.Contains("border-spacing:12pt", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border-collapse:separate", html, StringComparison.OrdinalIgnoreCase);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Equal(global::OfficeIMO.OfficeLength.Points(12), roundTrip.Tables[0].StyleDetails!.CellSpacing);
        }

        [Theory]
        [InlineData(WordBorderStyle.Nil)]
        [InlineData(WordBorderStyle.None)]
        public void WordToHtml_SpacedBorderlessTableUsesSeparateBorderMode(WordBorderStyle hiddenBorder) {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 1);
            table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points(12);
            var cell = table.Rows[0].Cells[0];
            cell.Paragraphs[0].Text = "Spaced";
            cell.Borders.LeftStyle = hiddenBorder;
            cell.Borders.RightStyle = hiddenBorder;
            cell.Borders.TopStyle = hiddenBorder;
            cell.Borders.BottomStyle = hiddenBorder;

            string html = doc.ToHtml();

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            string? style = parsed.QuerySelector("table")?.GetAttribute("style");
            Assert.Contains("border-spacing:12pt", style, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border-collapse:separate", style, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_TableCellVerticalAlignment_RoundTrips() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 1);
            table.Rows[0].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Center;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Centered";

            string html = doc.ToHtml();

            Assert.Contains("vertical-align:middle", html, StringComparison.OrdinalIgnoreCase);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Equal(OfficeTextVerticalAlignment.Center, roundTrip.Tables[0].Rows[0].Cells[0].VerticalAlignment);
        }

        [Fact]
        public void Test_WordToHtml_TableCellCss() {
            using var doc = WordDocument.Create();
            var table = doc.AddTable(1, 1);
            var cell = table.Rows[0].Cells[0];
            cell.Paragraphs[0].Alignment = OfficeAlignment.Right;
            cell.FillColor = OfficeColor.Parse("FF0000");
            cell.Borders.LeftStyle = WordBorderStyle.Single;
            cell.Borders.RightStyle = WordBorderStyle.Single;
            cell.Borders.TopStyle = WordBorderStyle.Single;
            cell.Borders.BottomStyle = WordBorderStyle.Single;
            cell.Borders.LeftColor = OfficeColor.Parse("00FF00");
            cell.Borders.RightColor = OfficeColor.Parse("00FF00");
            cell.Borders.TopColor = OfficeColor.Parse("00FF00");
            cell.Borders.BottomColor = OfficeColor.Parse("00FF00");
            cell.Borders.LeftSize = global::OfficeIMO.OfficeLength.Points(1);
            cell.Borders.RightSize = global::OfficeIMO.OfficeLength.Points(1);
            cell.Borders.TopSize = global::OfficeIMO.OfficeLength.Points(1);
            cell.Borders.BottomSize = global::OfficeIMO.OfficeLength.Points(1);

            string html = doc.ToHtml();

            Assert.Contains("background-color:#ff0000", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("text-align:right", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("border:1pt solid #00ff00", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_Blockquote() {
            using var doc = WordDocument.Create();
            var p = doc.AddParagraph("Quoted text");
            p.IndentStart = OfficeLength.Points(36);
            p.Borders.LeftStyle = WordBorderStyle.Single;

            string html = doc.ToHtml();

            Assert.Contains("<blockquote", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Quoted text", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_IndentedParagraphsAndHeadingsStayParagraphsWithMargins() {
            using var doc = WordDocument.Create();
            var heading = doc.AddParagraph("Monthly review");
            heading.Style = WordParagraphStyle.Heading1;
            heading.IndentStart = OfficeLength.Points(24.0);
            heading.IndentEnd = OfficeLength.Points(24.0);
            var body = doc.AddParagraph("Indented body");
            body.IndentStart = OfficeLength.Points(36.0);
            var boxed = doc.AddParagraph("Boxed note");
            boxed.IndentStart = OfficeLength.Points(24.0);
            boxed.IndentEnd = OfficeLength.Points(24.0);
            boxed.Borders.TopStyle = WordBorderStyle.Single;

            string html = doc.ToHtml();

            Assert.DoesNotContain("<blockquote", html, StringComparison.OrdinalIgnoreCase);
            Assert.Matches("(?is)<h1[^>]*margin-left:24pt[^>]*>Monthly review</h1>", html);
            Assert.Matches("(?is)<p[^>]*margin-left:36pt[^>]*>Indented body</p>", html);
            Assert.Matches("(?is)<p[^>]*margin-right:24pt[^>]*>Boxed note</p>", html);
        }

        [Fact]
        public void Test_WordToHtml_HorizontalRule() {
            using var doc = WordDocument.Create();
            doc.AddHorizontalLine();

            string html = doc.ToHtml();

            Assert.Contains("<hr", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_AdditionalHeadElements() {
            using var doc = WordDocument.Create();
            doc.Properties.Author = "Tester";
            doc.AddParagraph("Content");

            var options = new WordHtmlExportOptions();
            options.AdditionalMetaTags.Add(new WordHtmlMetaTag("viewport", "width=device-width"));
            options.AdditionalLinkTags.Add(new WordHtmlLinkTag("stylesheet", "styles.css"));

            string html = doc.ToHtml(options);

            var parsed = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
            Assert.Equal("width=device-width", Assert.Single(parsed.QuerySelectorAll("meta[name=viewport]")).GetAttribute("content"));
            Assert.Equal("styles.css", parsed.QuerySelector("link[rel=stylesheet]")?.GetAttribute("href"));
            Assert.Equal("Tester", parsed.QuerySelector("meta[name=author]")?.GetAttribute("content"));
        }

        [Fact]
        public void Test_WordToHtml_CustomProperties_ExportAsTypedMetaWhenEnabled() {
            using var doc = WordDocument.Create();
            doc.CustomProperties.Set("ReviewStatus", new OfficeCustomProperty("Approved"));
            doc.CustomProperties.Set("IsFinal", new OfficeCustomProperty(true));
            doc.CustomProperties.Set("Score", new OfficeCustomProperty(6.15));
            doc.CustomProperties.Set("ReviewedAt", new OfficeCustomProperty(new DateTime(2024, 1, 2, 3, 4, 5)));

            string defaultHtml = doc.ToHtml();
            Assert.DoesNotContain("word:custom:ReviewStatus", defaultHtml, StringComparison.OrdinalIgnoreCase);

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeCustomProperties = true });

            Assert.Contains("name=\"word:custom:ReviewStatus\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("content=\"Approved\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-word-custom-property=\"ReviewStatus\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-property-type=\"Text\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("name=\"word:custom:IsFinal\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("content=\"true\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-property-type=\"YesNo\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("name=\"word:custom:Score\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("content=\"6.15\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-property-type=\"NumberDouble\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("name=\"word:custom:ReviewedAt\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("content=\"2024-01-02T03:04:05.0000000\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-property-type=\"DateTime\"", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_CustomProperties_RoundTripTypedMetaWhenEnabled() {
            using var doc = WordDocument.Create();
            doc.CustomProperties.Set("ReviewStatus", new OfficeCustomProperty("Approved"));
            doc.CustomProperties.Set("IsFinal", new OfficeCustomProperty(true));
            doc.CustomProperties.Set("Score", new OfficeCustomProperty(6.15));
            doc.CustomProperties.Set("ReviewedAt", new OfficeCustomProperty(new DateTime(2024, 1, 2, 3, 4, 5)));

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeCustomProperties = true });

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Equal("Approved", roundTrip.CustomProperties["ReviewStatus"].Text);
            Assert.True(roundTrip.CustomProperties["IsFinal"].Bool);
            Assert.Equal(6.15, roundTrip.CustomProperties["Score"].NumberDouble);
            Assert.Equal(new DateTime(2024, 1, 2, 3, 4, 5), roundTrip.CustomProperties["ReviewedAt"].Date);
        }

        [Fact]
        public void Test_WordToHtml_BuiltinMetadata_RoundTrips() {
            using var doc = WordDocument.Create();
            doc.Properties.Title = "Round Trip Title";
            doc.Properties.Author = "Ada";
            doc.Properties.Description = "Round trip description";
            doc.Properties.Keywords = "alpha,beta";
            doc.Properties.Subject = "Metadata subject";
            doc.AddParagraph("Content");

            string html = doc.ToHtml();

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.Equal("Round Trip Title", roundTrip.Properties.Title);
            Assert.Equal("Ada", roundTrip.Properties.Author);
            Assert.Equal("Round trip description", roundTrip.Properties.Description);
            Assert.Equal("alpha,beta", roundTrip.Properties.Keywords);
            Assert.Equal("Metadata subject", roundTrip.Properties.Subject);
        }

        [Fact]
        public void Test_HtmlToWord_HeadStyles_AreParsedBeforeBodyImport() {
            string html = "<html><head><style>.title{font-weight:bold;font-size:24pt}</style></head><body><p class=\"title\">Title</p></body></html>";

            using var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var paragraph = Assert.Single(doc.Paragraphs, paragraph => string.Equals(paragraph.Text, "Title", StringComparison.Ordinal));
            Assert.Equal(WordParagraphStyle.Heading2, paragraph.Style);
        }

        [Fact]
        public void Test_WordToHtml_StyleClasses() {
            using var doc = WordDocument.Create();
            var p = doc.AddParagraph("Heading with style");
            p.Style = WordParagraphStyle.Heading1;
            p.AddText(" run").CharacterStyleId = "Heading1Char";

            var options = new WordHtmlExportOptions { IncludeParagraphClasses = true, IncludeRunClasses = true };
            string html = doc.ToHtml(options);

            Assert.Contains("<h1 class=\"Heading1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<span class=\"Heading1Char\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(".Heading1 {", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("font-size:" + OfficeTheme.Default.TypeScale.Heading1.ToPoints()
                .ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + "pt", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(".Heading1Char {", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("color:#" + OfficeTheme.Default.TextStyle.HeadingColor.Resolve(OfficeTheme.Default).ToRgbHex(), html, StringComparison.OrdinalIgnoreCase);

            string htmlNoClasses = doc.ToHtml(new WordHtmlExportOptions());
            Assert.DoesNotContain("class=\"Heading1\"", htmlNoClasses, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Heading1Char", htmlNoClasses, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_StyleDefinitions_OmitAutomaticColors() {
            using var doc = WordDocument.Create();
            var style = new Style { Type = StyleValues.Paragraph, StyleId = "AutoColorStyle" };
            style.Append(new StyleName { Val = "Auto Color Style" });
            var runProperties = new StyleRunProperties();
            runProperties.Append(new Color { Val = "auto" });
            style.Append(runProperties);
            WordPartXml.EditStyles(doc, partXml => partXml.Append(style));
            doc.AddParagraph("Automatic color").StyleId("AutoColorStyle");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeParagraphClasses = true });

            Assert.Contains(".AutoColorStyle {", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("color:#auto", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_RunColorAndHighlightStyles() {
            using var doc = WordDocument.Create();
            var p = doc.AddParagraph();
            var run = p.AddText("Colored");
            run.Color = OfficeColor.Parse("FF0000");
            run.Highlight = WordHighlightColor.Cyan;

            string html = doc.ToHtml(new WordHtmlExportOptions {
                IncludeRunColorStyles = true,
                IncludeRunHighlightStyles = true
            });

            Assert.Contains("color:#ff0000", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("background-color:#00ffff", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_RunColorAndHighlightStyles_AreEnabledByDefault() {
            using var doc = WordDocument.Create();
            WordParagraph run = doc.AddParagraph().AddText("Colored");
            run.Color = OfficeColor.Parse("FF0000");
            run.Highlight = WordHighlightColor.Cyan;

            string html = doc.ToHtml(new WordHtmlExportOptions());

            Assert.Contains("color:#ff0000", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("background-color:#00ffff", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ParagraphSpacingAndIndentationStyles() {
            using var doc = WordDocument.Create();
            var p = doc.AddParagraph("Spacing");
            p.SpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
            p.SpacingAfter = global::OfficeIMO.OfficeLength.Points(24D);
            p.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple((360) / 240D);
            p.FontFamily = "Georgia";
            p.IndentEnd = global::OfficeIMO.OfficeLength.Points(36D);
            p.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(18D);

            string html = doc.ToHtml(new WordHtmlExportOptions {
                IncludeParagraphSpacingStyles = true,
                IncludeParagraphIndentationStyles = true
            });

            Assert.Contains("margin-top:12pt", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("margin-bottom:24pt", html, StringComparison.OrdinalIgnoreCase);
            // One and a half of Georgia's single line of 1.1362em.
            Assert.Contains("line-height:1.7043", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("margin-right:36pt", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("text-indent:18pt", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_SectionMetadata_IsOptIn() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("First section");
            var second = doc.AddSection(WordSectionBreakType.NextPage);
            second.PageSetup.Orientation = OfficePageOrientation.Landscape;
            second.PageSetup.Size.PaperSize = WordPaperSize.Letter;
            second.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points(72D);
            second.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(36D);
            second.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(54D);
            second.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(54D);
            second.AddParagraph("Second section");

            string defaultHtml = doc.ToHtml();
            Assert.DoesNotContain("class=\"word-section\"", defaultHtml, StringComparison.OrdinalIgnoreCase);

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });

            Assert.Contains("class=\"word-section\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-word-section=\"1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-word-section=\"2\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-page-orientation=\"Landscape\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-page-size=\"Letter\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-margin-top-twips=\"1440\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("padding:96px 72px 48px 72px", html, StringComparison.OrdinalIgnoreCase);
            // The page is the box: its width and height include the margins.
            Assert.Contains("box-sizing:border-box", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("break-before:page", html, StringComparison.OrdinalIgnoreCase);
            Assert.True(html.IndexOf("First section", StringComparison.OrdinalIgnoreCase) < html.IndexOf("Second section", StringComparison.OrdinalIgnoreCase));
        }

        // A fixed height let a section holding more than a page of content spill over the next section
        // in a desktop browser.
        [Fact]
        public void Test_WordToHtml_SectionMetadata_SectionIsAtLeastAPageTall() {
            using var doc = WordDocument.Create();
            doc.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.Letter;
            doc.AddParagraph("Only section");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true });

            var section = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("section.word-section")!;
            var declarations = section.GetAttribute("style")!.Split(';');
            Assert.Contains("min-height:1056px", declarations);
            Assert.DoesNotContain(declarations, _ => _.StartsWith("height:", StringComparison.Ordinal));
        }

        // In print and on narrow screens a section is as tall as its content, so the shell's reset has to win
        // over the section's inline page-tall minimum.
        [Fact]
        public void Test_WordToHtml_SectionMetadata_ShellLetsSectionsShrinkInPrintAndOnNarrowScreens() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Only section");
            WordHtmlExportOptions options = WordHtmlExportOptions.CreatePrintReviewProfile(OfficeHtmlStyle.Report);
            options.IncludeSectionMetadata = true;

            var page = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(doc.ToHtml(options));
            var sheet = new AngleSharp.Css.Parser.CssParser().ParseStyleSheet(
                string.Concat(page.QuerySelectorAll("style").Select(_ => _.TextContent)));

            var resets = sheet.Rules.OfType<AngleSharp.Css.Dom.ICssMediaRule>()
                .SelectMany(media => media.Rules.OfType<AngleSharp.Css.Dom.ICssStyleRule>()
                    .Where(rule => rule.SelectorText == "body.officeimo-html .word-section")
                    .Select(rule => media.ConditionText + " => " + rule.Style.GetPropertyValue("min-height") + " " + rule.Style.GetPropertyPriority("min-height")))
                .ToArray();
            Assert.Equal(new[] { "screen and (max-width: 700px) => 0 important", "print => 0 important" }, resets);
        }

        // On narrow screens a section drops its margins and is no longer a page, so its page borders are hidden
        // rather than drawn a margin away from its text.
        [Fact]
        public void Test_WordToHtml_SectionMetadata_ShellHidesPageBordersOnNarrowScreens() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Only section");
            WordHtmlExportOptions options = WordHtmlExportOptions.CreatePrintReviewProfile(OfficeHtmlStyle.Report);
            options.IncludeSectionMetadata = true;

            var page = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(doc.ToHtml(options));
            var sheet = new AngleSharp.Css.Parser.CssParser().ParseStyleSheet(
                string.Concat(page.QuerySelectorAll("style").Select(_ => _.TextContent)));

            var hidden = sheet.Rules.OfType<AngleSharp.Css.Dom.ICssMediaRule>()
                .SelectMany(media => media.Rules.OfType<AngleSharp.Css.Dom.ICssStyleRule>()
                    .Where(rule => rule.SelectorText == "body.officeimo-html .word-page-border")
                    .Select(rule => media.ConditionText + " => " + rule.Style.GetPropertyValue("display")))
                .ToArray();
            Assert.Equal(new[] { "screen and (max-width: 700px) => none" }, hidden);
        }

        [Fact]
        public void Test_WordToHtml_SectionMetadata_RoundTripsWithoutExtraInitialSectionUnderStrictCss() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Only section");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            var options = new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            };

            HtmlToWordResult conversion = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);

            using var roundTrip = conversion.Value;

            Assert.Single(roundTrip.Sections);
            Assert.Contains(roundTrip.Paragraphs, paragraph => string.Equals(paragraph.Text, "Only section", StringComparison.Ordinal));
            Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic => diagnostic.Code.StartsWith("unsupported-css-", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void Test_WordToHtml_SectionMetadata_RoundTripsPageSetup() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("First section");
            var second = doc.AddSection(WordSectionBreakType.NextPage);
            second.PageSetup.Size.PaperSize = WordPaperSize.Letter;
            second.PageSetup.Orientation = OfficePageOrientation.Landscape;
            second.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points(72D);
            second.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(36D);
            second.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(54D);
            second.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(60D);
            second.AddParagraph("Second section");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
            var options = new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
                UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
            };

            HtmlToWordResult conversion = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);

            using var roundTrip = conversion.Value;

            Assert.Equal(2, roundTrip.Sections.Count);
            var roundTripSecond = roundTrip.Sections[1];
            Assert.Equal(OfficePageOrientation.Landscape, roundTripSecond.PageSetup.Orientation);
            Assert.Equal(WordPaperSize.Letter, roundTripSecond.PageSetup.Size.PaperSize);
            Assert.Equal(1440, checked((int?)(roundTripSecond.PageSetup.Margins.Top?.ToTwips())));
            Assert.Equal(720, checked((int?)(roundTripSecond.PageSetup.Margins.Bottom?.ToTwips())));
            Assert.Equal(1080U, checked((uint)(roundTripSecond.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
            Assert.Equal(1200U, checked((uint)(roundTripSecond.PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
            var paragraph = Assert.Single(roundTripSecond.Paragraphs, paragraph => string.Equals(paragraph.Text, "Second section", StringComparison.Ordinal));
            Assert.Null(checked((int?)(paragraph.IndentStart?.ToTwips())));
            Assert.Null(checked((int?)(paragraph.IndentEnd?.ToTwips())));
            Assert.Null(checked((int?)(paragraph.SpacingBefore?.ToTwips())));
            Assert.Null(checked((int?)(paragraph.SpacingAfter?.ToTwips())));
            Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic => diagnostic.Code.StartsWith("unsupported-css-", StringComparison.OrdinalIgnoreCase));
        }
    }
}
