using AngleSharp.Html.Parser;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using DocumentFormat.OpenXml.Packaging;
using System.Text;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class HtmlWordChartTests {
    [Fact]
    public void Export_ChartLabelsFollowTheCulture() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 0.35d, 0.85d }) }))
            .DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, NumberFormat = "0.00" });

        string Svg(System.Globalization.CultureInfo? culture) {
            var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { Culture = culture }));
            string source = html.QuerySelector("img")!.GetAttribute("src")!;
            return Encoding.UTF8.GetString(Convert.FromBase64String(source.Substring("data:image/svg+xml;base64,".Length)));
        }

        Assert.Contains(">0,35<", Svg(System.Globalization.CultureInfo.GetCultureInfo("de-DE")));
        Assert.Contains(">0.35<", Svg(null));
    }

    [Fact]
    public void Export_ProjectsOnlyVisibleChartInSinglePhysicalFieldRun() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var paragraphs = BodyParagraphs(package);
            var visibleRun = paragraphs[0].Elements<W.Run>().Single();
            var hiddenRun = paragraphs[1].Elements<W.Run>().Single();
            var hiddenDrawing = hiddenRun.GetFirstChild<W.Drawing>()!;
            hiddenDrawing.Remove();
            var visibleDrawing = visibleRun.GetFirstChild<W.Drawing>()!;
            visibleDrawing.Remove();
            visibleRun.Append(
                new W.FieldChar { FieldCharType = W.FieldCharValues.Begin },
                hiddenDrawing,
                new W.FieldChar { FieldCharType = W.FieldCharValues.Separate },
                visibleDrawing,
                new W.FieldChar { FieldCharType = W.FieldCharValues.End });
        });

        var result = edited.ConvertToHtmlWithEvidence();
        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Single(html.QuerySelectorAll("img"));
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }

    [Fact]
    public void Export_NestedTextBoxChartDoesNotTurnOuterDrawingIntoChart() {
        using var document = WordDocument.Create();
        WordTextBox box = document.AddTextBox("Text box content");
        box.Paragraphs.First().AddChart(OfficeChartType.ColumnClustered,Data());
        var outer = document.Paragraphs.First().GetRuns().First();
        Assert.Null(outer.Chart);

        var result = document.ConvertToHtmlWithEvidence();
        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Contains("Text box content", html.Body!.TextContent);
        Assert.Single(html.QuerySelectorAll("img"));
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }


    [Theory]
    [InlineData("Code")]
    [InlineData("HTMLPreformatted")]
    public void Export_StyledCodeParagraphWithChartRetainsImage(string style) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        var paragraph = document.Paragraphs.Single();
        paragraph.StyleId(style);
        using var edited = EditPackage(document, package =>
            BodyParagraphs(package).Single().Elements<W.Run>().Single().Append(new W.Text(" chart text")));
        var html = new HtmlParser().ParseDocument(edited.ToHtml());
        Assert.Single(html.QuerySelectorAll("img"));
        Assert.Contains("chart text", html.Body!.TextContent);
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(false, false)]
    public void Export_EachMixedRunNoteReferenceUsesItsOwnOccurrence(bool footnote, bool withChart) {
        using var document = WordDocument.Create();
        if (withChart) document.AddChart(OfficeChartType.ColumnClustered,Data());
        else document.AddParagraph("Adjacent text");
        for (int index = 1; index <= 2; index++) {
            var source = document.AddParagraph("Reference " + index);
            if (footnote) source.AddFootnote("Note " + index); else source.AddEndnote("Note " + index);
        }
        using var edited = EditPackage(document, package => {
            var paragraphs = BodyParagraphs(package);
            var targetRun = paragraphs[0].Elements<W.Run>().Single();
            for (int index = 1; index <= 2; index++) {
                var reference = footnote
                    ? (DocumentFormat.OpenXml.OpenXmlElement)paragraphs[index].Descendants<W.FootnoteReference>().Single()
                    : paragraphs[index].Descendants<W.EndnoteReference>().Single();
                reference.Remove();
                targetRun.Append(reference);
            }
        });
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeFootnotes = true, IncludeEndnotes = true });
        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Equal(withChart ? 1 : 0, html.QuerySelectorAll("img").Length);
        Assert.Single(html.QuerySelectorAll("a[href='#" + (footnote ? "fn1" : "en1") + "']"));
        Assert.Single(html.QuerySelectorAll("a[href='#" + (footnote ? "fn2" : "en2") + "']"));
        Assert.Contains("Note 1", html.Body!.TextContent);
        Assert.Contains("Note 2", html.Body.TextContent);
    }

    [Fact]
    public void Export_EachMixedChartRunCommentReferenceUsesItsOwnOccurrence() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        for (int index = 1; index <= 2; index++) {
            var source = document.AddParagraph("Comment " + index);
            source.AddComment("Note " + index, "Reviewer", "R");
        }
        using var edited = EditPackage(document, package => {
            var paragraphs = BodyParagraphs(package);
            var chartRun = paragraphs[0].Elements<W.Run>().Single();
            for (int index = 1; index <= 2; index++) {
                var reference = paragraphs[index].Descendants<W.CommentReference>().Single();
                reference.Remove();
                chartRun.Append(reference);
            }
        });
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeComments = true });
        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Single(html.QuerySelectorAll("img"));
        Assert.Single(html.QuerySelectorAll("a[href='#comment1']"));
        Assert.Single(html.QuerySelectorAll("a[href='#comment2']"));
        Assert.Contains("Note 1", html.Body!.TextContent);
        Assert.Contains("Note 2", html.Body.TextContent);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Export_RendersChartsInNotes(bool footnote) {
        using var document = WordDocument.Create();
        var source = document.AddParagraph("Reference");
        var reference = footnote ? source.AddFootnote("Note text").Paragraph : source.AddEndnote("Note text").Paragraph;
        var note = footnote ? reference.Footnote!.Paragraphs!.Skip(1).First() : reference.Endnote!.Paragraphs!.Skip(1).First();
        note.AddChart(OfficeChartType.ColumnClustered,Data());
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeFootnotes = true, IncludeEndnotes = true });
        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Single(html.QuerySelectorAll((footnote ? ".footnotes" : ".endnotes") + " img"));
        Assert.Contains("Note text", html.Body!.TextContent);
    }
    [Fact]
    public void Export_BorderedChartParagraphRetainsItsImage() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        document.Paragraphs.Single().Borders.BottomStyle = WordBorderStyle.Single;
        Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("img"));
    }
    [Fact]
    public void Export_ChartRunsRetainCarriageReturnsAndEachBreakType() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package =>
            BodyParagraphs(package).Single().Elements<W.Run>().Single().Append(new W.CarriageReturn(),
                new W.Break(),
                new W.Break { Type = W.BreakValues.Page }));
        var html = new HtmlParser().ParseDocument(edited.ToHtml());
        Assert.Equal(2, html.QuerySelectorAll("br").Length);
        Assert.Single(html.QuerySelectorAll("span[style*='break-after:page']"));
    }
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Export_ReviewProjectionPreservesMixedAliasesOfSharedStoryRoots(bool header) {
        using var document = WordDocument.Create();
        var first = document.Sections[0];
        var region = header ? (WordHeaderFooter)first.PageSetup.Header
            : first.PageSetup.Footer;
        region.AddParagraph().AddChart(OfficeChartType.ColumnClustered,Data());
        var paragraph = document.AddParagraph("Revision");
        paragraph.Edit(xml => {
            var run = xml.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>().Single(); run.Remove();
            xml.Append(new DocumentFormat.OpenXml.Wordprocessing.InsertedRun(run) { Id = "1", Author = "Review" });
        });
        var second = document.AddSection();
        var third = document.AddSection();
        foreach (WordSection section in new[] { second, third }) {
            if (header) {
                string id = WordPartXml.SectionProperties(first).GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.HeaderReference>()!.Id!;
                WordPartXml.EditSectionProperties(section, xml => xml.InsertAt(new DocumentFormat.OpenXml.Wordprocessing.HeaderReference {
                    Type = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues.Default, Id = id
                }, 0));
            } else {
                string id = WordPartXml.SectionProperties(first).GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.FooterReference>()!.Id!;
                WordPartXml.EditSectionProperties(section, xml => xml.InsertAt(new DocumentFormat.OpenXml.Wordprocessing.FooterReference {
                    Type = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues.Default, Id = id
                }, 0));
            }
        }
        var options = new WordHtmlExportOptions { IncludeHeadersAndFooters = true, TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup };
        for (var attempt = 0; attempt < 2; attempt++) {
            var result = document.ConvertToHtmlWithEvidence(options);
            Assert.Equal(3, new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll((header ? "header" : "footer") + " img").Length);
            Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
        }
    }
    [Theory]
    [InlineData(true, WordTrackedChangeExportPolicy.Markup)]
    [InlineData(false, WordTrackedChangeExportPolicy.Markup)]
    [InlineData(true, WordTrackedChangeExportPolicy.Final)]
    [InlineData(false, WordTrackedChangeExportPolicy.Final)]
    [InlineData(true, WordTrackedChangeExportPolicy.Original)]
    [InlineData(false, WordTrackedChangeExportPolicy.Original)]
    public void Export_ReviewProjectionPreservesHeaderFooterChartOwnership(bool header, WordTrackedChangeExportPolicy policy) {
        using var document = WordDocument.Create();
        var region = header ? (WordHeaderFooter)document.Sections[0].PageSetup.Header
            : document.Sections[0].PageSetup.Footer;
        region.AddParagraph().AddChart(OfficeChartType.ColumnClustered,Data());
        document.AddParagraph("Revision");
        using var edited = EditPackage(document, package =>
            WrapInRevision(Body(package).Elements<W.Paragraph>().Single(item => item.InnerText == "Revision"), inserted: true, "Review"));
        var editedRegion = header ? (WordHeaderFooter)edited.Sections[0].PageSetup.Header : edited.Sections[0].PageSetup.Footer;
        var chart = editedRegion.Paragraphs.SelectMany(item => item.GetRuns()).Single(item => item.IsChart).Chart!;
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeHeadersAndFooters = true, TrackedChangePolicy = policy });
        Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll((header ? "header" : "footer") + " img"));
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        var repeated = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeHeadersAndFooters = true, TrackedChangePolicy = policy });
        Assert.Single(new HtmlParser().ParseDocument(repeated.RequireValue()).QuerySelectorAll((header ? "header" : "footer") + " img"));
        Assert.Single(ReadPackage(edited, package => Body(package).Elements<W.Paragraph>().Single(item => item.InnerText == "Revision")
            .Elements<W.InsertedRun>().ToList()));
    }
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Export_PreservesChartsAndTextInNestedHyperlinkContentControls(bool hyperlinkOutside) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var paragraph = BodyParagraphs(package).Single();
            var run = paragraph.Elements<W.Run>().Single();
            run.Remove();
            var before = new W.Run(new W.Text("Before "));
            var after = new W.Run(new W.Text(" After"));
            var hyperlink = new W.Hyperlink { Anchor = "chart-target" };
            var content = new W.SdtContentRun();
            var control = new W.SdtRun(new W.SdtProperties(), content);
            if (hyperlinkOutside) {
                content.Append(run); hyperlink.Append(before, control, after); paragraph.Append(hyperlink);
            } else {
                hyperlink.Append(run); content.Append(before, hyperlink, after); paragraph.Append(control);
            }
        });
        var result = edited.ConvertToHtmlWithEvidence();
        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Single(html.QuerySelectorAll("a[href='#chart-target'] img"));
        Assert.Contains("Before", html.Body!.TextContent);
        Assert.Contains("After", html.Body.TextContent);
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }
    [Theory]
    [InlineData("HtmlDeletedText", "del")]
    [InlineData("HtmlInsertedText", "ins")]
    public void Export_NestedLinkedChartUsesItsOwnRevisionAndTextFormatting(string style, string tag) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var paragraph = BodyParagraphs(package).Single();
            var run = paragraph.Elements<W.Run>().Single();
            run.Remove();
            run.RunProperties = new W.RunProperties(
                new W.RunStyle { Val = style },
                new W.Bold());
            run.Append(new W.Text("Nested bold"));
            var hyperlink = new W.Hyperlink(
                new W.Run(new W.Text("Before ")),
                new W.SdtRun(new W.SdtProperties(),
                    new W.SdtContentRun(run))) { Anchor = "chart-target" };
            paragraph.Append(hyperlink);
        });
        var html = new HtmlParser().ParseDocument(edited.ToHtml());
        Assert.Single(html.QuerySelectorAll("a " + tag + " img"));
        Assert.Contains(html.QuerySelectorAll("strong"), item => item.TextContent == "Nested bold");
        Assert.DoesNotContain(html.QuerySelectorAll("strong"), item => item.TextContent.Contains("Before"));
    }
    [Fact]
    public void Export_RendersChartsInsideRichTextContentControls() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var paragraph = BodyParagraphs(package).Single();
            var run = paragraph.Elements<W.Run>().Single();
            run.Remove();
            paragraph.Append(new W.SdtRun(
                new W.SdtProperties(),
                new W.SdtContentRun(run)));
        });
        var result = edited.ConvertToHtmlWithEvidence();
        Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img"));
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Export_RevisionMarkupWrapsChartArtifacts(bool inserted) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => WrapInRevision(BodyParagraphs(package).Single(), inserted, "Reviewer"));
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup });
        Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll(inserted ? "ins img" : "del img"));
    }

    [Fact]
    public void Export_OmittedLinkedChartDoesNotConsumeTheDiscardedAnchorBudget() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.Line,Data());
        document.Paragraphs.Single().AddHyperlink("Link", new Uri("https://example.test/" + new string('a', 12000)));
        using var edited = EditPackage(document, package => {
            UseGradientSeriesLine(package);
            MoveChartRunIntoHyperlink(BodyParagraphs(package).Single());
        });
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }, MaxOutputCharacters = 5000 });
        Assert.DoesNotContain("<a ", result.RequireValue());
        Assert.Single(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }

    [Fact]
    public void Export_AdjacentChartTextPreservesExplicitCapsResets() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var run = BodyParagraphs(package).Single().Elements<W.Run>().Single();
            run.RunProperties = new W.RunProperties(
                new W.Caps { Val = false },
                new W.SmallCaps { Val = false });
            run.Append(new W.Text("Mixed case"));
        });
        var html = edited.ToHtml();
        Assert.Contains("text-transform:none", html);
        Assert.Contains("font-variant:normal", html);
    }
    [Fact]
    public void Export_PreservesEachVmlImageOccurrenceBesideAChart() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        byte[] first = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        byte[] second = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAABFSURBVEhLY1BNfv2flpgBXYDaeBhaILCzkSKMbt6oBRgY3bxRCzAwunmjFmBgdPNGLcDA6OaNWoCB0c3DsIDaeNQCghgAFxBXzP1LTe4AAAAASUVORK5CYII=");
        var firstImage = document.AddParagraph().AddImage(new MemoryStream(first), OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "first.gif" });
        var secondImage = document.AddParagraph().AddImage(new MemoryStream(second), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20), new OfficeIMO.Word.WordImageOptions { FileName = "second.png" });
        var images = new[] { (firstImage.RelationshipId!, "First"), (secondImage.RelationshipId!, "Second") };
        using var edited = EditPackage(document, package => {
            var paragraphs = BodyParagraphs(package);
            var target = paragraphs[0].Elements<W.Run>().Single();
            foreach (var (id, name) in images) {
                target.Append(new W.Picture(
                    new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.ImageData { RelationshipId = id }) {
                        Id = name, Style = "width:15pt;height:15pt"
                    }));
            }
            // The image paragraphs go with their drawings; the image parts stay for the VML pictures.
            paragraphs[1].Remove();
            paragraphs[2].Remove();
        });
        var result = edited.ConvertToHtmlWithEvidence();
        var rendered = new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img");
        Assert.Equal(3, rendered.Length);
        Assert.Equal("data:image/gif;base64," + Convert.ToBase64String(first), rendered[1].GetAttribute("src"));
        Assert.Equal("data:image/png;base64," + Convert.ToBase64String(second), rendered[2].GetAttribute("src"));
        Assert.Equal("20", rendered[2].GetAttribute("width"));
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Export_DiagnosesUnsupportedExtendedChartsIncludingChartOnlyHeaders(bool header) {
        using var document = WordDocument.Create();
        if (header) document.Sections[0].PageSetup.Header.AddParagraph().AddChart(OfficeChartType.ColumnClustered,Data());
        else document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var reference = StoryRoots(package).SelectMany(root => root.Descendants<C.ChartReference>()).Single();
            var extended = new DocumentFormat.OpenXml.OpenXmlUnknownElement("cx", "chart", "http://schemas.microsoft.com/office/drawing/2014/chartex");
            extended.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", reference.Id!.Value!));
            reference.Parent!.ReplaceChild(extended, reference);
        });
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });
        Assert.Single(result.Report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-chart");
        Assert.Empty(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img"));
    }
    [Fact]
    public void Export_DrawsWaterfallCharts() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Start", "Costs" }, new[] { new OfficeSeries("Amount", new[] { 10D, -4D }) }));
        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var result = reopened.ConvertToHtmlWithEvidence();
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-chart");
        string source = Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img")).GetAttribute("src")!;
        Assert.Contains(">Costs<", Encoding.UTF8.GetString(Convert.FromBase64String(source.Substring("data:image/svg+xml;base64,".Length))));
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Export_ElementBudgetIncludesChartPartsBeforeSnapshotReading(bool header) {
        using var document = WordDocument.Create();
        if (header) document.Sections[0].PageSetup.Header.AddParagraph().AddChart(OfficeChartType.ColumnClustered,Data());
        else document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var space = ChartParts(package).Single().ChartSpace!;
            var native = space.GetFirstChild<C.Chart>()!;
            native.Append(new C.TextProperties(new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                new DocumentFormat.OpenXml.Drawing.ListStyle(),
                new DocumentFormat.OpenXml.Drawing.Paragraph(Enumerable.Range(0, 1000).Select(index =>
                    new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text("Extra text"))))));
        });
        var error = Assert.Throws<OfficeLimitExceededException>(() => edited.ToHtml(new WordHtmlExportOptions { MaxDocumentElements = 500 }));
        Assert.Equal("word-element-limit-exceeded", error.Code);
        Assert.Contains("chart", HtmlWordLimitSource.Of(error), StringComparison.OrdinalIgnoreCase);
    }
    [Fact]
    public void Export_ReportsConfiguredAggregateLimitWhenTheFirstChartExhaustsIt() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        string source = new HtmlParser().ParseDocument(document.ToHtml()).QuerySelector("img")!.GetAttribute("src")!;
        long exactLimit = Convert.FromBase64String(source.Substring("data:image/svg+xml;base64,".Length)).LongLength;
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        var error = Assert.Throws<OfficeLimitExceededException>(() => document.ToHtml(new WordHtmlExportOptions { MaxTotalEmbeddedImageBytes = exactLimit }));
        Assert.Equal("word-image-total-size-limit-exceeded", error.Code);
        Assert.Equal(exactLimit, error.Limit);
        Assert.True(error.Actual > exactLimit);
    }

    [Fact]
    public void Export_PreservesChartAlternativeTextAndAuthoredSmallCanvas() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, Data(), new OfficeIMO.Word.WordChartOptions { Title = "Visible title", Width = OfficeIMO.OfficeLength.Pixels(120), Height = OfficeIMO.OfficeLength.Pixels(40) });
        chart.AltText = "Accessible chart description";
        var image = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("img"));
        Assert.Equal("Accessible chart description", image.GetAttribute("alt"));
        string svg = Encoding.UTF8.GetString(Convert.FromBase64String(image.GetAttribute("src")!.Substring("data:image/svg+xml;base64,".Length)));
        Assert.Contains("viewBox=\"0 0 90 30\"", svg);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Export_SelectsOnlyTheEffectiveAlternateContentChart(bool supportedChoice) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered, Data(), new OfficeIMO.Word.WordChartOptions { Title = "Selected chart" });
        using var edited = EditPackage(document, package => {
            var run = BodyParagraphs(package).Single().Elements<W.Run>().Single();
            var drawing = run.GetFirstChild<W.Drawing>()!;
            drawing.Remove();
            var choice = new DocumentFormat.OpenXml.AlternateContentChoice { Requires = supportedChoice ? "wps" : "unsupported" };
            var fallback = new DocumentFormat.OpenXml.AlternateContentFallback();
            if (supportedChoice) { choice.Append(drawing); fallback.Append(drawing.CloneNode(true)); }
            else { choice.Append(new W.Text("Unselected")); fallback.Append(drawing); }
            run.Append(new DocumentFormat.OpenXml.AlternateContent(choice, fallback));
        });
        var result = edited.ConvertToHtmlWithEvidence();
        Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img"));
        Assert.DoesNotContain("Unselected", result.RequireValue());
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Export_PreservesChartHyperlinkWithOrWithoutAdjacentText(bool adjacentText) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        document.Paragraphs.Single().AddHyperlink("Link", new Uri("https://example.test/chart"));
        using var edited = EditPackage(document, package => {
            var run = MoveChartRunIntoHyperlink(BodyParagraphs(package).Single());
            if (adjacentText) { run.PrependChild(new W.Text("Before ")); run.Append(new W.Text(" after")); }
        });
        var dom = new HtmlParser().ParseDocument(edited.ToHtml());
        var image = Assert.Single(dom.QuerySelectorAll("img"));
        Assert.Equal("https://example.test/chart", image.ParentElement!.GetAttribute("href"));
        if (adjacentText) Assert.Equal("Before  after", dom.Body!.TextContent.Trim());
    }

    [Fact]
    public void Export_PreservesPictureAndDistinctChartsInsideTheSameRun() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered, Data(), new OfficeIMO.Word.WordChartOptions { Title = "First chart" });
        document.AddChart(OfficeChartType.Doughnut, Data(), new OfficeIMO.Word.WordChartOptions { Title = "Second chart" });
        using var pixels = new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAABFSURBVEhLY1BNfv2flpgBXYDaeBhaILCzkSKMbt6oBRgY3bxRCzAwunmjFmBgdPNGLcDA6OaNWoCB0c3DsIDaeNQCghgAFxBXzP1LTe4AAAAASUVORK5CYII="));
        document.AddParagraph().AddImage(pixels, OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "marker.png", AltText = "Picture marker" });
        using var edited = EditPackage(document, package => {
            var runs = BodyParagraphs(package).SelectMany(paragraph => paragraph.Elements<W.Run>()).ToArray();
            var secondDrawing = runs[1].GetFirstChild<W.Drawing>()!;
            var pictureDrawing = runs[2].GetFirstChild<W.Drawing>()!;
            secondDrawing.Remove(); pictureDrawing.Remove();
            runs[0].PrependChild(pictureDrawing); runs[0].Append(secondDrawing);
            runs[1].Remove(); runs[2].Remove();
        });
        var result = edited.ConvertToHtmlWithEvidence();
        var images = new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img");
        Assert.Equal(3, images.Length);
        Assert.Equal(new[] { "Picture marker", "First chart", "Second chart" }, images.Select(image => image.GetAttribute("alt")));
        Assert.StartsWith("data:image/png;base64,", images[0].GetAttribute("src"));
    }

    [Fact]
    public void Export_PreservesTextAdjacentToChartInTheSameRun() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        using var edited = EditPackage(document, package => {
            var run = BodyParagraphs(package).Single().Elements<W.Run>().Single();
            run.PrependChild(new W.Text("Before chart "));
            run.Append(new W.Text(" after chart"));
        });
        var result = edited.ConvertToHtmlWithEvidence();
        string html = result.RequireValue();
        Assert.Contains("Before chart", html);
        Assert.Contains("after chart", html);
        Assert.True(html.IndexOf("Before chart", StringComparison.Ordinal) < html.IndexOf("data:image/svg+xml", StringComparison.Ordinal));
        Assert.True(html.IndexOf("data:image/svg+xml", StringComparison.Ordinal) < html.IndexOf("after chart", StringComparison.Ordinal));
    }

    [Fact]
    public void Export_TraversesChartOnlyHeaderEvenWhenItsRelationshipCannotBeProjected() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        document.Sections[0].PageSetup.Header.AddParagraph();
        using var edited = EditPackage(document, package => {
            var source = BodyParagraphs(package).Single().Elements<W.Run>().Single();
            var header = DefaultStoryPart<HeaderPart>(package, footer: false).Header!;
            header.Elements<W.Paragraph>().Last().Append(source.CloneNode(true));
        });
        var result = edited.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });
        var dom = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.NotNull(dom.QuerySelector("header"));
        Assert.Null(dom.QuerySelector("header img"));
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Export_UsesTheNativeHeaderOrFooterChartPart(bool footer) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Body", new[] { 1d }) { Color = OfficeColor.Parse("#224466") } }), new OfficeIMO.Word.WordChartOptions { Title = "Body" });
        WordHeaderFooter region = footer ? document.Sections[0].PageSetup.Footer : document.Sections[0].PageSetup.Header;
        region.AddParagraph().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "B" }, new[] { new OfficeSeries("Region", new[] { 9d }) { Color = OfficeColor.Parse("#D97706") } }), new OfficeIMO.Word.WordChartOptions { Title = "Region" });
        const string id = "rIdChartCollision";
        using var reopened = EditPackage(document, package => {
            MainDocumentPart main = package.MainDocumentPart!;
            main.ChangeIdOfPart(main.ChartParts.Single(), id);
            main.Document!.Descendants<C.ChartReference>().Single().Id = id;
            OpenXmlPart owner = footer ? DefaultStoryPart<FooterPart>(package, footer: true) : DefaultStoryPart<HeaderPart>(package, footer: false);
            owner.ChangeIdOfPart(owner.GetPartsOfType<ChartPart>().Single(), id);
            owner.RootElement!.Descendants<C.ChartReference>().Single().Id = id;
        });
        var result = reopened.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });
        var dom = new HtmlParser().ParseDocument(result.RequireValue());
        var image = Assert.Single(dom.QuerySelectorAll(footer ? "footer img" : "header img"));
        Assert.Equal("Region", image.GetAttribute("alt"));
        string svg = Encoding.UTF8.GetString(Convert.FromBase64String(image.GetAttribute("src")!.Substring("data:image/svg+xml;base64,".Length)));
        Assert.Contains("#D97706", svg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("#224466", svg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.Doughnut)]
    [InlineData(OfficeChartType.Bubble)]
    [InlineData(OfficeChartType.ColumnClustered)]
    public void Export_RendersNativeChartsInDocumentOrder(OfficeChartType kind) {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        var data = kind == OfficeChartType.Bubble
            ? new OfficeChartData(new[] { "1", "2" }, new[] { OfficeSeries.CreateBubble("Values", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 10d }, OfficeColor.Parse("#224466")) })
            : new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) { Color = OfficeColor.Parse("#224466") } });
        document.AddChart(kind, data, new OfficeIMO.Word.WordChartOptions { Title = "A <chart> & report", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(300) });
        document.AddParagraph("After");
        var result = document.ConvertToHtmlWithEvidence();
        string html = result.RequireValue();
        var dom = new HtmlParser().ParseDocument(html);
        var image = Assert.Single(dom.QuerySelectorAll("img"));
        Assert.Equal("A <chart> & report", image.GetAttribute("alt"));
        Assert.Equal("600", image.GetAttribute("width"));
        Assert.Equal("300", image.GetAttribute("height"));
        const string prefix = "data:image/svg+xml;base64,";
        Assert.StartsWith(prefix, image.GetAttribute("src"));
        string svg = Encoding.UTF8.GetString(Convert.FromBase64String(image.GetAttribute("src")!.Substring(prefix.Length)));
        Assert.Contains("<svg", svg);
        Assert.Contains("#224466", svg, StringComparison.OrdinalIgnoreCase);
        Assert.True(html.IndexOf("Before", StringComparison.Ordinal) < html.IndexOf("data:image/svg+xml", StringComparison.Ordinal));
        Assert.True(html.IndexOf("data:image/svg+xml", StringComparison.Ordinal) < html.IndexOf("After", StringComparison.Ordinal));
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "chart-flattened");
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
    }

    [Fact]
    public void Export_PreservesOutlinedAndHatchedRadialPointsWithoutMutatingTheNativeChart() {
        using var document = WordDocument.Create();
        var series = new OfficeSeries("Status", new[] { 3d, 2d, 1d }) {
            PointStyles = new OfficeChartPointStyle?[] {
            new(fillColor: OfficeColor.Parse("#224466")),
            new(noFill: true, outlineColor: OfficeColor.Parse("#778899"), outlineWidth: global::OfficeIMO.OfficeLength.Points(2), showOutline: true),
            new(hatch: OfficeChartHatchPattern.Cross, hatchColor: OfficeColor.Parse("#ABCDEF"))
        }
        };
        document.AddChart(OfficeChartType.Doughnut,new OfficeChartData(new[] { "Pass", "Unknown", "Fail" }, new[] { series }));
        string native = ChartSpaceXml(document);
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());
        var image = new HtmlParser().ParseDocument(result.RequireValue()).QuerySelector("img")!;
        string svg = Encoding.UTF8.GetString(Convert.FromBase64String(image.GetAttribute("src")!.Substring("data:image/svg+xml;base64,".Length)));
        Assert.Contains("#224466", svg, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#778899", svg, StringComparison.OrdinalIgnoreCase);
        // A hatch is a repeated image, whose lines have the hatch color.
        string tile = svg.Substring(svg.IndexOf("data:image/png;base64,", StringComparison.Ordinal) + "data:image/png;base64,".Length);
        Assert.True(OfficePngReader.TryDecode(Convert.FromBase64String(tile.Substring(0, tile.IndexOf('"'))), out OfficeRasterImage? hatch));
        Assert.Contains(OfficeColor.Parse("#ABCDEF"), Enumerable.Range(0, hatch!.Width * hatch.Height).Select(pixel => hatch.GetPixel(pixel % hatch.Width, pixel / hatch.Width)));
        Assert.Equal(native, ChartSpaceXml(document));
    }

    [Fact]
    public void Export_ReportsUnsupportedChartOmission() {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.Line,Data());
        using var edited = EditPackage(document, UseGradientSeriesLine);
        var result = edited.ConvertToHtmlWithEvidence();
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "unsupported-chart");
        Assert.Empty(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("img"));
    }

    private static void UseGradientSeriesLine(WordprocessingDocument package) {
        C.LineChartSeries series = ChartParts(package).Single().ChartSpace!.Descendants<C.LineChartSeries>().Single();
        series.GetFirstChild<C.ChartShapeProperties>()?.Remove();
        series.InsertAfter(new C.ChartShapeProperties(new A.Outline(new A.GradientFill(new A.GradientStopList(
            new A.GradientStop(new A.RgbColorModelHex { Val = "112233" }) { Position = 0 },
            new A.GradientStop(new A.RgbColorModelHex { Val = "445566" }) { Position = 100000 })))),
            series.GetFirstChild<C.SeriesText>());
    }

    [Theory]
    [InlineData("image")]
    [InlineData("aggregate")]
    [InlineData("output")]
    public void Export_EnforcesImageAndOutputBudgets(string limit) {
        using var document = WordDocument.Create();
        document.AddChart(OfficeChartType.ColumnClustered,Data());
        var options = new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } };
        if (limit == "image") options.MaxEmbeddedImageBytes = 16;
        if (limit == "aggregate") options.MaxTotalEmbeddedImageBytes = 16;
        if (limit == "output") options.MaxOutputCharacters = 1024;
        var error = Assert.Throws<OfficeLimitExceededException>(() => document.ToHtml(options));
        Assert.Equal(limit == "output" ? "word-html-output-limit-exceeded" : limit == "image" ? "word-image-size-limit-exceeded" : "word-image-total-size-limit-exceeded", error.Code);
        Assert.Equal(limit == "output" ? options.MaxOutputCharacters : limit == "image" ? options.MaxEmbeddedImageBytes : options.MaxTotalEmbeddedImageBytes, error.Limit);
        Assert.True(error.Actual > error.Limit);
    }

    private static OfficeChartData Data() => new(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) });

    /// <summary>Saves the document, changes the saved package through the Open XML SDK and loads the result.</summary>
    private static WordDocument EditPackage(WordDocument document, Action<WordprocessingDocument> edit) {
        using var stream = new MemoryStream();
        byte[] bytes = document.CurrentPackageBytes();
        stream.Write(bytes, 0, bytes.Length);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) edit(package);
        return WordDocument.Load(new MemoryStream(stream.ToArray()));
    }

    /// <summary>Reads a copy of the document's current package, leaving the document alone.</summary>
    private static T ReadPackage<T>(WordDocument document, Func<WordprocessingDocument, T> read) {
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.CurrentPackageBytes()), false);
        return read(package);
    }

    private static string ChartSpaceXml(WordDocument document) =>
        ReadPackage(document, package => ChartParts(package).Single().ChartSpace!.OuterXml);

    private static W.Body Body(WordprocessingDocument package) => package.MainDocumentPart!.Document!.Body!;

    private static W.Paragraph[] BodyParagraphs(WordprocessingDocument package) => Body(package).Elements<W.Paragraph>().ToArray();

    /// <summary>The document, header and footer roots, which hold the chart drawings.</summary>
    private static IEnumerable<DocumentFormat.OpenXml.OpenXmlElement> StoryRoots(WordprocessingDocument package) {
        MainDocumentPart main = package.MainDocumentPart!;
        yield return main.Document!;
        foreach (HeaderPart part in main.HeaderParts) yield return part.Header!;
        foreach (FooterPart part in main.FooterParts) yield return part.Footer!;
    }

    /// <summary>The chart parts of the document, its headers and its footers.</summary>
    private static IEnumerable<ChartPart> ChartParts(WordprocessingDocument package) {
        MainDocumentPart main = package.MainDocumentPart!;
        return main.ChartParts
            .Concat(main.HeaderParts.SelectMany(part => part.ChartParts))
            .Concat(main.FooterParts.SelectMany(part => part.ChartParts));
    }

    /// <summary>The default header or footer part of the first section.</summary>
    private static T DefaultStoryPart<T>(WordprocessingDocument package, bool footer) where T : OpenXmlPart {
        W.SectionProperties section = Body(package).Descendants<W.SectionProperties>().First();
        string id = footer
            ? section.Elements<W.FooterReference>().Single(reference => reference.Type?.Value == W.HeaderFooterValues.Default).Id!.Value!
            : section.Elements<W.HeaderReference>().Single(reference => reference.Type?.Value == W.HeaderFooterValues.Default).Id!.Value!;
        return (T)package.MainDocumentPart!.GetPartById(id);
    }

    /// <summary>Wraps the paragraph's only run in an insertion or a deletion.</summary>
    private static void WrapInRevision(W.Paragraph paragraph, bool inserted, string author) {
        var run = paragraph.Elements<W.Run>().Single();
        run.Remove();
        if (inserted) paragraph.Append(new W.InsertedRun(run) { Id = "1", Author = author });
        else paragraph.Append(new W.DeletedRun(run) { Id = "1", Author = author });
    }

    /// <summary>Moves the paragraph's chart run into its only hyperlink, in place of the hyperlink's own runs.</summary>
    private static W.Run MoveChartRunIntoHyperlink(W.Paragraph paragraph) {
        var run = paragraph.Elements<W.Run>().Single(item => item.GetFirstChild<W.Drawing>() != null);
        var hyperlink = paragraph.Elements<W.Hyperlink>().Single();
        hyperlink.RemoveAllChildren(); run.Remove(); hyperlink.Append(run);
        return run;
    }
}
