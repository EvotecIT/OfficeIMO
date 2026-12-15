using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordGapClosure {
    private const string ValidPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP4/w8AAv8B/h10yjMAAAAASUVORK5CYII=";

    [Theory]
    [InlineData("ltr", 150, 300)]
    [InlineData("rtl", 300, 150)]
    public void HtmlToWord_LogicalSpacing_ResolvesAgainstEffectiveDirection(
        string direction,
        int expectedBefore,
        int expectedAfter) {
        string html = $"""
            <div dir="{direction}">
              <p style="margin-inline-start:10px;margin-inline-end:20px;padding-block:4px 6px">
                Logical spacing
              </p>
            </div>
            """;

        HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence();
        using WordDocument document = conversion.Value;
        WordParagraph paragraph = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text.Contains("Logical spacing", StringComparison.Ordinal));

        Assert.Equal(expectedBefore, checked((int?)(paragraph.IndentationBefore?.ToTwips())));
        Assert.Equal(expectedAfter, checked((int?)(paragraph.IndentationAfter?.ToTwips())));
        Assert.Equal(60, checked((int?)(paragraph.LineSpacingBefore?.ToTwips())));
        Assert.Equal(90, checked((int?)(paragraph.LineSpacingAfter?.ToTwips())));
        Assert.DoesNotContain(
            conversion.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "unsupported-css-declaration" &&
                          diagnostic.Source?.Contains("inline", StringComparison.OrdinalIgnoreCase) == true);
    }

    [Fact]
    public void HtmlToWord_LogicalSpacing_RespectsDeclarationOrderWithPhysicalProperties() {
        const string html = """
            <p style="margin-inline-start:10px;margin-left:30px">Physical last</p>
            <p style="margin-left:30px;margin-inline-start:10px">Logical last</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph physicalLast = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Physical last");
        WordParagraph logicalLast = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Logical last");

        Assert.Equal(450, checked((int?)(physicalLast.IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(logicalLast.IndentationBefore?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_LogicalPadding_RespectsDeclarationOrderWithPhysicalProperties() {
        const string html = """
            <p style="padding-left:30px;padding-inline-start:10px;padding-top:40px;padding-block-start:20px">Logical last</p>
            <p style="padding-inline-start:10px;padding-left:30px;padding-block-start:20px;padding-top:40px">Physical last</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph logicalLast = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Logical last");
        WordParagraph physicalLast = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Physical last");

        Assert.Equal(150, checked((int?)(logicalLast.IndentationBefore?.ToTwips())));
        Assert.Equal(300, checked((int?)(logicalLast.LineSpacingBefore?.ToTwips())));
        Assert.Equal(450, checked((int?)(physicalLast.IndentationBefore?.ToTwips())));
        Assert.Equal(600, checked((int?)(physicalLast.LineSpacingBefore?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_StylesheetCascade_ReplaysWinningBoxDeclarationsInCascadeOrder() {
        const string html = """
            <style>
              .x { margin-left:5px; }
              .x { margin:10px; }
              .x { margin-left:30px; }
              #specific { margin-left:30px; }
              .y { margin:10px; }
            </style>
            <p class="x">Source order</p>
            <p id="specific" class="y">Specificity</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph sourceOrder = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Source order");
        WordParagraph specificity = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Specificity");

        Assert.Equal(450, checked((int?)(sourceOrder.IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(sourceOrder.IndentationAfter?.ToTwips())));
        Assert.Equal(450, checked((int?)(specificity.IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(specificity.IndentationAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_InlineLogicalSpacing_IsReportedAsUnsupported() {
        const string html = """<p>Before <span style="margin-inline-start:10px">inline</span> after</p>""";
        var options = new HtmlWordExportOptions {
            UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error,
        };

        HtmlUnsupportedCssException exception = Assert.Throws<HtmlUnsupportedCssException>(
            () => HtmlConversionDocument.Parse(html).ToWord(options));

        Assert.Equal("unsupported-css-declaration", exception.Code);
        Assert.Equal("span:margin-inline-start", exception.CssSource);
    }

    [Fact]
    public void HtmlToWord_LogicalSpacing_RespectsImportantPriorityBeforeDeclarationOrder() {
        const string html = """
            <p style="margin-left:30px!important;margin-inline-start:10px">Important physical</p>
            <p style="margin-left:30px;margin-inline-start:10px ! important">Important logical</p>
            <p style="margin-inline-start:10px!important;margin-left:30px!important">Important physical last</p>
            <p style="padding-left:30px!important;padding-inline-start:10px">Important padding</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();

        Assert.Equal(450, checked((int?)(Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Important physical").IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Important logical").IndentationBefore?.ToTwips())));
        Assert.Equal(450, checked((int?)(Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Important physical last").IndentationBefore?.ToTwips())));
        Assert.Equal(450, checked((int?)(Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Important padding").IndentationBefore?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_InvalidLogicalPair_DoesNotOverridePhysicalSpacing() {
        const string html = """
            <p style="margin-left:30px;margin-inline:10px bogus">Invalid pair</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(document.Paragraphs, candidate => candidate.Text == "Invalid pair");

        Assert.Equal(450, checked((int?)(paragraph.IndentationBefore?.ToTwips())));
        Assert.Null(checked((int?)(paragraph.IndentationAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_CssDirection_OverridesDirForLogicalSpacing() {
        const string html = """
            <style>
              .ltr { direction:ltr; }
              .ancestor { direction:ltr; }
            </style>
            <p class="ltr" dir="rtl" style="margin-inline-start:10px">CSS direction</p>
            <div class="ancestor">
              <p dir="rtl" style="margin-inline-start:10px">Own dir</p>
            </div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(document.Paragraphs, candidate => candidate.Text == "CSS direction");
        WordParagraph ownDir = Assert.Single(document.Paragraphs, candidate => candidate.Text == "Own dir");

        Assert.Equal(150, checked((int?)(paragraph.IndentationBefore?.ToTwips())));
        Assert.Null(checked((int?)(paragraph.IndentationAfter?.ToTwips())));
        Assert.Null(checked((int?)(ownDir.IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(ownDir.IndentationAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_ImportantDirection_MapsLogicalSpacingToTheResolvedSide() {
        const string html = """
            <p style="direction:rtl!important;direction:ltr;margin-inline-start:10px">Important direction</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(document.Paragraphs, candidate => candidate.Text == "Important direction");

        Assert.True(paragraph.BiDi);
        Assert.Null(checked((int?)(paragraph.IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(paragraph.IndentationAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_CssWideDirectionValues_ResolveBeforeLogicalSpacing() {
        const string html = """
            <p dir="rtl" style="direction:rtl;direction:initial;margin-inline-start:10px">Initial</p>
            <div dir="rtl">
              <p dir="ltr" style="direction:inherit;margin-inline-start:10px">Inherited</p>
            </div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph initial = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Initial");
        WordParagraph inherited = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Inherited");

        Assert.False(initial.BiDi);
        Assert.Equal(150, checked((int?)(initial.IndentationBefore?.ToTwips())));
        Assert.Null(checked((int?)(initial.IndentationAfter?.ToTwips())));
        Assert.True(inherited.BiDi);
        Assert.Null(checked((int?)(inherited.IndentationBefore?.ToTwips())));
        Assert.Equal(150, checked((int?)(inherited.IndentationAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_BlockContainer_PreservesOneNativeFrameAcrossParagraphs() {
        const string html = """
            <style>.frame { background-color:#abcdef; border:1px solid #123456; padding:4px 8px; }</style>
            <div class="frame"><p>First</p><p>Second</p></div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph first = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "First");
        WordParagraph second = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Second");

        Assert.Equal(OfficeColor.Parse("ABCDEF"), first.ShadingFillColor);
        Assert.Equal(OfficeColor.Parse("ABCDEF"), second.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, first.Borders.TopStyle);
        Assert.Null(first.Borders.BottomStyle);
        Assert.Null(second.Borders.TopStyle);
        Assert.Equal(WordBorderStyle.Single, second.Borders.BottomStyle);
        Assert.Equal(WordBorderStyle.Single, first.Borders.LeftStyle);
        Assert.Equal(WordBorderStyle.Single, second.Borders.RightStyle);
        Assert.Equal(OfficeColor.Parse("123456"), first.Borders.LeftColor);
        // The text sits inside the 1px border and the 8px padding, which becomes the border's w:space.
        Assert.Equal(135, checked((int?)(first.IndentationBefore?.ToTwips())));
        Assert.Equal(OfficeLength.Points(6), first.Borders.LeftSpace);
        Assert.Equal(135, checked((int?)(second.IndentationAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_BlockContainer_PreservesMoreSpecificDescendantBackground() {
        const string html = """
            <div style="background-color:#0000ff">
              <p style="background-color:#ff0000">Specific</p>
              <p>Inherited frame</p>
            </div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph specific = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Specific");
        WordParagraph inherited = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Inherited frame");

        Assert.Equal(OfficeColor.Parse("FF0000"), specific.ShadingFillColor);
        Assert.Equal(OfficeColor.Parse("0000FF"), inherited.ShadingFillColor);
    }

    [Fact]
    public void HtmlToWord_BlockFrame_ResolvesImportantDeclarationsBeforeNormalDeclarations() {
        const string html = """
            <p style="background-color:#abcdef!important;background-color:#ffffff;border:1px solid #123456!important;border:4px dashed #ffffff">
              Important frame
            </p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text.Contains("Important frame", StringComparison.Ordinal));

        Assert.Equal(OfficeColor.Parse("ABCDEF"), paragraph.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, paragraph.Borders.LeftStyle);
        Assert.Equal(OfficeColor.Parse("123456"), paragraph.Borders.LeftColor);
    }

    [Fact]
    public void HtmlToWord_Blockquote_AppliesBoxSpacingOnce() {
        const string html = """
            <blockquote style="margin-left:10px;padding-left:2px;margin-top:4px;padding-top:3px;margin-bottom:5px;padding-bottom:2px">
              <p>Quoted spacing</p>
            </blockquote>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(document.Paragraphs, candidate => candidate.Text == "Quoted spacing");

        Assert.Equal(180, checked((int?)(paragraph.IndentationBefore?.ToTwips())));
        Assert.Equal(105, checked((int?)(paragraph.LineSpacingBefore?.ToTwips())));
        Assert.Equal(105, checked((int?)(paragraph.LineSpacingAfter?.ToTwips())));
    }

    [Fact]
    public void HtmlToWord_BlockChild_StartsANewFramedParagraphAfterInlineContent() {
        const string html = """
            <span>Before</span><div style="border:1px solid #123456">Inside</div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph before = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Before");
        WordParagraph inside = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Inside");

        Assert.NotSame(before, inside);
        Assert.Equal(WordBorderStyle.Single, inside.Borders.TopStyle);
        Assert.Equal(WordBorderStyle.Single, inside.Borders.BottomStyle);
        Assert.Equal(OfficeColor.Parse("123456"), inside.Borders.LeftColor);
    }

    [Fact]
    public void WordTableCell_AddHtml_DirectTextBlockStartsANewFramedParagraph() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];

        cell.AddHtml(HtmlConversionDocument.Parse(
            """<div style="border:1px solid #123456">Inside cell</div>"""));

        WordParagraph inside = Assert.Single(cell.Paragraphs, paragraph => paragraph.Text == "Inside cell");
        Assert.Equal(WordBorderStyle.Single, inside.Borders.TopStyle);
        Assert.Equal(WordBorderStyle.Single, inside.Borders.BottomStyle);
        Assert.Equal(OfficeColor.Parse("123456"), inside.Borders.LeftColor);
    }

    [Fact]
    public void WordTableCell_AddHtml_FramesAContainerThatReplacesTheFreshPlaceholder() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];

        cell.AddHtml(HtmlConversionDocument.Parse(
            """<div style="border:1px solid #123456;break-before:page">Framed</div>"""));

        Paragraph paragraph = Assert.Single(cell.Xml().Elements<Paragraph>());
        WordParagraph framed = Assert.Single(cell.Paragraphs, candidate => candidate.Text == "Framed");
        Assert.Equal("Framed", paragraph.InnerText);
        Assert.Equal(WordBorderStyle.Single, framed.Borders.TopStyle);
        Assert.Equal(WordBorderStyle.Single, framed.Borders.BottomStyle);
        Assert.True(framed.PageBreakBefore);
    }

    [Fact]
    public void HtmlToWord_BorderColorLonghand_DoesNotSynthesizeVisibleBorder() {
        const string html = """<p style="border-left-color:#ff0000">No border style</p>""";

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(document.Paragraphs, candidate => candidate.Text == "No border style");

        Assert.Null(paragraph.Borders.LeftStyle);
    }

    [Fact]
    public void HtmlToWord_BorderShorthandWithoutStyle_DoesNotSynthesizeVisibleBorder() {
        const string html = """
            <p style="border:1px red">All sides</p>
            <p style="border-left:2px #00ff00">One side</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph allSides = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "All sides");
        WordParagraph oneSide = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "One side");

        Assert.Null(allSides.Borders.LeftStyle);
        Assert.Null(allSides.Borders.TopStyle);
        Assert.Null(allSides.Borders.RightStyle);
        Assert.Null(allSides.Borders.BottomStyle);
        Assert.Null(oneSide.Borders.LeftStyle);
    }

    [Fact]
    public void HtmlToWord_LaterStylelessBorderShorthand_ResetsEarlierVisibleBorder() {
        const string html = """
            <p style="border:1px solid red;border:1px red">Reset all sides</p>
            <p style="border-left:1px solid red;border-left:1px red">Reset one side</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph allSides = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Reset all sides");
        WordParagraph oneSide = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Reset one side");

        Assert.Null(allSides.Borders.LeftStyle);
        Assert.Null(allSides.Borders.TopStyle);
        Assert.Null(allSides.Borders.RightStyle);
        Assert.Null(allSides.Borders.BottomStyle);
        Assert.Null(oneSide.Borders.LeftStyle);
    }

    [Fact]
    public void HtmlToWord_InvalidFrameDeclarations_DoNotReplaceEarlierValidValues() {
        const string html = """
            <div style="background-color:red;background-color:bogus"><p>Background</p></div>
            <div style="border:1px solid red;border:1px solid bogus"><p>Border</p></div>
            <div style="background-color:red;background-color:transparent"><p>Transparent</p></div>
            <p style="border:1px solid rgb(1, 2, 3)">Functional color</p>
            """;

        HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(
            new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Warn });
        using WordDocument document = conversion.Value;
        WordParagraph background = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Background");
        WordParagraph border = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Border");
        WordParagraph transparent = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Transparent");
        WordParagraph functionalColor = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Functional color");

        Assert.Equal(OfficeColor.Parse("FF0000"), background.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, border.Borders.TopStyle);
        Assert.Equal(OfficeColor.Parse("FF0000"), border.Borders.TopColor);
        Assert.Null(transparent.ShadingFillColor);
        Assert.Equal(OfficeColor.Parse("010203"), functionalColor.Borders.TopColor);
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "unsupported-css-value" &&
            diagnostic.Source == "div:border");
    }

    [Fact]
    public void HtmlToWord_ExactTextBackground_SurvivesSaveReloadAndHtmlExport() {
        const string html = """<p>Before <span style="background-color:#abcdef">exact</span> after</p>""";
        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph exactRun = Assert.Single(
            document.Paragraphs[0].GetRuns(),
            run => run.Text.Contains("exact", StringComparison.Ordinal));

        Assert.Equal(OfficeColor.Parse("ABCDEF"), exactRun.BackgroundColor);
        Assert.Null(exactRun.Highlight);

        using var stream = new MemoryStream();
        document.Save(stream);
        using (WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(stream.ToArray()), false)) {
            var validationErrors = new OpenXmlValidator().Validate(package).ToList();
            Assert.True(
                validationErrors.Count == 0,
                OpenXmlValidationFormatting.FormatValidationErrors(validationErrors));
        }
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordParagraph reloadedRun = Assert.Single(
            reloaded.Paragraphs[0].GetRuns(),
            run => run.Text.Contains("exact", StringComparison.Ordinal));

        Assert.Equal(OfficeColor.Parse("ABCDEF"), reloadedRun.BackgroundColor);
        Assert.Contains(
            "background-color:#abcdef",
            reloaded.ToHtml(new WordHtmlExportOptions { IncludeRunHighlightStyles = true }),
            StringComparison.OrdinalIgnoreCase);

        AssertRenderedWordBackgrounds(reloaded, OfficeIMO.OfficeColor.Parse("#ABCDEF"));
    }

    [Fact]
    public void HtmlToWord_ExactTextBackground_OverridesInheritedHighlight() {
        const string html = """
            <p><mark>marked <span style="background-color:#abcdef!important">exact</span></mark></p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph markedRun = Assert.Single(
            document.Paragraphs[0].GetRuns(),
            run => run.Text.Contains("marked", StringComparison.Ordinal));
        WordParagraph exactRun = Assert.Single(
            document.Paragraphs[0].GetRuns(),
            run => run.Text.Contains("exact", StringComparison.Ordinal));

        Assert.Equal(WordHighlightColor.Yellow, markedRun.Highlight);
        Assert.Null(exactRun.Highlight);
        Assert.Equal(OfficeColor.Parse("ABCDEF"), exactRun.BackgroundColor);

        AssertRenderedWordBackgrounds(document, OfficeIMO.OfficeColor.Parse("#ABCDEF"), OfficeIMO.OfficeColor.Yellow);
        string roundTrip = document.ToHtml(new WordHtmlExportOptions { IncludeRunHighlightStyles = true });
        Assert.Contains("<mark", roundTrip, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("background-color:#abcdef", roundTrip, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void HtmlToWord_NearestHighlightMode_ReportsColorApproximation() {
        var options = new HtmlWordExportOptions {
            TextBackgroundMode = WordHtmlTextBackgroundMode.NearestHighlight
        };

        HtmlToWordResult conversion = HtmlConversionDocument
            .Parse("""<p><span style="background-color:#abcdef">approximate</span></p>""")
            .ConvertToWordWithEvidence(options);
        using WordDocument document = conversion.Value;
        WordParagraph run = Assert.Single(document.Paragraphs[0].GetRuns());

        Assert.NotNull(run.Highlight);
        Assert.Null(run.BackgroundColor);
        Assert.Contains(
            conversion.Report.Diagnostics,
            diagnostic => diagnostic.Code == "text-background-color-approximated");
    }

    [Fact]
    public async Task HtmlToWord_RemoteImages_UseConfiguredBoundedConcurrency() {
        int active = 0;
        int maximum = 0;
        byte[] imageBytes = Convert.FromBase64String(ValidPng);
        using var httpClient = new HttpClient(new TrackingHandler(async cancellationToken => {
            int current = Interlocked.Increment(ref active);
            UpdateMaximum(ref maximum, current);
            try {
                await Task.Delay(75, cancellationToken);
                var response = new HttpResponseMessage(HttpStatusCode.OK) {
                    Content = new ByteArrayContent(imageBytes)
                };
                response.Content.Headers.ContentType = new MediaTypeHeaderValue("image/png");
                return response;
            } finally {
                Interlocked.Decrement(ref active);
            }
        }));
        var options = new HtmlWordExportOptions {
            HttpClient = httpClient,
            ImageProcessing = WordHtmlImageProcessingMode.Embed,
            MaxConcurrentResourceLoads = 2
        };
        const string html = """
            <img src="https://example.test/one.png" alt="One">
            <img src="https://example.test/two.png" alt="Two">
            <img src="https://example.test/three.png" alt="Three">
            """;

        using WordDocument document = (await HtmlConversionDocument.Parse(html).ToWordAsync(options)).Value;

        Assert.Equal(3, document.Images.Count);
        Assert.Equal(2, maximum);
    }

    [Fact]
    public void HtmlToWordOptions_Clone_PreservesNewConversionContracts() {
        var options = new HtmlWordExportOptions {
            MaxConcurrentResourceLoads = 3,
            TextBackgroundMode = WordHtmlTextBackgroundMode.NearestHighlight
        };

        HtmlWordExportOptions clone = options.Clone();

        Assert.Equal(3, clone.MaxConcurrentResourceLoads);
        Assert.Equal(WordHtmlTextBackgroundMode.NearestHighlight, clone.TextBackgroundMode);
    }

    [Fact]
    public async Task HtmlToWord_InvalidResourceConcurrency_IsRejectedBeforeNetworkAccess() {
        var options = new HtmlWordExportOptions {
            ImageProcessing = WordHtmlImageProcessingMode.Embed,
            MaxConcurrentResourceLoads = 0
        };

        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() =>
            HtmlConversionDocument
                .Parse("""<img src="https://example.test/image.png">""")
                .ToWordAsync(options));
    }

    [Fact]
    public async Task WordTableCell_AddHtmlAsync_PreservesTypedContainerAndArtifact() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        IReadOnlyList<WordElement> created = await cell.AddHtmlAsync(HtmlConversionDocument.Parse("""
            <h2>Cell heading</h2>
            <ul><li>First item</li><li>Second item</li></ul>
            <table><tr><td>Nested</td></tr></table>
            """));

        Assert.Contains(cell.Paragraphs, paragraph => paragraph.Text.Contains("Cell heading", StringComparison.Ordinal));
        Assert.Contains(cell.Elements, element => element is WordTable);
        Assert.Equal(new[] { "Cell heading", "First item", "Second item", "[table]" },
            created.Select(element => element is WordParagraph paragraph ? paragraph.Text : "[table]")
                .Where(text => text.Length > 0));
        WordParagraph heading = Assert.Single(created.OfType<WordParagraph>(), paragraph => paragraph.Text == "Cell heading");
        heading.Bold = true;
        WordTable nested = Assert.Single(created.OfType<WordTable>());
        nested.Rows[0].Cells[0].Paragraphs.Single(paragraph => paragraph.Text == "Nested").Text = "Nested edited";

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordTableCell reloadedCell = reloaded.Tables[0].Rows[0].Cells[0];

        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text.Contains("Cell heading", StringComparison.Ordinal));
        Assert.Contains(reloadedCell.Elements, element => element is WordTable);
        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text.Contains("First item", StringComparison.Ordinal));
        Assert.True(reloadedCell.Paragraphs.Single(paragraph => paragraph.Text == "Cell heading").Bold);
        Assert.Contains(Assert.Single(reloadedCell.Elements.OfType<WordTable>()).Paragraphs,
            paragraph => paragraph.Text == "Nested edited");
    }

    [Fact]
    public async Task WordTableCell_AddHtml_AppendsTopLevelInlineSiblingsWithoutDeletingContent() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        cell.Paragraphs[0].Text = "Existing";

        IReadOnlyList<WordElement> created = await cell.AddHtmlAsync("""<span>First</span><span>Second</span>""");

        Assert.Contains(cell.Paragraphs, paragraph => paragraph.Text == "Existing");
        Assert.Equal("ExistingFirstSecond", string.Concat(cell.Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Equal(new[] { "First", "Second" }, created.OfType<WordParagraph>()
            .Where(paragraph => paragraph.Text.Length > 0).Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void WordTableCell_AddHtml_DoesNotReplaceSoleImageParagraph() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        using (var imageStream = new MemoryStream(Convert.FromBase64String(ValidPng))) {
            cell.Paragraphs[0].AddImage(imageStream, "existing.png", OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10));
        }

        cell.AddHtml(HtmlConversionDocument.Parse("""<span>Appended</span>"""));

        Assert.Single(document.Images);
        Assert.Contains(cell.Paragraphs, paragraph => paragraph.IsImage);
        Assert.Contains(cell.Paragraphs, paragraph => paragraph.Text == "Appended");

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordTableCell reloadedCell = reloaded.Tables[0].Rows[0].Cells[0];

        Assert.Single(reloaded.Images);
        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.IsImage);
        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text == "Appended");
    }

    [Theory]
    [InlineData("<p>Imported paragraph</p>", true)]
    [InlineData("<span>Imported paragraph</span>", false)]
    public void WordTableCell_AddHtml_MaterializesContentInFreshEmptyParagraph(string html, bool parsed) {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];

        Assert.Empty(cell.AddHtml(string.Empty));
        IReadOnlyList<WordElement> created = parsed
            ? cell.AddHtml(HtmlConversionDocument.Parse(html))
            : cell.AddHtml(html);

        Paragraph paragraph = Assert.Single(cell.Xml().Elements<Paragraph>());
        Assert.Equal("Imported paragraph", paragraph.InnerText);
        WordParagraph imported = Assert.Single(created.OfType<WordParagraph>(), element => element.Text == "Imported paragraph");
        var cellParagraph = Assert.Single(cell.Paragraphs.Select(item => item.ParagraphNode).Distinct());
        Assert.All(created, element => Assert.Equal(cellParagraph, Assert.IsType<WordParagraph>(element).ParagraphNode));
        imported.Bold = true;

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordTableCell reloadedCell = reloaded.Tables[0].Rows[0].Cells[0];
        Paragraph reloadedParagraph = Assert.Single(reloadedCell.Xml().Elements<Paragraph>());
        Assert.Equal("Imported paragraph", reloadedParagraph.InnerText);
        Assert.True(reloadedCell.Paragraphs.Single(element => element.Text == "Imported paragraph").Bold);
    }

    [Fact]
    public void WordTableCell_AddHtml_PreservesExistingContentAcrossBlockHandlers() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        cell.Paragraphs[0].Text = "Existing";

        cell.AddHtml(HtmlConversionDocument.Parse("""
            <hr>
            <input type="text" value="Form value">
            <pre>Preformatted</pre>
            <table>
              <caption>Nested caption</caption>
              <tr><td>Nested value</td></tr>
            </table>
            """));

        Assert.Contains(cell.Paragraphs, paragraph => paragraph.Text == "Existing");
        Assert.Contains(cell.Paragraphs, paragraph => paragraph.Text.Contains("Preformatted", StringComparison.Ordinal));
        Assert.Contains(cell.Elements, element => element is WordTable);

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordTableCell reloadedCell = reloaded.Tables[0].Rows[0].Cells[0];

        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text == "Existing");
        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text.Contains("Preformatted", StringComparison.Ordinal));
        Assert.Contains(reloadedCell.Elements, element => element is WordTable);
    }

    [Fact]
    public void WordTableCell_AddHtml_HonorsHeadingNumberingWithoutReplacingExistingContent() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        cell.Paragraphs[0].Text = "Existing";
        var options = new HtmlWordExportOptions { SupportsHeadingNumbering = true };

        cell.AddHtml(HtmlConversionDocument.Parse("<h1>One</h1><p>Middle</p><h2>Two</h2>"), options);

        Assert.Equal(
            new[] { "Existing", "One", "Middle", "Two" },
            cell.Xml().Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
        WordParagraph[] headings = cell.Paragraphs
            .Where(paragraph => paragraph.Text == "One" || paragraph.Text == "Two")
            .ToArray();
        Assert.Equal(2, headings.Length);
        Assert.All(headings, paragraph => Assert.Equal(WordListStyle.Headings111, paragraph.ListStyle));
        Assert.Equal(new int?[] { 0, 1 }, headings.Select(paragraph => paragraph.ListItemLevel).ToArray());

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordTableCell reloadedCell = reloaded.Tables[0].Rows[0].Cells[0];
        WordParagraph[] reloadedHeadings = reloadedCell.Paragraphs
            .Where(paragraph => paragraph.Text == "One" || paragraph.Text == "Two")
            .ToArray();

        Assert.Equal(
            new[] { "Existing", "One", "Middle", "Two" },
            reloadedCell.Xml().Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
        Assert.Equal(2, reloadedHeadings.Length);
        Assert.All(reloadedHeadings, paragraph => Assert.Equal(WordListStyle.Headings111, paragraph.ListStyle));
        Assert.Equal(new int?[] { 0, 1 }, reloadedHeadings.Select(paragraph => paragraph.ListItemLevel).ToArray());
    }

    [Fact]
    public void WordTableCell_AddHtml_NumberedHeadingsReplaceTheFreshPlaceholder() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        var options = new HtmlWordExportOptions { SupportsHeadingNumbering = true };

        cell.AddHtml(HtmlConversionDocument.Parse("<h1>One</h1><h2>Two</h2>"), options);

        Paragraph[] paragraphs = cell.Xml().Elements<Paragraph>().ToArray();
        Assert.Equal(2, paragraphs.Length);
        Assert.Equal(new[] { "One", "Two" }, paragraphs.Select(paragraph => paragraph.InnerText).ToArray());
        Assert.DoesNotContain(document.Sections[0].Paragraphs, paragraph => paragraph.Text == "One" || paragraph.Text == "Two");
        Assert.All(
            cell.Paragraphs.Where(paragraph => paragraph.Text == "One" || paragraph.Text == "Two"),
            paragraph => Assert.Equal(WordListStyle.Headings111, paragraph.ListStyle));
    }

    [Fact]
    public async Task WordTableCell_AddHtmlAsync_KeepsSectionsImagesAndSvgInCellScope() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        string html = $"""
            <section><p>Scoped section</p></section>
            <img src="data:image/png;base64,{ValidPng}" alt="Scoped PNG">
            <svg xmlns="http://www.w3.org/2000/svg" width="10" height="10">
              <rect width="10" height="10" fill="#123456"/>
            </svg>
            """;

        await cell.AddHtmlAsync(HtmlConversionDocument.Parse(html));

        Assert.Contains(cell.Paragraphs, paragraph => paragraph.Text == "Scoped section");
        Assert.Equal(2, document.Images.Count);
        Assert.DoesNotContain(document.Sections[0].Paragraphs, paragraph => paragraph.Text == "Scoped section");
        Assert.DoesNotContain(document.Sections[0].Paragraphs, paragraph => paragraph.IsImage);

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordTableCell reloadedCell = reloaded.Tables[0].Rows[0].Cells[0];

        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text == "Scoped section");
        Assert.Equal(2, reloaded.Images.Count);
    }

    [Fact]
    public async Task WordTableCell_AddHtmlAsync_UsesHeaderPartForTopLevelImage() {
        using WordDocument document = WordDocument.Create();
        WordHeader header = document.Sections[0].PageSetup.Header;
        WordTableCell cell = header.AddTable(1, 1).Rows[0].Cells[0];
        string html = $"""<img src="data:image/png;base64,{ValidPng}" alt="Header PNG">""";

        await cell.AddHtmlAsync(HtmlConversionDocument.Parse(html));

        Assert.Contains(cell.Paragraphs, paragraph => paragraph.IsImage);
        Assert.Empty(document.Images);

        using var stream = new MemoryStream();
        document.Save(stream);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(stream.ToArray()));

        WordTableCell reloadedCell = reloaded.Sections[0].PageSetup.Header.Tables[0].Rows[0].Cells[0];
        Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.IsImage);
        Assert.Empty(reloaded.Images);
    }

    [Fact]
    public void WordTableCell_AddHtml_CreatesTopBookmarkForATableOnlyDocument() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];

        cell.AddHtml(HtmlConversionDocument.Parse("""<p><a href="#top">Back</a></p>"""));

        Assert.Contains(document.Bookmarks, bookmark =>
            string.Equals(bookmark.Name, "_top", StringComparison.OrdinalIgnoreCase));
        WordParagraph hyperlinkParagraph = Assert.Single(
            cell.Paragraphs,
            paragraph => paragraph.Hyperlink != null);
        Assert.Equal("_top", hyperlinkParagraph.Hyperlink!.Anchor);
    }

    private static void UpdateMaximum(ref int maximum, int candidate) {
        int observed;
        while (candidate > (observed = Volatile.Read(ref maximum))) {
            if (Interlocked.CompareExchange(ref maximum, candidate, observed) == observed) {
                return;
            }
        }
    }

    private sealed class TrackingHandler : HttpMessageHandler {
        private readonly Func<CancellationToken, Task<HttpResponseMessage>> _handler;

        internal TrackingHandler(Func<CancellationToken, Task<HttpResponseMessage>> handler) {
            _handler = handler;
        }

        protected override Task<HttpResponseMessage> SendAsync(
            HttpRequestMessage request,
            CancellationToken cancellationToken) =>
            _handler(cancellationToken);
    }
}
