using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfInlineRuleTests {
    private static readonly global::OfficeIMO.OfficeColor RuleColor = OfficeColor.FromNormalizedRgb(.2D, .5D, .8D);
    private static readonly global::OfficeIMO.OfficeColor AdditionalColor = OfficeColor.FromNormalizedRgb(.8D, .2D, .4D);

    [Theory]
    [InlineData(100D, 40D)]
    [InlineData(24D, 24D)]
    public void CappedRuleClampsToTheActualFrame(double frameWidth, double expectedWidth) {
        var rule = new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, maximumWidth: global::OfficeIMO.OfficeLength.Points(40D), baselineOffset: global::OfficeIMO.OfficeLength.Points(3D));
        byte[] bytes = Create(frameWidth).Paragraph(p => p.AddRuns(new[] { PdfTextRun.Inline(rule) }), style: Style()).ToBytes();
        var band = Assert.Single(ReadBands(bytes));
        Assert.Equal(20D, band.X, 3);
        Assert.Equal(expectedWidth, band.Width, 3);
        Assert.Equal(.5D, band.Height, 3);
    }

    // A rule has no words to underline one by one, which leaves its strikethrough alone.
    [Theory]
    [InlineData(OfficeTextDecorationStyle.Words, 1)]
    [InlineData(OfficeTextDecorationStyle.Single, 2)]
    public void RuleKeepsItsStrikethroughBesideAnyUnderline(OfficeTextDecorationStyle underline, int lines) {
        byte[] bytes = Create(100D).Paragraph(p => {
            p.RunDefaults.UnderlineStyle = underline;
            p.RunDefaults.StrikethroughStyle = OfficeTextDecorationStyle.Single;
            p.AddInline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, maximumWidth: global::OfficeIMO.OfficeLength.Points(40D)));
        }, style: Style()).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(lines, pdf.GetPage(1).Paths.Count(path => path.IsStroked));
    }

    [Fact]
    public void FillRuleConsumesOnlyTheWidthAfterLeadingTextAndWrapsFollowingText() {
        byte[] bytes = Create(100D).Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Create("LEAD"), PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor)), PdfTextRun.Create("TAIL")
        }), style: Style()).ToBytes();
        var band = Assert.Single(ReadBands(bytes));
        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        var lead = letters.Take(4).ToArray();
        var tail = letters.Skip(4).ToArray();
        Assert.Equal("LEADTAIL", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(44D, band.X, 3);
        Assert.Equal(76D, band.Width, 3);
        Assert.Equal(lead[0].StartBaseLine.Y, lead[3].StartBaseLine.Y, 3);
        Assert.True(tail[0].StartBaseLine.Y < lead[0].StartBaseLine.Y);
        Assert.Equal(20D, tail[0].StartBaseLine.X, 3);
    }

    [Theory]
    [InlineData(OfficeAlignment.Left, 20D)]
    [InlineData(OfficeAlignment.Center, 50D)]
    [InlineData(OfficeAlignment.Right, 80D)]
    public void ParagraphAlignmentUsesTheResolvedBandWidth(OfficeAlignment alignment, double expectedX) {
        byte[] bytes = Create(100D).Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, maximumWidth: global::OfficeIMO.OfficeLength.Points(40D)))
        }), alignment, style: Style()).ToBytes();
        var band = Assert.Single(ReadBands(bytes));
        Assert.Equal(expectedX, band.X, 3);
        Assert.Equal(40D, band.Width, 3);
    }

    [Fact]
    public void ReusingTheSameRuleAcrossFramesAndSerializationsDoesNotFreezeItsWidth() {
        var rule = new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, maximumWidth: global::OfficeIMO.OfficeLength.Points(40D));
        var run = PdfTextRun.Inline(rule);
        var narrow = Create(24D).Paragraph(p => p.AddRuns(new[] { run }), style: Style());
        var wide = Create(100D).Paragraph(p => p.AddRuns(new[] { run }), style: Style());
        Assert.Equal(24D, Assert.Single(ReadBands(narrow.ToBytes())).Width, 3);
        Assert.Equal(40D, Assert.Single(ReadBands(wide.ToBytes())).Width, 3);
        Assert.Equal(24D, Assert.Single(ReadBands(narrow.ToBytes())).Width, 3);
        Assert.Equal(0D, rule.Width.ToPoints());
        Assert.Same(rule, run.InlineElement);
    }

    [Fact]
    public void AdditionalBandRetainsItsColorAndBaselineWhileSharingTheResolvedWidth() {
        var original = new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, maximumWidth: global::OfficeIMO.OfficeLength.Points(40D), baselineOffset: global::OfficeIMO.OfficeLength.Points(3D));
        var decorated = original.WithAdditionalBand(.75D, AdditionalColor, baselineOffset: -4D);
        PdfDocument Render(PdfInlineRule rule) => Create(60D).Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Create("A"), PdfTextRun.Inline(rule), PdfTextRun.Create("\nB")
        }), style: Style());

        byte[] originalBytes = Render(original).ToBytes();
        var document = Render(decorated);
        byte[] bytes = document.ToBytes();
        var primary = Assert.Single(ReadBands(bytes));
        var additional = Assert.Single(ReadBands(bytes, AdditionalColor));
        Assert.Equal(26D, primary.X, 3);
        Assert.Equal(40D, primary.Width, 3);
        Assert.Equal(primary.X, additional.X, 3);
        Assert.Equal(primary.Width, additional.Width, 3);
        Assert.Equal(-7D, additional.Y - primary.Y, 3);
        Assert.Equal(.75D, additional.Height, 3);
        Assert.Empty(ReadBands(originalBytes, AdditionalColor));
        Assert.Equal(Assert.Single(ReadBands(originalBytes)), primary);
        Assert.Equal(primary, Assert.Single(ReadBands(document.ToBytes())));
        Assert.Equal(additional, Assert.Single(ReadBands(document.ToBytes(), AdditionalColor)));
        using var reference = PdfPigDocument.Open(originalBytes);
        using var actual = PdfPigDocument.Open(bytes);
        Assert.Equal(Assert.Single(reference.GetPage(1).Letters, letter => letter.Value == "B").StartBaseLine.Y,
            Assert.Single(actual.GetPage(1).Letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Fact]
    public void ZeroRemainingWidthSuppressesEveryBandWithoutChangingTheSourceFontLineBox() {
        var original = new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, baselineOffset: global::OfficeIMO.OfficeLength.Points(3D));
        var decorated = original.WithAdditionalBand(.75D, AdditionalColor, baselineOffset: -40D);
        byte[] Render(PdfInlineRule rule) => Create(60D).Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Create("0123456789"),
            PdfTextRun.Inline(rule, PdfTextRun.Create(string.Empty, fontSize: global::OfficeIMO.OfficeLength.Points(24D))),
            PdfTextRun.Create("\nB")
        }), style: Style()).ToBytes();

        byte[] bytes = Render(decorated);
        Assert.Empty(ReadBands(bytes));
        Assert.Empty(ReadBands(bytes, AdditionalColor));
        using var reference = PdfPigDocument.Open(Render(original));
        using var actual = PdfPigDocument.Open(bytes);
        Assert.Equal(reference.NumberOfPages, actual.NumberOfPages);
        Assert.Equal(Assert.Single(reference.GetPage(1).Letters, letter => letter.Value == "B").StartBaseLine.Y,
            Assert.Single(actual.GetPage(1).Letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
    }

    [Theory]
    [InlineData(PdfStandardFont.Helvetica, false, 120D, 1)]
    [InlineData(PdfStandardFont.TimesRoman, true, 120D, 1)]
    [InlineData(PdfStandardFont.Helvetica, false, 65D, 2)]
    public void PublicInlineBuilderRetainsSelectedTypographyForFollowingLinesAndPages(
        PdfStandardFont font, bool boldItalic, double pageHeight, int expectedPages) {
        byte[] reference = RenderBuilderFontMetrics(rule: false, font, boldItalic, pageHeight);
        byte[] actual = RenderBuilderFontMetrics(rule: true, font, boldItalic, pageHeight);
        AssertBuilderFollowingLineMatches(reference, actual, expectedPages);
    }

    [Fact]
    public void PublicInlineBuilderRetainsRegisteredNamedFontLineMetrics() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(
            1000, -400, 150, 400, 'R');
        var family = new PdfEmbeddedFontFamily("Builder rule metrics", font);
        byte[] reference = RenderBuilderFontMetrics(rule: false, PdfStandardFont.Helvetica, false, 120D, family);
        byte[] actual = RenderBuilderFontMetrics(rule: true, PdfStandardFont.Helvetica, false, 120D, family);
        AssertBuilderFollowingLineMatches(reference, actual, expectedPages: 1);
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("table")]
    public void ThinRuleRetainsItsSourceRunFontLineBox(string frame) {
        using var reference = PdfPigDocument.Open(RenderFontMetrics(frame, rule: false));
        byte[] bytes = RenderFontMetrics(frame, rule: true);
        using var actual = PdfPigDocument.Open(bytes);
        var expectedNext = Assert.Single(reference.GetPage(1).Letters, letter => letter.Value == "B");
        var actualNext = Assert.Single(actual.GetPage(1).Letters, letter => letter.Value == "B");
        Assert.Equal(expectedNext.StartBaseLine.Y, actualNext.StartBaseLine.Y, 3);
        Assert.Equal(.5D, Assert.Single(ReadBands(bytes)).Height, 3);
    }

    [Fact]
    public void ZeroRemainingWidthRetainsSourceMetricsAndReferenceWithoutPaintingInk() {
        var document = Create(60D);
        var note = document.Content.DefineFootnote(body => body.Paragraph("Note", style: Style()));
        var source = PdfTextRun.Create(string.Empty).WithFootnoteReference(note);
        document.Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Create("0123456789"),
            PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor), source),
            PdfTextRun.Create("\nB")
        }), style: Style());
        byte[] bytes = document.ToBytes();
        using var actual = PdfPigDocument.Open(bytes);
        using var reference = PdfPigDocument.Open(Create(60D).Paragraph(p => p.AddText("0123456789\nB"), style: Style()).ToBytes());
        Assert.Empty(ReadBands(bytes));
        Assert.Equal(1, actual.NumberOfPages);
        Assert.Contains("Note", actual.GetPage(1).Text, StringComparison.Ordinal);
        var actualNext = Assert.Single(actual.GetPage(1).Letters, letter => letter.Value == "B");
        var expectedNext = Assert.Single(reference.GetPage(1).Letters, letter => letter.Value == "B");
        Assert.Equal(expectedNext.StartBaseLine.Y, actualNext.StartBaseLine.Y, 3);
    }

    [Theory]
    [InlineData(PdfTabAlignment.Center, 68D, 52D)]
    [InlineData(PdfTabAlignment.Right, 56D, 64D)]
    public void AlignedTabLookaheadMeasuresIntrinsicContentBeforeResolvingTheRule(
        PdfTabAlignment alignment, double expectedX, double expectedWidth) {
        var style = Style();
        style.AddTabStop(new PdfTabStop(global::OfficeIMO.OfficeLength.Points(60D), alignment));
        byte[] bytes = Create(100D).Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Create("A"), PdfTextRun.Tab(),
            PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor)), PdfTextRun.Create("TAIL")
        }), style: style).ToBytes();
        var band = Assert.Single(ReadBands(bytes));
        Assert.Equal(expectedX, band.X, 3);
        Assert.Equal(expectedWidth, band.Width, 3);
        using var pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        // The authored TAB positions the rule without adding a SPACE glyph.
        Assert.Equal("ATAIL", string.Concat(letters.Select(letter => letter.Value)));
        var lead = letters[0];
        Assert.Equal("A", lead.Value);
        var tail = Assert.Single(letters, letter => letter.Value == "T");
        Assert.True(tail.StartBaseLine.Y < lead.StartBaseLine.Y);
        Assert.Equal(20D, tail.StartBaseLine.X, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutomaticTableAndRowWidthsDoNotExpandFlexibleRulesDuringIntrinsicMeasurement(bool importedGrid) {
        PdfTextRun[] tableRuns = {
            PdfTextRun.Create("A\t"), PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor)), PdfTextRun.Create("B")
        };
        var document = Create(100D);
        document.Table(new[] { new[] { PdfTableCell.RichTextCell(tableRuns) } }, style: new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(10D), HeaderRowCount = 0, HeaderBold = false, AutoFitColumns = true,
            MaxWidth = global::OfficeIMO.OfficeLength.Points(100D), CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D), BorderColor = null,
            ShrinkTextToFit = true, MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(10D), AutoFitWidthUsesContentMinimum = importedGrid
        });
        document.Content.Row(row => row
            .AutoColumn(column => column.Paragraph(p => p.AddRuns(new[] {
                PdfTextRun.Create("C"), PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor))
            }), style: Style()))
            .RelativeColumn(column => column.Paragraph("D", style: Style())));
        byte[] bytes = document.ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(1, pdf.NumberOfPages);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("ABCD", string.Concat(letters.Select(letter => letter.Value)));
        Assert.True(Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y <
            Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y);
        Assert.All(letters, letter => Assert.InRange(letter.StartBaseLine.X, 20D, 120D));
        var band = Assert.Single(ReadBands(bytes));
        Assert.True(band.Width > 0D);
        Assert.True(band.X + band.Width <= 120.001D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NoWrapTableCellsStillResolveRulesAgainstTheirPhysicalFrame(bool paragraphCell) {
        PdfTextRun[] runs = { PdfTextRun.Create("A"), PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor)) };
        var cell = (paragraphCell
            ? new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(10D)) })
            : PdfTableCell.RichTextCell(runs)).WithNoWrap();
        byte[] bytes = Create(100D).Table(new[] { new[] { cell } }, style: new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(10D), HeaderRowCount = 0, HeaderBold = false, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D),
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D) }, MaxWidth = global::OfficeIMO.OfficeLength.Points(60D), PreserveWidth = true, BorderColor = null
        }).ToBytes();
        var band = Assert.Single(ReadBands(bytes));
        Assert.Equal(26D, band.X, 3);
        Assert.Equal(54D, band.Width, 3);
    }

    [Fact]
    public void PageContinuationRetainsTheFlexibleSourceAndItsLargeFontLineBox() {
        byte[] Render(bool rule) {
            var source = PdfTextRun.Create("R", fontSize: global::OfficeIMO.OfficeLength.Points(24D), standardFont: PdfStandardFont.Helvetica);
            var document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(140D), global::OfficeIMO.OfficeLength.Points(80D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
                }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(8D),
                DefaultFont = PdfStandardFont.Courier, CompressContentStreams = false
            });
            return document.Paragraph(p => p.AddRuns(new[] {
                PdfTextRun.Create("A\n", fontSize: global::OfficeIMO.OfficeLength.Points(8D)),
                rule ? PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor)
                    .WithAdditionalBand(.75D, AdditionalColor, baselineOffset: -2D), source) : source,
                PdfTextRun.Create("\nB", fontSize: global::OfficeIMO.OfficeLength.Points(8D))
            }), style: new PdfParagraphStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineSpacing = OfficeLineSpacing.Multiple(1.4D), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
            }).ToBytes();
        }

        byte[] bytes = Render(rule: true);
        using var actual = PdfPigDocument.Open(bytes);
        using var reference = PdfPigDocument.Open(Render(rule: false));
        Assert.True(reference.NumberOfPages > 1);
        Assert.Equal(reference.NumberOfPages, actual.NumberOfPages);
        var expectedPage = Assert.Single(reference.GetPages(), page => page.Letters.Any(letter => letter.Value == "B"));
        var actualPage = Assert.Single(actual.GetPages(), page => page.Letters.Any(letter => letter.Value == "B"));
        Assert.Equal(expectedPage.Number, actualPage.Number);
        Assert.Equal(Assert.Single(expectedPage.Letters, letter => letter.Value == "B").StartBaseLine.Y,
            Assert.Single(actualPage.Letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
        var primary = Assert.Single(ReadBands(bytes));
        var additional = Assert.Single(ReadBands(bytes, AdditionalColor));
        Assert.Equal(100D, primary.Width, 3);
        Assert.Equal(primary.Width, additional.Width, 3);
        Assert.Equal(primary.X, additional.X, 3);
        Assert.Equal(-2D, additional.Y - primary.Y, 3);
    }

    private static PdfDocument Create(double frameWidth) => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(frameWidth + 40D), global::OfficeIMO.OfficeLength.Points(240D)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
        }, DefaultFont = PdfStandardFont.Courier,
        DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10D), CompressContentStreams = false
    });

    private static PdfParagraphStyle Style() => new() {
        FontSize = global::OfficeIMO.OfficeLength.Points(10D), LineSpacing = OfficeLineSpacing.Multiple(1.2D), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
    };

    private static byte[] RenderBuilderFontMetrics(bool rule, PdfStandardFont font, bool boldItalic,
        double pageHeight, PdfEmbeddedFontFamily? family = null) {
        var options = new PdfCreateOptions { BackgroundColor = null,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12), DefaultParagraphStyle = new PdfParagraphStyle(),
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(200D), global::OfficeIMO.OfficeLength.Points(pageHeight)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(10D), Right = global::OfficeIMO.OfficeLength.Points(10D), Top = global::OfficeIMO.OfficeLength.Points(10D), Bottom = global::OfficeIMO.OfficeLength.Points(10D) }
            }, CompressContentStreams = false
        };
        if (family is not null) options.RegisterNamedFontFamily(family);
        var document = PdfDocument.Create(options);
        document.Content.Paragraph(p => {
            p.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(24D); p.RunDefaults.Bold = boldItalic; p.RunDefaults.Italic = boldItalic;
            if (family is null) { p.RunDefaults.StandardFont = font; p.RunDefaults.FontFamily = null; }
            else { p.RunDefaults.FontFamily = family.FamilyName; p.RunDefaults.StandardFont = null; }
            if (rule) p.AddInline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor));
            else p.AddText("R");
            p.RunDefaults.FontSize = null; p.RunDefaults.StandardFont = null; p.RunDefaults.FontFamily = null; p.RunDefaults.Bold = false; p.RunDefaults.Italic = false; p.AddText("\nB");
        });
        return document.ToBytes();
    }

    private static void AssertBuilderFollowingLineMatches(byte[] referenceBytes, byte[] actualBytes, int expectedPages) {
        using var reference = PdfPigDocument.Open(referenceBytes);
        using var actual = PdfPigDocument.Open(actualBytes);
        Assert.Equal(expectedPages, reference.NumberOfPages);
        Assert.Equal(reference.NumberOfPages, actual.NumberOfPages);
        var expectedPage = Assert.Single(reference.GetPages(), page => page.Letters.Any(letter => letter.Value == "B"));
        var actualPage = Assert.Single(actual.GetPages(), page => page.Letters.Any(letter => letter.Value == "B"));
        Assert.Equal(expectedPage.Number, actualPage.Number);
        Assert.Equal(Assert.Single(expectedPage.Letters, letter => letter.Value == "B").StartBaseLine.Y,
            Assert.Single(actualPage.Letters, letter => letter.Value == "B").StartBaseLine.Y, 3);
        Assert.Equal("B", string.Concat(actual.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value)));
        var band = Assert.Single(ReadBands(actualBytes));
        Assert.Equal(180D, band.Width, 3);
        Assert.Equal(.5D, band.Height, 3);
    }

    private static byte[] RenderFontMetrics(string frame, bool rule) {
        var source = PdfTextRun.Create(rule ? string.Empty : "R", fontSize: global::OfficeIMO.OfficeLength.Points(24D), standardFont: PdfStandardFont.Helvetica);
        source.IsLineBoxStrut = rule;
        PdfTextRun[] runs = { rule ? PdfTextRun.Inline(new PdfInlineRule(global::OfficeIMO.OfficeLength.Points(.5D), RuleColor, global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(3D)), source) : source,
            PdfTextRun.Create("\nB", fontSize: global::OfficeIMO.OfficeLength.Points(8D)) };
        var document = Create(100D);
        var style = new PdfParagraphStyle { FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineSpacing = OfficeLineSpacing.Multiple(1.4D), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D) };
        if (frame == "flow") document.Paragraph(p => p.AddRuns(runs), style: style);
        else if (frame == "column") document.Content.Row(row => row.RelativeColumn(column => column.Paragraph(p => p.AddRuns(runs), style: style)));
        else document.Table(new[] { new[] { new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(8D), lineSpacing: style.LayoutLineSpacing) }) } },
            style: new PdfTableStyle { FontSize = global::OfficeIMO.OfficeLength.Points(8D), HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D), BorderColor = null });
        return document.ToBytes();
    }

    private static (double X, double Y, double Width, double Height)[] ReadBands(byte[] bytes, global::OfficeIMO.OfficeColor? color = null) {
        const string number = @"-?\d+(?:\.\d+)?";
        global::OfficeIMO.OfficeColor fill = color ?? RuleColor;
        string fillCommand = string.Join(" ", new[] { fill.ToNormalizedRgb().R, fill.ToNormalizedRgb().G, fill.ToNormalizedRgb().B }
            .Select(value => value.ToString("0.###", CultureInfo.InvariantCulture))) + " rg";
        string pattern = Regex.Escape(fillCommand) + @"\s+(?<x>" + number + @")\s+(?<y>" + number +
            @")\s+(?<w>" + number + @")\s+(?<h>" + number + @")\s+re\s+f";
        return Regex.Matches(PdfEncoding.Latin1GetString(bytes), pattern, RegexOptions.CultureInvariant).Cast<Match>()
            .Select(match => (Parse(match, "x"), Parse(match, "y"), Parse(match, "w"), Parse(match, "h"))).ToArray();
    }

    private static double Parse(Match match, string group) => double.Parse(match.Groups[group].Value, CultureInfo.InvariantCulture);
}
