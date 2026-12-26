using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfWhitespaceFlowTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ParagraphWhitespaceOverrideIsSnapshottedAndDoesNotChangeFollowingProse(bool panel) {
        var options = Options(PdfTextWhitespaceMode.Collapse);
        options.DefaultFont = PdfStandardFont.Courier;
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300D), options.PageSetup.Size.Height);
        var document = PdfDocument.Create(options);
        var style = new PdfParagraphStyle { TextWhitespaceMode = PdfTextWhitespaceMode.Preformatted };
        if (panel) document.Panel(content => content.Paragraph(p => p.AddText("ROOT\n    INDENT\n\t\tTABS"), style: style));
        else document.Paragraph(p => p.AddText("ROOT\n    INDENT\n\t\tTABS"), style: style);
        style.TextWhitespaceMode = PdfTextWhitespaceMode.Collapse;
        document.Paragraph(p => p.AddText("X  Y"));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        var root = letters.First(l => l.Value == "R");
        var indent = letters.First(l => l.Value == "I");
        var tabs = letters.First(l => l.Value == "T" && l.StartBaseLine.Y < indent.StartBaseLine.Y);
        Assert.Equal(28.8D, indent.StartBaseLine.X - root.StartBaseLine.X, 3);
        Assert.Equal(72D, tabs.StartBaseLine.X - root.StartBaseLine.X, 3);
        var x = letters.First(l => l.Value == "X");
        var y = letters.First(l => l.Value == "Y");
        Assert.Equal(14.4D, y.StartBaseLine.X - x.StartBaseLine.X, 3);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SeparatorAfterAFullLineDoesNotIndentTheNextLine(bool table, bool splitRuns) {
        var options = Options(PdfTextWhitespaceMode.Preserve);
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(76D), options.PageSetup.Size.Height);
        options.DefaultFont = PdfStandardFont.Courier;
        var runs = splitRuns ? new[] { PdfTextRun.Create("ALPHA"), PdfTextRun.Create(" BETA") }
            : new[] { PdfTextRun.Create("ALPHA BETA") };
        var document = PdfDocument.Create(options);
        if (table) document.Table(new[] { new[] { PdfTableCell.RichTextCell(runs) } },
            style: new PdfTableStyle { HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12D) });
        else document.Paragraph(paragraph => paragraph.AddRuns(runs));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("ALPHABETA", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(20D, letters[5].StartBaseLine.X, 3);
        Assert.Equal(2, letters.Select(letter => Math.Round(letter.StartBaseLine.Y, 3)).Distinct().Count());
        Assert.True(letters[5].StartBaseLine.Y < letters[0].StartBaseLine.Y);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PreservedFlowKeepsLeadingAndRepeatedSpaceAdvances(bool table) {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preserve);
        PdfDocument document = PdfDocument.Create(options);
        var runs = new[] { PdfTextRun.Create("  ALPHA "), PdfTextRun.Create("  BETA") };
        if (table) document.Table(new[] { new[] { PdfTableCell.RichTextCell(runs) } },
            style: new PdfTableStyle { HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0) });
        else document.Paragraph(p => p.AddRuns(runs));
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.Equal("ALPHABETA", string.Concat(letters.Select(l => l.Value)));
        Assert.InRange(Math.Abs(letters[0].StartBaseLine.X - 20D - 2D * 3.336D), 0, .02D);
        Assert.InRange(Math.Abs(letters[5].StartBaseLine.X - letters[0].StartBaseLine.X - 39.348D - 3D * 3.336D), 0, .02D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FlowOverflowDiscardsExcessSpacesWithoutAdditionalBlankLines(bool leading) {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve))
            .Paragraph(p => p.AddText((leading ? "" : "ALPHA") + new string(' ', 60) + "BETA")).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        var beta = letters.First(l => l.Value == "B");
        Assert.InRange(Math.Abs(beta.StartBaseLine.X - 20D), 0, .02D);
        using var bare = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve))
            .Paragraph(p => p.AddText("BETA")).ToBytes());
        double bareBaseline = bare.GetPage(1).Letters.First(l => l.Value == "B").StartBaseLine.Y;
        Assert.InRange(Math.Abs(bareBaseline - beta.StartBaseLine.Y - 14.4D), 0, .02D);
        if (!leading) Assert.InRange(Math.Abs(letters[0].StartBaseLine.Y - beta.StartBaseLine.Y - 14.4D), 0, .02D);
    }

    // In Word a space after a no-break space does not end the line. Other preserved text breaks there.
    [Theory]
    [InlineData(false, "XAB C")]
    [InlineData(true, "X ABC")]
    public void OnlyWordLayoutKeepsTextTogetherAcrossASpaceAfterANoBreakSpace(bool wordLayout, string expected) {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preserve);
        options.UseFontUnitTextLayout = wordLayout;
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(76D), options.PageSetup.Size.Height);
        options.DefaultFont = PdfStandardFont.Courier;
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options).Paragraph(p => p.AddText("X AB\u00A0 C")).ToBytes());

        Assert.Equal(expected, string.Join(" ", pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))
            .Select(line => string.Concat(line.Select(letter => letter.Value)))));
    }

    [Fact]
    public void PreformattedModeRetainsItsLiteralOverflowBehavior() {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Collapse);
        options.TextWhitespaceMode = PdfTextWhitespaceMode.Preformatted;
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options)
            .Paragraph(p => p.AddText("ALPHA" + new string(' ', 60) + "BETA")).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.InRange(Math.Abs(letters[0].StartBaseLine.Y - letters[5].StartBaseLine.Y - 43.2D), 0, .02D);
        Assert.InRange(Math.Abs(letters[5].StartBaseLine.X - 28.16D), 0, .02D);
    }

    [Fact]
    public void JustificationWeightsEachPreservedSpaceAndOmitsWrappedTrailingSpaces() {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preserve);
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220D), options.PageSetup.Size.Height);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options).Paragraph(p =>
            p.AddText("ALPHA BETA   GAMMA DELTA EPSILON ZETA"), alignment: OfficeAlignment.Justify).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        var firstLine = letters.Where(l => Math.Abs(l.StartBaseLine.Y - letters[0].StartBaseLine.Y) < .02D).ToArray();
        Assert.Equal("ALPHABETAGAMMADELTA", string.Concat(firstLine.Select(l => l.Value)));
        Assert.InRange(Math.Abs(firstLine.Last().EndBaseLine.X - 200D), 0, .02D);
        double firstExpansion = firstLine[5].StartBaseLine.X - firstLine[4].EndBaseLine.X - 3.336D;
        double repeatedExpansion = firstLine[9].StartBaseLine.X - firstLine[8].EndBaseLine.X - 3D * 3.336D;
        Assert.InRange(Math.Abs(repeatedExpansion - 3D * firstExpansion), 0, .02D);
    }

    [Fact]
    public void PageContinuationRetainsRepeatedSpaceAdvances() {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preserve);
        options.PageSetup.Size = new OfficePageSize(options.PageSetup.Size.Width, global::OfficeIMO.OfficeLength.Points(82D));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options).Paragraph(p =>
            p.AddText(string.Join(" ", Enumerable.Repeat("ALPHA   BETA", 12)))).ToBytes());
        Assert.True(pdf.NumberOfPages > 1);
        foreach (var page in pdf.GetPages()) {
            var letters = page.Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
            foreach (var line in letters.GroupBy(l => Math.Round(l.StartBaseLine.Y, 2))) {
                var content = line.ToArray();
                Assert.Equal("ALPHABETA", string.Concat(content.Select(l => l.Value)));
                Assert.InRange(Math.Abs(content[5].StartBaseLine.X - content[0].StartBaseLine.X - 39.348D - 3D * 3.336D), 0, .02D);
            }
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SpacesBeforeInlineVisualKeepTheirAdvanceOrWrapOnce(bool overflow) {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve))
            .Paragraph(p => p.AddRuns(new[] {
                PdfTextRun.Create(new string(' ', overflow ? 60 : 2)),
                PdfTextRun.Inline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8))), PdfTextRun.Create("BETA")
            })).ToBytes());
        var beta = pdf.GetPage(1).Letters.First(l => l.Value == "B");
        Assert.InRange(Math.Abs(beta.StartBaseLine.X - 30D - (overflow ? 0D : 6.672D)), 0, .02D);
        using var bare = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve))
            .Paragraph(p => p.AddText("BETA")).ToBytes());
        double bareBaseline = bare.GetPage(1).Letters.First(l => l.Value == "B").StartBaseLine.Y;
        Assert.InRange(Math.Abs(bareBaseline - beta.StartBaseLine.Y - (overflow ? 14.4D : 0D)), 0, .02D);
    }

    private static PdfCreateOptions Options(PdfTextWhitespaceMode mode) => new PdfCreateOptions {
        DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D),
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(136D), global::OfficeIMO.OfficeLength.Points(240D)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
        },
        DefaultParagraphStyle = new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(14.4D)) },
        TextWhitespaceMode = mode
    };

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SplitCellRetainsTheFontsAndAdvancesOfEachSourceSpace(bool columns) {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preserve);
        options.PageSetup.Size = new OfficePageSize(options.PageSetup.Size.Width, global::OfficeIMO.OfficeLength.Points(82D));
        if (columns) options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(284D), options.PageSetup.Size.Height);
        var runs = Enumerable.Range(0, 12).SelectMany(_ => new[] {
            PdfTextRun.Create("ALPHA ", fontSize: global::OfficeIMO.OfficeLength.Points(12D)),
            new PdfTextRun(" ", bold: true, fontSize: global::OfficeIMO.OfficeLength.Points(20D)),
            PdfTextRun.Create(" BETA\n", fontSize: global::OfficeIMO.OfficeLength.Points(12D))
        }).ToArray();
        using var pdf = PdfPigDocument.Open(RenderCell(options, runs, columns));
        Assert.True(pdf.NumberOfPages > 1);
        foreach (var page in pdf.GetPages()) {
            foreach (var line in page.Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value))
                         .GroupBy(l => (Math.Round(l.StartBaseLine.Y, 2), columns && l.StartBaseLine.X >= 135.9D))) {
                var letters = line.ToArray();
                Assert.Equal("ALPHABETA", string.Concat(letters.Select(l => l.Value)));
                Assert.InRange(Math.Abs(letters[5].StartBaseLine.X - letters[0].StartBaseLine.X
                    - 39.348D - 12.232D), 0D, .02D);
            }
        }
    }

    [Fact]
    public void AFontOnAnEmptySpaceFragmentDoesNotMoveTheVisibleTextBaseline() {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preserve);
        options.DefaultParagraphStyle = new PdfParagraphStyle();
        using var plain = PdfPigDocument.Open(PdfDocument.Create(options).Paragraph(p => p.AddText("ALPHA BETA")).ToBytes());
        using var mixed = PdfPigDocument.Open(PdfDocument.Create(options).Paragraph(p => p.AddRuns(new[] {
            PdfTextRun.Create("ALPHA ", fontSize: global::OfficeIMO.OfficeLength.Points(12D)), new PdfTextRun(" ", fontSize: global::OfficeIMO.OfficeLength.Points(20D)),
            PdfTextRun.Create(" BETA", fontSize: global::OfficeIMO.OfficeLength.Points(12D))
        })).ToBytes());
        var actual = mixed.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        var expected = plain.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.Equal(expected.Length, actual.Length);
        for (int i = 0; i < actual.Length; i++) Assert.InRange(Math.Abs(actual[i].StartBaseLine.Y - expected[i].StartBaseLine.Y), 0D, .02D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SplitLiteralCellRetainsOnlyTheAdvanceOfEachPartialSpacer(bool columns) {
        PdfCreateOptions options = Options(PdfTextWhitespaceMode.Preformatted);
        options.PageSetup.Size = new OfficePageSize(options.PageSetup.Size.Width, global::OfficeIMO.OfficeLength.Points(82D));
        if (columns) options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(376D), options.PageSetup.Size.Height);
        var runs = new[] { PdfTextRun.Create(string.Join("\n", Enumerable.Repeat("ALPHA" + new string(' ', 60) + "BETA", columns ? 1 : 3))) };
        using var pdf = PdfPigDocument.Open(RenderCell(options, runs, columns, 220D));
        Assert.Equal(columns ? 1 : 6, pdf.NumberOfPages);
        var starts = pdf.GetPages().SelectMany(p => p.Letters).Where(l => l.Value == "B").ToArray();
        Assert.Equal(columns ? 1 : 3, starts.Length);
        Assert.All(starts, letter => Assert.InRange(Math.Abs(letter.StartBaseLine.X - (columns ? 240.16D : 28.16D)), 0D, .02D));
    }

    [Fact]
    public void AHighlightedSpaceRunKeepsItsOwnBackgroundBetweenUnhighlightedWords() {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve)).Paragraph(p =>
            p.AddRuns(new[] { PdfTextRun.Create("ALPHA"), new PdfTextRun("   ", backgroundColor: global::OfficeIMO.OfficeColor.FromNormalizedRgb(1D, 1D, 0D)),
                PdfTextRun.Create("BETA") })).ToBytes());
        Assert.NotEmpty(pdf.GetPage(1).Paths);
    }

    [Theory]
    [InlineData(OfficeAlignment.Center)]
    [InlineData(OfficeAlignment.Right)]
    public void TrailingFlowSpacesBeforeAHardBreakDoNotShiftAlignment(OfficeAlignment align) {
        using var expected = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve))
            .Paragraph(p => p.AddText("ALPHA\nBETA"), alignment: align).ToBytes());
        using var actual = PdfPigDocument.Open(PdfDocument.Create(Options(PdfTextWhitespaceMode.Preserve))
            .Paragraph(p => p.AddText("ALPHA   \nBETA"), alignment: align).ToBytes());
        var a = actual.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        var b = expected.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.Equal(b.Length, a.Length);
        for (int i = 0; i < a.Length; i++) Assert.InRange(Math.Abs(a[i].StartBaseLine.X - b[i].StartBaseLine.X), 0D, .02D);
    }

    [Theory]
    [InlineData(PdfTextWhitespaceMode.Preserve, -10D, false)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -6.672D, false)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -5D, false)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -10D, false)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -6.672D, false)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -5D, false)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -10D, true)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -6.672D, true)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -5D, true)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -10D, true)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -6.672D, true)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -5D, true)]
    public void MixedSignedSpacesPaintTheirTotalAdvance(PdfTextWhitespaceMode mode, double tracking, bool inline) {
        var runs = new List<PdfTextRun> { PdfTextRun.Create("A ", fontSize: global::OfficeIMO.OfficeLength.Points(12D)),
            PdfTextRun.Create(" ", fontSize: global::OfficeIMO.OfficeLength.Points(12D)).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(tracking)) };
        if (inline) runs.Add(PdfTextRun.Inline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(8D))));
        runs.Add(PdfTextRun.Create("B", fontSize: global::OfficeIMO.OfficeLength.Points(12D)));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(mode)).Paragraph(p => p.AddRuns(runs)).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => l.Value is "A" or "B").ToArray();
        Assert.Equal("AB", string.Concat(letters.Select(l => l.Value)));
        Assert.InRange(Math.Abs(letters[1].StartBaseLine.X - letters[0].EndBaseLine.X
            - 6.672D - tracking - (inline ? 10D : 0D)), 0D, .02D);
        Assert.InRange(Math.Abs(letters[1].StartBaseLine.Y - letters[0].StartBaseLine.Y), 0D, .02D);
    }

    [Theory]
    [InlineData(PdfTextWhitespaceMode.Preserve, false, false)]
    [InlineData(PdfTextWhitespaceMode.Preserve, true, false)]
    [InlineData(PdfTextWhitespaceMode.Preserve, false, true)]
    [InlineData(PdfTextWhitespaceMode.Preserve, true, true)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, false, false)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, true, false)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, false, true)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, true, true)]
    public void ATabFollowedBySpaceRetainsItsStopAndLeader(PdfTextWhitespaceMode mode, bool explicitStop, bool inline) {
        PdfCreateOptions options = Options(mode);
        PdfParagraphStyle style = options.DefaultParagraphStyle!;
        if (explicitStop) style.AddTabStop(global::OfficeIMO.OfficeLength.Points(60D), leader: PdfTabLeaderStyle.Dots);
        byte[] Render(bool space) {
            var runs = new List<PdfTextRun> { PdfTextRun.Create("A\t" + (space ? " " : "")) };
            if (inline) runs.Add(PdfTextRun.Inline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(8D))));
            runs.Add(PdfTextRun.Create("B"));
            return PdfDocument.Create(options).Paragraph(p => p.AddRuns(runs), style: style).ToBytes();
        }
        using var expected = PdfPigDocument.Open(Render(false));
        using var actual = PdfPigDocument.Open(Render(true));
        var a = actual.GetPage(1).Letters.First(l => l.Value == "B");
        var b = expected.GetPage(1).Letters.First(l => l.Value == "B");
        Assert.InRange(Math.Abs(a.StartBaseLine.X - b.StartBaseLine.X - 3.336D), 0D, .02D);
        Assert.InRange(Math.Abs(a.StartBaseLine.Y - b.StartBaseLine.Y), 0D, .02D);
        if (explicitStop) {
            Assert.InRange(Math.Abs(b.StartBaseLine.X - 80D - (inline ? 10D : 0D)), 0D, .02D);
            Assert.True(expected.GetPage(1).Letters.Count(l => l.Value == ".") > 0);
            Assert.Equal(expected.GetPage(1).Letters.Count(l => l.Value == "."),
                actual.GetPage(1).Letters.Count(l => l.Value == "."));
        }
    }

    [Theory]
    [InlineData(PdfTextWhitespaceMode.Preserve)]
    [InlineData(PdfTextWhitespaceMode.Preformatted)]
    public void TabThenSpaceSurvivesChangedWidthColumnContinuation(PdfTextWhitespaceMode mode) {
        PdfCreateOptions options = Options(mode); options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(284D), global::OfficeIMO.OfficeLength.Points(82D));
        byte[] Render(bool space) => RenderCell(options, new[] {
            PdfTextRun.Create(string.Join("\n", Enumerable.Repeat("A\t" + (space ? " " : "") + "B", 12)))
        }, true);
        using var expected = PdfPigDocument.Open(Render(false));
        using var actual = PdfPigDocument.Open(Render(true));
        Assert.True(actual.NumberOfPages > 1);
        Assert.Equal(expected.NumberOfPages, actual.NumberOfPages);
        var a = actual.GetPages().SelectMany(p => p.Letters).Where(l => l.Value == "B").ToArray();
        var b = expected.GetPages().SelectMany(p => p.Letters).Where(l => l.Value == "B").ToArray();
        Assert.Equal(12, a.Length); Assert.Equal(b.Length, a.Length);
        for (int i = 0; i < a.Length; i++) {
            Assert.InRange(Math.Abs(a[i].StartBaseLine.X - b[i].StartBaseLine.X - 3.336D), 0D, .02D);
            Assert.InRange(Math.Abs(a[i].StartBaseLine.Y - b[i].StartBaseLine.Y), 0D, .02D);
        }
    }

    [Theory]
    [InlineData(PdfTextWhitespaceMode.Preserve, PdfTabAlignment.Right, false, 0D)]
    [InlineData(PdfTextWhitespaceMode.Preserve, PdfTabAlignment.Center, false, 1.668D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, PdfTabAlignment.Right, false, 0D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, PdfTabAlignment.Center, false, 1.668D)]
    [InlineData(PdfTextWhitespaceMode.Preserve, PdfTabAlignment.Right, true, 0D)]
    [InlineData(PdfTextWhitespaceMode.Preserve, PdfTabAlignment.Center, true, 1.668D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, PdfTabAlignment.Right, true, 0D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, PdfTabAlignment.Center, true, 1.668D)]
    public void BufferedTabUsesTheFollowingSpaceAndContentForAlignment(
        PdfTextWhitespaceMode mode, PdfTabAlignment align, bool inline, double delta) {
        PdfCreateOptions options = Options(mode);
        PdfParagraphStyle style = options.DefaultParagraphStyle!; style.AddTabStop(global::OfficeIMO.OfficeLength.Points(60D), align);
        byte[] Render(bool space) {
            var runs = new List<PdfTextRun> { PdfTextRun.Create("A\t" + (space ? " " : "")) };
            if (inline) runs.Add(PdfTextRun.Inline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(8D))));
            runs.Add(PdfTextRun.Create("B"));
            return PdfDocument.Create(options).Paragraph(p => p.AddRuns(runs), style: style).ToBytes();
        }
        using var expected = PdfPigDocument.Open(Render(false));
        using var actual = PdfPigDocument.Open(Render(true));
        var a = actual.GetPage(1).Letters.First(l => l.Value == "B");
        var b = expected.GetPage(1).Letters.First(l => l.Value == "B");
        Assert.True(Math.Abs(a.StartBaseLine.X - b.StartBaseLine.X - delta) <= .02D,
            $"Buffered tab B={a.StartBaseLine.X}, bare tab B={b.StartBaseLine.X}, expected delta={delta}.");
        Assert.InRange(Math.Abs(a.StartBaseLine.Y - b.StartBaseLine.Y), 0D, .02D);
    }

    [Theory]
    [InlineData(PdfTextWhitespaceMode.Preserve, -10D)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -6.672D)]
    [InlineData(PdfTextWhitespaceMode.Preserve, -5D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -10D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -6.672D)]
    [InlineData(PdfTextWhitespaceMode.Preformatted, -5D)]
    public void MixedSignedSpacesSurviveChangedWidthColumnContinuation(PdfTextWhitespaceMode mode, double tracking) {
        PdfCreateOptions options = Options(mode); options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(284D), global::OfficeIMO.OfficeLength.Points(82D));
        var runs = Enumerable.Range(0, 12).SelectMany(_ => new[] {
            PdfTextRun.Create("A "), PdfTextRun.Create(" ").WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(tracking)), PdfTextRun.Create("B\n")
        }).ToArray();
        using var pdf = PdfPigDocument.Open(RenderCell(options, runs, true));
        Assert.True(pdf.NumberOfPages > 1);
        var letters = pdf.GetPages().SelectMany(p => p.Letters).Where(l => l.Value is "A" or "B").ToArray();
        Assert.Equal(24, letters.Length);
        for (int i = 0; i < letters.Length; i += 2) {
            Assert.Equal("A", letters[i].Value); Assert.Equal("B", letters[i + 1].Value);
            Assert.InRange(Math.Abs(letters[i + 1].StartBaseLine.X - letters[i].EndBaseLine.X - 6.672D - tracking), 0D, .02D);
            Assert.InRange(Math.Abs(letters[i + 1].StartBaseLine.Y - letters[i].StartBaseLine.Y), 0D, .02D);
        }
    }

    private static byte[] RenderCell(PdfCreateOptions options, PdfTextRun[] runs, bool columns, double secondColumnWidth = 128D) {
        var cells = new[] { new[] { new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs,
            fontSize: global::OfficeIMO.OfficeLength.Points(12D), lineSpacing: PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(14.4D)), widowControl: false) }) } };
        var style = new PdfTableStyle { HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0), RowSeparatorWidth = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12D), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) };
        PdfDocument document = PdfDocument.Create(options);
        if (columns) document.Columns(content => content.Table(cells, new PdfTableOptions { Style = style }), new PdfMultiColumnOptions {
            BalanceLastPage = false, ColumnDefinitions = new[] {
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(96D)), global::OfficeIMO.OfficeLength.Points(20D)), new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(secondColumnWidth)), global::OfficeIMO.OfficeLength.Points(0D))
            } });
        else document.Table(cells, style: style);
        return document.ToBytes();
    }
}
