using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_HiddenParagraphMarkJoinsTextWithoutMutatingSource(bool nativeDoc, bool columns) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordParagraph alpha = source.AddParagraph("ALPHA");
        HideJoinMark(alpha, true);
        WordParagraph hiddenBlank = source.AddParagraph("SECRET"); hiddenBlank.Hidden = true; HideJoinMark(hiddenBlank, true);
        source.AddParagraph("BETA");
        source.AddParagraph("SECOND");
        if (columns) source.Sections[0].ColumnCount = 2;
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        string before = WordPartXml.Document(document).OuterXml;
        using var pdf = OpenJoinedParagraphPdf(document);
        var letters = pdf.GetPage(1).Letters;
        Assert.Contains("ALPHABETA", pdf.GetPage(1).Text);
        Assert.DoesNotContain("SECRET", pdf.GetPage(1).Text);
        Assert.Equal(letters.First(l => l.Value == "A").StartBaseLine.Y,
            Assert.Single(letters, l => l.Value == "B").StartBaseLine.Y, 3);
        Assert.Equal(before, WordPartXml.Document(document).OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_VisibleParagraphMarkOverridesInheritedHiddenMark(bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(new W.Style { StyleId = "HiddenJoin", Type = W.StyleValues.Paragraph,
            StyleName = new W.StyleName { Val = "Hidden Join" }, BasedOn = new W.BasedOn { Val = "Normal" },
            StyleRunProperties = new W.StyleRunProperties(new W.Vanish()) }));
        WordParagraph alpha = source.AddParagraph("ALPHA"); alpha.StyleId("HiddenJoin"); alpha.Hidden = false;
        HideJoinMark(alpha, false);
        source.AddParagraph("BETA");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.True(pdf.GetPage(1).Letters.First(l => l.Value == "A").StartBaseLine.Y >
            Assert.Single(pdf.GetPage(1).Letters, l => l.Value == "B").StartBaseLine.Y);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_JoinedParagraphRetainsEachSourceStyleFont(bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordPartXml.EditStyles(source, styles => {
            foreach (var item in new[] { ("LargeJoin", "32"), ("SmallJoin", "16") })
                styles.Append(new W.Style { StyleId = item.Item1, Type = W.StyleValues.Paragraph,
                    StyleName = new W.StyleName { Val = item.Item1 }, BasedOn = new W.BasedOn { Val = "Normal" },
                    StyleRunProperties = new W.StyleRunProperties(new W.FontSize { Val = item.Item2 }, new W.FontSizeComplexScript { Val = item.Item2 }) });
        });
        WordParagraph alpha = source.AddParagraph("ALPHA"); alpha.StyleId("LargeJoin"); HideJoinMark(alpha, true);
        source.AddParagraph("BETA").StyleId("SmallJoin");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        var a = pdf.GetPage(1).Letters.First(l => l.Value == "A");
        var b = Assert.Single(pdf.GetPage(1).Letters, l => l.Value == "B");
        Assert.Equal(a.StartBaseLine.Y, b.StartBaseLine.Y, 3);
        Assert.Equal(16D, a.FontSize, 3); Assert.Equal(8D, b.FontSize, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HiddenMarkChainRetainsFirstAlignmentAndFinalSpacing(bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordParagraph alpha = source.AddParagraph("ALPHA"); alpha.ParagraphAlignment = WordParagraphAlignment.Right;
        alpha.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(20D); alpha.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(80D); HideJoinMark(alpha, true);
        WordParagraph beta = source.AddParagraph("BETA"); beta.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(80D); beta.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(20D);
        source.AddParagraph("SECOND");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        var letters = pdf.GetPage(1).Letters;
        var a = letters.First(l => l.Value == "A"); var b = Assert.Single(letters, l => l.Value == "B");
        Assert.Equal(a.StartBaseLine.Y, b.StartBaseLine.Y, 3);
        Assert.True(a.StartBaseLine.X > 400);
        Assert.InRange(a.StartBaseLine.Y - letters.Last(l => l.Value == "S").StartBaseLine.Y, 33D, 35D);
    }

    private static WordDocument CreateJoinedParagraphDocument() {
        WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
            normal.StyleRunProperties = new W.StyleRunProperties(new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial", EastAsia = "Arial", ComplexScript = "Arial" },
                new W.FontSize { Val = "24" }, new W.FontSizeComplexScript { Val = "24" });
            normal.StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto });
        });
        return document;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HiddenParagraphJoinUsesInheritedMarkVisibility(bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(new W.Style { StyleId = "InheritedHiddenJoin", Type = W.StyleValues.Paragraph,
            StyleName = new W.StyleName { Val = "Inherited Hidden Join" }, BasedOn = new W.BasedOn { Val = "Normal" },
            StyleRunProperties = new W.StyleRunProperties(new W.Vanish()) }));
        WordParagraph alpha = source.AddParagraph("ALPHA"); alpha.StyleId("InheritedHiddenJoin"); alpha.Hidden = false;
        source.AddParagraph("BETA");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Contains("ALPHABETA", pdf.GetPage(1).Text);
        Assert.Equal(pdf.GetPage(1).Letters.First(l => l.Value == "A").StartBaseLine.Y,
            Assert.Single(pdf.GetPage(1).Letters, l => l.Value == "B").StartBaseLine.Y, 3);
    }

    [Fact]
    public void SaveAsPdf_HiddenParagraphJoinDoesNotRemoveFollowingPageBreakBefore() {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph alpha = document.AddParagraph("ALPHA"); HideJoinMark(alpha, true);
        document.AddParagraph("BETA").PageBreakBeforeOverride = true;
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        };
        using var pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("ALPHA", pdf.GetPage(1).Text); Assert.Contains("BETA", pdf.GetPage(2).Text);
    }

    [Fact]
    public void SaveAsPdf_HiddenParagraphJoinReportsUnsupportedDecorationWithoutLosingText() {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph alpha = document.AddParagraph("ALPHA"); HideJoinMark(alpha, true);
        alpha.Edit(p => p.ParagraphProperties!.AddChild(new W.Shading { Fill = "FFCC00", Val = W.ShadingPatternValues.Clear }, true));
        document.AddParagraph("BETA");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        };
        var result = document.ConvertToPdfWithEvidence(options);
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        Assert.Contains("ALPHA", pdf.GetPage(1).Text); Assert.Contains("BETA", pdf.GetPage(1).Text);
        Assert.True(pdf.GetPage(1).Letters.First(l => l.Value == "A").StartBaseLine.Y >
            Assert.Single(pdf.GetPage(1).Letters, l => l.Value == "B").StartBaseLine.Y);
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "native-hidden-paragraph-join-unsupported");
    }

    [Fact]
    public void SaveAsPdf_UnsupportedHiddenMarkChainStillJoinsValidSuffix() {
        using WordDocument document = CreateJoinedParagraphDocument();
        for (int index = 0; index < 3; index++) HideJoinMark(document.AddParagraph("P" + index), true);
        WordParagraph decorated = document.AddParagraph("DECORATED");
        HideJoinMark(decorated, true);
        decorated.Edit(p => p.ParagraphProperties!.AddChild(new W.Shading { Fill = "FFCC00", Val = W.ShadingPatternValues.Clear }, true));
        WordParagraph suffix = document.AddParagraph("SUFFIX");
        HideJoinMark(suffix, true);
        document.AddParagraph("END");

        using var pdf = OpenJoinedParagraphPdf(document);
        var letters = pdf.GetPage(1).Letters;
        Assert.Contains("SUFFIXEND", pdf.GetPage(1).Text);
        Assert.Equal(letters.First(letter => letter.Value == "S").StartBaseLine.Y,
            letters.Last(letter => letter.Value == "D").StartBaseLine.Y, 3);
    }

    private static void HideJoinMark(WordParagraph paragraph, bool hidden) {
        paragraph.Edit(p => {
            p.ParagraphProperties ??= new W.ParagraphProperties();
            p.ParagraphProperties.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(new W.Vanish { Val = hidden });
        });
    }

    [Theory]
    [InlineData("body", false)]
    [InlineData("body", true)]
    [InlineData("columns", false)]
    [InlineData("columns", true)]
    [InlineData("block", false)]
    [InlineData("block", true)]
    public void SaveAsPdf_JoinedParagraphContinuationDoesNotInheritLargeLineMinimum(string route, bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordPartXml.EditStyles(source, styles => {
            foreach (var item in new[] { ("LargeContinuation", "32"), ("SmallContinuation", "16") })
                styles.Append(new W.Style { StyleId = item.Item1, Type = W.StyleValues.Paragraph,
                    StyleName = new W.StyleName { Val = item.Item1 }, BasedOn = new W.BasedOn { Val = "Normal" },
                    StyleRunProperties = new W.StyleRunProperties(new W.FontSize { Val = item.Item2 },
                        new W.FontSizeComplexScript { Val = item.Item2 }) });
        });
        WordParagraph alpha = source.AddParagraph("ALPHA"); alpha.StyleId("LargeContinuation"); HideJoinMark(alpha, true);
        WordParagraph beta = source.AddParagraph("BETA"); beta.StyleId("SmallContinuation");
        beta.EditRun(r => r.Append(new W.Break(), new W.Text("TAIL"), new W.Break(), new W.Text("END")));
        if (route == "columns") source.Sections[0].ColumnCount = 2;
        if (route == "block") {
            WordPartXml.EditBody(source, body => {
                W.Paragraph alphaXml = body.Elements<W.Paragraph>().Single(p => p.InnerText == "ALPHA");
                W.Paragraph betaXml = body.Elements<W.Paragraph>().Single(p => p.InnerText.StartsWith("BETA", StringComparison.Ordinal));
                alphaXml.Remove(); betaXml.Remove();
                body.InsertAt(
                    new W.SdtBlock(new W.SdtProperties(new W.Tag { Val = "JoinedText" }),
                        new W.SdtContentBlock(alphaXml, betaXml)), 0);
            });
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        var tail = Assert.Single(words, word => word.Text == "TAIL"); var end = Assert.Single(words, word => word.Text == "END");
        Assert.InRange(tail.BoundingBox.Bottom - end.BoundingBox.Bottom, 9D, 10D);
        Assert.Contains("ALPHABETA", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void SaveAsPdf_JoinedParagraphOnlyNoteReferencesRemainVisible(bool endnote, bool nativeDoc, bool finalParagraph) {
        using WordDocument source = CreateJoinedParagraphDocument();
        WordParagraph first = source.AddParagraph(); HideJoinMark(first, true);
        WordParagraph last = source.AddParagraph();
        WordParagraph reference = finalParagraph ? last : first;
        if (endnote) reference.AddEndNote("NOTETEXT"); else reference.AddFootNote("NOTETEXT");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Contains("NOTETEXT", pdf.GetPage(1).Text);
        // One marker belongs to the body and another labels its rendered note.
        Assert.Equal(2, pdf.GetPage(1).Letters.Count(letter => letter.Value == (endnote ? "i" : "1")));
    }

    private static PdfPigDocument OpenJoinedParagraphPdf(WordDocument document) => PdfPigDocument.Open(document.ToPdf(
        new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
}
