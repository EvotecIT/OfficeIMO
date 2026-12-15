using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfRunSpacingReviewTests {
    [Fact]
    public void NumberingLevelSpacingUsesTheFullInstanceOverride() {
        Letter[] actual = RenderList("body", 100, 0, 50, -10, fullOverride: true);
        double advance = actual.Single(letter => letter.Value == "2").StartBaseLine.X
            - actual.Single(letter => letter.Value == "1").StartBaseLine.X;
        Assert.InRange(Math.Abs(advance - 2.836D), 0D, 0.03D);
    }
    [Theory]
    [InlineData("body", false)]
    [InlineData("cell", false)]
    [InlineData("header", false)]
    [InlineData("footer", false)]
    [InlineData("header-box", false)]
    [InlineData("footer-box", true)]
    [InlineData("body", true)]
    [InlineData("cell", true)]
    [InlineData("header", true)]
    [InlineData("footer", true)]
    public void NumberingLevelSpacingOverridesParagraphMarkerSpacing(string route, bool reset) {
        Letter[] actual = RenderList(route, reset ? 200 : 100, reset ? 20 : 0,
            reset ? 100 : 200, reset ? 0 : 20);
        double advance = actual.Single(letter => letter.Value == "2").StartBaseLine.X
            - actual.Single(letter => letter.Value == "1").StartBaseLine.X;
        Assert.InRange(Math.Abs(advance - (reset ? 6.672D : 14.344D)), 0D, 0.03D);
        double bodyAdvance = actual.Single(letter => letter.Value == "O").StartBaseLine.X
            - actual.Single(letter => letter.Value == "B").StartBaseLine.X;
        Assert.InRange(Math.Abs(bodyAdvance - (reset ? 17.008D : 8.004D)), 0D, 0.03D);
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LiteralTokenTextKeepsItsIdentityBesideAGenuinePageField(bool spaced) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Main");
        foreach (string literal in new[] { "{page}", "{pages}", "{documentpages}" }) {
            WordParagraph paragraph = document.PageSetup.Header.AddParagraph(literal);
            if (spaced) paragraph.CharacterSpacing = OfficeLength.Emus((long)(20) * 635);
        }
        WordParagraph mixed = document.PageSetup.Header.AddParagraph("{page}");
        mixed.CharacterSpacing = OfficeLength.Emus((long)(20) * 635);
        mixed.Edit(p => p.Append(new SimpleField(new Run(new Text("888"))) { Instruction = " PAGE " }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("{page}", text, StringComparison.Ordinal);
        Assert.Contains("{pages}", text, StringComparison.Ordinal);
        Assert.Contains("{documentpages}", text, StringComparison.Ordinal);
        Assert.Equal(1, pdf.GetPage(1).Letters.Count(letter => letter.Value == "1"));
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void NaturalDocumentPageFieldKeepsItsValueInAStyledHeaderZone() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Main");
        document.PageSetup.Header.AddParagraph("Styled label").CharacterSpacing = OfficeLength.Emus((long)(20) * 635);
        WordParagraph count = document.PageSetup.Header.AddParagraph();
        count.Edit(p => p.Append(new SimpleField(new Run(new Text("888"))) { Instruction = " NUMPAGES " }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.DoesNotContain("{documentpages}", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Equal(1, pdf.GetPage(1).Letters.Count(letter => letter.Value == "1"));
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData("body", 50)]
    [InlineData("body", 200)]
    [InlineData("inline", 50)]
    [InlineData("inline", 200)]
    [InlineData("cell", 50)]
    [InlineData("cell", 200)]
    [InlineData("header", 50)]
    [InlineData("header", 200)]
    [InlineData("footer", 50)]
    [InlineData("footer", 200)]
    public void InheritedListMarkerSpacingReachesRenderingAndColumnReservation(string route, int scale) {
        Letter[] natural = RenderList(route, 100, 0);
        Letter[] styled = RenderList(route, scale, 20);
        double naturalAdvance = natural.Single(letter => letter.Value == "2").StartBaseLine.X
            - natural.Single(letter => letter.Value == "1").StartBaseLine.X;
        double styledAdvance = styled.Single(letter => letter.Value == "2").StartBaseLine.X
            - styled.Single(letter => letter.Value == "1").StartBaseLine.X;
        Assert.InRange(Math.Abs(styledAdvance - naturalAdvance * scale / 100D - 1D), 0D, 0.03D);
        // A right-aligned marker fits inside the same hanging-indent column.
        Assert.InRange(Math.Abs(styled.Single(letter => letter.Value == "B").StartBaseLine.X
            - natural.Single(letter => letter.Value == "B").StartBaseLine.X), 0D, 2D);
    }

    [Theory]
    [InlineData(false, "PAGE")]
    [InlineData(true, "PAGE")]
    [InlineData(false, "NUMPAGES")]
    [InlineData(true, "NUMPAGES")]
    [InlineData(false, "SECTIONPAGES")]
    [InlineData(true, "SECTIONPAGES")]
    public void PageFieldResultDirectSpacingStylesTheGeneratedToken(bool complex, string instruction) {
        double natural = FieldFollowingTextOrigin(complex, instruction, false);
        double styled = FieldFollowingTextOrigin(complex, instruction, true);
        // Helvetica's single page-number digit advances 6.672 points at 12pt.
        Assert.InRange(Math.Abs(styled - natural - (6.672D + 1D)), 0D, 0.03D);
    }

    private static Letter[] RenderList(string route, int scale, int spacing, int? markerScale = null, int? markerSpacing = null, bool fullOverride = false) {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Numbered);
        WordListLevel level = list.Numbering.Levels[0];
        level.StartNumberingValue = 12;
        level.LevelText = "%1.";
        level.LevelJustification = WordListLevelAlignment.Right;
        level.LevelSuffix = WordListLevelSuffix.Tab;
        level.IndentationLeft= global::OfficeIMO.OfficeLength.Points(54D);
        level.HangingIndent= global::OfficeIMO.OfficeLength.Points(36D);
        if (markerScale.HasValue) {
            var properties = new NumberingSymbolRunProperties(new Spacing { Val = markerSpacing }, new CharacterScale { Val = markerScale.Value });
            if (fullOverride) {
                WordNodeXml.Edit<Level>(document, level.Node, xml =>
                    xml.AddChild(new NumberingSymbolRunProperties(new Spacing { Val = 20 }, new CharacterScale { Val = 200L }), true));
                var effective = (Level)WordNodeXml.Read<Level>(level.Node).CloneNode(true);
                effective.RemoveAllChildren<NumberingSymbolRunProperties>();
                effective.AddChild(properties, true);
                WordPartXml.EditNumbering(document, numbering =>
                    numbering.Elements<NumberingInstance>().First().Append(new LevelOverride(effective) { LevelIndex = 0 }));
            } else WordNodeXml.Edit<Level>(document, level.Node, xml => xml.AddChild(properties, true));
        }
        WordParagraph item = list.AddItem("BODY");
        WordParagraph paragraph = item;
        if (route == "cell") paragraph = document.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0];
        else if (route == "header") paragraph = document.PageSetup.Header.AddParagraph();
        else if (route == "footer") paragraph = document.PageSetup.Footer.AddParagraph();
        else if (route == "header-box") paragraph = document.PageSetup.Header.AddParagraph().AddTextBox("Placeholder", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        else if (route == "footer-box") paragraph = document.PageSetup.Footer.AddParagraph().AddTextBox("Placeholder", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        if (!ReferenceEquals(item, paragraph)) {
            Paragraph itemMarkup = item.Xml();
            paragraph.Edit(p => {
                p.RemoveAllChildren();
                foreach (var child in itemMarkup.ChildElements) p.Append(child.CloneNode(true));
            });
            WordPartXml.EditBody(document, body => body.Elements<Paragraph>().First(p => p.InnerText == "BODY").Remove());
            document.AddParagraph("Main");
        }
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleRunProperties(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new Spacing { Val = spacing },
            new CharacterScale { Val = scale }, new FontSize { Val = "24" })) {
            StyleId = "MarkerSpacing", Type = StyleValues.Paragraph
        }));
        paragraph.Edit(p => p.ParagraphProperties!.ParagraphStyleId = new ParagraphStyleId { Val = "MarkerSpacing" });
        if (route == "inline") paragraph.PageBreakBefore = true;
        Assert.Empty(document.ValidateDocument());
        using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return pdf.GetPages().SelectMany(page => page.Letters).ToArray();
    }

    private static double FieldFollowingTextOrigin(bool complex, string instruction, bool styled) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Main");
        WordParagraph paragraph = document.PageSetup.Header.AddParagraph();
        var result = new Run(new RunProperties(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new Caps(),
            new Spacing { Val = styled ? 20 : 0 }, new CharacterScale { Val = styled ? 200 : 100 },
            new FontSize { Val = "24" }), new Text("888"));
        paragraph.Edit(p => {
            if (complex) p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" " + instruction + " ")), new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                result, new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            else p.Append(new SimpleField(result) { Instruction = " " + instruction + " " });
            p.Append(new Run(new RunProperties(new RunFonts { Ascii = "Arial", HighAnsi = "Arial" },
                new FontSize { Val = "24" }), new Text("X")));
        });
        using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(1, letters.Count(letter => letter.Value == "1"));
        Assert.DoesNotContain(letters, letter => letter.Value == "8");
        return letters.Single(letter => letter.Value == "X").StartBaseLine.X;
    }

    private static WordPdfExportOptions Options() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
    };
}
