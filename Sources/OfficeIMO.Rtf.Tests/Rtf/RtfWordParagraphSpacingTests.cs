using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfWordParagraphSpacingTests {
    [Theory]
    [InlineData(360, false, OfficeLineSpacingRule.AtLeast)]
    [InlineData(-360, false, OfficeLineSpacingRule.Exact)]
    [InlineData(360, true, OfficeLineSpacingRule.Multiple)]
    [InlineData(360, null, OfficeLineSpacingRule.AtLeast)]
    [InlineData(-360, null, OfficeLineSpacingRule.Exact)]
    public void Rtf_To_Word_Persists_Signed_Line_Spacing_And_Units(int line, bool? multiple, OfficeLineSpacingRule rule) {
        RtfDocument source = RtfDocument.Create();
        RtfParagraph spacing = source.AddParagraph("Spacing");
        spacing.LineSpacingTwips = line;
        spacing.LineSpacingMultiple = multiple;

        using WordDocument word = source.ToWord();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(word.ToBytes()));

        AssertSpacing(Assert.Single(WordPartXml.Document(reopened).Body!.Elements<Paragraph>()), Math.Abs(line), rule);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeLineSpacingRule.AtLeast, 360, false)]
    [InlineData(OfficeLineSpacingRule.Exact, -360, false)]
    [InlineData(OfficeLineSpacingRule.Multiple, 360, true)]
    [InlineData(null, 360, true)]
    public void Word_To_Rtf_Persists_Line_Spacing_Rule_In_Sign_And_Multiple(
        OfficeLineSpacingRule? rule, int expectedLine, bool expectedMultiple) {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Spacing");
        paragraph.LineSpacing = (rule) switch { global::OfficeIMO.OfficeLineSpacingRule.Exact => global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(360) * 635))), global::OfficeIMO.OfficeLineSpacingRule.AtLeast => global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Emus(checked((long)(360) * 635))), _ => global::OfficeIMO.OfficeLineSpacing.Multiple((360) / 240D) };

        if (!rule.HasValue) {
            paragraph.NativeLineSpacingRule = null;
            Assert.Null(paragraph.Xml().ParagraphProperties!.SpacingBetweenLines!.LineRule);
        }

        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument parsed = RtfDocument.Parse(rtf);
        RtfParagraph mapped = Assert.Single(parsed.Paragraphs);

        Assert.Equal(expectedLine, mapped.LineSpacingTwips);
        Assert.Equal(expectedMultiple, mapped.LineSpacingMultiple);
        using WordDocument roundTrip = parsed.ToWord();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(roundTrip.ToBytes()));
        AssertSpacing(Assert.Single(WordPartXml.Document(reopened).Body!.Elements<Paragraph>()), 360, rule ?? OfficeLineSpacingRule.Multiple);
    }

    [Theory]
    [InlineData(360, false, OfficeLineSpacingRule.AtLeast)]
    [InlineData(-360, false, OfficeLineSpacingRule.Exact)]
    [InlineData(480, true, OfficeLineSpacingRule.Multiple)]
    public void Word_Rtf_Styles_Preserve_Signed_Spacing_And_BasedOn_Inheritance(
        int line, bool multiple, OfficeLineSpacingRule rule) {
        RtfDocument source = RtfDocument.Create();
        RtfStyle parent = source.AddStyle(7, "Spacing parent");
        parent.LineSpacingTwips = line;
        parent.LineSpacingMultiple = multiple;
        source.AddStyle(8, "Inherited spacing").BasedOnStyleId = 7;
        source.AddParagraph("Styled").Style(8);

        using WordDocument word = source.ToWord();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(word.ToBytes()));
        Styles styles = WordPartXml.Styles(reopened);
        Style mappedParent = Assert.Single(styles.Elements<Style>(), style => style.StyleId?.Value == "RtfP7");
        Style mappedChild = Assert.Single(styles.Elements<Style>(), style => style.StyleId?.Value == "RtfP8");
        AssertSpacing(mappedParent.StyleParagraphProperties!.SpacingBetweenLines!, Math.Abs(line), rule);
        Assert.Null(mappedChild.StyleParagraphProperties?.SpacingBetweenLines);
        Assert.Equal("RtfP7", mappedChild.BasedOn?.Val?.Value);
        AssertSpacing(Assert.Single(WordPartXml.Document(reopened).Body!.Elements<Paragraph>()), Math.Abs(line), rule);

        RtfDocument returned = RtfDocument.Parse(reopened.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }));
        RtfStyle returnedParent = Assert.Single(returned.Styles, style => style.Name == "Spacing parent");
        RtfStyle returnedChild = Assert.Single(returned.Styles, style => style.Name == "Inherited spacing");
        Assert.Equal(line, returnedParent.LineSpacingTwips);
        Assert.Equal(multiple, returnedParent.LineSpacingMultiple);
        Assert.Null(returnedChild.LineSpacingTwips);
        Assert.Null(returnedChild.LineSpacingMultiple);
        Assert.Equal(returnedParent.Id, returnedChild.BasedOnStyleId);
    }

    [Fact]
    public void Word_To_Rtf_Styles_Use_Automatic_Units_When_Line_Rule_Is_Omitted() {
        using WordDocument word = WordDocument.Create();
        Style style = new Style { Type = StyleValues.Paragraph, StyleId = "AutomaticSpacing" };
        style.StyleParagraphProperties = new StyleParagraphProperties(new SpacingBetweenLines { Line = "360" });
        WordPartXml.EditStyles(word, partXml => partXml.Append(style));
        word.AddParagraph("Styled").StyleId("AutomaticSpacing");

        RtfStyle mapped = Assert.Single(word.ToRtf().Styles, item => item.Name == "AutomaticSpacing");

        Assert.Equal(360, mapped.LineSpacingTwips);
        Assert.True(mapped.LineSpacingMultiple);
    }

    [Fact]
    public void Word_Rtf_Bridge_Leaves_Undeclared_Spacing_Absent() {
        RtfDocument source = RtfDocument.Create();
        source.AddStyle(7, "Spacing omitted");
        source.AddParagraph("Plain").Style(7);

        using WordDocument word = source.ToWord();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(word.ToBytes()));
        Assert.Null(Assert.Single(WordPartXml.Document(reopened).Body!.Elements<Paragraph>()).ParagraphProperties?.SpacingBetweenLines);
        Style style = Assert.Single(WordPartXml.Styles(reopened).Elements<Style>(),
            item => item.StyleId?.Value == "RtfP7");
        Assert.Null(style.StyleParagraphProperties?.SpacingBetweenLines);
        RtfDocument returned = reopened.ToRtf();
        Assert.Null(Assert.Single(returned.Paragraphs).LineSpacingTwips);
        Assert.Null(Assert.Single(returned.Paragraphs).LineSpacingMultiple);
        RtfStyle returnedStyle = Assert.Single(returned.Styles, item => item.Name == "Spacing omitted");
        Assert.Null(returnedStyle.LineSpacingTwips);
        Assert.Null(returnedStyle.LineSpacingMultiple);
    }

    [Fact]
    public void Word_Rule_Without_Line_Does_Not_Change_Inherited_Spacing_Units() {
        using WordDocument word = WordDocument.Create();
        var parent = new Style { Type = StyleValues.Paragraph, StyleId = "ExactParent" };
        parent.StyleParagraphProperties = new StyleParagraphProperties(new SpacingBetweenLines {
            Line = "360", LineRule = LineSpacingRuleValues.Exact
        });
        var child = new Style { Type = StyleValues.Paragraph, StyleId = "RuleOnlyChild" };
        child.BasedOn = new BasedOn { Val = "ExactParent" };
        child.StyleParagraphProperties = new StyleParagraphProperties(new SpacingBetweenLines { LineRule = LineSpacingRuleValues.Auto });
        WordPartXml.EditStyles(word, partXml => partXml.Append(parent, child));
        WordParagraph paragraph = word.AddParagraph("Inherited").StyleId("RuleOnlyChild");
        paragraph.NativeLineSpacingRule = WordLineSpacingRule.AtLeast;

        RtfDocument authored = word.ToRtf();
        RtfStyle authoredChild = Assert.Single(authored.Styles, item => item.Name == "RuleOnlyChild");
        Assert.Null(authoredChild.LineSpacingTwips);
        Assert.Null(authoredChild.LineSpacingMultiple);
        Assert.Null(Assert.Single(authored.Paragraphs).LineSpacingTwips);
        Assert.Null(Assert.Single(authored.Paragraphs).LineSpacingMultiple);

        // The default writer materializes effective style formatting in body
        // controls; it must retain the inherited exact value and twip units.
        RtfDocument mapped = RtfDocument.Parse(authored.ToRtf(new RtfSaveOptions { IncludeGenerator = false }));
        RtfStyle mappedChild = Assert.Single(mapped.Styles, item => item.Name == "RuleOnlyChild");
        Assert.Null(mappedChild.LineSpacingTwips);
        Assert.Null(mappedChild.LineSpacingMultiple);
        Assert.Equal(-360, Assert.Single(mapped.Paragraphs).LineSpacingTwips);
        Assert.False(Assert.Single(mapped.Paragraphs).LineSpacingMultiple);
        using WordDocument returned = mapped.ToWord();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(returned.ToBytes()));
        AssertSpacing(Assert.Single(WordPartXml.Document(reopened).Body!.Elements<Paragraph>()), 360, OfficeLineSpacingRule.Exact);
    }

    [Fact]
    public void Rtf_To_Word_Rejects_Unrepresentable_Exact_Spacing_Magnitude() {
        RtfDocument source = RtfDocument.Create();
        RtfParagraph spacing = source.AddParagraph("Spacing");
        spacing.LineSpacingTwips = int.MinValue;
        spacing.LineSpacingMultiple = false;

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() => source.ToWord());

        Assert.Contains("line-spacing magnitude", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Word_Rtf_Signed_Spacing_Reaches_Tables_Running_Stories_And_Both_Note_Kinds() {
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("Body").LineSpacing(RtfLineSpacing.AtLeast(OfficeLength.Points(18)));
        RtfTableCell cell = source.AddTable(1, 1).Rows[0].Cells[0];
        cell.AddParagraph("Cell").LineSpacing(RtfLineSpacing.Exact(OfficeLength.Points(18)));
        cell.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("Nested").LineSpacing(RtfLineSpacing.Multiple(2));
        source.AddHeader().AddParagraph("Header").LineSpacing(RtfLineSpacing.AtLeast(OfficeLength.Points(18)));
        source.AddFooter().AddParagraph("Footer").LineSpacing(RtfLineSpacing.Exact(OfficeLength.Points(18)));
        var footnote = new RtfNote(RtfNoteKind.Footnote);
        footnote.AddParagraph("Footnote").LineSpacing(RtfLineSpacing.AtLeast(OfficeLength.Points(18)));
        var endnote = new RtfNote(RtfNoteKind.Endnote);
        endnote.AddParagraph("Endnote").LineSpacing(RtfLineSpacing.Exact(OfficeLength.Points(18)));
        source.AddParagraph("Footnote anchor").AddText(" F").Note(footnote);
        source.AddParagraph("Endnote anchor").AddText(" E").Note(endnote);

        using WordDocument word = source.ToWord();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(word.ToBytes()));
        var main = WordPackageXml.OpenSaved(reopened).MainDocumentPart!;
        Document mainDocument = Assert.IsType<Document>(main.Document);
        AssertSpacing(Assert.Single(mainDocument.Descendants<Paragraph>(), item => item.InnerText == "Body"), 360, OfficeLineSpacingRule.AtLeast);
        AssertSpacing(Assert.Single(mainDocument.Descendants<Paragraph>(), item => item.InnerText == "Cell"), 360, OfficeLineSpacingRule.Exact);
        AssertSpacing(Assert.Single(mainDocument.Descendants<Paragraph>(), item => item.InnerText == "Nested"), 480, OfficeLineSpacingRule.Multiple);
        AssertSpacing(Assert.Single(main.HeaderParts.SelectMany(part => Assert.IsType<Header>(part.Header).Descendants<Paragraph>()), item => item.InnerText == "Header"), 360, OfficeLineSpacingRule.AtLeast);
        AssertSpacing(Assert.Single(main.FooterParts.SelectMany(part => Assert.IsType<Footer>(part.Footer).Descendants<Paragraph>()), item => item.InnerText == "Footer"), 360, OfficeLineSpacingRule.Exact);
        AssertSpacing(Assert.Single(main.FootnotesPart!.Footnotes!.Descendants<Paragraph>(), item => item.InnerText == "Footnote"), 360, OfficeLineSpacingRule.AtLeast);
        AssertSpacing(Assert.Single(main.EndnotesPart!.Endnotes!.Descendants<Paragraph>(), item => item.InnerText == "Endnote"), 360, OfficeLineSpacingRule.Exact);

        RtfDocument returned = RtfDocument.Parse(reopened.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }));
        RtfTable returnedTable = Assert.Single(returned.Blocks.OfType<RtfTable>());
        AssertRawSpacing(Assert.Single(returned.Paragraphs, item => item.ToPlainText() == "Body"), 360, false);
        AssertRawSpacing(Assert.Single(returnedTable.Rows[0].Cells[0].Paragraphs, item => item.ToPlainText() == "Cell"), -360, false);
        RtfTable nested = Assert.Single(returnedTable.Rows[0].Cells[0].Blocks.OfType<RtfTable>());
        AssertRawSpacing(Assert.Single(nested.Rows[0].Cells[0].Paragraphs, item => item.ToPlainText() == "Nested"), 480, true);
        AssertRawSpacing(Assert.Single(returned.HeaderFooters, item => item.Kind == RtfHeaderFooterKind.Header).Paragraphs.Single(), 360, false);
        AssertRawSpacing(Assert.Single(returned.HeaderFooters, item => item.Kind == RtfHeaderFooterKind.Footer).Paragraphs.Single(), -360, false);
        RtfRun returnedFootnote = Assert.Single(Assert.Single(returned.Paragraphs, item => item.ToPlainText() == "Footnote anchor F").Runs, item => item.Note != null);
        RtfRun returnedEndnote = Assert.Single(Assert.Single(returned.Paragraphs, item => item.ToPlainText() == "Endnote anchor E").Runs, item => item.Note != null);
        AssertRawSpacing(Assert.Single(returnedFootnote.Note!.Paragraphs), 360, false);
        AssertRawSpacing(Assert.Single(returnedEndnote.Note!.Paragraphs), -360, false);
    }

    private static void AssertRawSpacing(RtfParagraph paragraph, int line, bool multiple) {
        Assert.Equal(line, paragraph.LineSpacingTwips);
        Assert.Equal(multiple, paragraph.LineSpacingMultiple);
    }

    private static void AssertSpacing(Paragraph paragraph, int line, OfficeLineSpacingRule rule) =>
        AssertSpacing(Assert.IsType<SpacingBetweenLines>(paragraph.ParagraphProperties?.SpacingBetweenLines), line, rule);

    private static void AssertSpacing(SpacingBetweenLines spacing, int line, OfficeLineSpacingRule rule) {
        Assert.Equal(line.ToString(System.Globalization.CultureInfo.InvariantCulture), spacing.Line?.Value);
        LineSpacingRuleValues expectedRule = rule == OfficeLineSpacingRule.Multiple ? LineSpacingRuleValues.Auto
            : rule == OfficeLineSpacingRule.Exact ? LineSpacingRuleValues.Exact : LineSpacingRuleValues.AtLeast;
        Assert.Equal(expectedRule, spacing.LineRule?.Value);
    }
}
