using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using M = DocumentFormat.OpenXml.Math;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void TransformTextCasePreservesRunFormatting() {
        using WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "TextCase.docx"));
        WordParagraph run = document.AddParagraph("Styled");
        run.Bold().Italic().UnderlineStyle(OfficeTextDecorationStyle.WavyDouble)
            .StrikethroughStyle(OfficeTextDecorationStyle.Double).Superscript().Color(OfficeColor.FromRgb(51, 102, 153)).FontFamily("Aptos");

        run.TransformTextCase(OfficeTextCase.ToggleCase);

        WordParagraph actual = document.Paragraphs.Single();
        Assert.Equal("sTYLED", actual.Text);
        Assert.True(actual.Bold);
        Assert.True(actual.Italic);
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, actual.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, actual.StrikethroughStyle);
        Assert.Equal(WordVerticalTextPosition.Superscript, actual.VerticalTextAlignment);
        Assert.Equal("Aptos", actual.FontFamily);
    }

    [Fact]
    public void TransformTextCasePreservesStructuredEquationMarkup() {
        string path = Path.Combine(_directoryWithFiles, "EquationTextCase.docx");
        OfficeMathExpression expression = OfficeMath.Fraction(
            OfficeMath.Text("MIXED Case"),
            OfficeMath.Radical(OfficeMath.Text("OTHER Text")));

        using (WordDocument document = WordDocument.Create(path)) {
            WordParagraph paragraph = document.AddEquation(expression).Paragraph;
            paragraph.TransformTextCase(OfficeTextCase.Lowercase);

            WordEquation equation = Assert.Single(document.Equations);
            Assert.Equal(OfficeMath.Fraction(
                OfficeMath.Text("mixed case"),
                OfficeMath.Radical(OfficeMath.Text("other text"))), equation.ToExpression());
            Assert.Contains("<m:f>", equation.Omml, StringComparison.Ordinal);
            Assert.Contains("<m:rad>", equation.Omml, StringComparison.Ordinal);
            document.Save();
        }

        using WordDocument reopened = WordDocument.Load(path);
        WordEquation actual = Assert.Single(reopened.Equations);
        Assert.Contains("<m:f>", actual.Omml, StringComparison.Ordinal);
        Assert.Contains("<m:rad>", actual.Omml, StringComparison.Ordinal);
        Assert.Equal(OfficeMath.Fraction(
            OfficeMath.Text("mixed case"),
            OfficeMath.Radical(OfficeMath.Text("other text"))), actual.ToExpression());
    }

    [Fact]
    public void TransformTextCasePreservesOmmlRunFormattingInPlace() {
        const string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r><m:rPr><m:nor/></m:rPr><w:rPr><w:b/><w:color w:val="336699"/></w:rPr><m:t>MiXeD</m:t></m:r>
            </m:oMath>
            """;
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph().AddEquation(omml).Paragraph;
        var markup = new M.OfficeMath(paragraph.Equation!.Omml!);
        M.Run run = Assert.Single(markup.Descendants<M.Run>());
        string[] formattingBefore = run.ChildElements
            .Where(element => element.LocalName == "rPr")
            .Select(element => element.OuterXml)
            .ToArray();

        paragraph.TransformTextCase(OfficeTextCase.Lowercase);

        Assert.Equal("mixed", paragraph.Text);
        Assert.Equal(formattingBefore, run.ChildElements
            .Where(element => element.LocalName == "rPr")
            .Select(element => element.OuterXml));
    }

    [Fact]
    public void TransformTextCasePreservesFormattingAcrossStructuredMultiRunContainers() {
        using WordDocument document = WordDocument.Create();

        W.Run Bold(string text) => new W.Run(new W.RunProperties(new W.Bold()), new W.Text(text));
        W.Run Italic(string text) => new W.Run(new W.RunProperties(new W.Italic()), new W.Text(text));
        void AssertRuns(IEnumerable<W.Run> runs, string first, string second) {
            W.Run[] actual = runs.ToArray();
            Assert.Equal(first, actual[0].InnerText);
            Assert.Equal(second, actual[1].InnerText);
            Assert.NotNull(actual[0].RunProperties?.Bold);
            Assert.NotNull(actual[1].RunProperties?.Italic);
        }

        WordParagraph hyperlinkOwner = document.AddParagraph();
        hyperlinkOwner.Edit(p => p.Append(new W.Hyperlink(Bold("MIXED "), Italic("LINK"))));
        WordParagraph.WrapHyperlink(document, hyperlinkOwner.ParagraphNode, hyperlinkOwner.ParagraphNode.Child(WordXml.W, "hyperlink"))
            .TransformTextCase(OfficeTextCase.Lowercase);
        AssertRuns(hyperlinkOwner.Xml().Elements<W.Hyperlink>().Single().Elements<W.Run>(), "mixed ", "link");

        WordParagraph fieldOwner = document.AddParagraph();
        fieldOwner.Edit(p => p.Append(new W.SimpleField(Bold("FIELD "), Italic("VALUE")) { Instruction = " AUTHOR " }));
        WordParagraph.WrapField(document, fieldOwner.ParagraphNode, fieldOwner.ParagraphNode.Child(WordXml.W, "fldSimple"), runs: null)
            .TransformTextCase(OfficeTextCase.Lowercase);
        AssertRuns(fieldOwner.Xml().Elements<W.SimpleField>().Single().Elements<W.Run>(), "field ", "value");

        WordParagraph controlOwner = document.AddParagraph();
        controlOwner.Edit(p => p.Append(new W.SdtRun(new W.SdtProperties(), new W.SdtContentRun(Bold("CONTROL "), Italic("VALUE")))));
        WordParagraph.WrapContentControl(document, controlOwner.ParagraphNode, controlOwner.ParagraphNode.Child(WordXml.W, "sdt"))
            .TransformTextCase(OfficeTextCase.Lowercase);
        AssertRuns(controlOwner.Xml().Elements<W.SdtRun>().Single().Descendants<W.Run>(), "control ", "value");

        WordParagraph complexOwner = document.AddParagraph();
        var complexRuns = new List<W.Run> {
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" AUTHOR ")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
            Bold("COMPLEX "),
            Italic("VALUE"),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })
        };
        complexOwner.Edit(p => p.Append(complexRuns));
        WordParagraph.WrapField(document, complexOwner.ParagraphNode, default, TrailingRuns(complexOwner, complexRuns.Count))
            .TransformTextCase(OfficeTextCase.Lowercase);
        complexRuns = TrailingRunsXml(complexOwner, complexRuns.Count);
        AssertRuns(complexRuns.Skip(3).Take(2), "complex ", "value");
        Assert.Equal(" AUTHOR ", complexRuns[1].InnerText);
    }

    private static List<OfficeXmlNode> TrailingRuns(WordParagraph paragraph, int count) {
        List<OfficeXmlNode> runs = paragraph.ParagraphNode.Children(WordXml.W, "r").ToList();
        return runs.Skip(runs.Count - count).ToList();
    }

    private static List<W.Run> TrailingRunsXml(WordParagraph paragraph, int count) {
        List<W.Run> runs = paragraph.Xml().Elements<W.Run>().ToList();
        return runs.Skip(runs.Count - count).ToList();
    }
}
