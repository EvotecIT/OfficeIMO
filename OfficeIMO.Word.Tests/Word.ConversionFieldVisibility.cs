using DocumentFormat.OpenXml.Wordprocessing;
using M = DocumentFormat.OpenXml.Math;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;
using V = DocumentFormat.OpenXml.Vml;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordConversionFieldVisibilityTests {
    [Fact]
    public void NestedFieldStateAcrossParagraphsKeepsInstructionAndResultVisibility() {
        using WordDocument document = WordDocument.Create();
        WordParagraph start = document.AddParagraph();
        start.Edit(p => {
            for (int index = 0; index < 64; index++)
                p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
        });
        WordParagraph hidden = document.AddParagraph();
        hidden.Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new SimpleField(new Run(new Text("Secret"))) { Instruction = " PAGE " },
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate })));
        WordParagraph visible = document.AddParagraph();
        visible.Edit(p => {
            p.Append(new SimpleField(new Run(new Text("Visible"))) { Instruction = " PAGE " });
            for (int index = 0; index < 65; index++)
                p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        });

        WordDocumentInfo snapshot = document.Inspect();
        WordParagraphInfo[] paragraphs = snapshot.Sections[0].Elements.OfType<WordParagraphInfo>().ToArray();
        WordInlineFieldInfo[] fields = paragraphs.SelectMany(paragraph => paragraph.InlineFields).ToArray();
        Assert.DoesNotContain(fields, field => field.ResultText == "Secret" && !field.IsHiddenInstructionContent);
        Assert.Contains(fields, field => field.ResultText == "Visible" && !field.IsHiddenInstructionContent);
        Assert.DoesNotContain("Secret", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("Visible", document.ToHtml(), StringComparison.Ordinal);
    }

    [Fact]
    public void RunsReflectFieldMarkersEditedBetweenReads() {
        using WordDocument document = WordDocument.Create();
        WordParagraph start = document.AddParagraph("Start");
        WordParagraph middle = document.AddParagraph("Middle");
        WordParagraph end = document.AddParagraph("End");
        string Visible() => string.Join("|", new[] { start, middle, end }
            .Select(paragraph => string.Concat(paragraph.GetRuns().Select(run => run.Text))));
        Assert.Equal("Start|Middle|End", Visible());

        start.Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin })));
        Assert.Equal("Start||", Visible());

        end.Edit(p => p.PrependChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
        Assert.Equal("Start||End", Visible());

        start.Edit(p => p.Elements<Run>().Single(run => run.GetFirstChild<FieldChar>()?.FieldCharType?.Value == FieldCharValues.Begin).Remove());
        Assert.Equal("Start|Middle|End", Visible());
    }

    [Fact]
    public void MixedFieldMarkersWithinOneRunKeepOnlyVisibleSegments() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Prefix ");
        paragraph.Edit(p => p.Append(new Run(
            new Text("Before"),
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Text("Hidden"),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new Text("Shown"),
            new FieldChar { FieldCharType = FieldCharValues.End },
            new Text("After"))));

        Assert.Equal("Prefix BeforeShownAfter", string.Concat(paragraph.GetRuns().Select(run => run.Text)));
        Assert.DoesNotContain("Hidden", document.ToHtml(), StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden", document.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void MixedMarkerRunRetainsSourcePositionAndMutationTarget() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Prefix ");
        paragraph.Edit(p => p.Append(new Run(
                new FieldChar { FieldCharType = FieldCharValues.Begin },
                new Text("Hidden"),
                new FieldChar { FieldCharType = FieldCharValues.Separate },
                new Text("Before"),
                new FieldChar { FieldCharType = FieldCharValues.End }),
            new M.OfficeMath(new M.Run(new M.Text("Equation"))),
            new Run(new Text("After"))));
        static Run Mixed(WordParagraph owner) =>
            owner.Xml().Elements<Run>().Single(run => run.Elements<FieldChar>().Any());

        WordParagraph projected = Assert.Single(paragraph.GetRuns(), run => run.RunXml()?.Elements<FieldChar>().Any() == true);
        Assert.Equal("Before", projected.Text);
        string html = document.ToHtml();
        Assert.True(html.IndexOf("Before", StringComparison.Ordinal) < html.IndexOf("Equation", StringComparison.Ordinal));
        Assert.True(html.IndexOf("Equation", StringComparison.Ordinal) < html.IndexOf("After", StringComparison.Ordinal));

        projected.Text = "Changed";
        Assert.Equal("Changed", projected.Text);
        Assert.Contains("Changed", Mixed(paragraph).InnerText, StringComparison.Ordinal);
    }

    [Fact]
    public void HiddenDrawingInMixedFieldRunIsAbsentFromVisibleArtifacts() {
        using WordDocument document = WordDocument.Create();
        var drawing = new WordDrawing(new DW.Inline(
            new A.Graphic(new A.GraphicData(new PIC.Picture()))));
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Edit(p => p.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            drawing,
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new Text("Visible"),
            new FieldChar { FieldCharType = FieldCharValues.End })));

        WordParagraph run = Assert.Single(paragraph.GetRuns());
        Assert.Equal("Visible", run.Text);
        Assert.Null(run.Image);
        Assert.Empty(run.GetPositionedImages());
        Assert.DoesNotContain("<img", document.ToHtml(), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(document.ConvertToPdfWithEvidence().Warnings, warning =>
            warning.Code.Contains("image", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void HiddenDrawingInTableCellInstructionIsAbsentFromPdf() {
        using WordDocument document = WordDocument.Create();
        WordParagraph cell = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        cell.Edit(p => p.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new WordDrawing(new DW.Inline(new A.Graphic(new A.GraphicData(new PIC.Picture())))),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new Text("Cell result"),
            new FieldChar { FieldCharType = FieldCharValues.End })));

        Assert.DoesNotContain(document.ConvertToPdfWithEvidence().Warnings, warning =>
            warning.Code.Contains("image", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void VisibleDrawingInMixedHeaderFieldRetainsItsSourcePart() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.PageSetup.Header.AddParagraph();
        var drawing = new WordDrawing(new DW.Inline(
            new A.Graphic(new A.GraphicData(new PIC.Picture()))));
        paragraph.Edit(p => p.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Text("Instruction"),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            drawing,
            new FieldChar { FieldCharType = FieldCharValues.End })));

        WordParagraph projected = Assert.Single(paragraph.GetRuns());
        OfficeIMO.OpenXml.Internal.OfficeXmlNode drawingNode = projected.Image!.ImageDrawingNode;
        Assert.Equal("drawing", drawingNode.LocalName);
        Assert.Equal(paragraph.ParagraphNode, drawingNode.Parent.Parent);
        Assert.Equal("hdr", paragraph.ParagraphNode.Parent.LocalName);
    }

    [Fact]
    public void VisibleBreakInMixedFieldRemovesTheSourceBreak() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Edit(p => p.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Text("Instruction"),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new Break { Type = BreakValues.Page },
            new FieldChar { FieldCharType = FieldCharValues.End })));
        Assert.Single(paragraph.Xml().Descendants<Break>());

        WordParagraph projected = Assert.Single(paragraph.GetRuns());
        projected.Break!.Remove();

        Run sourceRun = paragraph.Xml().Elements<Run>().Single(run => run.Elements<FieldChar>().Any());
        Assert.Empty(paragraph.Xml().Descendants<Break>());
        Assert.Empty(sourceRun.Elements<Break>());
    }

    [Fact]
    public void VisibleVmlShapeAndLineInMixedFieldSelectSourceArtifacts() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        var hidden = new V.Rectangle { FillColor = "#FF0000" };
        var shown = new V.Rectangle { FillColor = "#00FF00" };
        var hiddenLine = new V.Line { StrokeColor = "#FF0000" };
        var shownLine = new V.Line { StrokeColor = "#00FF00" };
        paragraph.Edit(p => p.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Picture(hidden, hiddenLine),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new Picture(shown, shownLine),
            new FieldChar { FieldCharType = FieldCharValues.End })));

        WordParagraph projected = Assert.Single(paragraph.GetRuns());
        Assert.Equal(shown.FillColor!.Value, projected.Shape!.VmlShapeNode.Attribute("fillcolor"));
        Assert.Equal(shownLine.StrokeColor!.Value, projected.Line!.LineNode.Attribute("strokecolor"));
    }

    [Fact]
    public void VisibleDirectDrawingTextBoxIgnoresHiddenVmlTextBoxInSameRun() {
        using WordDocument document = WordDocument.Create();
        WordDrawing visibleDrawing = (WordDrawing)WordNodeXml.Read<WordDrawing>(document.AddTextBox("Visible box").DrawingNode).CloneNode(true);
        WordParagraph paragraph = document.AddParagraph();
        var hiddenVml = new V.TextBox(new TextBoxContent(new Paragraph(new Run(new Text("Hidden box")))));
        paragraph.Edit(p => p.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Picture(new V.Shape(hiddenVml)),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            visibleDrawing,
            new FieldChar { FieldCharType = FieldCharValues.End })));

        WordParagraph projected = Assert.Single(paragraph.GetRuns());
        OfficeIMO.OpenXml.Internal.OfficeXmlNode drawingNode = projected.TextBox!.DrawingNode;
        Assert.Equal("drawing", drawingNode.LocalName);
        Assert.Equal(paragraph.ParagraphNode, drawingNode.Parent.Parent);
        Assert.Contains("Visible box", WordNodeXml.Read<TextBoxContent>(projected.TextBox.BoxContentNode).InnerText);
    }

    [Fact]
    public void ComplexFieldInstructionAcrossParagraphsStaysHidden() {
        using WordDocument document = WordDocument.Create();
        WordParagraph start = document.AddParagraph("Start ");
        start.Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin })));
        WordParagraph instruction = document.AddParagraph("Hidden instruction");
        WordParagraph result = document.AddParagraph("Result ");
        result.Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text("Visible")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

        Assert.Empty(instruction.GetRuns());
        Assert.DoesNotContain("Hidden instruction", document.ToHtml(), StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden instruction", document.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
        Assert.Contains("Visible", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("Visible", document.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void LoadedTextBoxTableProjectsRowsAndCells() {
        using WordDocument source = WordDocument.Create();
        WordTextBox box = source.AddTextBox("Box text");
        WordNodeXml.Edit<TextBoxContent>(source, box.BoxContentNode, content => content.Append(new Table(new TableProperties(),
            new TableGrid(new GridColumn { Width = "1600" }),
            new TableRow(new TableCell(new Paragraph(new Run(new Text("Nested text"))))))));

        using var input = new MemoryStream(source.ToBytes(), writable: false);
        using WordDocument document = WordDocument.Load(input);
        WordTextBox loaded = Assert.Single(document.Paragraphs
            .Select(paragraph => paragraph.TextBox).OfType<WordTextBox>());
        WordTable table = Assert.Single(loaded.Elements.OfType<WordTable>());
        WordTableCell cell = Assert.Single(Assert.Single(table.Rows).Cells);
        Assert.Equal("Nested text", Assert.Single(cell.Paragraphs).Text);
    }

    [Fact]
    public void TextBoxFieldMarkersDoNotHideLaterBodyParagraphs() {
        using WordDocument document = WordDocument.Create();
        WordTextBox textBox = document.AddTextBox("Box instruction");
        WordNodeXml.Edit<TextBoxContent>(document, textBox.BoxContentNode, content =>
            content.Descendants<Paragraph>().First().InsertAt(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }), 0));
        WordParagraph body = document.AddParagraph("Visible body");

        Assert.Equal("Visible body", string.Concat(body.GetRuns().Select(run => run.Text)));
        Assert.Contains("Visible body", document.ToHtml(), StringComparison.Ordinal);
        WordParagraphInfo inspectedBody = Assert.Single(
            document.Inspect().Sections.SelectMany(section => section.Elements).OfType<WordParagraphInfo>(),
            paragraph => paragraph.Text == "Visible body");
        Assert.Equal("Visible body", string.Concat(inspectedBody.Runs.Select(run => run.Text)));
    }

    [Fact]
    public void SimpleFieldInsideComplexInstructionIsHiddenAcrossRunConverters() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Prefix ");
        paragraph.Edit(p => p.Append(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new SimpleField(new Run(new Text("Hidden"))) { Instruction = " PAGE " },
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new SimpleField(new Run(new Text("Visible"))) { Instruction = " PAGE " },
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

        Assert.Equal("Prefix Visible", string.Concat(paragraph.GetRuns().Select(run => run.Text)));
        Assert.DoesNotContain("Hidden", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("Visible", document.ToHtml(), StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden", document.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
        Assert.Contains("Visible", document.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void HyperlinkAroundContentControlRetainsLinkAndOnlyItsOwnText() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Prefix ");
        paragraph.AddHyperLink("Original", new Uri("https://example.com/"));
        paragraph.Edit(p => {
            Hyperlink hyperlink = p.Elements<Hyperlink>().Single();
            hyperlink.RemoveAllChildren();
            hyperlink.Append(
                new SdtRun(new SdtContentRun(new Run(new Text("Linked")))),
                new Run(new Text(" tail") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
        });

        WordParagraph[] runs = paragraph.GetRuns().ToArray();
        Assert.Equal(new[] { "Prefix ", "Linked", " tail" }, runs.Select(run => run.Text));
        Assert.All(runs.Skip(1), run => Assert.Equal("https://example.com/", run.Hyperlink?.Uri?.ToString()));
        Assert.Contains("href=\"https://example.com/\"", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("Linked", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("[Linked]", document.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
    }
}

internal static class WordTestDrawingMarkup {
    internal static WordDrawing SdkTextBoxDrawing(this WordTextBox box) =>
        (WordDrawing)box.DrawingNode.SdkElement!;

    internal static WordDrawing SdkShapeDrawing(this WordShape shape) =>
        (WordDrawing)shape.ShapeDrawingNode.SdkElement!;

    internal static Run SdkShapeRun(this WordShape shape) =>
        (Run)shape.ShapeRunNode.SdkElement!;

    internal static DocumentFormat.OpenXml.Drawing.Wordprocessing.HorizontalPosition SdkHorizontalPosition(this WordImage image) =>
        (DocumentFormat.OpenXml.Drawing.Wordprocessing.HorizontalPosition)image.PositionNode(horizontal: true, required: true).SdkElement!;

    internal static DocumentFormat.OpenXml.Wordprocessing.Drawing SdkDrawing(this WordImage image) {
        _ = image.Paragraph._paragraph;
        return (DocumentFormat.OpenXml.Wordprocessing.Drawing)image.ImageDrawingNode.SdkElement!;
    }

    internal static TextBoxContent SdkTextBoxContent(this WordTextBox box) =>
        (TextBoxContent)box.BoxContentNode.SdkElement!;

    internal static DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor SdkTextBoxAnchor(this WordTextBox box) =>
        (DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor)box.AnchorNode.SdkElement!;

    internal static DocumentFormat.OpenXml.Office2010.Word.DrawingShape.ShapeProperties SdkTextBoxShape(this WordTextBox box) =>
        (DocumentFormat.OpenXml.Office2010.Word.DrawingShape.ShapeProperties)box.ShapePropertiesNode.SdkElement!;
}
