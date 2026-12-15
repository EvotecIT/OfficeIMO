using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Color = OfficeIMO.OfficeColor;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void LineColorFallsBackForMissingAutomaticAndMalformedValues() {
        using WordDocument document = WordDocument.Create();
        WordLine line = document.AddParagraph("line").AddLine(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Zero);

        line.LineNode.SetAttribute("strokecolor", "auto");
        Assert.Equal(Color.Black, line.StrokeColor);
        line.LineNode.SetAttribute("strokecolor", "not-a-color");
        Assert.Equal(Color.Black, line.StrokeColor);
        line.LineNode.SetAttribute("strokecolor", null);
        Assert.Equal(Color.Black, line.StrokeColor);
    }

    [Fact]
    public void CloneListBeforeParagraphPreservesSourceOrderInDocumentXml() {
        using WordDocument document = WordDocument.Create();
        WordParagraph marker = document.AddParagraph("marker");
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("first");
        list.AddItem("second");

        _ = list.Clone(marker, after: false);

        string[] paragraphs = document.Paragraphs.Select(paragraph => paragraph.Text).ToArray();
        int markerIndex = Array.IndexOf(paragraphs, "marker");
        Assert.True(markerIndex >= 2);
        Assert.Equal("first", paragraphs[markerIndex - 2]);
        Assert.Equal("second", paragraphs[markerIndex - 1]);
    }

    [Fact]
    public void RemovingSectionDoesNotDeleteSameNumberingItemsOutsideTheSection() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Bulleted);
        WordParagraph outside = list.AddItem("outside-list-item");
        WordSection targetSection = document.AddSection();
        WordParagraph target = targetSection.AddParagraph("target-list-item");
        var numberingProperties = (NumberingProperties)outside.Xml().ParagraphProperties!.NumberingProperties!.CloneNode(true);
        target.Edit(paragraphXml => {
            paragraphXml.ParagraphProperties ??= new ParagraphProperties();
            paragraphXml.ParagraphProperties.NumberingProperties = numberingProperties;
        });

        Assert.NotEmpty(targetSection.Lists);
        targetSection.Remove();

        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "outside-list-item");
        Assert.DoesNotContain(document.Paragraphs, paragraph => paragraph.Text == "target-list-item");
    }

    [Fact]
    public void RemovingSectionCleansNumberingUsedOnlyInTablesAndHeaders() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("retained");
        WordSection targetSection = document.AddSection();

        WordList tableList = targetSection.AddTable(1, 1).Rows[0].Cells[0].AddList(WordListStyle.Bulleted);
        tableList.AddItem("table-list-item");
        _ = targetSection.PageSetup.Header;
        WordHeaderFooter header = Assert.IsAssignableFrom<WordHeaderFooter>(targetSection.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
        WordList headerList = header.AddList(WordListStyle.Numbered);
        headerList.AddItem("header-list-item");
        int[] removedNumberingIds = { tableList._numberId, headerList._numberId };

        targetSection.Remove();

        Numbering? numbering = WordPartXml.Numbering(document);
        Assert.DoesNotContain(
            numbering?.Elements<NumberingInstance>() ?? Enumerable.Empty<NumberingInstance>(),
            instance => removedNumberingIds.Contains(instance.NumberID?.Value ?? -1));
    }

    [Fact]
    public void RemovingSectionPreservesNumberingReferencedByFootnotes() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("retained");
        WordSection targetSection = document.AddSection();
        WordList removedList = targetSection.AddParagraph("section-list").AddList(WordListStyle.Bulleted);
        int sharedNumberingId = removedList._numberId;

        var footnotes = new Footnotes(
            new Footnote(
                new Paragraph(
                    new ParagraphProperties(
                        new NumberingProperties(new NumberingId { Val = sharedNumberingId })),
                    new Run(new Text("footnote-list-item")))) {
                Id = 1
            });
        if (WordPartXml.Footnotes(document) == null) {
            WordPartXml.AddPart(document, WordPackageView.FootnotesRelationshipType,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml", "/word/footnotes", footnotes.OuterXml);
        } else {
            WordPartXml.EditFootnotes(document, existing => {
                existing.RemoveAllChildren();
                existing.Append(footnotes.ChildElements.Select(child => child.CloneNode(true)));
            });
        }

        targetSection.Remove();

        Numbering numbering = Assert.IsType<Numbering>(WordPartXml.Numbering(document));
        Assert.Contains(
            numbering.Elements<NumberingInstance>(),
            instance => instance.NumberID?.Value == sharedNumberingId);
    }

    [Fact]
    public void RemoveSectionToleratesMissingAndDuplicateHeaderRelationships() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("first section");
        WordSection section = document.AddSection();
        _ = section.PageSetup.Header;
        WordPartXml.EditSectionProperties(section, properties => {
            HeaderReference valid = properties.Elements<HeaderReference>().First();
            properties.Append((HeaderReference)valid.CloneNode(true));
            properties.Append(new HeaderReference {
                Type = HeaderFooterValues.Even,
                Id = "rIdMissingHeader"
            });
        });

        Exception? exception = Record.Exception(section.Remove);

        Assert.Null(exception);
        Assert.Single(document.Sections);
    }

    [Fact]
    public void SelectiveHeaderFooterRemovalToleratesMissingAndDuplicateRelationships() {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordPartXml.EditSectionProperties(document.Sections[0], section => {
            HeaderReference header = section.Elements<HeaderReference>().First(reference => reference.Type?.Value == HeaderFooterValues.Default);
            FooterReference footer = section.Elements<FooterReference>().First(reference => reference.Type?.Value == HeaderFooterValues.Default);
            section.Append((HeaderReference)header.CloneNode(true));
            section.Append((FooterReference)footer.CloneNode(true));
            section.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = "rIdMissingHeader" });
            section.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = "rIdMissingFooter" });
        });

        Exception? exception = Record.Exception(() => {
            document.RemoveHeaders(OfficeHeaderFooterKind.Default);
            document.RemoveFooters(OfficeHeaderFooterKind.Default);
        });

        Assert.Null(exception);
        SectionProperties section = WordPartXml.SectionProperties(document.Sections[0]);
        Assert.DoesNotContain(section.Elements<HeaderReference>(), reference => reference.Type?.Value == HeaderFooterValues.Default);
        Assert.DoesNotContain(section.Elements<FooterReference>(), reference => reference.Type?.Value == HeaderFooterValues.Default);
    }

    [Fact]
    public void RemovingShapePreservesTextInItsParagraph() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("keep this text");
        WordShape shape = paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(10), new WordShapeOptions { Vml = true });

        shape.Remove();

        Assert.Equal("keep this text", paragraph.Text);
        Assert.False(paragraph.IsShape);
    }

    [Fact]
    public void SetFixedWidthAcceptsRowsWhoseCellsWereRemoved() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        table.Rows[0].Cells[0].Remove();

        Exception? exception = Record.Exception(() => table.FixedWidth(50));

        Assert.Null(exception);
    }

    [Fact]
    public void ListFormattingReturnsNullForAutomaticAndMalformedColors() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Bulleted);

        list.Color = OfficeColor.Red;
        int colorIndex = -1;
        WordPartXml.EditNumbering(document, numbering => {
            var colors = numbering.Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>().ToList();
            colorIndex = colors.FindIndex(color => color.Val?.Value == "FF0000");
            colors[colorIndex].Val = "auto";
        });
        Assert.Null(list.Color);
        WordPartXml.EditNumbering(document, numbering => numbering.Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>()
            .ElementAt(colorIndex).Val = "not-a-color");
        Assert.Null(list.Color);
    }

    [Fact]
    public void DotxConversionRemovesAttachedTemplateRelationships() {
        string templatePath = Path.Combine(_directoryDocuments, "ExampleTemplate.dotx");
        string outputPath = Path.Combine(_directoryWithFiles, "ExampleTemplate_NoAttachedTemplate.docx");

        WordHelpers.ConvertDotxToDocx(templatePath, outputPath);

        using WordprocessingDocument converted = WordprocessingDocument.Open(outputPath, false);
        DocumentSettingsPart? settingsPart = converted.MainDocumentPart?.DocumentSettingsPart;
        Assert.DoesNotContain(settingsPart?.ExternalRelationships ?? Enumerable.Empty<ExternalRelationship>(),
            relationship => relationship.RelationshipType.EndsWith("/attachedTemplate", StringComparison.Ordinal));
        Assert.Empty(settingsPart?.Settings?.Elements<AttachedTemplate>() ?? Enumerable.Empty<AttachedTemplate>());
    }
}
