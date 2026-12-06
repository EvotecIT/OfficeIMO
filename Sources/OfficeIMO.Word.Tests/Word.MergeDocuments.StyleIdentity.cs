using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(WordStyleConflictMode.KeepTarget)]
    [InlineData(WordStyleConflictMode.Rename)]
    public void MergePreservesCaseDistinctStyleIdsAndDependencies(WordStyleConflictMode mode) {
        using var input = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
            MainDocumentPart mainPart = package.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "CaseBody" }), new Run(new Text("Upper paragraph"))),
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "casebody" }), new Run(new Text("Lower paragraph")))));
            mainPart.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new Style(new StyleName { Val = "Upper source base" }, new StyleRunProperties(new Color { Val = "D42137" })) {
                    Type = StyleValues.Paragraph, StyleId = "CaseBase"
                },
                new Style(new StyleName { Val = "Lower source base" }, new StyleRunProperties(new Bold(), new Color { Val = "164FBA" })) {
                    Type = StyleValues.Paragraph, StyleId = "casebase"
                },
                new Style(new StyleName { Val = "Upper source body" }, new BasedOn { Val = "CaseBase" }) {
                    Type = StyleValues.Paragraph, StyleId = "CaseBody"
                },
                new Style(new StyleName { Val = "Lower source body" }, new BasedOn { Val = "casebase" }) {
                    Type = StyleValues.Paragraph, StyleId = "casebody"
                });
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }
        input.Position = 0;
        using WordDocument source = WordDocument.Load(input);
        // Reading the sections gives a body without final section properties Word's defaults, as loading it on the SDK does.
        _ = source.Sections;
        string sourceStylesXml = WordPartXml.Styles(source).OuterXml;
        string sourceBodyXml = WordPartXml.Body(source).OuterXml;
        using WordDocument destination = WordDocument.Create();
        destination.AddParagraph("Destination text");

        destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = mode });

        Assert.Equal(sourceStylesXml, WordPartXml.Styles(source).OuterXml);
        Assert.Equal(sourceBodyXml, WordPartXml.Body(source).OuterXml);
        using var savedStream = new MemoryStream(destination.ToBytes(), writable: false);
        using WordprocessingDocument saved = WordprocessingDocument.Open(savedStream, false);
        MainDocumentPart savedMain = saved.MainDocumentPart!;
        Style[] styles = savedMain.StyleDefinitionsPart!.Styles!.Elements<Style>().ToArray();
        var expected = new[] {
            (Text: "Upper paragraph", Id: "CaseBody", Parent: "CaseBase", Color: "D42137", Bold: false),
            (Text: "Lower paragraph", Id: "casebody", Parent: "casebase", Color: "164FBA", Bold: true)
        };
        foreach (var item in expected) {
            Paragraph paragraph = Assert.Single(savedMain.Document.Body!.Elements<Paragraph>(), value => value.InnerText == item.Text);
            Assert.Equal(item.Id, paragraph.ParagraphProperties!.ParagraphStyleId!.Val!.Value);
            Style bodyStyle = Assert.Single(styles, style => style.StyleId == item.Id);
            Assert.Equal(item.Parent, bodyStyle.BasedOn!.Val!.Value);
            Style parentStyle = Assert.Single(styles, style => style.StyleId == bodyStyle.BasedOn.Val);
            Assert.Equal(item.Color, parentStyle.StyleRunProperties!.Color!.Val!.Value);
            Assert.Equal(item.Bold, parentStyle.StyleRunProperties.Bold != null);
        }
        Assert.Empty(new OpenXmlValidator().Validate(saved));
    }

    [Theory]
    [InlineData("333333")]
    [InlineData("111111")] // the style matched by name has the destination's definition, so it is shared with it first
    public void MergeOverwriteReplacesEachDestinationStyleOnceInPlace(string byNameColor) {
        static WordDocument Create(Style[] styles, params (string Text, string StyleId)[] paragraphs) {
            WordDocument document = WordDocument.Create();
            WordPartXml.EditStyles(document, root => {
                foreach (Style style in styles) root.Append(style);
            });
            WordPartXml.EditBody(document, body => {
                foreach ((string text, string styleId) in paragraphs) {
                    body.Append(new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = styleId }), new Run(new Text(text))));
                }
            });
            return document;
        }
        static Style Paragraph(string id, string name, string color) =>
            new(new StyleName { Val = name }, new StyleRunProperties(new Color { Val = color })) { Type = StyleValues.Paragraph, StyleId = id };

        using WordDocument destination = Create(new[] {
            Paragraph("Body", "Body", "111111"),
            new Style(new StyleName { Val = "Label" }) { Type = StyleValues.Character, StyleId = "Label" }
        }, ("Destination", "Body"));
        WordStyle handle = destination.Styles["Body"];

        // One source style matches "Body" by id (and is named like the destination's character style), the other by name,
        // and the first is based on the second.
        Style byId = Paragraph("Body", "Label", "222222");
        byId.BasedOn = new BasedOn { Val = "Other" };
        using WordDocument source = Create(new[] { byId, Paragraph("Other", "Body", byNameColor) },
            ("By id", "Body"), ("By name", "Other"));

        destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = WordStyleConflictMode.Overwrite });

        Style[] styles = WordPartXml.Styles(destination).Elements<Style>().ToArray();
        Style body = Assert.Single(styles, style => style.StyleId == "Body");
        Assert.Equal("Body", body.StyleName!.Val!.Value);
        Assert.Equal(styles.Length, styles.Select(style => style.StyleName?.Val?.Value).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.DoesNotContain(styles, style => style.BasedOn?.Val?.Value == style.StyleId?.Value);

        // The first matching source style overwrites "Body"; the other is copied, so both source paragraphs keep their look.
        Body merged = WordPartXml.Body(destination);
        string ColorOf(string text) {
            string styleId = merged.Descendants<Paragraph>().Single(paragraph => paragraph.InnerText == text).ParagraphProperties!.ParagraphStyleId!.Val!.Value!;
            return styles.Single(style => style.StyleId == styleId).StyleRunProperties!.Color!.Val!.Value!;
        }
        Assert.Equal("222222", ColorOf("By id"));
        Assert.Equal(byNameColor, ColorOf("By name"));
        string color = body.StyleRunProperties!.Color!.Val!.Value!;
        Assert.Equal(color, ColorOf("Destination"));

        Assert.Equal(OfficeColor.Parse("#" + color), handle.Color);
        handle.Bold = true;
        Assert.NotNull(Assert.Single(WordPartXml.Styles(destination).Elements<Style>(), style => style.StyleId == "Body").StyleRunProperties!.Bold);
    }
}
