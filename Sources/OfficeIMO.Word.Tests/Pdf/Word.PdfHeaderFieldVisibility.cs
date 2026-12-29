using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The outer field shows its value in place of the fields in its result, so those are not read however many there are.
    [Fact]
    public void HeaderFieldWithManyFieldsInItsResultShowsItsValueOnce() {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY");
        WordParagraph paragraph = document.PageSetup.Header.AddParagraph();
        for (int index = 0; index < 230; index++) {
            paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.FieldCode(" PAGE ")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate })));
        }
        for (int index = 0; index < 230; index++) {
            paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));
        }

        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(new[] { "1", "BODY" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    [Fact]
    public void HeaderFieldsRejectResultsBeyondTheScanLimit() {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY");
        document.PageSetup.Header.AddParagraph().Edit(p => {
            p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }), new W.Run(new W.FieldCode(" PAGE ")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }));
            for (int index = 0; index < 33_000; index++) p.Append(new W.Run(new W.NoBreakHyphen()));
            p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }));
        });

        InvalidDataException error = Assert.Throws<InvalidDataException>(() =>
            document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Contains("scan limit", error.Message);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void HeaderPageFieldInsideATrackedChangeShowsTheCurrentPage(bool deleted) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY");
        document.AddPageBreak();
        document.AddParagraph("NEXT");
        document.PageSetup.Header.AddParagraph().Edit(p => {
            W.Run[] runs = {
                new(deleted ? new W.DeletedText("Page") : new W.Text("Page")),
                new(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new(new W.RunProperties(new W.FontSize { Val = "40" }), deleted ? new W.DeletedFieldCode(" PAGE ") : new W.FieldCode(" PAGE ")),
                new(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                new(new W.FieldChar { FieldCharType = W.FieldCharValues.End })
            };
            if (deleted) p.Append(new W.DeletedRun(runs) { Id = "1", Author = "Reviewer" });
            else p.Append(new W.InsertedRun(runs) { Id = "1", Author = "Reviewer" });
        });

        using var pdf = OpenJoinedParagraphPdf(document);
        for (int page = 1; page <= 2; page++) {
            var letters = pdf.GetPage(page).Letters.Take(5).ToList();
            Assert.Equal("Page" + page, string.Concat(letters.Select(letter => letter.Value)));
            // Without a stored result the number takes the formatting of the field code.
            Assert.Equal(20D, letters[4].PointSize, 1);
        }
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, true, true)]
    public void HeaderFieldSplitResultKeepsGeneratedTokenAndEffectiveVisibility(bool footer, bool hiddenResult, bool visibleOverride) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY");
        WordPartXml.EditStyles(document, styles => styles.Append(
            new W.Style(new W.StyleRunProperties(new W.Vanish())) { Type = W.StyleValues.Character, StyleId = "HiddenSplitResult" }));
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordParagraph start = story.AddParagraph("VISIBLE");
        start.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" PAGE ")), new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate })));
        WordParagraph result = story.AddParagraph();
        var properties = new W.RunProperties();
        if (hiddenResult) properties.AddChild(new W.RunStyle { Val = "HiddenSplitResult" }, true);
        if (visibleOverride) properties.AddChild(new W.Vanish { Val = false }, true);
        result.Edit(p => p.Append(new W.Run(properties, new W.Text("999")), new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.DoesNotContain("999", text);
        if (!hiddenResult || visibleOverride) Assert.Contains("1", text);
        else Assert.DoesNotContain("1", text);
    }

    [Theory]
    [InlineData(false, "literal", "character", false)]
    [InlineData(true, "literal", "paragraph", false)]
    [InlineData(false, "literal", "character", true)]
    [InlineData(true, "literal", "direct", false)]
    [InlineData(false, "simple", "direct", false)]
    [InlineData(true, "simple", "character", false)]
    [InlineData(false, "simple", "paragraph", false)]
    [InlineData(true, "simple", "character", true)]
    [InlineData(false, "complex", "direct", false)]
    [InlineData(true, "complex", "character", false)]
    [InlineData(false, "complex", "paragraph", false)]
    [InlineData(true, "complex", "paragraph", true)]
    [InlineData(false, "simple", "document", false)]
    [InlineData(true, "simple", "document", true)]
    [InlineData(false, "complex", "document", true)]
    [InlineData(true, "complex", "document", false)]
    public void HeaderFieldSerializationRespectsEffectiveVisibility(bool footer, string route, string hiddenSource, bool visibleOverride) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY");
        WordPartXml.EditStyles(document, styles => {
            if (hiddenSource == "document") styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!
                .AddChild(new W.Vanish(), true);
            styles.Append(new W.Style(new W.StyleRunProperties(new W.Vanish())) {
                Type = hiddenSource == "paragraph" ? W.StyleValues.Paragraph : W.StyleValues.Character, StyleId = "HiddenFieldText"
            });
        });
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordParagraph paragraph = story.AddParagraph();
        if (hiddenSource == "paragraph") paragraph.StyleId("HiddenFieldText");
        W.Run Visible(string text) => new(new W.RunProperties(new W.Vanish { Val = false }), new W.Text(text));
        var hiddenProperties = new W.RunProperties();
        if (hiddenSource == "direct") hiddenProperties.AddChild(new W.Vanish(), true);
        if (hiddenSource == "character") hiddenProperties.AddChild(new W.RunStyle { Val = "HiddenFieldText" }, true);
        if (visibleOverride) hiddenProperties.AddChild(new W.Vanish { Val = false }, true);
        paragraph.Edit(p => p.Append(Visible("VISIBLE")));
        if (route == "literal") {
            paragraph.Edit(p => p.Append(new W.Run(hiddenProperties, new W.Text("SECRET")),
                new W.SimpleField(Visible("999")) { Instruction = " PAGE " }));
        } else if (route == "simple") {
            paragraph.Edit(p => p.Append(new W.SimpleField(new W.Run(hiddenProperties, new W.Text("999"))) { Instruction = " PAGE " }));
        } else {
            paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.FieldCode(" PAGE ")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                new W.Run(hiddenProperties, new W.Text("999")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));
        }
        paragraph.Edit(p => p.Append(Visible("TAIL")));
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        string expected = route == "literal" ? "VISIBLE" + (visibleOverride ? "SECRET" : "") + "1TAIL"
            : "VISIBLE" + (visibleOverride ? "1" : "") + "TAIL";
        Assert.Contains(expected, text);
        Assert.DoesNotContain("999", text);
        if (!visibleOverride) Assert.DoesNotContain("SECRET", text);
        if (route != "literal" && !visibleOverride) Assert.DoesNotContain("1", text);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void HeaderFieldWithoutCachedTextUsesItsEffectiveVisibility(bool complex, bool hiddenParagraph) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.AddParagraph("BODY");
        WordParagraph paragraph = document.PageSetup.Header.AddParagraph("VISIBLE");
        if (hiddenParagraph) {
            WordPartXml.EditStyles(document, styles => styles.Append(
                new W.Style(new W.StyleRunProperties(new W.Vanish())) { Type = W.StyleValues.Paragraph, StyleId = "HiddenUncachedField" }));
            paragraph.StyleId("HiddenUncachedField");
            paragraph.Hidden = false;
        }
        if (complex) paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" PAGE ")), new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));
        else paragraph.Edit(p => p.Append(new W.SimpleField { Instruction = " PAGE " }));
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains(hiddenParagraph ? "VISIBLE" : "VISIBLE1", text);
        if (hiddenParagraph) Assert.DoesNotContain("1", text);
    }

    // The stored text can be older than the property, whose value then takes its place in the paragraph, in the formatting of the control.
    [Theory]
    [InlineData("BoundTitle", "")]
    [InlineData("Old title", "")]
    [InlineData("title", "<w:r><w:rPr><w:vanish/></w:rPr><w:t>Old </w:t></w:r>")]
    [InlineData("title", "<w:ins w:id=\"1\" w:author=\"Anna\"><w:r><w:t>Old </w:t></w:r></w:ins>")]
    [InlineData("title", "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>9</w:t></w:r></w:fldSimple>")]
    [InlineData("title", "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")]
    public void HeaderBlockBoundToAPropertyShowsItsValueInThePlaceOfItsStoredText(string stored, string before) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.Properties.Title = "BoundTitle";
        document.AddParagraph("BODY");
        ((WordHeader)document.PageSetup.Header).Edit(document, header => header.PrependChild(new W.SdtBlock(
            new W.SdtProperties(new W.RunProperties(new W.FontSize { Val = "60" }), new W.SdtAlias { Val = "Title" }, new W.DataBinding {
                PrefixMappings = "xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'",
                XPath = "/ns1:coreProperties[1]/ns0:title[1]", StoreItemId = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"
            }),
            new W.SdtContentBlock(new W.Paragraph(new W.ParagraphProperties(new W.Justification { Val = W.JustificationValues.Right }),
                new W.Run(new W.RunProperties(new W.FontSize { Val = "60" }), new W.Text(stored)))))));
        ((WordHeader)document.PageSetup.Header).Edit(document, header => {
            W.Run first = header.Descendants<W.Run>().First();
            foreach (var part in new W.Paragraph("<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" + before + "</w:p>").ChildElements) first.InsertBeforeSelf(part.CloneNode(true));
        });

        using var pdf = OpenJoinedParagraphPdf(document);
        var title = pdf.GetPage(1).Letters.Where(letter => letter.PointSize > 20D).ToList();
        Assert.Equal("BoundTitle", string.Concat(title.Select(letter => letter.Value)));
        Assert.Equal(30D, title[0].PointSize, 1);
        Assert.Equal(pdf.GetPage(1).Width - document.Sections[0].PageSetup.Margins.Right!.Value.ToPoints(), title[9].EndBaseLine.X, 0);
    }

    // The value takes the first paragraph; a table beside the control makes no difference.
    [Fact]
    public void HeaderBlockBoundToAPropertyReplacesAllParagraphsOfItsStoredText() {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.Properties.Title = "BoundTitle";
        document.AddParagraph("BODY");
        ((WordHeader)document.PageSetup.Header).Edit(document, header => {
            header.PrependChild(new W.Table(new W.TableProperties(), new W.TableGrid(new W.GridColumn { Width = "2000" }),
                new W.TableRow(new W.TableCell(new W.Paragraph(new W.Run(new W.Text("CELL")))))));
            header.PrependChild(new W.SdtBlock(new W.SdtProperties(new W.SdtAlias { Val = "Title" }, new W.DataBinding { XPath = "/ns1:coreProperties[1]/ns0:title[1]" }),
                new W.SdtContentBlock(new W.Paragraph(new W.Run(new W.Text("Old"))), new W.Paragraph(new W.Run(new W.Text("title"))))));
        });

        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(new[] { "BoundTitle", "CELL", "BODY" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }
}
