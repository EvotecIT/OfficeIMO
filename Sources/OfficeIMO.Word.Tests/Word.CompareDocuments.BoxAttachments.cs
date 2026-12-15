using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using Element = DocumentFormat.OpenXml.OpenXmlElement;

namespace OfficeIMO.Tests {
    public partial class Word {
        public static IEnumerable<object[]> BoxAttachmentCases() {
            yield return new object[] { "body", "picture", "deletedFirst" };
            yield return new object[] { "body", "picture", "deletedLast" };
            foreach (string layout in new[] { "twoParagraphs", "betweenText", "oneParagraph", "betweenBlank" }) {
                yield return new object[] { "body", "picture", layout };
            }
            yield return new object[] { "cell", "picture", "twoParagraphs" };
            yield return new object[] { "cell", "picture", "betweenText" };
            foreach (string wrapper in new[] { "customXml", "blockControl" }) {
                yield return new object[] { "body", "sourceWrapper", wrapper };
                yield return new object[] { "body", "wrapper", wrapper };
                yield return new object[] { "body", "bookmark", wrapper };
            }
            foreach (string extent in new[] { "keptCellInserted", "keptCellChanged", "keptCellRow", "keptCellTab", "keptCellBreak" }) {
                yield return new object[] { "cell", "picture", extent };
            }
            yield return new object[] { "cell", "picture", "keptCellMiddle" };
            yield return new object[] { "cell", "picture", "keptCellHeading" };
            foreach (string location in new[] { "cell", "nested" }) {
                yield return new object[] { location, "picture", "keptCell" };
                yield return new object[] { location, "picture", "keptCellReplacement" };
            }
            yield return new object[] { "cell", "table", "nestedOut" };
            yield return new object[] { "body", "table", "boxFirst" };
            yield return new object[] { "body", "table", "between" };
            yield return new object[] { "body", "control", "nested" };
            foreach (string place in new[] { "body", "cell", "nested" }) {
                yield return new object[] { place, "picture", "mergedRun" };
                yield return new object[] { place, "picture", "replaced" };
                foreach (string kind in new[] { "picture", "link", "field", "control" }) {
                    yield return new object[] { place, kind, "removed" };
                }
                foreach (string kind in new[] { "bookmark", "comment", "permission" }) {
                    foreach (string extent in new[] { "inside", "extra", "outside", "before" }) yield return new object[] { place, kind, extent };
                    yield return new object[] { place, kind, "otherCell" };
                    yield return new object[] { place, kind, place == "body" ? "mixed" : "cellExtra" };
                }
                foreach (string kind in new[] { "picture", "link", "control", "field", "footnote", "endnote" }) {
                    yield return new object[] { place, kind, "inside" };
                }
            }
        }

        [Theory]
        [MemberData(nameof(BoxAttachmentCases))]
        public void CompareRedlineBoxAttachments(string place, string kind, string extent) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_attachment_{place}_{kind}_{extent}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string otherImage = Path.Combine(_directoryWithImages, "Kulek.jpg");
            bool retainedText = extent == "mergedRun" || extent.StartsWith("keptCell", System.StringComparison.Ordinal);
            bool pictureLayout = extent is "twoParagraphs" or "betweenText" or "oneParagraph" or "betweenBlank";
            bool picturesOnly = extent is "deletedFirst" or "deletedLast";
            const string address = "https://example.org/address";
            foreach (string file in new[] { source, target }) {
                bool edited = file == target;
                using (var document = WordDocument.Create(file)) {
                    var paragraph = picturesOnly || pictureLayout ? document.AddParagraph() : document.AddParagraph("Address");
                    if (!edited && extent == "deletedFirst") paragraph.AddImage(otherImage, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    if (kind == "comment") paragraph.AddComment("Verify address", "Ann Reviewer", "AR");
                    if (kind == "picture" && (!edited || extent != "removed")) {
                        string path = edited && extent is "replaced" or "keptCellReplacement" ? otherImage : imagePath;
                        paragraph.AddImage(path, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    }
                    if ((!edited && extent == "deletedLast") || (pictureLayout && extent != "betweenText")) paragraph.AddImage(otherImage, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    if (!edited && kind == "footnote") paragraph.AddFootnote("Source note");
                    if (!edited && kind == "endnote") paragraph.AddEndnote("Source note");
                    if (extent == "keptCellHeading") {
                        var heading = document.AddParagraph("Heading");
                        if (edited) heading.AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    } else if (edited) document.AddParagraph().AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    document.AddParagraph("Tail");
                    document.Save();
                }
                using var package = WordprocessingDocument.Open(file, true);
                var main = package.MainDocumentPart!;
                var body = main.Document.Body!;
                var first = body.Elements<Paragraph>().First();
                var tail = body.Elements<Paragraph>().Last();
                first.Remove();
                Element block = first;
                for (int level = 0; level < (place == "body" ? 0 : place == "cell" ? 1 : 2); level++) {
                    var cell = new TableCell(block);
                    if (block is Table) cell.Append(new Paragraph());
                    block = new Table(new TableProperties(), new TableGrid(new GridColumn { Width = "1200" }), new TableRow(cell));
                }
                if (pictureLayout) {
                    var drawings = first.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().ToArray();
                    foreach (var drawing in drawings) drawing.Remove();
                    var lines = new List<Paragraph>();
                    if (extent == "betweenText") lines.Add(new Paragraph(new Run(new Text("Before"))));
                    var line = new Paragraph(new Run(drawings[0]));
                    lines.Add(line);
                    if (extent == "betweenText") lines.Add(new Paragraph(new Run(new Text("After"))));
                    else if (edited || extent == "oneParagraph") line.Append(new Run(drawings[1]));
                    else {
                        if (extent == "betweenBlank") lines.Add(new Paragraph());
                        lines.Add(new Paragraph(new ParagraphProperties(new SpacingBetweenLines { After = "240" }), new Run(drawings[1])));
                    }
                    if (!edited) line.PrependChild(new ParagraphProperties(new Justification { Val = JustificationValues.Center }));
                    if (place == "cell") {
                        body.PrependChild(block);
                        if (!edited) first.Remove();
                        else if (extent == "betweenText") {
                            first.InsertBeforeSelf(lines.First());
                            first.InsertBeforeSelf(lines.Last());
                            first.Remove();
                            lines = new List<Paragraph> { line };
                        }
                    }
                    if (edited) {
                        var box = body.Descendants<TextBoxContent>().Single();
                        box.RemoveAllChildren();
                        box.Append(lines);
                    } else if (place == "cell") block.Descendants<TableCell>().Single().Append(lines);
                    else foreach (var item in lines) tail.InsertBeforeSelf(item);
                    if (place == "body" && extent == "twoParagraphs") tail.Remove();
                    continue;
                }
                if (retainedText) {
                    if (extent == "keptCellMiddle") body.PrependChild(new CustomXmlBlock(block) { Element = "item" });
                    else body.PrependChild(block);
                    var picture = first.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single();
                    picture.Remove();
                    var runWithPicture = new Run(picture);
                    if (edited && extent == "keptCellInserted") {
                        block.GetFirstChild<TableGrid>()!.Append(new GridColumn { Width = "1200" });
                        block.GetFirstChild<TableRow>()!.PrependChild(new TableCell(new Paragraph(new Run(new Text("New")))));
                    }
                    if (edited && extent == "keptCellChanged") first.Descendants<Text>().First().Text = "City";
                    if (edited && extent == "keptCellRow") block.Append(new TableRow(new TableCell(new Paragraph(new Run(new Text("Extra row"))))));
                    if (extent == "keptCellTab") first.Append(new Run(new TabChar()));
                    if (extent == "keptCellBreak") first.Append(new Run(new Break()));
                    if (extent == "mergedRun") {
                        first.RemoveAllChildren<Run>();
                        first.Append(new Run(new RunProperties(new Bold()), new Text(edited ? "BeforeAfter" : "Before")));
                    }
                    if (edited) {
                        var box = body.Descendants<TextBoxContent>().Single();
                        box.RemoveAllChildren();
                        box.Append(new Paragraph(runWithPicture));
                    } else if (extent == "keptCellReplacement") first.Elements<Run>().First().InsertBeforeSelf(runWithPicture);
                    else first.Append(runWithPicture);
                    if (!edited && extent == "mergedRun") first.Append(new Run(new RunProperties(new Bold()), new Text("After")));
                    if (extent is "keptCellTab" or "keptCellBreak") first.Append(new Run(new Text("After")));
                    if (extent == "keptCellMiddle") first.Append(new Run(new Text("City")));
                    continue;
                }
                Paragraph last = first;
                if (edited) {
                    var box = body.Descendants<TextBoxContent>().Single();
                    box.RemoveAllChildren();
                    if (kind == "sourceWrapper") box.Append(block);
                    else if (extent == "customXml") box.Append(new CustomXmlBlock(block) { Element = "item" });
                    else if (extent == "blockControl") box.Append(new SdtBlock(new SdtProperties(new Tag { Val = "Group" }), new SdtContentBlock(block)));
                    else box.Append(block);
                    if (extent == "deletedFirst") {
                        // A VML box has no outer drawing to be mistaken for the first picture.
                        var choice = box.Ancestors<DocumentFormat.OpenXml.AlternateContentChoice>().Single();
                        box.Remove();
                        choice.RemoveAllChildren();
                        choice.AddNamespaceDeclaration("v", "urn:schemas-microsoft-com:vml");
                        choice.Requires = "v";
                        choice.Append(new Picture(new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.TextBox(box)) {
                            Id = "PictureBox", Style = "width:120pt;height:72pt"
                        }));
                    }
                    if (extent == "extra") box.Append(last = new Paragraph(new Run(new Text("Extra"))));
                    else if (block is Table) box.Append(new Paragraph());
                } else {
                    if (kind == "sourceWrapper") {
                        if (extent == "customXml") body.PrependChild(new CustomXmlBlock(block) { Element = "item" });
                        else body.PrependChild(new SdtBlock(new SdtProperties(new Tag { Val = "Group" }), new SdtContentBlock(block)));
                    } else body.PrependChild(block);
                    if (extent == "outside") last = tail;
                }

                if (extent == "nestedOut") {
                    var outer = new TableCell(new Paragraph(new Run(new Text("Kept"))));
                    if (!edited) {
                        block.Remove();
                        outer.Append(block);
                    }
                    outer.Append(new Paragraph());
                    body.PrependChild(new Table(new TableProperties(), new TableGrid(new GridColumn { Width = "1200" }), new TableRow(outer)));
                    continue;
                }
                if (extent is "between" or "boxFirst") {
                    var table = new Table(new TableProperties(), new TableGrid(new GridColumn { Width = "1200" }),
                        new TableRow(new TableCell(new Paragraph(new Run(new Text("Kept"))))));
                    var second = first.InsertAfterSelf(new Paragraph(new Run(new Text("Second"))))!;
                    if (extent == "boxFirst") second.InsertAfterSelf(new Paragraph(new Run(new Text("Third"))));
                    if (edited && extent == "boxFirst") tail.InsertBeforeSelf(table);
                    else if (edited) body.PrependChild(table);
                    else first.InsertAfterSelf(table);
                }
                if (extent == "otherCell") {
                    var paragraph = new Paragraph(new Run(new Text("Next")));
                    tail.InsertBeforeSelf(new Table(new TableProperties(), new TableGrid(new GridColumn { Width = "1200" }),
                        new TableRow(new TableCell(paragraph))));
                    if (!edited) last = paragraph;
                }
                if (edited && extent == "cellExtra") {
                    last = new Paragraph(new Run(new Text("Extra")));
                    first.InsertAfterSelf(last);
                }
                if (extent == "mixed") {
                    last = new Paragraph(new Run(new Text("Cell")));
                    var table = new Table(new TableProperties(), new TableGrid(new GridColumn { Width = "1200" }),
                        new TableRow(new TableCell(last)));
                    first.InsertAfterSelf(table);
                    if (edited) table.InsertAfterSelf(new Paragraph());
                }

                if (edited && extent == "removed") continue;
                string id = edited ? "19" : "4";
                var run = first.Elements<Run>().First();
                if (extent == "before") {
                    var lead = body.PrependChild(new Paragraph(new Run(new Text("Lead"))))!;
                    if (!edited) run = lead.Elements<Run>().Single();
                }
                switch (kind) {
                    case "bookmark":
                        run.InsertBeforeSelf(new BookmarkStart { Name = "Destination", Id = id });
                        last.Append(new BookmarkEnd { Id = id });
                        break;
                    case "permission":
                        var permission = new PermStart { Id = edited ? 19 : 4 };
                        permission.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("w", "ed", permission.NamespaceUri, "editor@example.org"));
                        run.InsertBeforeSelf(permission);
                        last.Append(new PermEnd { Id = edited ? 19 : 4 });
                        break;
                    case "comment":
                        var start = first.Descendants<CommentRangeStart>().Single();
                        if (run.Parent != first) {
                            start.Remove();
                            run.InsertBeforeSelf(start);
                        }
                        var end = first.Descendants<CommentRangeEnd>().Single();
                        var reference = first.Descendants<CommentReference>().Single();
                        start.Id = end.Id = reference.Id = main.WordprocessingCommentsPart!.Comments!.Elements<Comment>().Single().Id = id;
                        var anchor = reference.Ancestors<Run>().First();
                        end.Remove();
                        anchor.Remove();
                        last.Append(end, anchor);
                        break;
                    case "link":
                        run.Remove();
                        first.Append(new Hyperlink(run) { Id = main.AddHyperlinkRelationship(new System.Uri(address), true).Id });
                        break;
                    case "control":
                        if (edited && extent == "nested") break;
                        run.Remove();
                        Element value = extent == "nested" ? new SdtRun(new SdtProperties(new Tag { Val = "Inner" }), new SdtContentRun(run)) : run;
                        first.Append(new SdtRun(new SdtProperties(new Tag { Val = "Destination" }), new SdtContentRun(value)));
                        break;
                    case "field":
                        run.Remove();
                        first.Append(new SimpleField(run) { Instruction = " MERGEFIELD Address " });
                        break;
                }
            }

            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var package = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var main = package.MainDocumentPart!;
                var body = main.Document.Body!;
                if (kind == "picture") {
                    var pictures = body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().ToArray();
                    var expected = (accept, extent) switch {
                        (_, "twoParagraphs" or "oneParagraph" or "betweenBlank") => new[] { imagePath, otherImage },
                        (true, "removed") => System.Array.Empty<string>(),
                        (true, "replaced" or "keptCellReplacement") => new[] { otherImage },
                        (false, "deletedFirst") => new[] { otherImage, imagePath },
                        (false, "deletedLast") => new[] { imagePath, otherImage },
                        _ => new[] { imagePath }
                    };
                    Assert.Equal(expected.Length, pictures.Length);
                    for (int i = 0; i < pictures.Length; i++) {
                        Assert.Equal(accept, pictures[i].Ancestors<TextBoxContent>().Any());
                        using var stream = main.GetPartById(pictures[i].Embed!.Value!).GetStream();
                        using var bytes = new MemoryStream();
                        stream.CopyTo(bytes);
                        Assert.Equal(File.ReadAllBytes(expected[i]), bytes.ToArray());
                    }
                    if (pictureLayout) {
                        using var input = WordprocessingDocument.Open(accept ? target : source, false);
                        static IEnumerable<string> Layout(Body root) => root.Descendants<Paragraph>().Select(p =>
                            $"{p.Ancestors<TableCell>().Any()}|{p.InnerText}|{p.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Count()}|" +
                            $"{p.ParagraphProperties?.Justification?.Val?.InnerText}|{p.ParagraphProperties?.SpacingBetweenLines?.After?.Value}");
                        Assert.Equal(Layout(input.MainDocumentPart!.Document.Body!), Layout(body));
                        continue;
                    }
                    if (picturesOnly) continue;
                    if (extent == "keptCellChanged") {
                        var cell = Assert.Single(body.Descendants<TableCell>());
                        Assert.Equal(accept ? "City" : "Address", cell.InnerText);
                        if (!accept) Assert.Same(cell, pictures[0].Ancestors<TableCell>().First());
                        Assert.Equal(new[] { "Tail" }, body.Elements<Paragraph>().Where(p => !p.Descendants<TextBoxContent>().Any()).Select(p => p.InnerText));
                        continue;
                    }
                    if (extent == "mergedRun") {
                        var paragraph = Assert.Single(body.Descendants<Paragraph>(), p => p.InnerText == "BeforeAfter");
                        Assert.Equal(place == "body" ? 0 : place == "cell" ? 1 : 2, paragraph.Ancestors<Table>().Count());
                        Assert.All(paragraph.Descendants<Text>(), t => Assert.NotNull(t.Ancestors<Run>().First().RunProperties?.Bold));
                        if (!accept) {
                            Assert.Same(paragraph, pictures[0].Ancestors<Paragraph>().First());
                            Assert.Equal("Before", string.Concat(paragraph.Descendants().TakeWhile(n => n != pictures[0]).OfType<Text>().Select(t => t.Text)));
                            Assert.Empty(body.Descendants<TextBoxContent>());
                        }
                        continue;
                    }
                }
                var text = Assert.Single(body.Descendants<Text>(), t => t.Text == "Address");
                Assert.Equal(accept && !retainedText, text.Ancestors<TextBoxContent>().Any());
                if (extent == "nestedOut") {
                    Assert.Equal(accept ? "Kept" : "KeptAddress", Assert.Single(body.Elements<Table>()).InnerText);
                    Assert.Equal(accept ? 1 : 2, text.Ancestors<Table>().Count());
                    continue;
                }
                if (extent is "customXml" or "blockControl") {
                    if (kind == "sourceWrapper") {
                        Assert.Equal(new[] { "Address", "Tail" }, body.Elements()
                            .Where(e => e is Paragraph or CustomXmlBlock or SdtBlock).Select(e => string.Concat(e.Descendants<Text>().Select(t => t.Text))));
                        if (accept) Assert.Empty(body.Elements<SdtBlock>());
                    }
                    bool wrapped = kind == "sourceWrapper" ? !accept : accept;
                    Assert.Equal(wrapped && extent == "customXml", text.Ancestors<CustomXmlBlock>().Any());
                    Assert.Equal(wrapped && extent == "blockControl", text.Ancestors<SdtBlock>().Any());
                    if (!accept) Assert.Empty(body.Descendants<TextBoxContent>());
                }
                Assert.Equal(place == "body" ? 0 : place == "cell" ? 1 : 2, text.Ancestors<Table>().Count());
                if (accept && extent == "removed") {
                    Assert.Empty(body.Descendants<Hyperlink>());
                    Assert.Empty(body.Descendants<SdtRun>());
                    Assert.Empty(body.Descendants<SimpleField>());
                    Assert.Empty(body.Descendants<FieldCode>());
                    continue;
                }
                void CheckRange(Element start, Element end) {
                    // A single whole-paragraph bookmark can surround the drawing
                    // and the restored text on their shared paragraph mark.
                    bool shared = accept && place == "body" && kind == "bookmark" && extent == "inside";
                    bool before = !accept && extent == "before";
                    Assert.Equal(before ? body.Elements<Paragraph>().First() :
                        shared ? text.Ancestors<Paragraph>().Last() : text.Ancestors<Paragraph>().First(), start.Parent);
                    var range = body.Descendants().SkipWhile(node => node != start).TakeWhile(node => node != end);
                    string suffix = extent == "mixed" ? "Cell" : !accept && extent == "otherCell" ? "Next" :
                        accept && extent is "extra" or "cellExtra" ? "Extra" :
                        !accept && extent == "outside" ? "Tail" : "";
                    Assert.Equal((before ? "LeadAddress" : "Address") + suffix, string.Concat(range.OfType<Text>().Select(t => t.Text)));
                    Assert.Equal(accept && !shared, end.Ancestors<TextBoxContent>().Any());
                }
                switch (kind) {
                    case "bookmark":
                        var mark = Assert.Single(body.Descendants<BookmarkStart>());
                        var close = Assert.Single(body.Descendants<BookmarkEnd>());
                        Assert.Equal("Destination", mark.Name!.Value);
                        Assert.Equal(mark.Id!.Value, close.Id!.Value);
                        CheckRange(mark, close);
                        break;
                    case "permission":
                        var permission = Assert.Single(body.Descendants<PermStart>());
                        var stop = Assert.Single(body.Descendants<PermEnd>());
                        Assert.Equal("editor@example.org", permission.GetAttribute("ed", permission.NamespaceUri).Value);
                        Assert.Equal(permission.Id!.Value, stop.Id!.Value);
                        CheckRange(permission, stop);
                        break;
                    case "comment":
                        var comment = Assert.Single(main.WordprocessingCommentsPart!.Comments!.Elements<Comment>());
                        var start = Assert.Single(body.Descendants<CommentRangeStart>());
                        var end = Assert.Single(body.Descendants<CommentRangeEnd>());
                        var reference = Assert.Single(body.Descendants<CommentReference>());
                        Assert.Equal("Verify address", comment.InnerText);
                        Assert.Equal(comment.Id!.Value, start.Id!.Value);
                        Assert.Equal(comment.Id.Value, end.Id!.Value);
                        Assert.Equal(comment.Id.Value, reference.Id!.Value);
                        Assert.Equal(end.Parent, reference.Parent!.Parent);
                        CheckRange(start, end);
                        break;
                    case "picture":
                        var blip = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                        if (extent == "keptCellInserted") {
                            Assert.Equal(accept ? new[] { "New", "Address" } : new[] { "Address" },
                                body.Elements<Table>().Single().Descendants<TableCell>().Select(c => c.InnerText).Where(value => value.Length > 0));
                        }
                        if (extent == "keptCellRow") {
                            Assert.Equal(accept ? new[] { "Address", "Extra row" } : new[] { "Address" },
                                body.Elements<Table>().Single().Elements<TableRow>().Select(r => r.InnerText));
                        }
                        if (extent is "keptCellTab" or "keptCellBreak") {
                            string separator = extent == "keptCellTab" ? "tab" : "br";
                            Assert.Equal(accept ? new[] { "Address", separator, "After" } : new[] { "Address", separator, "drawing", "After" },
                                text.Ancestors<Paragraph>().First().Descendants().Where(n => n.LocalName is "t" or "tab" or "br" or "drawing")
                                    .Select(n => n is Text t ? t.Text : n.LocalName));
                        }
                        if (retainedText && accept) Assert.Empty(blip.Ancestors<TableCell>());
                        else Assert.Equal(text.Parent!.Parent, blip.Ancestors<Paragraph>().First());
                        if (retainedText && !accept) {
                            Assert.Empty(body.Descendants<TextBoxContent>());
                            Assert.Equal(extent == "keptCellHeading" ? new[] { "Heading", "Tail" } : new[] { "Tail" },
                                body.Elements<Paragraph>().Select(p => p.InnerText));
                            Assert.Equal(extent == "keptCellReplacement" ? "" : "Address",
                                string.Concat(text.Ancestors<Paragraph>().First().Descendants().TakeWhile(n => n != blip).OfType<Text>().Select(t => t.Text)));
                        }
                        break;
                    case "link":
                        var link = Assert.Single(body.Descendants<Hyperlink>());
                        Assert.Equal("Address", link.InnerText);
                        Assert.Equal(address, main.HyperlinkRelationships.Single(r => r.Id == link.Id!.Value).Uri.AbsoluteUri);
                        break;
                    case "table":
                        string[] blocks = extent == "boxFirst"
                            ? accept ? new[] { "AddressSecondThird", "Kept", "Tail" } : new[] { "Address", "Kept", "Second", "Third", "Tail" }
                            : accept ? new[] { "Kept", "AddressSecond", "Tail" } : new[] { "Address", "Kept", "Second", "Tail" };
                        Assert.Equal(blocks,
                            body.Elements().Where(e => e is Paragraph or Table).Select(e => string.Concat(e.Descendants<Text>().Select(t => t.Text))));
                        Assert.Equal("Kept", Assert.Single(body.Elements<Table>()).InnerText);
                        break;
                    case "control" when extent == "nested":
                        Assert.Equal(accept ? System.Array.Empty<string>() : new[] { "Destination", "Inner" },
                            body.Descendants<SdtRun>().Select(c => c.SdtProperties!.GetFirstChild<Tag>()!.Val!.Value));
                        if (!accept) Assert.Equal(2, text.Ancestors<SdtRun>().Count());
                        break;
                    case "control":
                        var control = Assert.Single(body.Descendants<SdtRun>());
                        Assert.Equal("Destination", control.Descendants<Tag>().Single().Val!.Value);
                        Assert.Equal("Address", control.InnerText);
                        break;
                    case "field":
                        var instructions = body.Descendants<SimpleField>().Select(f => f.Instruction!.Value)
                            .Concat(body.Descendants<FieldCode>().Select(f => f.Text));
                        Assert.Equal("MERGEFIELD Address", Assert.Single(instructions)!.Trim());
                        break;
                    case "footnote":
                        if (accept) Assert.Empty(body.Descendants<FootnoteReference>());
                        else {
                            var id = Assert.Single(body.Descendants<FootnoteReference>()).Id!.Value;
                            Assert.Contains("Source note", main.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(n => n.Id!.Value == id).InnerText);
                        }
                        break;
                    case "endnote":
                        if (accept) Assert.Empty(body.Descendants<EndnoteReference>());
                        else {
                            var id = Assert.Single(body.Descendants<EndnoteReference>()).Id!.Value;
                            Assert.Contains("Source note", main.EndnotesPart!.Endnotes!.Elements<Endnote>().Single(n => n.Id!.Value == id).InnerText);
                        }
                        break;
                }
            }
        }
    }
}
