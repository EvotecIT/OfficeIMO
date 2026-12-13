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
            foreach (string place in new[] { "body", "cell", "nested" }) {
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
            const string address = "https://example.org/address";
            foreach (string file in new[] { source, target }) {
                bool edited = file == target;
                using (var document = WordDocument.Create(file)) {
                    var paragraph = document.AddParagraph("Address");
                    if (kind == "comment") paragraph.AddComment("Ann Reviewer", "AR", "Verify address");
                    if (kind == "picture") paragraph.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    if (!edited && kind == "footnote") paragraph.AddFootNote("Source note");
                    if (!edited && kind == "endnote") paragraph.AddEndNote("Source note");
                    if (edited) document.AddParagraph().AddTextBox("", WordImageTextWrapping.Square);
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
                Paragraph last = first;
                if (edited) {
                    var box = body.Descendants<TextBoxContent>().Single();
                    box.RemoveAllChildren();
                    box.Append(block);
                    if (extent == "extra") box.Append(last = new Paragraph(new Run(new Text("Extra"))));
                    else if (block is Table) box.Append(new Paragraph());
                } else {
                    body.PrependChild(block);
                    if (extent == "outside") last = tail;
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
                        run.Remove();
                        first.Append(new SdtRun(new SdtProperties(new Tag { Val = "Destination" }), new SdtContentRun(run)));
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
                var text = Assert.Single(body.Descendants<Text>(), t => t.Text == "Address");
                Assert.Equal(accept, text.Ancestors<TextBoxContent>().Any());
                Assert.Equal(place == "body" ? 0 : place == "cell" ? 1 : 2, text.Ancestors<Table>().Count());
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
                        Assert.Equal(text.Parent!.Parent, blip.Ancestors<Paragraph>().First());
                        using (var stream = main.GetPartById(blip.Embed!.Value!).GetStream())
                        using (var bytes = new MemoryStream()) {
                            stream.CopyTo(bytes);
                            Assert.Equal(File.ReadAllBytes(imagePath), bytes.ToArray());
                        }
                        break;
                    case "link":
                        var link = Assert.Single(body.Descendants<Hyperlink>());
                        Assert.Equal("Address", link.InnerText);
                        Assert.Equal(address, main.HyperlinkRelationships.Single(r => r.Id == link.Id!.Value).Uri.AbsoluteUri);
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
