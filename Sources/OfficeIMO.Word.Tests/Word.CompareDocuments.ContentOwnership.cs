using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using M = DocumentFormat.OpenXml.Math;
using V = DocumentFormat.OpenXml.Vml;
using Element = DocumentFormat.OpenXml.OpenXmlElement;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("drawings")]
        [InlineData("groupPicture")]
        [InlineData("groupBesideBox")]
        [InlineData("cellDrawing")]
        [InlineData("drawingFallback")]
        [InlineData("rowPicture")]
        [InlineData("rowPictureReverse")]
        [InlineData("controlToRow")]
        [InlineData("rowToControl")]
        [InlineData("twoCellPictures")]
        [InlineData("removedNestedLogo")]
        [InlineData("block")]
        [InlineData("nestedPicture")]
        [InlineData("nestedLast")]
        [InlineData("nestedReplacedControl")]
        [InlineData("nestedRemovedControl")]
        [InlineData("insertedArtwork")]
        [InlineData("wrappedCustom")]
        [InlineData("wrappedChoice")]
        [InlineData("wrappedFallback")]
        [InlineData("wrappedControl")]
        [InlineData("wrappedAddedTable")]
        [InlineData("wrappedInsertedCell")]
        [InlineData("fallbackTable")]
        [InlineData("mixedPicture")]
        [InlineData("cellPicture")]
        [InlineData("keptPicture")]
        [InlineData("inlineBesidePicture")]
        [InlineData("cellMarkers")]
        [InlineData("cellNotes")]
        [InlineData("cellMath")]
        [InlineData("cellCaption")]
        [InlineData("cellLink")]
        [InlineData("nestedCellLink")]
        [InlineData("cellField")]
        [InlineData("removedControlCell")]
        [InlineData("removedControlRow")]
        [InlineData("removedControlTable")]
        [InlineData("cellBlock")]
        [InlineData("removedTable")]
        [InlineData("equation")]
        [InlineData("nestedAdded")]
        [InlineData("nestedRemoved")]
        [InlineData("nestedRetained")]
        [InlineData("nestedDeeper")]
        [InlineData("nestedAfter")]
        [InlineData("nestedContact")]
        [InlineData("deletedBoxLogo")]
        [InlineData("deletedCellLogo")]
        [InlineData("sectionHeader")]
        [InlineData("sectionFirst")]
        [InlineData("sectionEven")]
        [InlineData("sectionFooter")]
        [InlineData("sectionSeparate")]
        [InlineData("sectionBox")]
        [InlineData("sectionNested")]
        [InlineData("logoToCell")]
        [InlineData("logoFromCell")]
        [InlineData("logoFromMultiCell")]
        [InlineData("logoFromNestedCell")]
        [InlineData("logoToNestedCell")]
        [InlineData("headerControl")]
        [InlineData("fieldRow")]
        public void CompareRedlineContentOwnership(string scenario) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_owner_" + scenario);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            static Paragraph Line(string value) => new Paragraph(new Run(new Text(value)));
            static TableRow Row(params Element[] blocks) => new TableRow(new TableCell(blocks));
            static Table Grid(params TableRow[] rows) => new Table(new Element[] { new TableProperties(), new TableGrid(new GridColumn { Width = "4000" }) }.Concat(rows));
            static SdtBlock Group(params Element[] blocks) => new SdtBlock(new SdtProperties(new Tag { Val = "Section" }), new SdtContentBlock(blocks));
            static Paragraph Label(string name) => new Paragraph(new Run(new Picture(new V.Shape(new V.TextBox(
                new TextBoxContent(Line(name)))) { Id = name, Style = "width:90pt;height:24pt" })), new Run(new Text("Caption " + name)));

            foreach (string file in new[] { source, target }) {
                bool edited = file == target;
                using var package = WordprocessingDocument.Create(file, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
                var body = new Body();
                package.AddMainDocumentPart().Document = new Document(body);
                if (scenario.StartsWith("section", System.StringComparison.Ordinal)) {
                    var main = package.MainDocumentPart!;
                    bool footer = scenario == "sectionFooter";
                    var type = scenario == "sectionFirst" ? HeaderFooterValues.First :
                        scenario == "sectionEven" ? HeaderFooterValues.Even : HeaderFooterValues.Default;
                    if (scenario == "sectionEven") main.AddNewPart<DocumentSettingsPart>().Settings = new Settings(new EvenAndOddHeaders());
                    SectionProperties Section(string id) {
                        var section = new SectionProperties();
                        if (footer) section.Append(new FooterReference { Type = type, Id = id });
                        else section.Append(new HeaderReference { Type = type, Id = id });
                        if (scenario == "sectionFirst") section.Append(new TitlePage());
                        return section;
                    }
                    Run Image(OpenXmlPart partOwner, ImagePart image, string name) {
                        using var data = File.OpenRead(Path.Combine(_directoryWithImages, name + ".png"));
                        image.FeedData(data);
                        return new Run(new Picture(new V.Shape(new V.ImageData { RelationshipId = partOwner.GetIdOfPart(image) })
                            { Id = name, Style = "width:60pt;height:20pt" }));
                    }
                    string Story(bool second) {
                        OpenXmlPart part = footer ? main.AddNewPart<FooterPart>() : main.AddNewPart<HeaderPart>();
                        var line = Line(edited ? second ? "Other" : "Acme edited" : "Acme original");
                        if (!edited || !second) line.Append(Image(part, part is HeaderPart hp ? hp.AddImagePart(ImagePartType.Png) :
                            ((FooterPart)part).AddImagePart(ImagePartType.Png), "EvotecLogo"));
                        Element block = line;
                        if (scenario == "sectionBox") block = new Paragraph(new Run(new Picture(new V.Shape(new V.TextBox(
                            new TextBoxContent(line))) { Id = "Box", Style = "width:150pt;height:60pt" })));
                        if (scenario == "sectionNested") block = Grid(Row(Grid(Row(line)), Line("End")));
                        if (part is HeaderPart headerPart) headerPart.Header = new Header(block);
                        else ((FooterPart)part).Footer = new Footer(block);
                        return main.GetIdOfPart(part);
                    }
                    var first = Story(false);
                    var second = edited || scenario == "sectionSeparate" ? Story(true) : first;
                    var start = Line("First");
                    if (edited) start.Append(Image(main, main.AddImagePart(ImagePartType.Png), "BackgroundImage"));
                    start.PrependChild(new ParagraphProperties(Section(first)));
                    body.Append(start, Line("Second"), Section(second));
                    continue;
                }
                switch (scenario) {
                    case "drawings":
                        if (edited) body.Append(Line("Replacement"));
                        else body.Append(Label("North"), Label("South"));
                        break;
                    case "groupBesideBox":
                    case "groupPicture":
                        if (!edited) {
                            var main = package.MainDocumentPart!;
                            var part = main.AddImagePart(ImagePartType.Png);
                            using (var stream = File.OpenRead(Path.Combine(_directoryWithImages, "EvotecLogo.png"))) part.FeedData(stream);
                            var image = new V.Shape(new V.ImageData { RelationshipId = main.GetIdOfPart(part) }) { Id = "Logo", Style = "width:100;height:40" };
                            var link = main.AddHyperlinkRelationship(new System.Uri("https://example.org/credit"), true);
                            var label = new Paragraph(new Hyperlink(new Run(new Text("Photo"))) { Id = link.Id }, new Run(new Text(" credit")));
                            var credit = new V.Shape(new V.TextBox(new TextBoxContent(label))) { Id = "Credit", Style = "top:40;width:100;height:20" };
                            body.Append(new Paragraph(new Run(new Picture(new V.Group(image, credit) { Style = "width:100pt;height:60pt", CoordinateSize = "100,60" }))));
                        }
                        var end = Line("End");
                        if (scenario == "groupBesideBox") {
                            end = Label("End");
                            end.Elements<Run>().Last().Remove();
                        }
                        if (!edited && scenario == "groupBesideBox") body.Elements<Paragraph>().Single().Append(end.FirstChild!.CloneNode(true));
                        else body.Append(end);
                        break;
                    case "deletedBoxLogo":
                        if (!edited) {
                            using (var seed = WordDocument.Create(prefix + "_box.docx")) {
                                seed.AddParagraph().AddTextBox("Logo", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                                seed.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                                seed.Save();
                            }
                            using var boxFile = WordprocessingDocument.Open(prefix + "_box.docx", false);
                            var seedMain = boxFile.MainDocumentPart!;
                            var holder = seedMain.Document.Body!.Elements<Paragraph>().First().CloneNode(true);
                            var drawing = seedMain.Document.Body!.Elements<Paragraph>().Last(p => p.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Any())
                                .Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single().CloneNode(true);
                            var blip = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single();
                            var part = package.MainDocumentPart!.AddPart((ImagePart)seedMain.GetPartById(blip.Embed!.Value!));
                            blip.Embed = package.MainDocumentPart.GetIdOfPart(part);
                            var box = holder.Descendants<TextBoxContent>().First();
                            box.RemoveAllChildren();
                            box.Append(new Paragraph(new Run(drawing)));
                            body.Append(holder);
                        }
                        body.Append(Line("End"));
                        break;
                    case "drawingFallback":
                    case "cellDrawing":
                        using (var seed = WordDocument.Create(prefix + "_seed.docx")) {
                            seed.AddParagraph().AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                            seed.Save();
                        }
                        using (var seed = WordprocessingDocument.Open(prefix + "_seed.docx", false)) {
                            var line = seed.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First();
                            var alternate = line.Descendants<DocumentFormat.OpenXml.AlternateContent>().Single();
                            alternate.RemoveAllChildren<DocumentFormat.OpenXml.AlternateContentFallback>();
                            alternate.Append(new DocumentFormat.OpenXml.AlternateContentFallback(new Picture(
                                new V.Shape(new V.TextBox(new TextBoxContent(Line("Address")))) { Id = "Address", Style = "width:90pt;height:24pt" })));
                            if (scenario == "drawingFallback") {
                                var retained = new Run(new Picture(new V.Shape(new V.TextBox(new TextBoxContent(Grid(Row(Line("Office"))))))
                                    { Id = "Office", Style = "width:90pt;height:24pt" }));
                                body.Append(new Paragraph(retained, edited ? new Run(new Text("City")) : alternate.Parent!.CloneNode(true)));
                            } else body.Append(Grid(Row(edited ? Line("City") : line.CloneNode(true))));
                        }
                        break;
                    case "block":
                        if (edited) body.Append(Line("New title"), Line("New value"));
                        else body.Append(Group(Line("Old title"), Line("Old value")));
                        break;
                    case "nestedReplacedControl":
                    case "nestedRemovedControl":
                        var boundary = Grid(Row(Line("Retained")));
                        body.Append(Grid(!edited ? Row(Group(Line("Original")), boundary, Line("End")) :
                            scenario == "nestedReplacedControl" ? Row(Line("Replacement"), boundary, Line("End")) : Row(boundary, Line("End"))));
                        break;
                    case "insertedArtwork": {
                        var owner = package.MainDocumentPart!;
                        var inner = new Paragraph();
                        if (!edited) {
                            var artLogo = owner.AddImagePart(ImagePartType.Png);
                            using var data = File.OpenRead(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                            artLogo.FeedData(data);
                            inner.Append(new Run(new Picture(new V.Shape(new V.ImageData { RelationshipId = owner.GetIdOfPart(artLogo) })
                                { Id = "Logo", Style = "width:30pt;height:10pt" })));
                        }
                        var frame = new V.Shape(new V.TextBox(new TextBoxContent(inner))) { Id = "Frame", Style = "width:100pt;height:40pt" };
                        var artwork = Line(edited ? "Artwork" : "Office contact details Original");
                        var banner = owner.AddImagePart(ImagePartType.Png);
                        using (var stream = File.OpenRead(Path.Combine(_directoryWithImages, edited ? "BackgroundImage.png" : "EvotecLogo.png"))) banner.FeedData(stream);
                        var outside = new V.Shape(new V.ImageData { RelationshipId = owner.GetIdOfPart(banner) }) { Id = "Banner", Style = "width:100;height:40" };
                        artwork.Append(new Run(new Picture(new V.Group(outside, frame) { Style = "width:100pt;height:60pt", CoordinateSize = "100,60" })));
                        body.Append(edited ? Grid(Row(artwork), Row(Line("Office contact details Revised"))) : Grid(Row(artwork)));
                        break;
                    }
                    case "wrappedCustom":
                    case "wrappedChoice":
                    case "wrappedFallback":
                    case "wrappedControl":
                    case "wrappedAddedTable":
                    case "wrappedInsertedCell":
                        var lineInCell = Line(edited ? "Revised" : "Original");
                        Element wrapped = new CustomXmlBlock(lineInCell) { Element = "item" };
                        if (scenario is "wrappedChoice" or "wrappedFallback") {
                            bool fallback = scenario == "wrappedFallback";
                            lineInCell.Remove();
                            var selected = new DocumentFormat.OpenXml.AlternateContentChoice(fallback ? Line("Unused") : lineInCell)
                                { Requires = "feature" };
                            selected.AddNamespaceDeclaration("feature", fallback ? "urn:example:future" :
                                "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
                            wrapped = new DocumentFormat.OpenXml.AlternateContent(selected,
                                new DocumentFormat.OpenXml.AlternateContentFallback(fallback ? lineInCell : Line("Unused")));
                        }
                        if (scenario == "wrappedInsertedCell") {
                            var retainedRow = Row(Line("Anchor"));
                            if (edited) retainedRow.Append(new TableCell(wrapped, Grid(Row(Line("New"))), Line("End")));
                            body.Append(Grid(retainedRow));
                        } else if (scenario == "wrappedControl") body.Append(Grid(Row(edited ? wrapped : Group(Line("Original")))));
                        else if (scenario == "wrappedAddedTable" && !edited) body.Append(Grid(Row(wrapped, Line("End"))));
                        else body.Append(Grid(Row(wrapped, Grid(Row(Line("Retained"))), Line("End"))));
                        break;
                    case "fallbackTable":
                        var choice = new DocumentFormat.OpenXml.AlternateContentChoice(Grid(Row(Line("Unavailable")))) { Requires = "future" };
                        choice.AddNamespaceDeclaration("future", "urn:example:future");
                        body.Append(new DocumentFormat.OpenXml.AlternateContent(choice,
                            new DocumentFormat.OpenXml.AlternateContentFallback(Grid(Row(Line(edited ? "Updated" : "Original"))))));
                        break;
                    case "nestedLast":
                        body.Append(Grid(edited ? Row(Line("Start"), Line("Extra"), Line("Finish")) :
                            Row(Line("Start"), Grid(Row(Line("Phone"))), Line("Finish"))));
                        break;
                    case "nestedPicture":
                    case "cellPicture":
                    case "inlineBesidePicture":
                    case "keptPicture":
                    case "logoToCell":
                    case "logoFromCell":
                    case "logoFromMultiCell":
                    case "logoFromNestedCell":
                    case "logoToNestedCell":
                    case "rowPicture":
                    case "rowPictureReverse":
                    case "controlToRow":
                    case "rowToControl":
                    case "twoCellPictures":
                    case "removedNestedLogo":
                    case "mixedPicture":
                    case "deletedCellLogo":
                        if (scenario == "deletedCellLogo" && edited) {
                            body.Append(Grid(Row(Line("New")), Row(Line("Original"))));
                            break;
                        }
                        if (scenario == "removedNestedLogo" && edited) {
                            body.Append(Line("End"));
                            break;
                        }
                        if (scenario == "nestedPicture" && edited) {
                            body.Append(Grid(Row(Line("Start"), Grid(Row(Line("Phone"))), Line("Address"))));
                            break;
                        }
                        if (scenario == "cellPicture" && edited) {
                            body.Append(Grid(Row(Line("Updated"))));
                            break;
                        }
                        var picturePart = package.MainDocumentPart!.AddImagePart(ImagePartType.Png);
                        using (var stream = File.OpenRead(Path.Combine(_directoryWithImages, "EvotecLogo.png"))) picturePart.FeedData(stream);
                        var picture = new Picture(new V.Shape(new V.ImageData { RelationshipId = package.MainDocumentPart.GetIdOfPart(picturePart) })
                            { Id = "OfficeLogo", Style = "width:100pt;height:40pt" });
                        var logo = new Paragraph(new Run(picture, new Text(edited ? "Updated" : "Original")));
                        if (scenario == "deletedCellLogo") body.Append(Grid(Row(logo)));
                        else if (scenario.StartsWith("logo", System.StringComparison.Ordinal)) {
                            bool inCell = edited == scenario.StartsWith("logoTo", System.StringComparison.Ordinal);
                            var cell = Row(inCell ? logo : Line("Office"));
                            if (scenario == "logoFromMultiCell") cell.GetFirstChild<TableCell>()!.Append(Line("Address"));
                            if (scenario.Contains("Nested")) cell = Row(Grid(cell), Line("Address"));
                            body.Append(Grid(cell, Row(Line("Anchor"))));
                            if (!inCell) body.Append(Group(logo));
                        } else if (scenario == "removedNestedLogo") {
                            body.Append(Grid(Row(Grid(Row(logo)), Line("Details"))), Line("End"));
                        } else if (scenario is "controlToRow" or "rowToControl") {
                            if (edited == (scenario == "controlToRow")) body.Append(Grid(Row(logo), Row(Line("Anchor"))));
                            else body.Append(Grid(Row(Line("Anchor"))), Group(logo));
                        } else if (scenario == "twoCellPictures") {
                            var anchor = Row(Line("Anchor"));
                            var contact = Line("Contact");
                            var secondLogo = picture.CloneNode(true);
                            secondLogo.Elements<V.Shape>().Single().Id = "ContactLogo";
                            contact.Append(new Run(secondLogo));
                            body.Append(edited ? Grid(Row(contact), Row(logo), anchor) : Grid(Row(Group(contact, logo)), anchor));
                        } else if (scenario is "rowPicture" or "rowPictureReverse") {
                            var anchor = Row(Line("Anchor"));
                            body.Append(edited == (scenario == "rowPicture") ? Grid(Row(logo), anchor) : Grid(anchor, Row(Group(logo))));
                        } else if (scenario == "mixedPicture") body.Append(Grid(Row(logo, Grid(Row(Line("Phone"))), Line("Email"))));
                        else if (scenario == "nestedPicture") body.Append(Grid(Row(Line("Start"), Grid(Row(Line("Phone"))),
                            Line("Address"), Line("Website"), logo, Line("Email"))));
                        else if (scenario == "inlineBesidePicture" && !edited) {
                            logo.Append(new SdtRun(new SdtProperties(new Tag { Val = "Contact" }), new SdtContentRun(new Run(new Text("Website")))));
                            body.Append(Grid(Row(logo)));
                        } else body.Append(Grid(Row(edited ? logo : Group(logo))));
                        break;
                    case "cellMarkers":
                    case "cellNotes":
                    case "cellMath":
                    case "cellCaption":
                        if (edited) body.Append(Grid(Row(Line("Updated"))));
                        else {
                            var owner = package.MainDocumentPart!;
                            var content = Line("Original");
                            if (scenario == "cellMarkers") {
                                owner.AddNewPart<WordprocessingCommentsPart>().Comments = new Comments(new Comment(Line("Review")) { Id = "2", Author = "Editor" });
                                content.PrependChild(new CommentRangeStart { Id = "2" });
                                content.PrependChild(new BookmarkStart { Name = "Contact", Id = "1" });
                                content.Append(new CommentRangeEnd { Id = "2" }, new Run(new CommentReference { Id = "2" }), new BookmarkEnd { Id = "1" });
                            } else if (scenario == "cellNotes") {
                                owner.AddNewPart<FootnotesPart>().Footnotes = new Footnotes(new Footnote(Line("First note")) { Id = 1 });
                                owner.AddNewPart<EndnotesPart>().Endnotes = new Endnotes(new Endnote(Line("Last note")) { Id = 1 });
                                content.Append(new Run(new FootnoteReference { Id = 1 }), new Run(new EndnoteReference { Id = 1 }));
                            } else if (scenario == "cellMath") {
                                content.Append(new M.OfficeMath(new M.Run(new M.Text("x+y"))));
                            } else content = Label("North");
                            body.Append(Grid(Row(Group(content))));
                        }
                        break;
                    case "removedControlCell":
                        var kept = Row(Line("Keep"));
                        if (!edited) kept.Append(new TableCell(Group(Line("Original"))));
                        var changed = Grid(kept);
                        if (!edited) changed.GetFirstChild<TableGrid>()!.Append(new GridColumn { Width = "4000" });
                        body.Append(changed);
                        break;
                    case "nestedCellLink":
                    case "cellLink":
                    case "cellField":
                    case "removedControlRow":
                    case "removedControlTable":
                        var records = Grid();
                        if (scenario == "removedControlRow") records.Append(Row(Line("Keep")));
                        if (!edited) {
                            var address = package.MainDocumentPart!.AddHyperlinkRelationship(new System.Uri("https://example.org/contact"), true);
                            var value = scenario == "cellField" ? new Paragraph(
                                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }), new Run(new FieldCode(" AUTHOR ")),
                                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }), new Run(new Text("Original")),
                                new Run(new FieldChar { FieldCharType = FieldCharValues.End })) :
                                new Paragraph(new Hyperlink(new Run(new Text("Original"))) { Id = address.Id });
                            records.Append(Row(scenario == "nestedCellLink" ? Group(Group(value)) : Group(value)));
                        } else if (scenario is "cellLink" or "nestedCellLink" or "cellField") records.Append(Row(Line("Updated")));
                        if (scenario == "removedControlTable" && edited) body.Append(Line("Outside"));
                        else body.Append(records);
                        break;
                    case "cellBlock":
                    case "removedTable":
                        if (scenario == "removedTable" && edited) body.Append(Line("Outside"));
                        else body.Append(Grid(Row(edited ? Line("Replacement") : Group(Line("Original")))));
                        break;
                    case "equation":
                        body.Append(Line("Calculation"), edited ? new Paragraph() : new Paragraph(
                            new M.Paragraph(new M.OfficeMath(new M.Run(new M.Text("x+y"))))));
                        break;
                    case "headerControl":
                        var header = package.MainDocumentPart!.AddNewPart<HeaderPart>();
                        header.Header = new Header(edited ? Line("Updated") : Group(Line("Original")));
                        body.Append(Line("Body"), new SectionProperties(new HeaderReference {
                            Type = HeaderFooterValues.Default, Id = package.MainDocumentPart.GetIdOfPart(header)
                        }));
                        break;
                    case "nestedAfter":
                        var contacts = Row(Line("Address"), Grid(Row(Line("Phone"))), Line("Email"));
                        if (!edited) contacts.GetFirstChild<TableCell>()!.Append(Line("Website"));
                        body.Append(Grid(contacts));
                        break;
                    case "nestedContact":
                        if (edited) body.Append(Grid(Row(Line("Office"), Grid(Row(Line("Phone"))), Line("Email"))));
                        else body.Append(Grid(Row(Line("Address"))), Grid(Row(Line("Website"))));
                        break;
                    case "nestedDeeper":
                        body.Append(Grid(edited ? Row(Line("Address")) : Row(Line("Home"),
                            Grid(Row(Line("Office"), Grid(Row(Line("Phone"))), Line("Email"))), Line("Website"))));
                        break;
                    case "fieldRow":
                        if (!edited) body.Append(Grid(Row(Line("Obsolete"))));
                        var table = Grid(Row(Line("Keep")), Row(Line("Also keep")));
                        if (!edited) table.Append(Row(new Paragraph(
                            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                            new Run(new FieldCode(" FORMCHECKBOX ")),
                            new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
                            new Run(new Text("Consent")))));
                        body.Append(table);
                        break;
                    default:
                        bool nested = scenario == "nestedRetained" || edited == (scenario == "nestedAdded");
                        var row = nested ? Row(Line(edited ? "Office" : "Home"), Grid(Row(Line("Phone"))), Line("Email")) : Row(Line("Address"));
                        body.Append(Grid(Row(Line("Contact")), row, Row(Line("End"))));
                        break;
                }
            }

            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var expected = WordprocessingDocument.Open(accept ? target : source, false);
                using var resolved = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                static string Visible(Body body) => string.Concat(body.Descendants().Where(e => e is Text or M.Text)
                    .Where(e => !e.Ancestors<DocumentFormat.OpenXml.AlternateContentFallback>().Any()).Select(e => e.InnerText));
                var original = expected.MainDocumentPart!.Document.Body!;
                var actual = resolved.MainDocumentPart!.Document.Body!;
                if (scenario is "wrappedFallback" or "fallbackTable") {
                    // Only the version that is read stays in the redline.
                    var alternate = original.Descendants<DocumentFormat.OpenXml.AlternateContent>().Single();
                    foreach (var read in alternate.GetFirstChild<DocumentFormat.OpenXml.AlternateContentFallback>()!.ChildElements) alternate.InsertBeforeSelf(read.CloneNode(true));
                    alternate.Remove();
                }
                if (accept && scenario is "cellMarkers" or "cellNotes" or "cellMath" or "cellCaption" or "cellPicture" or "keptPicture") {
                    Assert.Empty(actual.Descendants<SdtBlock>());
                }
                if (!accept && scenario is "cellMarkers" or "cellNotes" or "cellMath" or "cellCaption") {
                    var restored = Assert.Single(actual.Descendants<SdtBlock>());
                    var owner = resolved.MainDocumentPart;
                    if (scenario == "cellMarkers") {
                        var mark = restored.Descendants<BookmarkStart>().Single();
                        Assert.Equal("Contact", mark.Name!.Value);
                        Assert.Equal(mark.Id!.Value, restored.Descendants<BookmarkEnd>().Single().Id!.Value);
                        var id = restored.Descendants<CommentReference>().Single().Id!.Value;
                        Assert.Equal(id, restored.Descendants<CommentRangeStart>().Single().Id!.Value);
                        Assert.Equal(id, restored.Descendants<CommentRangeEnd>().Single().Id!.Value);
                        Assert.Equal("Review", owner.WordprocessingCommentsPart!.Comments!.Elements<Comment>().Single(c => c.Id!.Value == id).InnerText);
                    } else if (scenario == "cellNotes") {
                        var first = restored.Descendants<FootnoteReference>().Single().Id!.Value;
                        var last = restored.Descendants<EndnoteReference>().Single().Id!.Value;
                        Assert.Contains("First note", owner.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(n => n.Id!.Value == first).InnerText);
                        Assert.Contains("Last note", owner.EndnotesPart!.Endnotes!.Elements<Endnote>().Single(n => n.Id!.Value == last).InnerText);
                    } else if (scenario == "cellMath") Assert.Equal("x+y", restored.Descendants<M.OfficeMath>().Single().InnerText);
                    else Assert.Equal("North", restored.Descendants<TextBoxContent>().Single().InnerText);
                }
                if (scenario is "nestedReplacedControl" or "nestedRemovedControl") {
                    Assert.Equal(original.Descendants<SdtBlock>().Select(c => c.InnerText), actual.Descendants<SdtBlock>().Select(c => c.InnerText));
                }
                if (scenario == "insertedArtwork") {
                    static string[] Artwork(MainDocumentPart main) => main.Document.Descendants<V.ImageData>().Select(image => {
                        using var stream = main.GetPartById(image.RelationshipId!.Value!).GetStream();
                        using var hash = System.Security.Cryptography.SHA256.Create();
                        return image.Ancestors<TableRow>().First().InnerText + "/" + image.Ancestors<TextBoxContent>().Any() +
                            "/" + System.Convert.ToBase64String(hash.ComputeHash(stream));
                    }).ToArray();
                    Assert.Equal(Artwork(expected.MainDocumentPart), Artwork(resolved.MainDocumentPart));
                }
                if (scenario.StartsWith("wrapped", System.StringComparison.Ordinal)) {
                    static string[] CellLines(Body content) => content.Descendants<Paragraph>()
                        .Where(p => p.InnerText.Length > 0 && p.InnerText != "Unused")
                        .Select(p => p.Ancestors<TableCell>().Count() + "/" + p.InnerText).ToArray();
                    Assert.Equal(CellLines(original), CellLines(actual));
                    if (scenario == "wrappedControl" && !accept)
                        Assert.Equal("Original", actual.Descendants<SdtBlock>().Single().InnerText);
                }
                if (scenario == "fallbackTable") Assert.Equal(original.Descendants<Table>().Single().InnerText, actual.Descendants<Table>().Single().InnerText);
                if (scenario == "inlineBesidePicture") {
                    if (accept) Assert.Empty(actual.Descendants<SdtRun>());
                    else Assert.Equal("Website", actual.Descendants<SdtRun>().Single().InnerText);
                }
                if (scenario.StartsWith("logo", System.StringComparison.Ordinal) || scenario is "controlToRow" or "rowToControl" or "twoCellPictures" or "removedNestedLogo") {
                    static (bool Control, int CellDepth, string Text)[] Owners(Body body) => body.Descendants<V.ImageData>()
                        .Select(image => (image.Ancestors<SdtBlock>().Any(), image.Ancestors<TableCell>().Count(),
                            image.Ancestors<Paragraph>().First().InnerText)).ToArray();
                    Assert.Equal(Owners(original), Owners(actual));
                    foreach (var image in actual.Descendants<V.ImageData>()) {
                        var id = image.RelationshipId!.Value!;
                        Assert.IsType<ImagePart>(resolved.MainDocumentPart.GetPartById(id));
                    }
                }
                if (scenario is "rowPicture" or "rowPictureReverse" or "mixedPicture" or "nestedPicture" or "cellPicture" or "keptPicture" or "inlineBesidePicture") {
                    static byte[] Logo(MainDocumentPart main) {
                        var id = main.Document.Descendants<V.ImageData>().Single().RelationshipId!.Value!;
                        using var data = main.GetPartById(id).GetStream();
                        using var bytes = new MemoryStream();
                        data.CopyTo(bytes);
                        return bytes.ToArray();
                    }
                    if (accept && scenario is "cellPicture" or "nestedPicture") Assert.Empty(actual.Descendants<V.ImageData>());
                    else {
                        Assert.Equal(Logo(expected.MainDocumentPart), Logo(resolved.MainDocumentPart));
                        var image = actual.Descendants<V.ImageData>().Single();
                        Assert.NotEmpty(image.Ancestors<TableCell>());
                        if (scenario is "rowPicture" or "rowPictureReverse") {
                            var expectedImage = original.Descendants<V.ImageData>().Single();
                            Assert.Equal(expectedImage.Ancestors<TableRow>().Single().InnerText, image.Ancestors<TableRow>().Single().InnerText);
                            Assert.Equal(expectedImage.Ancestors<SdtBlock>().Any(), image.Ancestors<SdtBlock>().Any());
                        }
                        if (scenario == "cellPicture") Assert.NotEmpty(image.Ancestors<SdtBlock>());
                    }
                }
                if (scenario is "cellLink" or "nestedCellLink" or "cellField" or "removedControlRow" or "removedControlTable") {
                    if (accept) Assert.Empty(actual.Descendants<SdtBlock>());
                    else {
                        var restored = Assert.Single(actual.Descendants<TableCell>().SelectMany(c => c.Elements<SdtBlock>()));
                        Assert.Equal("Section", restored.SdtProperties!.GetFirstChild<Tag>()!.Val!.Value);
                        if (scenario == "nestedCellLink") Assert.Single(restored.Descendants<SdtBlock>());
                        if (scenario == "cellField") Assert.Equal(" AUTHOR ", restored.Descendants<FieldCode>().Single().InnerText);
                        else {
                            var id = restored.Descendants<Hyperlink>().Single().Id!.Value;
                            Assert.Equal("https://example.org/contact", resolved.MainDocumentPart.HyperlinkRelationships.Single(r => r.Id == id).Uri.AbsoluteUri);
                        }
                        Assert.Equal("Original", restored.Ancestors<TableCell>().Single().InnerText.Replace(" AUTHOR ", ""));
                    }
                }
                if (scenario == "removedControlCell") {
                    Assert.Equal(original.Descendants<TableCell>().Select(c => c.InnerText), actual.Descendants<TableCell>().Select(c => c.InnerText));
                    if (!accept) Assert.Equal("Original", actual.Descendants<TableCell>().Last().Elements<SdtBlock>().Single().InnerText);
                }
                if (scenario == "deletedCellLogo") Assert.Equal(original.Descendants<V.ImageData>().Select(x => x.Ancestors<TableRow>().First().InnerText),
                    actual.Descendants<V.ImageData>().Select(x => x.Ancestors<TableRow>().First().InnerText));
                if (scenario == "deletedBoxLogo") Assert.Equal(original.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Select(x => x.Ancestors<TextBoxContent>().Any()),
                    actual.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Select(x => x.Ancestors<TextBoxContent>().Any()));
                if (scenario.StartsWith("section", System.StringComparison.Ordinal)) {
                    // A redline has an empty default header beside the footer.
                    string[] Stories(MainDocumentPart main) => main.Document.Descendants<SectionProperties>().Select(section => {
                        var id = scenario == "sectionFooter" ? section.GetFirstChild<FooterReference>()!.Id! : section.GetFirstChild<HeaderReference>()!.Id!;
                        var part = main.GetPartById(id.Value!);
                        var root = part.RootElement!;
                        var pictures = root.Descendants<V.ImageData>().Select(image => {
                            using var stream = part.GetPartById(image.RelationshipId!.Value!).GetStream();
                            using var hash = System.Security.Cryptography.SHA256.Create();
                            return System.Convert.ToBase64String(hash.ComputeHash(stream));
                        });
                        return root.InnerText + string.Join(",", pictures);
                    }).ToArray();
                    Assert.Equal(Stories(expected.MainDocumentPart), Stories(resolved.MainDocumentPart));
                    Assert.Equal(original.Descendants<V.ImageData>().Any(), actual.Descendants<V.ImageData>().Any());
                }
                Assert.Equal(Visible(original), Visible(actual));
                if (scenario == "headerControl") Assert.Equal(expected.MainDocumentPart.HeaderParts.Single().Header!.InnerText,
                    resolved.MainDocumentPart.HeaderParts.Single().Header!.InnerText);
                if (scenario is "groupPicture" or "groupBesideBox") {
                    Assert.Empty(actual.Descendants<TextBoxContent>().SelectMany(box => box.Descendants<V.ImageData>()));
                    Assert.Equal(original.Descendants<V.ImageData>().Any(), actual.Descendants<V.ImageData>().Any());
                    if (!accept) {
                        var id = actual.Descendants<Hyperlink>().Single().Id!.Value;
                        Assert.Equal("https://example.org/credit", resolved.MainDocumentPart.HyperlinkRelationships.Single(r => r.Id == id).Uri.AbsoluteUri);
                    }
                }
                if (scenario == "equation") Assert.Equal(original.Descendants<M.OfficeMath>().Select(m => m.InnerText),
                    actual.Descendants<M.OfficeMath>().Select(m => m.InnerText));
                if (scenario.StartsWith("nested", System.StringComparison.Ordinal)) {
                    Assert.Equal(original.Descendants<Table>().Select(t => t.InnerText), actual.Descendants<Table>().Select(t => t.InnerText));
                }
            }
        }
    }
}
