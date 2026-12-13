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
        [InlineData("cellDrawing")]
        [InlineData("block")]
        [InlineData("cellBlock")]
        [InlineData("removedTable")]
        [InlineData("equation")]
        [InlineData("nestedAdded")]
        [InlineData("nestedRemoved")]
        [InlineData("nestedRetained")]
        [InlineData("nestedDeeper")]
        [InlineData("nestedAfter")]
        [InlineData("nestedContact")]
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
                switch (scenario) {
                    case "drawings":
                        if (edited) body.Append(Line("Replacement"));
                        else body.Append(Label("North"), Label("South"));
                        break;
                    case "groupPicture":
                        if (edited) body.Append(Line("End"));
                        else {
                            var main = package.MainDocumentPart!;
                            var part = main.AddImagePart(ImagePartType.Png);
                            using (var stream = File.OpenRead(Path.Combine(_directoryWithImages, "EvotecLogo.png"))) part.FeedData(stream);
                            var image = new V.Shape(new V.ImageData { RelationshipId = main.GetIdOfPart(part) }) { Id = "Logo", Style = "width:100;height:40" };
                            var link = main.AddHyperlinkRelationship(new System.Uri("https://example.org/credit"), true);
                            var label = new Paragraph(new Hyperlink(new Run(new Text("Photo"))) { Id = link.Id }, new Run(new Text(" credit")));
                            var credit = new V.Shape(new V.TextBox(new TextBoxContent(label))) { Id = "Credit", Style = "top:40;width:100;height:20" };
                            body.Append(new Paragraph(new Run(new Picture(new V.Group(image, credit) { Style = "width:100pt;height:60pt", CoordinateSize = "100,60" }))), Line("End"));
                        }
                        break;
                    case "cellDrawing":
                        using (var seed = WordDocument.Create(prefix + "_seed.docx")) {
                            seed.AddParagraph().AddTextBox("Address", WordImageTextWrapping.Square);
                            seed.Save();
                        }
                        using (var seed = WordprocessingDocument.Open(prefix + "_seed.docx", false)) {
                            var line = seed.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First();
                            var alternate = line.Descendants<DocumentFormat.OpenXml.AlternateContent>().Single();
                            alternate.RemoveAllChildren<DocumentFormat.OpenXml.AlternateContentFallback>();
                            alternate.Append(new DocumentFormat.OpenXml.AlternateContentFallback(new Picture(
                                new V.Shape(new V.TextBox(new TextBoxContent(Line("Address")))) { Id = "Address", Style = "width:90pt;height:24pt" })));
                            body.Append(Grid(Row(edited ? Line("City") : line.CloneNode(true))));
                        }
                        break;
                    case "block":
                        if (edited) body.Append(Line("New title"), Line("New value"));
                        else body.Append(Group(Line("Old title"), Line("Old value")));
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
                Assert.Equal(Visible(original), Visible(actual));
                if (scenario == "headerControl") Assert.Equal(expected.MainDocumentPart.HeaderParts.Single().Header!.InnerText,
                    resolved.MainDocumentPart.HeaderParts.Single().Header!.InnerText);
                if (scenario == "groupPicture") {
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
