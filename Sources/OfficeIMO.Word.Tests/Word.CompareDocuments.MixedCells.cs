using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests {
    public partial class Word {
        public static IEnumerable<object[]> MixedCellChanges() {
            yield return new object[] { "holder", "edit", "", "" };
            yield return new object[] { "group", "edit", "", "" };
            string[] blocks = { "table", "control", "wrapper", "picture" };
            string[] edits = { "keep", "insert", "delete", "edit" };
            for (int i = 0; i < blocks.Length; i++) {
                foreach (string change in edits) {
                    yield return new object[] { blocks[i], change, "", "" };
                    foreach (string second in blocks.Where(block => block != blocks[i])) {
                        foreach (string other in edits) yield return new object[] { blocks[i], change, second, other };
                    }
                }
            }
            foreach (string wrapper in new[] { "customTable", "choiceTable", "fallbackTable" }) {
                foreach (string edit in edits) yield return new object[] { wrapper, edit, "", "" };
            }
        }

        [Theory]
        [MemberData(nameof(MixedCellChanges))]
        public void CompareMixedCellChanges(string first, string change, string second, string other) {
            var prefix = Path.Combine(_directoryWithFiles, $"mixed_{first}_{change}_{second}_{other}");
            static Paragraph Line(string value) => new Paragraph(new Run(new Text(value)));
            static Table Grid(TableCell cell) => new Table(new TableProperties(), new TableGrid(new GridColumn { Width = "4000" }), new TableRow(cell));
            string Create(bool edited) {
                var path = prefix + (edited ? "_target.docx" : "_source.docx");
                using var package = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
                var main = package.AddMainDocumentPart();
                var cell = new TableCell(Line(edited ? "Office revised" : "Office original"));
                main.Document = new Document(new Body(Grid(cell)));
                void Add(string kind, string edit) {
                    if (kind.Length == 0 || edit == "insert" && !edited || edit == "delete" && edited) return;
                    bool updated = edited && edit == "edit";
                    var line = Line(kind + (updated ? " revised" : " original"));
                    switch (kind) {
                        case "control":
                            cell.Append(new SdtBlock(new SdtProperties(new Tag { Val = "Contact" }), new SdtContentBlock(line)));
                            break;
                        case "wrapper":
                            cell.Append(new CustomXmlBlock(line) { Element = "item" });
                            break;
                        case "picture":
                            var image = main.AddImagePart(ImagePartType.Png);
                            using (var stream = File.OpenRead(Path.Combine(_directoryWithImages, updated ? "BackgroundImage.png" : "EvotecLogo.png"))) image.FeedData(stream);
                            var logo = new V.Shape(new V.ImageData { RelationshipId = main.GetIdOfPart(image) }) { Id = "Logo", Style = "width:30pt;height:12pt" };
                            var box = new V.Shape(new V.TextBox(new TextBoxContent(new Paragraph(new Run(new Picture(logo)))))) {
                                Id = "Contact", Style = "width:100pt;height:40pt"
                            };
                            cell.Append(new Paragraph(new Run(new Picture(box))));
                            break;
                        default:
                            var nested = Grid(new TableCell(line));
                            if (kind == "table") cell.Append(nested);
                            else if (kind == "customTable") cell.Append(new CustomXmlBlock(nested) { Element = "item" });
                            else {
                                bool fallback = kind == "fallbackTable";
                                var choice = new DocumentFormat.OpenXml.AlternateContentChoice(fallback ? Line("Unused") : nested) { Requires = "feature" };
                                choice.AddNamespaceDeclaration("feature", fallback ? "urn:example:future" :
                                    "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
                                cell.Append(new DocumentFormat.OpenXml.AlternateContent(choice,
                                    new DocumentFormat.OpenXml.AlternateContentFallback(fallback ? nested : Line("Unused"))));
                            }
                            break;
                    }
                }
                if (first is "group" or "holder") {
                    cell.RemoveAllChildren();
                    Add("picture", first == "group" ? "edit" : "keep");
                    var holder = cell.GetFirstChild<Paragraph>()!;
                    var logo = holder.Descendants<V.Shape>().Last();
                    var content = holder.Descendants<TextBoxContent>().Single();
                    if (first == "holder") {
                        logo.Remove();
                        content.RemoveAllChildren();
                        content.Append(Line("X"));
                        var picture = new Run(new Picture(logo));
                        if (edited) main.Document.Body!.GetFirstChild<Table>()!.Append(new TableRow(new TableCell(Line("Inserted"), new Paragraph(picture))));
                        else holder.Append(picture);
                        cell.Append(Line(edited ? "Z" : "Y"), Grid(new TableCell(Line("T"))));
                    } else {
                        var outer = (V.Shape)logo.CloneNode(true);
                        outer.Id = "Outer";
                        var box = holder.Descendants<V.Shape>().First();
                        box.Remove();
                        holder.Descendants<Picture>().First().Append(new V.Group(outer, box) { Style = "width:100pt;height:60pt", CoordinateSize = "100,60" });
                        if (!edited) {
                            holder.Remove();
                            main.Document.Body!.Append(new SdtBlock(new SdtProperties(new Tag { Val = "Art" }), new SdtContentBlock(holder)));
                        }
                    }
                } else Add(first, change);
                Add(second, other);
                cell.Append(Line("End"));
                return path;
            }

            static string[] Content(string path) {
                using var file = WordprocessingDocument.Open(path, false);
                var main = file.MainDocumentPart!;
                var result = new List<string>();
                foreach (var node in main.Document.Body!.Descendants()) {
                    if (node is Table) result.Add("table");
                    if (node is CustomXmlBlock wrapper) result.Add("wrapper:" + wrapper.InnerText);
                    if (node is TextBoxContent) result.Add("box");
                    if (node is SdtBlock control) result.Add("control:" + control.InnerText);
                    if (node is Paragraph p && !p.Descendants<TextBoxContent>().Any() && p.InnerText.Length != 0 && p.InnerText != "Unused")
                        result.Add(p.Ancestors<TableCell>().Count() + "/" + p.Ancestors<TextBoxContent>().Any() + "/" + p.InnerText);
                    if (node is V.ImageData picture) {
                        using var data = main.GetPartById(picture.RelationshipId!.Value!).GetStream();
                        using var hash = System.Security.Cryptography.SHA256.Create();
                        result.Add(picture.Ancestors<TableCell>().Count() + "/" + picture.Ancestors<TextBoxContent>().Any() +
                            "/" + System.Convert.ToBase64String(hash.ComputeHash(data)));
                    }
                }
                return result.ToArray();
            }

            string source = Create(false), target = Create(true), output = prefix + "_output.docx";
            WordDocumentComparer.Compare(source, target, output);
            string accepted = ResolveRedline(output, prefix, true), rejected = ResolveRedline(output, prefix, false);
            Assert.Equal(Content(target), Content(accepted));
            Assert.Equal(Content(source), Content(rejected));
        }
    }
}
