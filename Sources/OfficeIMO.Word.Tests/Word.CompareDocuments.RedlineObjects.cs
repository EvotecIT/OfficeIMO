using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareTracksACommentWithTheTextItIsOn(bool added) {
            const string plain = "<w:p><w:r><w:t>Keep this.</w:t></w:r></w:p>";
            const string commented = "<w:p><w:r><w:t xml:space=\"preserve\">Keep this. </w:t></w:r><w:commentRangeStart w:id=\"4\"/><w:r><w:t>Extra words.</w:t></w:r>" +
                "<w:commentRangeEnd w:id=\"4\"/><w:r><w:commentReference w:id=\"4\"/></w:r></w:p>";
            string output = CompareObjectBodies(added ? plain : commented, added ? commented : plain, $"comment_{added}", out _, out _);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                CommentReference reference = redline.MainDocumentPart!.Document.Descendants<CommentReference>().Single();
                Assert.Equal(added, reference.Ancestors<InsertedRun>().Any());
                Assert.Equal(!added, reference.Ancestors<DeletedRun>().Any());
            }
            Assert.Equal(added ? 1 : 0, Comments(ResolveRedline(output, output, accept: true)));
            Assert.Equal(added ? 0 : 1, Comments(ResolveRedline(output, output, accept: false)));

            static int Comments(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                int references = package.MainDocumentPart!.Document.Descendants<CommentReference>().Count();
                Assert.Equal(references, package.MainDocumentPart.WordprocessingCommentsPart?.Comments?.Elements<Comment>().Count() ?? 0);
                return references;
            }
        }

        [Fact]
        public void CompareDeletesATextBoxWithItsText() {
            const string box = "<w:p><w:r><w:pict><v:shape id=\"box\" style=\"width:100pt;height:50pt\"><v:textbox><w:txbxContent>" +
                "<w:p><w:r><w:t>First box line</w:t></w:r></w:p><w:p><w:r><w:t>Second box line</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";
            const string start = "<w:p><w:r><w:t>Opening words</w:t></w:r></w:p>", end = "<w:p><w:r><w:t>Closing words</w:t></w:r></w:p>";
            string output = CompareObjectBodies(start + box + end, start + end, "box", out _, out _);

            Assert.Equal("Opening words|Closing words", BodyLines(ResolveRedline(output, output, accept: true), out int kept));
            Assert.Equal(0, kept);
            Assert.Equal("Opening words|First box lineSecond box line|Closing words", BodyLines(ResolveRedline(output, output, accept: false), out int restored));
            Assert.Equal(1, restored);
        }

        [Fact]
        public void CompareKeepsTextReplacedByATextBox() {
            const string box = "<w:p><w:r><w:pict><v:shape id=\"box\" style=\"width:100pt;height:50pt\"><v:textbox><w:txbxContent>" +
                "<w:p><w:r><w:t>First box line</w:t></w:r></w:p><w:p><w:r><w:t>Second box line</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";
            string output = CompareObjectBodies("<w:p><w:r><w:t>Words: 12</w:t></w:r></w:p><w:p><w:r><w:t>Pages: 3</w:t></w:r></w:p>", box, "box_added", out _, out _);

            Assert.Equal("First box lineSecond box line", BodyLines(ResolveRedline(output, output, accept: true), out int kept).Trim('|'));
            Assert.Equal(1, kept);
            Assert.Equal("Words: 12|Pages: 3", BodyLines(ResolveRedline(output, output, accept: false), out int restored).Trim('|'));
            Assert.Equal(0, restored);
        }

        [Fact]
        public void CompareKeepsTextReplacedByANewContentControl() {
            const string start = "<w:p><w:r><w:t>Opening words</w:t></w:r></w:p>", end = "<w:p><w:r><w:t>Closing words</w:t></w:r></w:p>";
            string output = CompareObjectBodies(start + "<w:p><w:r><w:t>Original remark</w:t></w:r></w:p>" + end,
                start + "<w:sdt><w:sdtPr><w:id w:val=\"41\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Contents</w:t></w:r></w:p></w:sdtContent></w:sdt>" + end,
                "new_control", out _, out _);

            Assert.Equal("Opening words|Contents|Closing words", BodyLines(ResolveRedline(output, output, accept: true), out _));
            // The control itself has no revision, so it stays behind without text.
            Assert.Equal("Opening words|Original remark|Closing words", BodyLines(ResolveRedline(output, output, accept: false), out _).Replace("||", "|"));
        }

        [Fact]
        public void CompareRestoresATextBoxOfARemovedControl() {
            const string control = "<w:sdt><w:sdtPr><w:id w:val=\"41\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:pict><v:shape id=\"box\" style=\"width:100pt;height:50pt\"><v:textbox><w:txbxContent>" +
                "<w:sdt><w:sdtPr><w:alias w:val=\"Author\"/><w:id w:val=\"42\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Author name</w:t></w:r></w:p></w:sdtContent></w:sdt>" +
                "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:sdtContent></w:sdt>";
            const string start = "<w:p><w:r><w:t>Opening words</w:t></w:r></w:p>", end = "<w:p><w:r><w:t>Closing words</w:t></w:r></w:p>";
            string output = CompareObjectBodies(start + control + end, start + end, "box_control", out _, out _);

            BodyLines(ResolveRedline(output, output, accept: true), out int kept);
            Assert.Equal(0, kept);
            Assert.Equal("Opening words|Author name|Closing words", BodyLines(ResolveRedline(output, output, accept: false), out int restored));
            Assert.Equal(1, restored);
        }

        private static string BodyLines(string path, out int boxes) {
            using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
            Body body = package.MainDocumentPart!.Document.Body!;
            boxes = body.Descendants<TextBoxContent>().Count();
            return string.Join("|", body.Descendants<Paragraph>().Where(paragraph => !paragraph.Ancestors<TextBoxContent>().Any()).Select(paragraph => paragraph.InnerText));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareTracksAnAddedOrRemovedChart(bool added) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_redline_object_chart_{added}_");
            string plain = prefix + "plain.docx", charted = prefix + "charted.docx", output = prefix + "output.docx";
            using (WordDocument document = WordDocument.Create(plain)) {
                document.AddParagraph("Sales");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(charted)) {
                document.AddParagraph("Sales");
                document.AddChart(OfficeIMO.OfficeChartType.Pie, new OfficeIMO.OfficeChartData(new[] { "A" }, new[] { new OfficeIMO.OfficeSeries("Plan", new[] { 1d }) }));
                document.Save();
            }
            WordDocumentComparer.Compare(added ? plain : charted, added ? charted : plain, output);

            Assert.Equal(added ? 1 : 0, Charts(ResolveRedline(output, output, accept: true)));
            Assert.Equal(added ? 0 : 1, Charts(ResolveRedline(output, output, accept: false)));

            static int Charts(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                MainDocumentPart main = package.MainDocumentPart!;
                return main.Document.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Count(chart => main.GetPartById(chart.Id!.Value!) is ChartPart);
            }
        }

        [Fact]
        public void CompareKeepsTabsAndNoteReferencesInChangedCells() {
            static string Table(string content) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>" + content + "</w:p></w:tc></w:tr></w:tbl><w:p/>";
            string output = CompareObjectBodies(
                Table("<w:r><w:t>Office</w:t></w:r><w:r><w:tab/><w:t>Male</w:t></w:r>"),
                Table("<w:r><w:t>Partner Egypt</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r>"), "cell", out string sourcePath, out string targetPath);

            Assert.Equal(CellContent(targetPath), CellContent(ResolveRedline(output, output, accept: true)));
            Assert.Equal(CellContent(sourcePath), CellContent(ResolveRedline(output, output, accept: false)));

            static string CellContent(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return string.Concat(package.MainDocumentPart!.Document.Descendants<TableCell>().Single().Descendants<Run>().SelectMany(run => run.ChildElements)
                    .Where(node => node is not RunProperties).Select(node => node is Text ? node.InnerText : $"<{node.LocalName}>"));
            }
        }

        private string CompareObjectBodies(string source, string target, string name, out string sourcePath, out string targetPath) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_redline_object_{name}_");
            Write(sourcePath = prefix + "source.docx", source);
            Write(targetPath = prefix + "target.docx", target);
            string output = prefix + "output.docx";
            WordDocumentComparer.Compare(sourcePath, targetPath, output);
            return output;

            static void Write(string path, string body) {
                using WordprocessingDocument package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
                MainDocumentPart main = package.AddMainDocumentPart();
                main.Document = new Document($"<w:document {LinkMarkupNamespaces} xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:body>{body}<w:sectPr/></w:body></w:document>");
                if (body.Contains("w:commentReference")) {
                    main.AddNewPart<WordprocessingCommentsPart>().Comments =
                        new Comments(new Comment(new Paragraph(new Run(new Text("Why?")))) { Id = "4", Author = "Reviewer" });
                }
                if (body.Contains("w:footnoteReference")) {
                    main.AddNewPart<FootnotesPart>().Footnotes = new Footnotes(new Footnote(new Paragraph(new Run(new Text("A note")))) { Id = 1 });
                }
            }
        }
    }
}
