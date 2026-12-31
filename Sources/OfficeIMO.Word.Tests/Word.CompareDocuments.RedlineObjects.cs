using System.Text;
using System.Text.RegularExpressions;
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

        [Theory]
        [InlineData("Closing words")]
        [InlineData(null)]
        public void CompareKeepsTheParagraphOfARemovedPicture(string? closing) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_object_picture_");
            string sourcePath = prefix + "source.docx", targetPath = prefix + "target.docx", output = prefix + "output.docx";
            Write(sourcePath, pictured: true);
            Write(targetPath, pictured: false);
            WordDocumentComparer.Compare(sourcePath, targetPath, output);

            Assert.Equal(Paragraphs(targetPath), Paragraphs(ResolveRedline(output, output, accept: true)));
            Assert.Equal(Paragraphs(sourcePath), Paragraphs(ResolveRedline(output, output, accept: false)));

            void Write(string path, bool pictured) {
                using WordDocument document = WordDocument.Create(path);
                document.AddParagraph("Opening words");
                if (pictured) document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                if (closing != null) document.AddParagraph(closing);
                document.Save();
            }

            static string Paragraphs(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return string.Join("|", package.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Select(paragraph => paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any() ? "picture" : paragraph.InnerText));
            }
        }

        // "@" is a logo, "%" a photo and "#" starts a table cell.
        [Theory]
        // The same logo stays elsewhere, or comes back beside other text.
        [InlineData("Opening words|@Signed by the board|Closing words|@", "Opening words|Closing words|@")]
        [InlineData("Opening words|Signed by @ the board|Closing words|@", "Opening words|Closing words|@")]
        [InlineData("Opening words|Signed by the board@|Closing words|@", "Opening words|Closing words|@")]
        // The new picture stands in a table.
        [InlineData("@|Opening words|Closing words", "#%|Opening words|Closing words")]
        [InlineData("Opening words|@Signed by the board|Closing words", "#%|Opening words|Closing words")]
        [InlineData("Opening words|Closing words|@Signed by the board", "#%|Entirely new terms")]
        public void CompareReturnsARemovedPictureToItsOwnParagraph(string original, string edited) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_object_picture_home_");
            string sourcePath = prefix + "source.docx", targetPath = prefix + "target.docx", output = prefix + "output.docx";
            Write(sourcePath, original);
            Write(targetPath, edited);
            WordDocumentComparer.Compare(sourcePath, targetPath, output);

            Assert.Equal(edited, Read(ResolveRedline(output, output, accept: true)));
            Assert.Equal(original, Read(ResolveRedline(output, output, accept: false)));

            void Write(string path, string lines) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string line in lines.Split('|')) {
                    string text = line.TrimStart('#');
                    WordParagraph paragraph = line.StartsWith("#", StringComparison.Ordinal) ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : document.AddParagraph();
                    foreach (Match part in Regex.Matches(text, "[@%]|[^@%]+")) {
                        if (part.Value is "@" or "%") {
                            paragraph.AddImage(Path.Combine(_directoryWithImages, part.Value == "@" ? "EvotecLogo.png" : "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        } else {
                            paragraph.AddText(part.Value);
                        }
                    }
                }
                document.Save();
            }

            static string Read(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return string.Join("|", package.MainDocumentPart!.Document.Body!.Descendants<Paragraph>().Select(paragraph =>
                    (paragraph.Ancestors<TableCell>().Any() ? "#" : string.Empty) + string.Concat(paragraph.Descendants().Select(node => node switch {
                        Text text => text.Text,
                        DocumentFormat.OpenXml.Wordprocessing.Drawing drawing => drawing.InnerXml.Contains("Kulek") ? "%" : "@",
                        _ => string.Empty
                    }))));
            }
        }

        [Fact]
        public void CompareKeepsARemovedPictureAboveTheRemovedTableItStoodOn() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_object_picture_place_");
            string sourcePath = prefix + "source.docx", targetPath = prefix + "target.docx", output = prefix + "output.docx";
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Exchange rates";
                foreach (string line in new[] { "Course handbook", "Chapter one" }) document.AddParagraph(line);
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Press release number twelve");
                document.AddParagraph("Payments open on Monday");
                document.Save();
            }

            WordDocumentComparer.Compare(sourcePath, targetPath, output);

            using (WordprocessingDocument package = WordprocessingDocument.Open(output, false)) {
                OpenXmlElement picture = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Single(paragraph => paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                Table table = Assert.IsType<Table>(picture.NextSibling());
                Assert.Equal("Exchange rates", table.InnerText);
            }
            Assert.Equal(new[] { "Payments open on Monday", "Press release number twelve" }, Lines(ResolveRedline(output, output, accept: true)));
            Assert.Contains("Course handbook", Lines(ResolveRedline(output, output, accept: false)));

            static string[] Lines(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(paragraph => paragraph.InnerText)
                    .Where(text => text.Length > 0).OrderBy(text => text, StringComparer.Ordinal).ToArray();
            }
        }

        [Fact]
        public void CompareTracksHeaderAndFooterContentKeptInPartsOfOtherNames() {
            const string control = "<w:sdt><w:sdtPr><w:id w:val=\"51\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Page one</w:t></w:r></w:p></w:sdtContent></w:sdt>";
            const string shape = "<w:p><w:r><w:pict><v:rect id=\"line\" style=\"width:100pt;height:2pt\"/></w:pict></w:r></w:p>";
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_object_stories_");
            string sourcePath = prefix + "source.docx", targetPath = prefix + "target.docx", output = prefix + "output.docx";
            Write(sourcePath, "<w:p/>", control + "<w:p/>", footerFirst: false);
            Write(targetPath, shape, "<w:p/>", footerFirst: true);
            WordDocumentComparer.Compare(sourcePath, targetPath, output);

            Assert.Equal(("|1", ""), Stories(ResolveRedline(output, output, accept: true)));
            Assert.Equal(("|0", "Page one"), Stories(ResolveRedline(output, output, accept: false)));

            static void Write(string path, string header, string footer, bool footerFirst) {
                using WordprocessingDocument package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
                MainDocumentPart main = package.AddMainDocumentPart();
                const string names = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\"";
                if (footerFirst) main.AddNewPart<FooterPart>().Footer = new Footer($"<w:ftr {names}><w:p><w:r><w:t>First page</w:t></w:r></w:p></w:ftr>");
                FooterPart footerPart = main.AddNewPart<FooterPart>();
                footerPart.Footer = new Footer($"<w:ftr {names}>{footer}</w:ftr>");
                HeaderPart headerPart = main.AddNewPart<HeaderPart>();
                headerPart.Header = new Header($"<w:hdr {names}>{header}</w:hdr>");
                main.Document = new Document(new Body(new Paragraph(new Run(new Text("Body text"))), new SectionProperties(
                    new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) },
                    new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) })));
            }

            static (string Header, string Footer) Stories(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                MainDocumentPart main = package.MainDocumentPart!;
                SectionProperties section = main.Document.Descendants<SectionProperties>().Single();
                Header header = ((HeaderPart)main.GetPartById(section.Elements<HeaderReference>().Single().Id!.Value!)).Header!;
                Footer footer = ((FooterPart)main.GetPartById(section.Elements<FooterReference>().Single().Id!.Value!)).Footer!;
                return ($"{header.InnerText}|{header.Descendants<DocumentFormat.OpenXml.Vml.Rectangle>().Count()}", footer.InnerText);
            }
        }

        // Each story lists its paragraphs, blank ones too, with # for a table.
        [Theory]
        [InlineData("One day|Two days", "One day||Two days")]
        [InlineData("Quarterly results||||#|", "Quarterly results||#|")]
        [InlineData("Alpha beta gamma||Second original line|Third original line|Last original line", "New opening text|Other words entirely|Budget plan|Closing remark")]
        [InlineData("The world is big|", "Text||Quite different")]
        [InlineData("|Dickens wrote this line", "Achensee|Bergbahn|Wanderweg am See|Zuletzt")]
        public void CompareRestoresBlankParagraphsAroundReplacedText(string source, string target) {
            string output = CompareObjectBodies(Body(source), Body(target), "blanks", out string sourcePath, out string targetPath);

            Assert.Equal(BodyLines(targetPath, out _), BodyLines(ResolveRedline(output, output, accept: true), out _));
            Assert.Equal(BodyLines(sourcePath, out _), BodyLines(ResolveRedline(output, output, accept: false), out _));

            static string Body(string lines) => string.Concat(lines.Split('|').Select(line => line == "#"
                ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                : line.Length == 0 ? "<w:p/>" : $"<w:p><w:r><w:t>{line}</w:t></w:r></w:p>"));
        }

        // Each story lists its paragraphs: [x] is a text box alone in its paragraph, [x*] one with a picture in its fallback only,
        // {} a shape without text and # a table.
        [Theory]
        // Blank lines on both sides of a table that stays.
        [InlineData("Quartz timber river||#|Jungle basket candle", "Candle harbor zebra quartz|#|Lantern quartz ember amber||")]
        // A caption compared with unrelated new text.
        [InlineData("|[River zebra amber dragon]|Zebra harbor river|Dragon window lantern|Umbrella meadow", "Window saddle meadow|Zebra harbor river")]
        // Boxes of one size that differ in their text only.
        [InlineData("[Lantern window]|Yellow basket|#|Island zebra needle||Jungle quartz kettle", "#|=|Pepper zebra falcon|Island zebra needle|")]
        [InlineData("[Meadow quartz pepper timber]|[Saddle dragon velvet]|=", "Island timber falcon|Kettle falcon|Candle falcon needle|Zebra meadow saddle")]
        // A shape right before a table that stays.
        [InlineData("{}|#|Dragon quartz umbrella", "Needle timber|#|Garden island dragon")]
        // A picture for old versions only, and a blank caption that matches a blank line.
        [InlineData("Old text|[Results*]|Closing words", "New opening|Entirely other words")]
        [InlineData("Old text|[ ]|Closing words", "New opening| |Entirely other words")]
        public void CompareReturnsRemovedShapesToTheirParagraphs(string source, string target) {
            string output = CompareObjectBodies(Body(source), Body(target), "shapes", out string sourcePath, out string targetPath);

            Assert.Equal(target, Lines(ResolveRedline(output, output, accept: true)));
            Assert.Equal(source, Lines(ResolveRedline(output, output, accept: false)));

            static string Body(string lines) => string.Concat(lines.Split('|').Select(line => line == "#"
                ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                : "<w:p>" + string.Concat(System.Text.RegularExpressions.Regex.Split(line, @"(\{\}|\[[^\]]*\])").Where(part => part.Length != 0).Select(part =>
                    part == "=" ? "<w:r><w:br/></w:r>" : part == "{}" ? Shape(null) : part[0] == '[' ? Shape(part.Trim('[', ']')) : $"<w:r><w:t xml:space=\"preserve\">{part}</w:t></w:r>")) + "</w:p>"));

            static string Shape(string? caption) {
                string text = caption == null ? string.Empty
                    : $"<wps:txbx><w:txbxContent><w:p><w:r><w:t xml:space=\"preserve\">{caption.TrimEnd('*')}</w:t></w:r></w:p></w:txbxContent></wps:txbx>";
                string fallback = caption?.EndsWith("*", StringComparison.Ordinal) == true
                    ? "<mc:Fallback>" + Drawing("http://schemas.openxmlformats.org/drawingml/2006/picture", "<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:blipFill><a:blip/></pic:blipFill></pic:pic>") + "</mc:Fallback>" : string.Empty;
                return "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" Requires=\"wps\">" +
                    Drawing("http://schemas.microsoft.com/office/word/2010/wordprocessingShape", $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>{text}<wps:bodyPr/></wps:wsp>") +
                    $"</mc:Choice>{fallback}</mc:AlternateContent></w:r>";
            }

            static string Drawing(string uri, string content) =>
                "<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"914400\" cy=\"457200\"/><wp:docPr id=\"1\" name=\"Shape\"/>" +
                $"<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"{uri}\">{content}</a:graphicData></a:graphic></wp:inline></w:drawing>";

            static string Lines(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return string.Join("|", package.MainDocumentPart!.Document.Body!.ChildElements.Where(block => block is Paragraph or Table).Select(block => block is Table ? "#"
                    : string.Concat(block.Descendants().Where(node => !node.Ancestors<TextBoxContent>().Any()).Select(node => node switch {
                        Text plain => plain.Text,
                        Break => "=",
                        AlternateContent shape => !shape.Descendants<TextBoxContent>().Any() ? "{}"
                            : "[" + shape.Descendants<TextBoxContent>().First().InnerText + (shape.Descendants().Any(part => part.LocalName == "blip") ? "*]" : "]"),
                        _ => string.Empty
                    }))));
            }
        }

        // @ is a logo, % another picture, ~ a logo only in the fallback of a drawing this version can't read and # a table.
        [Theory]
        [InlineData("Intro line|Zebra words gone|@Report for the harbor|#|End", "Intro line|#|@Report for the airport|%|End")]
        [InlineData("Intro line|Zebra words gone|@Report for the harbor|#|%|End", "Intro line|#|@Report for the airport|End")]
        [InlineData("Start|~|End", "Start|End")]
        [InlineData("Start|~Caption|End", "Start|Caption|End")]
        public void CompareReturnsARemovedPictureOnce(string source, string target) {
            string output = CompareObjectBodies(Body(source), Body(target), "pictures", out _, out _);

            Assert.Equal(target, Lines(ResolveRedline(output, output, accept: true)));
            Assert.Equal(source.Replace('~', '@'), Lines(ResolveRedline(output, output, accept: false)));

            static string Body(string lines) => string.Concat(lines.Split('|').Select(line => line == "#"
                ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                : "<w:p>" + (line[0] == '@' ? Picture("rIdLogo") : line[0] == '%' ? Picture("rIdMap") : line[0] == '~' ? Fallback() : string.Empty) +
                  (line.TrimStart('@', '%', '~') is { Length: > 0 } text ? $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>" : string.Empty) + "</w:p>"));

            static string Picture(string id) => "<w:r>" + Drawing("http://schemas.openxmlformats.org/drawingml/2006/picture",
                "<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"P\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>" +
                $"<a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"{id}\"/></pic:blipFill><pic:spPr/></pic:pic>") + "</w:r>";

            static string Fallback() => "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:x=\"urn:example:unknown\" Requires=\"x\">" +
                Drawing("urn:example:unknown", "<x:thing/>") + "</mc:Choice><mc:Fallback><w:pict><v:shape style=\"width:72pt;height:36pt\">" +
                "<v:imagedata xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdLogo\"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>";

            static string Drawing(string uri, string content) =>
                "<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"914400\" cy=\"457200\"/><wp:docPr id=\"1\" name=\"Picture\"/>" +
                $"<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"{uri}\">{content}</a:graphicData></a:graphic></wp:inline></w:drawing>";

            static string Lines(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                MainDocumentPart main = package.MainDocumentPart!;
                return string.Join("|", main.Document.Body!.ChildElements.Where(block => block is Paragraph or Table).Select(block => block is Table ? "#"
                    : string.Concat(block.Descendants().Where(node => node.LocalName is "blip" or "imagedata").Select(node =>
                        Data(main.GetPartById(node.GetAttributes().Single(attribute => attribute.LocalName is "embed" or "id").Value!)).Contains("rIdMap") ? "%" : "@")) + block.InnerText));
            }

            static string Data(OpenXmlPart part) {
                using var reader = new StreamReader(part.GetStream(), Encoding.ASCII);
                return reader.ReadToEnd();
            }
        }

        [Fact]
        public void CompareKeepsTheCommentOfTextOnTheOtherSideOfATableWithoutTextTracking() {
            const string commented = "<w:p><w:commentRangeStart w:id=\"4\"/><w:r><w:t>Commented text</w:t></w:r><w:commentRangeEnd w:id=\"4\"/><w:r><w:commentReference w:id=\"4\"/></w:r></w:p>";
            const string table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
            const string end = "<w:p><w:r><w:t>End</w:t></w:r></w:p>";
            string output = CompareObjectBodies(commented + table + end, table + "<w:p><w:r><w:t>Commented text</w:t></w:r></w:p>" + end, "comment_apart", out _, out _,
                new WordComparisonOptions { TrackTextFindings = false });

            using WordprocessingDocument package = WordprocessingDocument.Open(output, false);
            CommentReference reference = Assert.Single(package.MainDocumentPart!.Document.Descendants<CommentReference>());
            Assert.Equal("Commented text", reference.Ancestors<Paragraph>().Single().InnerText);
        }

        [Fact]
        public void CompareKeepsAPageNumberBesideChangedBlanks() {
            static string Line(string before, string number, string after) => "<w:p><w:r><w:t xml:space=\"preserve\">" + before + "</w:t></w:r><w:fldSimple w:instr=\"PAGE\"><w:r><w:t xml:space=\"preserve\">" + number +
                "</w:t></w:r></w:fldSimple><w:r><w:t xml:space=\"preserve\">" + after + "</w:t></w:r></w:p>";
            string output = CompareObjectBodies(Line("Page ", "1", " of ten"), Line("Page       ", "1       ", "of       ten"), "number", out string sourcePath, out string targetPath);

            Assert.Equal(FieldResult(targetPath), FieldResult(ResolveRedline(output, output, accept: true)));
            Assert.Equal(FieldResult(sourcePath), FieldResult(ResolveRedline(output, output, accept: false)));

            static string FieldResult(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.InnerText.Replace("PAGE", string.Empty);
            }
        }

        [Fact]
        public void CompareRemovesARejectedTableWithABookmarkAroundItsRows() {
            const string table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:bookmarkStart w:id=\"7\" w:name=\"cells\"/><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr><w:bookmarkEnd w:id=\"7\"/></w:tbl>";
            string output = CompareObjectBodies("<w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p/>", "<w:p><w:r><w:t>Text</w:t></w:r></w:p>" + table + "<w:p/>", "table", out _, out _);

            using WordprocessingDocument package = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Empty(package.MainDocumentPart!.Document.Descendants<Table>());
        }

        private string CompareObjectBodies(string source, string target, string name, out string sourcePath, out string targetPath, WordComparisonOptions? options = null) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_redline_object_{name}_");
            Write(sourcePath = prefix + "source.docx", source);
            Write(targetPath = prefix + "target.docx", target);
            string output = prefix + "output.docx";
            WordDocumentComparer.Compare(sourcePath, targetPath, output, options);
            return output;

            static void Write(string path, string body) {
                using WordprocessingDocument package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
                MainDocumentPart main = package.AddMainDocumentPart();
                main.Document = new Document($"<w:document {LinkMarkupNamespaces} xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:body>{body}<w:sectPr/></w:body></w:document>");
                foreach (string id in new[] { "rIdLogo", "rIdMap" }.Where(id => body.Contains(id))) {
                    ImagePart picture = main.AddImagePart(ImagePartType.Png, id);
                    picture.FeedData(new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==").Concat(Encoding.ASCII.GetBytes(id)).ToArray()));
                }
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
