using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains tests for repeating sections.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_AddingRepeatingSection() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithRepeatingSection.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var rs = document.AddParagraph().AddRepeatingSection("Section", "RS", "RSTag");

                Assert.Single(document.RepeatingSections);
                Assert.Equal("RS", rs.Alias);
                Assert.Equal("RSTag", rs.Tag);

                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.RepeatingSections);
                var control = document.GetContentControl<WordRepeatingSection>("RS", WordContentControlFormKey.Alias);
                Assert.NotNull(control);
                Assert.Equal("RSTag", document.GetContentControl<WordRepeatingSection>("RSTag", WordContentControlFormKey.Tag)?.Tag);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.RepeatingSections[0].Remove();
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.RepeatingSections);
            }
        }

        [Fact]
        public void RepeatingSectionsHoldWholeParagraphsBecauseWordRefusesThemInsideOne() {
            using WordDocument document = WordDocument.Create();
            WordParagraph empty = document.AddParagraph();
            empty.Alignment = OfficeAlignment.Center;
            empty.AddRepeatingSection("First", "First", "First").TextItems(new[] { "Rope", "Paint" });
            document.AddParagraph("Tools:").AddRepeatingSection("Second", "Second", "Second").TextItems(new[] { "Saw" });
            WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
            cell.Paragraphs[0].AddRepeatingSection("Third", "Third", "Third").TextItems(new[] { "Cell" });
            document.AddParagraph("After");
            empty.AddText(" and rope ladder");

            Assert.Equal(new[] { "First", "Second", "Third" }, document.RepeatingSections.Select(section => section.Tag));
            Assert.Equal(new[] { "Third" }, document.Tables[0].RepeatingSections.Select(section => section.Tag));
            Assert.Equal(2, document.ParagraphsRepeatingSections.Count);

            using var stream = new MemoryStream(document.ToBytes(), writable: false);
            using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package).Select(error => error.Description));
            Body body = package.MainDocumentPart!.Document!.Body!;
            Assert.Empty(body.Descendants<SdtRun>());
            Assert.IsType<SdtBlock>(Assert.Single(body.Descendants<TableCell>()).ChildElements.Single(child => child is not TableCellProperties));
            Assert.Equal(new[] { "Rope and rope ladder|Paint", "Tools:", "Saw" }, body.ChildElements.Take(3).Select(block =>
                string.Join("|", block is Paragraph paragraph ? new[] { paragraph.InnerText } : block.Descendants<Paragraph>().Select(paragraph => paragraph.InnerText))));
            Assert.All(body.GetFirstChild<SdtBlock>()!.Descendants<Paragraph>(), paragraph =>
                Assert.Equal(JustificationValues.Center, paragraph.ParagraphProperties!.Justification!.Val!.Value));
            Assert.Equal("First", body.Descendants<DocumentFormat.OpenXml.Office2013.Word.SectionTitle>().First().Val!.Value);
        }

        [Fact]
        public void ControlsInsideRepeatingSectionsAreFoundAndEditedInPlace() {
            using WordDocument document = WordDocument.Create();
            WordParagraph line = document.AddParagraph(string.Empty);
            line.AddRepeatingSection("Tasks", "Tasks", "Tasks");
            line.AddCheckBox(false, tag: "Accepted");
            WordParagraph cell = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
            cell.AddRepeatingSection("Cells", "Cells", "Cells");
            cell.AddCheckBox(true, tag: "InCell");
            WordHeader header = document.Sections[0].PageSetup.Header;
            WordParagraph top = header.AddParagraph();
            top.AddRepeatingSection("Top", "Top", "Top");
            top.AddCheckBox(true, tag: "InHeader");

            Assert.Equal(new[] { "Accepted", "InCell" }, document.CheckBoxes.Select(box => box.Tag));
            Assert.NotNull(document.GetContentControl<WordCheckBox>("Accepted", WordContentControlFormKey.Tag));
            Assert.Equal(new[] { "InCell" }, document.Tables[0].CheckBoxes.Select(box => box.Tag));
            Assert.Equal(new[] { "InHeader" }, header.CheckBoxes.Select(box => box.Tag));
            Assert.Equal(new[] { "Tasks", "Accepted", "Cells", "InCell" }, document.StructuredDocumentTags.Select(tag => tag.Tag));
            Assert.Single(document.Tables[0].RepeatingSections);
            Assert.Single(document.ParagraphsRepeatingSections);

            header.StructuredDocumentTags.Single(tag => tag.Tag == "Top").Bold = true;
            document.AddParagraph().AddRepeatingSection(tag: "Named");
            document.Sections[0].ParagraphsRepeatingSections.Single(paragraph => paragraph.RepeatingSection!.Tag == "Named").StructuredDocumentTag!.Text = "Updated";
            Assert.Equal(new[] { "Updated" }, document.RepeatingSections.Single(section => section.Tag == "Named").TextItems);

            using var stream = new MemoryStream(document.ToBytes(), writable: false);
            using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package).Select(error => error.Description));
            Assert.IsType<SdtBlock>(package.MainDocumentPart!.Document!.Body!.FirstChild); // The blank paragraph went into the section.
        }

        [Fact]
        public void ControlsInATableInsideARepeatingSectionAreListedOnce() {
            using WordDocument created = WordDocument.Create();
            WordTableCell outer = created.AddTable(1, 1).Rows[0].Cells[0];
            outer.Paragraphs[0].AddRepeatingSection("Outer", "Outer", "Outer");
            outer.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddCheckBox(true, tag: "Nested");
            using var stream = new MemoryStream();
            created.Save(stream);
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                TableCell cell = package.MainDocumentPart!.Document!.Body!.Descendants<TableCell>().First();
                Table nested = cell.Elements<Table>().Single();
                nested.Remove();
                cell.Descendants<SdtContentBlock>().Last().Append(nested, new Paragraph());
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(stream.ToArray()));
            Assert.Equal(new[] { "Nested" }, document.CheckBoxes.Select(box => box.Tag));
            Assert.Equal(new[] { "Nested" }, document.Tables[0].CheckBoxes.Select(box => box.Tag));
            Assert.Equal(1, document.StructuredDocumentTags.Count(tag => tag.Tag == "Nested"));
        }

        [Fact]
        public void CopiedItemsHaveNoIdentityOfTheFirstItem() {
            using WordDocument document = WordDocument.Create();
            WordParagraph line = document.AddParagraph();
            WordRepeatingSection section = line.AddRepeatingSection("Tasks", "Tasks", "Tasks");
            line.AddText("Rope").AddFootnote("Coiled.");
            line.AddComment("Which one?", "Robin Vale", "RV");
            WordBookmark.AddBookmark(line, "Rope");
            section.TextItems(new[] { "One", "Two", "Three" });

            using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            Body body = package.MainDocumentPart!.Document!.Body!;
            Assert.Single(body.Descendants<BookmarkStart>());
            Assert.Single(body.Descendants<BookmarkEnd>());
            Assert.Single(body.Descendants<CommentRangeStart>());
            Assert.Single(body.Descendants<CommentReference>());
            Assert.Single(body.Descendants<FootnoteReference>());
            Assert.Equal(new[] { "One", "Two", "Three" }, section.TextItems);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package).Select(error => error.Description));
        }

        [Fact]
        public void WritingItemTextKeepsNestedControlsAndTables() {
            const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"";
            static string Item(string label, string control, string cell) => "<w:sdt><w:sdtPr><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>" +
                $"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>{label}</w:t></w:r><w:r><w:t xml:space=\"preserve\"> now</w:t></w:r><w:sdt><w:sdtPr><w:tag w:val=\"Note\"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>{control}</w:t></w:r></w:sdtContent></w:sdt></w:p>" +
                $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>{cell}</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:sdtContent></w:sdt>";
            using WordDocument created = WordDocument.Create();
            WordRepeatingSection seed = created.AddParagraph().AddRepeatingSection("Tasks", "Tasks", "Tasks");
            WordNodeXml.Edit<SdtBlock>(created, seed.Node, block => block.GetFirstChild<SdtContentBlock>()!.InnerXml =
                (Item("Rope", "new", "3 m") + Item("Paint", "old", "2 l")).Replace("<w:sdt><w:sdtPr><w15", $"<w:sdt {W}><w:sdtPr><w15"));
            using WordDocument document = WordDocument.Load(new MemoryStream(created.ToBytes()));
            WordRepeatingSection section = Assert.Single(document.RepeatingSections);

            string before = WordNodeXml.Read<SdtBlock>(section.Node).OuterXml;
            Assert.Equal(new[] { "Rope now", "Paint now" }, section.TextItems);
            section.TextItems(section.TextItems);
            Assert.Equal(before, WordNodeXml.Read<SdtBlock>(section.Node).OuterXml);

            section.TextItems(new[] { "Sail", "Paint now", "Oil" });
            Assert.Equal(new[] { "Sail", "Paint now", "Oil" }, section.TextItems);
            Assert.Equal(new[] { "Sailnew3 m", "Paint nowold2 l", "Oilnew3 m" }, WordRepeatingSection.ReadVisibleItemTexts(section.Node));
            section.TextItems(new[] { "Sail" });
            Assert.Equal("Sailnew3 m", Assert.Single(WordRepeatingSection.ReadVisibleItemTexts(section.Node)));
            WordNodeXml.Edit<SdtBlock>(document, section.Node, block => block.GetFirstChild<SdtContentBlock>()!.RemoveAllChildren());
            section.TextItems(Array.Empty<string>());
            Assert.Single(WordNodeXml.Read<SdtBlock>(section.Node).Descendants<Paragraph>());
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void AnEmptyItemTextStaysEmptyBesideANestedControl() {
            using WordDocument document = WordDocument.Create();
            WordRepeatingSection section = document.AddParagraph().AddRepeatingSection("Tasks", "Tasks", "Tasks");
            WordNodeXml.Edit<SdtBlock>(document, section.Node, block => block.Descendants<Paragraph>().Single().InnerXml =
                "<w:sdt xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:sdtPr><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Keep</w:t></w:r></w:sdtContent></w:sdt>");
            Assert.Equal("Keep", Assert.Single(section.TextItems));

            section.TextItems(new[] { "" });

            Assert.Equal("", Assert.Single(section.TextItems));
            Assert.Equal("Keep", Assert.Single(WordRepeatingSection.ReadVisibleItemTexts(section.Node)));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void WritingItemTextKeepsTheCellsOfRepeatedRows() {
            using WordDocument created = WordDocument.Create();
            WordTable table = created.AddTable(1, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Rope";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "3 m";
            using var stream = new MemoryStream();
            created.Save(stream);
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                TableRow row = package.MainDocumentPart!.Document!.Body!.Descendants<TableRow>().Single();
                var item = new SdtRow(new SdtProperties(new DocumentFormat.OpenXml.Office2013.Word.SdtRepeatedSectionItem()), new SdtContentRow(row.CloneNode(true)));
                row.Parent!.ReplaceChild(new SdtRow(new SdtProperties(new Tag { Val = "Rows" }, new DocumentFormat.OpenXml.Office2013.Word.SdtRepeatedSection()), new SdtContentRow(item)), row);
            }
            using WordDocument document = WordDocument.Load(new MemoryStream(stream.ToArray()));
            OfficeIMO.OpenXml.Internal.OfficeXmlNode node = OfficeIMO.Word.OpenXml.WordXmlNodes.Descendants(WordConverterNodes.BodyNode(document)).First(element => element.LocalName == "sdt");
            var section = new WordRepeatingSection(document, node);

            section.SetTextItems(new[] { "Rope", "Paint" });
            Assert.Equal(new[] { "Rope", "Paint" }, section.TextItems);
            Assert.Equal(new[] { "Rope3 m", "Paint3 m" }, WordRepeatingSection.ReadVisibleItemTexts(section.Node));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void ARepeatingSectionInTheLastParagraphOfASectionStaysInThatSection() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("One");
            document.AddSection();
            document.AddParagraph("Two");
            WordParagraph last = document.Sections[0].Paragraphs.Last();
            last.AddRepeatingSection("Items", "Items", "Items").TextItems(new[] { "Rope" });

            Assert.Single(document.Sections[0].RepeatingSections);
            Assert.Empty(document.Sections[1].RepeatingSections);
            Assert.Equal(2, document.Sections.Count);
            Body body = WordPartXml.Body(document);
            OpenXmlElement boundary = Assert.Single(body.Elements<Paragraph>(), paragraph => paragraph.ParagraphProperties?.SectionProperties != null);
            Assert.True(body.GetFirstChild<SdtBlock>()!.IsBefore(boundary));
            Assert.Empty(body.Descendants<SdtBlock>().SelectMany(block => block.Descendants<SectionProperties>()));
        }
    }
}
