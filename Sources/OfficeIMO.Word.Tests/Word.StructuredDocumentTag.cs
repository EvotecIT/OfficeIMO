using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_AddingStructuredDocumentTag() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControl.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var sdt = document.AddStructuredDocumentTag("Hello world", "Alias1");

                Assert.True(document.StructuredDocumentTags.Count == 1);
                Assert.True(document.ParagraphsStructuredDocumentTags.Count == 1);
                Assert.Equal("Hello world", sdt.Text);

                document.Save();

                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.StructuredDocumentTags.Count == 1);
                Assert.Equal("Hello world", document.StructuredDocumentTags[0].Text);

                document.StructuredDocumentTags[0].Text = "Changed";
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal("Changed", document.StructuredDocumentTags[0].Text);
            }
        }

        [Fact]
        public void Test_StructuredDocumentTagWithTag() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControlTag.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var sdt = document.AddStructuredDocumentTag("Hello", "Alias1", "Tag1");

                Assert.Equal("Tag1", sdt.Tag);
                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var loaded = document.GetContentControl<WordStructuredDocumentTag>("Tag1", WordContentControlFormKey.Tag);
                Assert.NotNull(loaded);
                Assert.Equal("Hello", loaded.Text);

                loaded.Text = "Updated";
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal("Updated", document.StructuredDocumentTags[0].Text);
                Assert.Equal("Tag1", document.StructuredDocumentTags[0].Tag);
            }
        }

        [Fact]
        public void Test_StructuredDocumentTagGetByAlias() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControlAlias.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var sdt = document.AddStructuredDocumentTag("Hello", "Alias100", "Tag100");

                Assert.NotNull(document.GetContentControl<WordStructuredDocumentTag>("Alias100", WordContentControlFormKey.Alias));
                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var alias = document.GetContentControl<WordStructuredDocumentTag>("Alias100", WordContentControlFormKey.Alias);
                Assert.NotNull(alias);
                alias.Text = "Updated";
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal("Updated", document.StructuredDocumentTags[0].Text);
                Assert.Equal("Tag100", document.StructuredDocumentTags[0].Tag);
            }
        }

        [Fact]
        public void ContentControlReadsExplicitlyDisabledBoldAndItalic() {
            using WordDocument document = WordDocument.Create();
            WordParagraph host = document.AddParagraph();
            host.Edit(paragraph => paragraph.Append(new SdtRun(new SdtProperties(),
                new SdtContentRun(new Run(new RunProperties(new Bold { Val = false }, new Italic { Val = false }), new Text("Plain"))))));

            var tag = Assert.Single(document.StructuredDocumentTags);
            Assert.False(tag.Bold);
            Assert.False(tag.Italic);
            tag.Bold = true;
            tag.Italic = true;
            Assert.True(tag.Bold);
            Assert.True(tag.Italic);
        }

        [Fact]
        public void Test_StructuredDocumentTagFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControlFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var para1 = document.AddParagraph("Formatted:");
                var sdt1 = para1.AddStructuredDocumentTag("Styled", "AliasProps", "TagProps");
                sdt1.Bold = true;
                sdt1.Italic = true;
                sdt1.UnderlineStyle = OfficeTextDecorationStyle.Single;
                sdt1.FontFamily = "Calibri";
                sdt1.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                sdt1.Color = OfficeColor.Parse("2F5597");
                sdt1.Highlight = WordHighlightColor.Yellow;

                var para2 = document.AddParagraph("Formatted fluent:");
                para2.AddStructuredDocumentTag("Fluent", "AliasFluent", "TagFluent")
                    .Bold()
                    .Italic()
                    .UnderlineStyle(OfficeTextDecorationStyle.Single)
                    .FontFamily("Calibri")
                    .FontSize(global::OfficeIMO.OfficeLength.Points(14))
                    .Color(OfficeColor.Parse("C00000"))
                    .Highlight(WordHighlightColor.LightGray);

                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var props = document.GetContentControl<WordStructuredDocumentTag>("TagProps", WordContentControlFormKey.Tag);
                Assert.NotNull(props);
                Assert.True(props!.Bold);
                Assert.True(props.Italic);
                Assert.Equal(OfficeTextDecorationStyle.Single, props.UnderlineStyle);
                Assert.Equal(12, props.FontSize?.ToPoints());
                Assert.Equal("Calibri", props.FontFamily);
                Assert.Equal(OfficeColor.Parse("2F5597"), props.Color);
                Assert.Equal(WordHighlightColor.Yellow, props.Highlight);

                var fluent = document.GetContentControl<WordStructuredDocumentTag>("TagFluent", WordContentControlFormKey.Tag);
                Assert.NotNull(fluent);
                Assert.True(fluent!.Bold);
                Assert.True(fluent.Italic);
                Assert.Equal(OfficeTextDecorationStyle.Single, fluent.UnderlineStyle);
                Assert.Equal(14, fluent.FontSize?.ToPoints());
                Assert.Equal("Calibri", fluent.FontFamily);
                Assert.Equal(OfficeColor.Parse("C00000"), fluent.Color);
                Assert.Equal(WordHighlightColor.LightGray, fluent.Highlight);
            }
        }

        [Fact]
        public void Test_SettingTextOnEmptyStructuredDocumentTag() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithEmptySdt.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var sdtRun = new SdtRun();

                var properties = new SdtProperties();
                properties.Append(new SdtId() { Val = new DocumentFormat.OpenXml.Int32Value(new System.Random().Next(1, int.MaxValue)) });
                sdtRun.Append(properties);
                sdtRun.Append(new SdtContentRun());

                WordParagraph host = document.AddParagraph();
                host.Edit(paragraph => {
                    paragraph.RemoveAllChildren<Run>();
                    paragraph.Append(sdtRun);
                });
                var wordParagraph = WordParagraph.WrapContentControl(document, host.ParagraphNode, host.ParagraphNode.Child(WordXml.W, "sdt"));
                SdtRun Sdt() => host.Xml().Elements<SdtRun>().Single();

                var sdt = wordParagraph.StructuredDocumentTag;
                Assert.NotNull(sdt);
                Assert.Null(sdt!.Text);

                sdt.Text = "New text";

                Assert.Equal("New text", sdt.Text);
                var run = Sdt().SdtContentRun?.GetFirstChild<Run>();
                Assert.NotNull(run);
                Assert.Equal("New text", run!.GetFirstChild<Text>()?.Text);

                wordParagraph.Text = "Paragraph setter text";

                Assert.Empty(Sdt().Elements<Run>());
                run = Sdt().SdtContentRun?.GetFirstChild<Run>();
                Assert.NotNull(run);
                Assert.Equal("Paragraph setter text", run!.GetFirstChild<Text>()?.Text);

                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.StructuredDocumentTags);
                Assert.Equal("Paragraph setter text", document.StructuredDocumentTags[0].Text);
            }
        }
    }
}
