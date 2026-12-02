using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(true, false)]
        [InlineData(false, false)]
        [InlineData(true, true)]
        [InlineData(false, true)]
        public void Test_RunningStoryFieldVisibleResultSurvivesSaveAndReopen(bool header, bool complex) {
            const string expected = "Cached\tDraft\nNext\nFinal\u2011\u00adEnd";
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                WordHeaderFooter story = header ? source.PageSetup.Header : source.PageSetup.Footer;
                Paragraph paragraph = story.AddParagraph()._paragraph;
                var cached = new Run(new Text("Cached"), new TabChar(), new Text("Draft"),
                    new Break(), new Text("Next"), new CarriageReturn(), new Text("Final"),
                    new NoBreakHyphen(), new SoftHyphen(), new Text("End"));
                if (complex) {
                    cached.PrependChild(new FieldChar { FieldCharType = FieldCharValues.Separate });
                    paragraph.Append(FieldCarrierMarker(FieldCharValues.Begin), new Run(new FieldCode(" TITLE ")),
                        cached, FieldCarrierMarker(FieldCharValues.End));
                } else {
                    paragraph.Append(new SimpleField(cached) { Instruction = " TITLE " });
                }
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            WordHeaderFooter reopened = header ? document.PageSetup.Header : document.PageSetup.Footer;
            WordField field = Assert.Single(reopened.Fields);
            Assert.Equal(expected, field.Text);
            field.Text = "Updated";
            Assert.Equal("Updated", field.Text);

            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            WordHeaderFooter updated = header ? saved.PageSetup.Header : saved.PageSetup.Footer;
            Assert.Equal("Updated", Assert.Single(updated.Fields).Text);
#if NET
            Assert.True(document.IsSdkDeferred);
            Assert.True(saved.IsSdkDeferred);
#endif
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_BareIndexInAnInsertionSurvivesSaveAndReopen(bool pageBreakAfter) {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                var insertion = new InsertedRun(FieldCarrierMarker(FieldCharValues.Begin), new Run(new FieldCode(" INDEX ")),
                    FieldCarrierMarker(FieldCharValues.Separate), new Run(new Text("Cached index")),
                    FieldCarrierMarker(FieldCharValues.End)) { Id = "3", Author = "Editor" };
                Run suffix = pageBreakAfter ? new Run(new Break { Type = BreakValues.Page }) : new Run(new Text("After index"));
                source.AddParagraph("Before index")._paragraph.Append(insertion, suffix);
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            Assert.IsType<WordTableOfContent>(document.TableOfContent);
            using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));

            Assert.IsType<WordTableOfContent>(reopened.TableOfContent);
            Assert.Equal("Cached index", Assert.Single(reopened.InspectFields(), field => field.FieldType == WordFieldType.Index).ResultText);
#if NET
            Assert.True(document.IsSdkDeferred);
            Assert.True(reopened.IsSdkDeferred);
#endif
            Body body = reopened._wordprocessingDocument.MainDocumentPart!.Document.Body!;
            SdtBlock block = Assert.Single(body.Elements<SdtBlock>());
            InsertedRun carrier = Assert.Single(block.Descendants<InsertedRun>());
            Assert.Equal("Editor", carrier.Author!.Value);
            Assert.Equal("3", carrier.Id!.Value);
            if (pageBreakAfter) {
                Assert.Equal(BreakValues.Page, Assert.Single(body.Elements<Paragraph>().SelectMany(paragraph => paragraph.Descendants<Break>())).Type!.Value);
            } else {
                Assert.Equal(new[] { "Before index", "After index" }, body.Elements<Paragraph>().Select(paragraph => paragraph.InnerText));
            }
        }

        [Fact]
        public void Test_BareIndexInAnInsertionWithTrailingTextLeavesTheCarrierInPlace() {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                var insertion = new InsertedRun(FieldCarrierMarker(FieldCharValues.Begin), new Run(new FieldCode(" INDEX ")),
                    FieldCarrierMarker(FieldCharValues.Separate), new Run(new Text("Cached index")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }, new Text("Keep inside insertion"))) {
                    Id = "3", Author = "Editor"
                };
                source.AddParagraph()._paragraph.Append(insertion);
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            Assert.Null(document.TableOfContent);
            using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Body body = reopened._wordprocessingDocument.MainDocumentPart!.Document.Body!;
            Assert.Empty(body.Elements<SdtBlock>());
            Assert.Equal("Keep inside insertion",
                Assert.Single(body.Descendants<InsertedRun>()).Descendants<Text>().Last().Text);
        }

        private static Run FieldCarrierMarker(FieldCharValues type) => new(new FieldChar { FieldCharType = type });
    }
}
