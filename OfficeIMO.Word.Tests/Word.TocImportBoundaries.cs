using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("intervening table")]
        [InlineData("wrapped simple field")]
        [InlineData("different field boundaries in alternate branches")]
        public void Test_BareIndexLeavesAnUnsplitRangeInPlace(string shape) {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                Paragraph first = source.AddParagraph()._paragraph;
                if (shape == "wrapped simple field") {
                    first.Append(new AlternateContent(
                        new AlternateContentChoice(new Run(new Text("Before")), new SimpleField(new Run(new Text("Old index"))) {
                            Instruction = " INDEX "
                        }, new Run(new Text("After"))) { Requires = "w14" },
                        new AlternateContentFallback(new Run(new Text("Fallback")))));
                } else if (shape == "different field boundaries in alternate branches") {
                    first.Append(TocImportFieldMarker(FieldCharValues.Begin), new Run(new FieldCode(" INDEX ")),
                        TocImportFieldMarker(FieldCharValues.Separate),
                        new AlternateContent(
                            new AlternateContentChoice(new Run(new Text("Old index"))) { Requires = "w14" },
                            new AlternateContentFallback(TocImportFieldMarker(FieldCharValues.End),
                                new Run(new Text("Keep this fallback")), TocImportFieldMarker(FieldCharValues.Begin),
                                new Run(new FieldCode(" AUTHOR ")), TocImportFieldMarker(FieldCharValues.Separate))),
                        TocImportFieldMarker(FieldCharValues.End));
                } else {
                    first.Append(TocImportFieldMarker(FieldCharValues.Begin), new Run(new FieldCode(" INDEX ")),
                        TocImportFieldMarker(FieldCharValues.Separate));
                    source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Table in the existing result";
                    source.AddParagraph()._paragraph.Append(TocImportFieldMarker(FieldCharValues.End));
                }
                bytes = source.ToBytes();
            }

            using WordDocument reference = WordDocument.Load(new MemoryStream(bytes));
            string expected = reference._wordprocessingDocument.MainDocumentPart!.Document.Body!.OuterXml;
            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            Assert.Null(document.TableOfContent);
#if NET
            Assert.True(document.IsSdkDeferred);
#endif
            Assert.Equal(expected, document._wordprocessingDocument.MainDocumentPart!.Document.Body!.OuterXml);
        }

        [Fact]
        public void Test_BareIndexRefreshPreservesTheFollowingBookmarkEnd() {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                source.AddParagraph("Bookmark start")._paragraph.PrependChild(new BookmarkStart { Id = "42", Name = "Range" });
                source.AddParagraph()._paragraph.Append(new SimpleField(new Run(new Text("Old index"))) { Instruction = " INDEX " },
                    new BookmarkEnd { Id = "42" });
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            Assert.IsType<WordTableOfContent>(document.TableOfContent).RefreshIndex();
            var body = document._wordprocessingDocument.MainDocumentPart!.Document.Body!;
            Assert.Equal("42", Assert.Single(body.Descendants<BookmarkEnd>()).Id!.Value);
            Assert.Single(Assert.Single(body.Elements<Paragraph>(), paragraph => paragraph.Elements<BookmarkEnd>().Any()).Elements<BookmarkEnd>());
        }

        [Fact]
        public void Test_BareIndexRefreshSplitsAtTheOuterFieldEnd() {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                source.AddParagraph()._paragraph.Append(TocImportFieldMarker(FieldCharValues.Begin),
                    new Run(new FieldCode(" INDEX ")), TocImportFieldMarker(FieldCharValues.Separate),
                    TocImportFieldMarker(FieldCharValues.Begin), new Run(new FieldCode(" PAGE ")),
                    TocImportFieldMarker(FieldCharValues.Separate), new Run(new Text("Old result")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End },
                        new FieldChar { FieldCharType = FieldCharValues.End }, new Text("After index")));
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            Assert.IsType<WordTableOfContent>(document.TableOfContent).RefreshIndex();
            var body = document._wordprocessingDocument.MainDocumentPart!.Document.Body!;
            Paragraph suffix = Assert.Single(body.Elements<Paragraph>());
            Assert.Equal("After index", suffix.InnerText);
            Assert.Empty(suffix.Descendants<FieldChar>());
        }

        [Fact]
        public void Test_BareIndexRefreshPreservesAdjacentFieldsThatShareRuns() {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                source.AddParagraph()._paragraph.Append(TocImportFieldMarker(FieldCharValues.Begin),
                    new Run(new FieldCode(" AUTHOR ")), TocImportFieldMarker(FieldCharValues.Separate), new Run(new Text("Ada")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }, new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" INDEX ")), TocImportFieldMarker(FieldCharValues.Separate), new Run(new Text("Old index")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }, new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" PAGE ")), TocImportFieldMarker(FieldCharValues.Separate), new Run(new Text("1")),
                    TocImportFieldMarker(FieldCharValues.End));
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            Assert.IsType<WordTableOfContent>(document.TableOfContent).RefreshIndex();
            var adjacentFields = document.InspectFields().Where(field => field.FieldType is WordFieldType.Author or WordFieldType.Page).ToArray();
            Assert.Equal(new[] { "Ada", "1" }, adjacentFields.Select(field => field.ResultText));
            var body = document._wordprocessingDocument.MainDocumentPart!.Document.Body!;
            Assert.All(body.Elements<Paragraph>(), paragraph => Assert.Equal(
                new[] { FieldCharValues.Begin, FieldCharValues.Separate, FieldCharValues.End },
                paragraph.Descendants<FieldChar>().Select(marker => marker.FieldCharType!.Value)));
        }

        [Fact]
        public void Test_OddEvenHeadersAreInsertedBeforeTheUiCompatibilitySetting() {
            byte[] bytes;
            using (WordDocument source = WordDocument.Create()) {
                Settings settings = source._wordprocessingDocument.MainDocumentPart!.DocumentSettingsPart!.Settings!;
                settings.RemoveAllChildren();
                settings.Append(new UICompatibleWith97To2003());
                bytes = source.ToBytes();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            document.PageSetup.DifferentOddAndEvenPages = true;
            using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Settings result = reopened._wordprocessingDocument.MainDocumentPart!.DocumentSettingsPart!.Settings!;
            Assert.Collection(result.ChildElements, element => Assert.IsType<EvenAndOddHeaders>(element),
                element => Assert.IsType<UICompatibleWith97To2003>(element));
        }

        private static Run TocImportFieldMarker(FieldCharValues type) => new(new FieldChar { FieldCharType = type });
    }
}
