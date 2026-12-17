using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_GeneratedTableOfContentKeepsOwnedPackageThroughSave() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("First heading").Style = WordParagraphStyle.Heading1;
            WordTableOfContents toc = document.AddTableOfContents(title: "Contents", insertAtTop: true);
            toc.TextNoContent = "No headings";
            document.AddParagraph("Second heading").Style = WordParagraphStyle.Heading2;

#if NET
#endif
            byte[] bytes = document.ToBytes();
#if NET
#endif

            using WordDocument loaded = WordDocument.Load(new MemoryStream(bytes));
            WordTableOfContents stored = Assert.IsType<WordTableOfContents>(loaded.TableOfContents);
            Assert.Equal("Contents", stored.Text);
            Assert.Equal("No headings", stored.TextNoContent);
            Assert.Equal(2, loaded.InspectFields().Count(field => field.FieldType == WordFieldType.PageRef));
#if NET
#endif

            WordPartView glossaryPart = Assert.Single(WordPackageXml.Parts(loaded, WordPackageXml.GlossaryRelationshipType));
            WordPartXml.EditPart(loaded, glossaryPart, xml => new DocumentFormat.OpenXml.Wordprocessing.GlossaryDocument(xml), glossary => {
                Text placeholder = Assert.Single(glossary.Descendants<Text>(), text => text.Text == "No headings");
                placeholder.Text = "Updated through Open XML";
            });
            loaded.Dispose();
            Assert.Equal("Updated through Open XML", stored.TextNoContent);

            document.Dispose();
            Assert.Equal("No headings", toc.TextNoContent);
        }

        [Fact]
        public void Test_ReadingStoredTableOfContentLeavesFieldUpdatesDisabled() {
            byte[] bytes;
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Stored heading").Style = WordParagraphStyle.Heading1;
                document.AddTableOfContents();
                bytes = document.ToBytes();
            }
            using (WordDocument document = WordDocument.Load(new MemoryStream(bytes))) {
                WordPartXml.EditBody(document, body => {
                    foreach (var marker in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldChar>()) marker.Dirty = false;
                });
                document.Settings.UpdateFieldsOnOpen = false;
                bytes = document.ToBytes();
            }
            using WordDocument loaded = WordDocument.Load(new MemoryStream(bytes));
            Assert.IsType<WordTableOfContents>(loaded.TableOfContents);
            Assert.False(loaded.Settings.UpdateFieldsOnOpen);
            Assert.DoesNotContain(loaded.InspectFields(), field => field.IsDirty);
#if NET
#endif
        }

        [Fact]
        public void Test_CreatingWordDocumentWithTOC() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithTOC.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                Assert.True(document.Paragraphs.Count == 0, "Number of paragraphs during creation is wrong. Current: " + document.Paragraphs.Count);
                Assert.True(document.Tables.Count == 0, "Tables count matches");
                Assert.True(document.Lists.Count == 0, "List count matches");
                Assert.True(document.TableOfContents == null, "TableOfContent Should not be set");
                Assert.True(document.Settings.UpdateFieldsOnOpen == false, "UpdateFieldsOnOpen should not be set");

                WordTableOfContents wordTableContent = document.AddTableOfContents(WordTableOfContentsStyle.Template1);
                wordTableContent.Text = "This is Table of Contents";
                wordTableContent.TextNoContent = "Ooopsi, no content";

                Assert.True(document.Settings.UpdateFieldsOnOpen, "UpdateFieldsOnOpen should be enabled once TOC is added");

                wordTableContent.Refresh();

                Assert.True(document.Settings.UpdateFieldsOnOpen == true);

                document.Settings.UpdateFieldsOnOpen = true;

                document.AddPageBreak();

                var paragraph = document.AddParagraph("Test Heading 1");
                paragraph.Style = WordParagraphStyle.Heading1;

                Assert.True(document.Settings.UpdateFieldsOnOpen == true, "UpdateFieldsOnOpen should be set");
                Assert.True(document.TableOfContents != null, "TableOfContent Should be set");
                Assert.True(document.Tables.Count == 0, "Tables count matches");
                Assert.True(document.Lists.Count == 0, "List count matches");
                Assert.True(document.PageBreaks.Count == 1, "PageBreak count should be 1");
                Assert.True(document.Paragraphs.Count == 2, "Number of paragraphs during creation is wrong. Current: " + document.Paragraphs.Count);
                Assert.True(document.Sections.Count == 1, "Number of sections during creation is wrong.");
                Assert.True(document.Sections[0].Paragraphs.Count == 2, "Number of paragraphs on 1st section is wrong.");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithTOC.docx"))) {
                Assert.True(document.Settings.UpdateFieldsOnOpen == true, "UpdateFieldsOnOpen should be set");
                Assert.True(document.TableOfContents != null, "TableOfContent Should be set");
                Assert.True(document.Tables.Count == 0, "Tables count matches");
                Assert.True(document.Lists.Count == 0, "List count matches");
                Assert.True(document.PageBreaks.Count == 1, "PageBreak count should be 1");
                // Saving stores the TOC entry and bookmarks the heading, which Paragraphs reports as one more part.
                Assert.True(document.Paragraphs.Count == 3, "Number of paragraphs after load is wrong. Current: " + document.Paragraphs.Count);
                Assert.True(document.Sections.Count == 1, "Number of sections during creation is wrong.");
                Assert.True(document.Sections[0].Paragraphs.Count == 3, "Number of paragraphs on 1st section is wrong.");

                document.TableOfContents.Text = "This is a test";
                document.TableOfContents.TextNoContent = "This is sub test";
                document.Settings.UpdateFieldsOnOpen = false;

                Assert.True(document.TableOfContents.Text == "This is a test", "TableOfContent Text should be set");
                Assert.True(document.TableOfContents.TextNoContent == "This is sub test", "TableOfContent Text should be set");
                Assert.True(document.Settings.UpdateFieldsOnOpen == false, "UpdateFieldsOnOpen should be set");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithTOC.docx"))) {
                Assert.True(document.Settings.UpdateFieldsOnOpen == false, "UpdateFieldsOnOpen should not be set");
                Assert.True(document.TableOfContents != null, "TableOfContent Should be set");
                Assert.True(document.Tables.Count == 0, "Tables count matches");
                Assert.True(document.Lists.Count == 0, "List count matches");
                Assert.True(document.PageBreaks.Count == 1, "PageBreak count should be 1");
                Assert.True(document.Paragraphs.Count == 3, "Number of paragraphs after load is wrong. Current: " + document.Paragraphs.Count);
                Assert.True(document.Sections.Count == 1, "Number of sections during creation is wrong.");
                Assert.True(document.Sections[0].Paragraphs.Count == 3, "Number of paragraphs on 1st section is wrong.");

                Assert.True(document.TableOfContents.Text == "This is a test", "TableOfContent Text should be set");
                Assert.True(document.TableOfContents.TextNoContent == "This is sub test", "TableOfContent Text should be set");
                document.Save();
            }
        }

        // Saving writes the generated TOC entries and bookmarks each listed heading with a
        // TOC bookmark, which Paragraphs reports as an extra part; count authored parts only.
        private static bool IsTocHeadingBookmark(WordParagraph paragraph) =>
            paragraph.IsBookmark && paragraph.Bookmark?.Name is string name &&
            (name.StartsWith("_Toc", StringComparison.Ordinal) || name.StartsWith("_OfficeIMO_Toc_", StringComparison.Ordinal));

        private static int CountStoredTocEntries(WordDocument document) =>
            document.Paragraphs.Count(IsTocHeadingBookmark);

        [Fact]
        public void Test_CreatingWordDocumentWithTOCAndList() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithTOCandList.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                Assert.True(document.Settings.UpdateFieldsOnOpen == false, "Update field settings should be turned off for new document");

                document.Settings.UpdateFieldsOnOpen = true;
                document.AddTableOfContents(tableOfContentStyle: WordTableOfContentsStyle.Template2);
                //var pageNumber = document.Header!.Default.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.Circle });
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var pageNumber = footer.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.VerticalOutline2 });
                pageNumber.Alignment = OfficeAlignment.Center;

                document.AddPageBreak();

                var wordListToc = document.AddTableOfContentList(WordListStyle.Numbered);

                Assert.True(document.Lists.Count == 1, "Lists count should be 1, just TOC");

                wordListToc.AddItem("This is first item");

                wordListToc.AddItem("This is second item");

                document.AddPageBreak();

                wordListToc.AddItem("Text 2.1", 1);

                wordListToc.AddItem("Text 2.1", 1);

                wordListToc.AddItem("Text 2.1", 1);

                wordListToc.AddItem("Text 2.2", 2);

                var para = document.AddParagraph("Let's show everyone how to create a list within already defined list");
                para.CapsStyle = WordCapsStyle.Caps;
                para.Highlight = WordHighlightColor.DarkMagenta;

                var wordList = document.AddList(WordListStyle.Bulleted);
                wordList.AddItem("List Item 1");
                wordList.AddItem("List Item 2");
                wordList.AddItem("List Item 3");
                wordList.AddItem("List Item 3.1", 1);
                wordList.AddItem("List Item 3.2", 1);
                wordList.AddItem("List Item 3.3", 2);

                wordListToc.AddItem("Text 2.3", 2);

                wordListToc.AddItem("Text 3.3", 3);

                Assert.True(document.Lists.Count == 2, "Lists count should be 2, just TOC + Bullets");
                Assert.True(document.Settings.UpdateFieldsOnOpen == true, "Update field settings should be turned on when it was enabled");
                Assert.True(document.Paragraphs.Count == 17, "All paragraphs including from lists and toc should be here");
                Assert.True(document.PageBreaks.Count == 2, "All page breaks should be shown");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Lists.Count == 2, "Lists count should be 2, just TOC + Bullets");
                Assert.True(document.Settings.UpdateFieldsOnOpen == true, "Update field settings should be turned on when it was enabled");
                Assert.True(document.Paragraphs.Count - CountStoredTocEntries(document) == 17, "All paragraphs including from lists and toc should be here");
                Assert.True(document.PageBreaks.Count == 2, "All page breaks should be shown");

                // we loaded document, lets add some text to continue 
                document.AddParagraph().Color(Color.CornflowerBlue).Text("This is some text");

                // we loaded document, lets add page break to continue
                document.AddPageBreak();

                // lets find a list which has items which suggest it's a TOC attached list
                WordList? wordListToc = null;
                foreach (var list in document.Lists) {
                    if (list.IsToc) {
                        wordListToc = list;
                    }
                }

                // finally lets add another list item
                if (wordListToc != null) {
                    wordListToc.AddItem("Text 4.4", 2);
                }

                document.Settings.UpdateFieldsOnOpen = true;

                Assert.True(document.Lists.Count == 2, "Lists count should be 2, just TOC + Bullets");
                Assert.True(document.Settings.UpdateFieldsOnOpen == true, "Update field settings should be turned on when it was enabled");
                Assert.True(document.Paragraphs.Count - CountStoredTocEntries(document) == 20, "All paragraphs including from lists and toc should be here");
                Assert.True(document.PageBreaks.Count == 3, "All page breaks should be shown");

                Assert.True(document.Lists[0].IsToc == true, "This list should be TOC");
                Assert.True(document.Lists[1].IsToc == false, "This list should not be TOC");
                var authoredParagraphs = document.Paragraphs.Where(paragraph => !IsTocHeadingBookmark(paragraph)).ToList();
                var authoredItems = document.Lists[0].ListItems.Where(paragraph => !IsTocHeadingBookmark(paragraph)).ToList();
                Assert.True(authoredItems[0].Text == authoredParagraphs[1].Text, "Text should be identical");

                Assert.True(authoredItems[authoredItems.Count - 1].Text == authoredParagraphs[authoredParagraphs.Count - 1].Text, "Text should be identical");

                document.Save();
            }
        }

        [Fact]
        public void Test_RemoveAndRegenerateTOC() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentTOCRemove.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddTableOfContents();
                document.AddParagraph("Heading 1").Style = WordParagraphStyle.Heading1;
                document.TableOfContents!.Remove();
                Assert.True(document.TableOfContents == null);
                document.AddTableOfContents();
                Assert.True(document.TableOfContents != null);
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.TableOfContents != null);
            }
        }

        [Fact]
        public void Test_TocListLevelClamping() {
            string filePath = Path.Combine(_directoryWithFiles, "TocLevelClamp.docx");
            using (var document = WordDocument.Create(filePath)) {
                var tocList = document.AddTableOfContentList(WordListStyle.Numbered);
                tocList.AddItem("First", -2);
                tocList.AddItem("Last", 10);
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var list = document.Lists[0];
                Assert.Equal(2, list.ListItems.Count);
                Assert.Equal(WordParagraphStyle.Heading1, list.ListItems[0].Style);
                Assert.Equal(WordParagraphStyle.Heading9, list.ListItems[1].Style);
            }
        }

        [Fact]
        public void Test_AutoUpdateToc() {
            string filePath = Path.Combine(_directoryWithFiles, "AutoUpdateToc.docx");
            using (var document = WordDocument.Create(filePath)) {
                document.AddTableOfContents();
                document.AutoUpdateToc = true;
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.True(document.Settings.UpdateFieldsOnOpen);
            }
        }

        [Fact]
        public void Test_TableOfContent_UpdateMarksFieldsDirty() {
            string filePath = Path.Combine(_directoryWithFiles, "TocMarkedDirty.docx");

            using (var document = WordDocument.Create(filePath)) {
                var toc = document.AddTableOfContents();
                var heading = document.AddParagraph("Heading 1");
                heading.Style = WordParagraphStyle.Heading1;

                toc.Refresh();
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var toc = document.TableOfContents;
                Assert.NotNull(toc);

                SdtBlock tocBlock = toc!.Xml();
                var simpleFields = tocBlock.Descendants<SimpleField>().ToList();
                Assert.All(simpleFields, field => Assert.True(field.Dirty is not null && field.Dirty.Value));

                var fieldChars = tocBlock.Descendants<FieldChar>().ToList();
                Assert.NotEmpty(fieldChars);
                Assert.All(fieldChars, fieldChar => Assert.True(fieldChar.Dirty is not null && fieldChar.Dirty.Value));

                Assert.True(document.Settings.UpdateFieldsOnOpen);
            }
        }

        [Fact]
        public void Test_TocQueueUpdateHandlesMissingFields() {
            string filePath = Path.Combine(_directoryWithFiles, "TocMissingFields.docx");

            using (var document = WordDocument.Create(filePath)) {
                var toc = document.AddTableOfContents();
                Assert.NotNull(toc);
                Assert.True(document.Settings.UpdateFieldsOnOpen);

                document.Settings.UpdateFieldsOnOpen = false;
                Assert.False(document.Settings.UpdateFieldsOnOpen);

                toc!.Edit(block => {
                    foreach (var simpleField in block.Descendants<SimpleField>().ToList()) {
                        simpleField.Remove();
                    }

                    foreach (var fieldChar in block.Descendants<FieldChar>().ToList()) {
                        fieldChar.Remove();
                    }
                });

                toc.QueueUpdateOnOpen();

                Assert.True(document.Settings.UpdateFieldsOnOpen);
            }
        }

        [Fact]
        public void Test_TocAccessDoesNotAutoQueueUpdates() {
            string filePath = Path.Combine(_directoryWithFiles, "TocAccessDoesNotQueue.docx");
            using (var document = WordDocument.Create(filePath)) {
                var toc = document.AddTableOfContents();
                Assert.True(document.Settings.UpdateFieldsOnOpen);

                document.Settings.UpdateFieldsOnOpen = false;
                Assert.False(document.Settings.UpdateFieldsOnOpen);

                var existingToc = document.TableOfContents;
                Assert.NotNull(existingToc);
                Assert.False(document.Settings.UpdateFieldsOnOpen);

                toc.Refresh();
                Assert.True(document.Settings.UpdateFieldsOnOpen);
            }
        }

        [Fact]
        public void ClearingOrdinaryStylesPreservesFieldSettingsAndHeadingEditsQueueTocUpdates() {
            using var document = WordDocument.Create();
            document.AddTableOfContents();
            var paragraph = document.AddParagraph("Section").Style(WordParagraphStyle.Normal);
            document.Settings.UpdateFieldsOnOpen = false;
            paragraph.Style(null);
            Assert.False(document.Settings.UpdateFieldsOnOpen);

            paragraph.ApplyStyle(document.Styles.GetOrAdd(WordParagraphStyle.Heading1));
            Assert.True(document.Settings.UpdateFieldsOnOpen);
            document.Settings.UpdateFieldsOnOpen = false;
            paragraph.Style(null);
            Assert.True(document.Settings.UpdateFieldsOnOpen);

            var section = document.Styles.AddParagraphStyle("SectionTitle", "Section title");
            section.OutlineLevel = 1;
            document.Settings.UpdateFieldsOnOpen = false;
            paragraph.ApplyStyle(section);
            Assert.True(document.Settings.UpdateFieldsOnOpen);
            document.Settings.UpdateFieldsOnOpen = false;
            paragraph.Style(WordParagraphStyle.Normal);
            Assert.True(document.Settings.UpdateFieldsOnOpen);
        }

        [Fact]
        public void Test_HeadingChangesReEnableTocUpdatesAfterDisable() {
            string filePath = Path.Combine(_directoryWithFiles, "TocHeadingChanges.docx");
            using (var document = WordDocument.Create(filePath)) {
                document.AddTableOfContents();

                document.AddParagraph("Heading 1").Style = WordParagraphStyle.Heading1;
                Assert.True(document.Settings.UpdateFieldsOnOpen);

                document.Settings.UpdateFieldsOnOpen = false;
                Assert.False(document.Settings.UpdateFieldsOnOpen);

                document.AddParagraph("Heading 2").Style = WordParagraphStyle.Heading2;
                Assert.True(document.Settings.UpdateFieldsOnOpen);

                document.AddParagraph("Heading 3").Style = WordParagraphStyle.Heading3;
                Assert.True(document.Settings.UpdateFieldsOnOpen);
            }
        }

    }
}
