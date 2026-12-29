using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml.Bibliography;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {

        [Fact]
        public void Test_OpeningWordWithFieldsAndHyperlinks() {
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "FieldsAndSections.docx"))) {
                Assert.True(document.Paragraphs.Count == 30);
                Assert.True(document.Sections.Count == 2);
                Assert.True(document.Fields.Count == 3);
                Assert.True(document.Hyperlinks.Count == 2);

                Assert.True(document.Sections[0].Fields.Count == 3);
                Assert.True(document.Sections[0].Hyperlinks.Count == 2);

                Assert.True(document.Sections[1].Fields.Count == 0);
                Assert.True(document.Sections[1].Hyperlinks.Count == 0);

                Assert.True(document.ParagraphsHyperlinks[0].Hyperlink!.IsEmail == false);
                Assert.True(document.ParagraphsHyperlinks[1].Hyperlink!.IsEmail == true);
                Assert.True(document.ParagraphsHyperlinks[1].Hyperlink!.EmailAddress == "przemyslaw.klys@test.pl");

                Assert.True(document.Sections[0].ParagraphsFields[0].Field!.Text == "Przemysław Kłys");
                Assert.True(document.Sections[0].ParagraphsFields[1].Field!.Text == "FieldsAndSections.docx");
                Assert.True(document.Sections[0].ParagraphsFields[2].Field!.Text == "1");

                Assert.True(document.Sections[0].ParagraphsFields[0].Field!.Field == @" AUTHOR  \* Caps  \* MERGEFORMAT ");
                Assert.True(document.Sections[0].ParagraphsFields[1].Field!.Field == @" FILENAME   \* MERGEFORMAT ");
                Assert.True(document.Sections[0].ParagraphsFields[2].Field!.Field == @" PAGE  \* Arabic  \* MERGEFORMAT ");


                Assert.Equal(new[] { WordFieldFormat.Caps, WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.True(document.Fields[0].FieldType == WordFieldType.Author);
                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[1].FieldFormat);
                Assert.True(document.Fields[1].FieldType == WordFieldType.FileName);

                //Assert.Equal(new[] { WordFieldFormat.Arabic, WordFieldFormat.MergeFormat }, document.Fields[2].FieldFormat);
                Assert.True(document.Fields[2].FieldType == WordFieldType.Page);

            }
        }
        [Fact]
        public void Test_OpeningWordWithFieldsAndHyperlinksAndEquationsAndBookmarks() {
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "FieldsAndSectionsAdvanced.docx"))) {
                Assert.True(document.Paragraphs.Count == 52);
                Assert.True(document.Sections.Count == 2);
                Assert.True(document.Fields.Count == 3);
                Assert.True(document.Hyperlinks.Count == 2);
                Assert.True(document.Equations.Count == 2);
                Assert.True(document.StructuredDocumentTags.Count == 2);
                Assert.True(document.Bookmarks.Count == 3);
                Assert.True(document.Comments.Count == 0);
                Assert.True(document.Images.Count == 0);
                Assert.True(document.PageBreaks.Count == 1);

                Assert.True(document.ParagraphsFields.Count == 3);
                Assert.True(document.ParagraphsHyperlinks.Count == 2);
                Assert.True(document.ParagraphsEquations.Count == 2);
                Assert.True(document.ParagraphsStructuredDocumentTags.Count == 2);
                Assert.True(document.ParagraphsBookmarks.Count == 3);
                Assert.True(document.Comments.Count == 0);
                Assert.True(document.ParagraphsImages.Count == 0);
                Assert.True(document.ParagraphsPageBreaks.Count == 1);

                Assert.True(document.Sections[0].ParagraphsFields.Count == 3);
                Assert.True(document.Sections[0].ParagraphsHyperlinks.Count == 2);
                Assert.True(document.Sections[0].ParagraphsEquations.Count == 0);
                Assert.True(document.Sections[0].ParagraphsStructuredDocumentTags.Count == 0);
                Assert.True(document.Sections[0].ParagraphsBookmarks.Count == 2);
                //Assert.True(document.Sections[0].Comments.Count == 0);
                Assert.True(document.Sections[0].ParagraphsImages.Count == 0);
                Assert.True(document.Sections[0].ParagraphsPageBreaks.Count == 1);

                Assert.True(document.Sections[1].ParagraphsFields.Count == 0);
                Assert.True(document.Sections[1].ParagraphsHyperlinks.Count == 0);
                Assert.True(document.Sections[1].ParagraphsEquations.Count == 2);
                Assert.True(document.Sections[1].ParagraphsStructuredDocumentTags.Count == 2);
                Assert.True(document.Sections[1].ParagraphsBookmarks.Count == 1);
                //Assert.True(document.Sections[0].Comments.Count == 0);
                Assert.True(document.Sections[1].ParagraphsImages.Count == 0);
                Assert.True(document.Sections[1].ParagraphsPageBreaks.Count == 0);


                Assert.True(document.Sections[0].Fields.Count == 3);
                Assert.True(document.Sections[0].Hyperlinks.Count == 2);

                Assert.True(document.Sections[1].Fields.Count == 0);
                Assert.True(document.Sections[1].Hyperlinks.Count == 0);

                Assert.True(document.ParagraphsHyperlinks[0].Hyperlink!.IsEmail == false);
                Assert.True(document.ParagraphsHyperlinks[1].Hyperlink!.IsEmail == true);
                Assert.True(document.ParagraphsHyperlinks[1].Hyperlink!.EmailAddress == "przemyslaw.klys@test.pl");

                Assert.True(document.Sections[0].ParagraphsFields[0].Field!.Text == "Przemysław Kłys");
                Assert.True(document.Sections[0].ParagraphsFields[1].Field!.Text == "FieldsAndSections.docx");
                Assert.True(document.Sections[0].ParagraphsFields[2].Field!.Text == "1");

                Assert.True(document.Sections[0].ParagraphsFields[0].Field!.Field == @" AUTHOR  \* Caps  \* MERGEFORMAT ");
                Assert.True(document.Sections[0].ParagraphsFields[1].Field!.Field == @" FILENAME   \* MERGEFORMAT ");
                Assert.True(document.Sections[0].ParagraphsFields[2].Field!.Field == @" PAGE  \* Arabic  \* MERGEFORMAT ");

                document.Fields[0].UpdateField = true;
                document.Fields[1].UpdateField = true;
                Assert.True(document.Fields[0].UpdateField == true);
                Assert.True(document.Fields[1].UpdateField == true);
                document.Fields[2].LockField = true;
                Assert.True(document.Fields[2].LockField == true);
                Assert.True(document.Fields[1].LockField == false);
                Assert.True(document.Fields[0].LockField == false);
                document.Save();
            }
        }
        [Fact]
        public void Test_OpeningWordWithImages() {
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "DocumentWithImages.docx"))) {
                Assert.True(document.Paragraphs.Count == 23);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.Hyperlinks.Count == 0);
                Assert.True(document.Equations.Count == 0);
                Assert.True(document.StructuredDocumentTags.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);
                Assert.True(document.Comments.Count == 0);
                Assert.True(document.Images.Count == 7);


                document.Save();
            }
        }

        [Fact]
        public void Test_CreatingWordWithFields() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "DocumentWithFields.docx"))) {

                document.AddParagraph("This is page number ").AddField(WordFieldType.Page);
                document.AddParagraph("Our title is ").AddField(WordFieldType.Title, WordFieldFormat.Caps);
                document.AddParagraph("Our author is ").AddField(WordFieldType.Author);

                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.True(document.Fields[0].FieldType == WordFieldType.Page);
                Assert.Equal(new[] { WordFieldFormat.Caps, WordFieldFormat.MergeFormat }, document.Fields[1].FieldFormat);
                Assert.True(document.Fields[1].FieldType == WordFieldType.Title);
                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[2].FieldFormat);
                Assert.True(document.Fields[2].FieldType == WordFieldType.Author);

                Assert.True(document.Paragraphs.Count == 6);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "DocumentWithFields.docx"))) {
                Assert.True(document.Paragraphs.Count == 6);
                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.True(document.Fields[0].FieldType == WordFieldType.Page);
                Assert.Equal(new[] { WordFieldFormat.Caps, WordFieldFormat.MergeFormat }, document.Fields[1].FieldFormat);
                Assert.True(document.Fields[1].FieldType == WordFieldType.Title);
                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[2].FieldFormat);
                Assert.True(document.Fields[2].FieldType == WordFieldType.Author);

                var fieldTypes = (WordFieldType[])Enum.GetValues(typeof(WordFieldType));
                foreach (var fieldType in fieldTypes) {
                    var paragraph = document.AddParagraph("field Type " + fieldType.ToString() + ": ").AddField(fieldType).Paragraph;
                    Assert.NotNull(paragraph.Field);
                    Assert.True(paragraph.Field!.FieldType == fieldType, "FieldType matches");
                }

                Assert.True(document.Paragraphs.Count == 6 + fieldTypes.Length * 2);

                foreach (var fieldType in fieldTypes) {
                    var paragraph = document.AddParagraph("field Type " + fieldType.ToString() + ": ").AddField(fieldType, null, advanced: true).Paragraph;
                    Assert.NotNull(paragraph.Field);
                    Assert.True(paragraph.Field!.FieldType == fieldType, "FieldType matches");
                }

                Assert.True(document.Paragraphs.Count == 6 + fieldTypes.Length * 4);

                var fieldTypesFormats = Enum.GetValues(typeof(WordFieldFormat))
                    .Cast<WordFieldFormat>()
                    .GroupBy(f => f.ToString().ToUpperInvariant())
                    .Select(g => g.First())
                    .ToArray();

                foreach (var fieldType in fieldTypes) {
                    foreach (var fieldTypeFormat in fieldTypesFormats) {
                        var paragraph = document.AddParagraph("field Type " + fieldType.ToString() + ": ").AddField(fieldType, fieldTypeFormat).Paragraph;
                        Assert.NotNull(paragraph.Field);
                        Assert.True(paragraph.Field!.FieldType == fieldType, "FieldType matches");
                        Assert.Contains(fieldTypeFormat, paragraph.Field!.FieldFormat);
                    }
                }

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "DocumentWithFields.docx"))) {
                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.True(document.Fields[0].FieldType == WordFieldType.Page);
                Assert.Equal(new[] { WordFieldFormat.Caps, WordFieldFormat.MergeFormat }, document.Fields[1].FieldFormat);
                Assert.True(document.Fields[1].FieldType == WordFieldType.Title);
                Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[2].FieldFormat);
                Assert.True(document.Fields[2].FieldType == WordFieldType.Author);

                document.Save();
            }
        }
        [Fact]
        public void Test_CreatingWordFieldsAndSwitches() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "DocumentWithFieldSwitches.docx"))) {

                var instructions = new List<String> { "ANSWER", "\"What is the answer of life and everything?\"" };
                var switches = new List<String> { "\\d \"42\"" };

                var parameters = instructions.Concat(switches).ToList();
                document.AddField(WordFieldType.Ask, parameters: parameters, wordFieldFormat: WordFieldFormat.FirstCap);


                var p = document.AddParagraph(" ");
                p.AddField(WordFieldType.Bibliography);

                document.Save();

                Assert.Equal(2, document.Fields.Count);
                Assert.Equal(WordFieldType.Ask, document.Fields[0].FieldType);
                Assert.Equal(new[] { WordFieldFormat.FirstCap, WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.Equal(instructions, document.Fields[0].FieldInstructions);
                Assert.Equal(switches, document.Fields[0].FieldSwitches);
            }
        }

        [Fact]
        public void Test_CreatingWordFieldsTyped() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "DocumentWithFieldSwitchesTyped.docx"))) {
                var ask = new WordAskField {
                    Bookmark = "ANSWER",
                    Prompt = "What is the answer of life and everything?",
                    DefaultResponse = "42"
                };

                document.AddField(ask, wordFieldFormat: WordFieldFormat.FirstCap);

                document.Save();

                Assert.Single(document.Fields);
                Assert.Equal(WordFieldType.Ask, document.Fields[0].FieldType);
                Assert.Equal(new[] { WordFieldFormat.FirstCap, WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.Equal(new[] { "ANSWER", "\"What is the answer of life and everything?\"" }, document.Fields[0].FieldInstructions);
                Assert.Equal(new[] { "\\d \"42\"" }, document.Fields[0].FieldSwitches);
            }
        }

        [Fact]
        public void Test_AdditionalTypedFields() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "DocumentWithAdditionalTypedFields.docx"))) {
                document.AddField(new WordAuthorField { Author = "John Doe" });
                document.AddField(new WordFileNameField { IncludePath = true });
                document.AddField(new WordSetField { Bookmark = "ANSWER", Value = "42" });
                document.AddField(new WordRefField { Bookmark = "ANSWER", InsertHyperlink = true });

                document.Save();

                Assert.Equal(4, document.Fields.Count);
                Assert.Equal(WordFieldType.Author, document.Fields[0].FieldType);
                Assert.Equal(new[] { "\"John Doe\"" }, document.Fields[0].FieldInstructions);

                Assert.Equal(WordFieldType.FileName, document.Fields[1].FieldType);
                Assert.Equal(new[] { "\\p" }, document.Fields[1].FieldSwitches);

                Assert.Equal(WordFieldType.Set, document.Fields[2].FieldType);
                Assert.Equal(new[] { "ANSWER", "\"42\"" }, document.Fields[2].FieldInstructions);

                Assert.Equal(WordFieldType.Ref, document.Fields[3].FieldType);
                Assert.Equal(new[] { "ANSWER" }, document.Fields[3].FieldInstructions);
                Assert.Equal(new[] { "\\h" }, document.Fields[3].FieldSwitches);
            }
        }

        [Fact]
        public void Test_FieldWithMultipleSwitches() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldMultipleSwitches.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph().AddField(WordFieldType.Page, WordFieldFormat.Caps);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(new[] { WordFieldFormat.Caps, WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
            }
        }

        [Fact]
        public void Test_FieldWithCustomFormat() {
            string filePath = Path.Combine(_directoryWithFiles, "CustomFormattedField.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Time: ").AddField(WordFieldType.Time, customFormat: "dd/MM/yyyy HH:mm").Paragraph;
                Assert.NotNull(paragraph.Field);
                Assert.Equal(" TIME  \\@ \"dd/MM/yyyy HH:mm\" \\* MERGEFORMAT ", paragraph.Field!.Field);
                document.Save();
            }

                using (WordDocument document = WordDocument.Load(filePath)) {
                    Assert.Single(document.Fields);
                    Assert.Equal(" TIME  \\@ \"dd/MM/yyyy HH:mm\" \\* MERGEFORMAT ", document.Fields[0].Field);
                    Assert.Equal(WordFieldType.Time, document.Fields[0].FieldType);
                }
        }

        [Fact]
        public void Test_FieldPartsFollowInstructionEdits() {
            using WordDocument document = WordDocument.Create();
            _ = document.PageSetup.Header;
            var pageNumber = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.PlainNumber });
            WordField field = pageNumber.Field!;
            Assert.DoesNotContain(field.FieldSwitches, value => value.StartsWith("\\@", StringComparison.Ordinal));

            // The setter rewrites the instruction through another handle after this one has read it.
            pageNumber.CustomFormat = "0.00";

            Assert.Contains("\\@ \"0.00\"", field.FieldSwitches);
            Assert.Equal(WordFieldType.Page, field.FieldType);
        }

        [Fact]
        public void CitationsAndBibliographiesShowTheirSourcesWhenSaved() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Tide ").AddCitation("B");
            document.AddCitation("Missing");
            document.AddField(WordFieldType.Bibliography);
            document.AddBibliographySource(new WordBibliographySource("B", WordBibliographySourceType.Book) { Author = "Robin Vale", Title = "Tides", Year = "2024" });
            document.AddBibliographySource(new WordBibliographySource("A", WordBibliographySourceType.Book) { Title = "Atlas" });

            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(new[] { "(Robin Vale, 2024)", "[Document Citation]", "Atlas. (n.d.).\nRobin Vale. (2024). Tides." }, saved.Fields.Select(field => field.Text));

            // Word shows a line feed in a text as a space, so the entries need a break between them.
            using (WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false)) {
                Assert.DoesNotContain(package.MainDocumentPart!.Document!.Descendants<Text>(), text => text.Text.Contains('\n'));
                Assert.Single(package.MainDocumentPart.Document.Descendants<Break>());
            }
            document.AddBibliographySource(new WordBibliographySource("C", WordBibliographySourceType.Book) { Title = "Coasts" });
            using (WordDocument again = WordDocument.Load(new MemoryStream(document.ToBytes())))
                Assert.Equal("Atlas. (n.d.).\nCoasts. (n.d.).\nRobin Vale. (2024). Tides.", again.Fields[2].Text);

            using (WordDocument formatted = WordDocument.Create()) {
                formatted.AddBibliographySource(new WordBibliographySource("B", WordBibliographySourceType.Book) { Author = "Robin Vale", Year = "2024" });
                formatted.AddField(WordFieldType.Citation, WordFieldFormat.Upper, parameters: new List<string> { "B" });
                using WordDocument reopened = WordDocument.Load(new MemoryStream(formatted.ToBytes()));
                Assert.Equal("(ROBIN VALE, 2024)", Assert.Single(reopened.Fields).Text);
            }

            // What Word or the user wrote into the field stays.
            saved.Fields[0].Text = "(Vale, 2024, p. 5)";
            // Counting words reads the live document, which must not touch the citation either.
            saved.AddField(WordFieldType.NumWords);
            saved.UpdateFields();
            Assert.Equal("(Vale, 2024, p. 5)", saved.Fields[0].Text);
        }

        /// <summary>The expected texts are what Word 16 writes when it updates the same fields.</summary>
        [Fact]
        public void CitationsNamePeopleAsWordDoes() {
            using WordDocument document = WordDocument.Create();
            document.AddBibliographySource(new WordBibliographySource("X", WordBibliographySourceType.Book) { Title = "Placeholder" });
            foreach (string tag in new[] { "Two", "Three", "Six", "Same", "NoYear" }) document.AddCitation(tag);
            document.AddField(WordFieldType.Bibliography);
            string sources = Source("Two", "2024", "Aa", "Ab") + Source("Three", "2024", "Ba", "Bb", "Bc") + Source("Six", "2024", "Ca", "Cb", "Cc", "Cd", "Ce", "Cf") +
                Source("Same", "2024", "Da") + Source("Uncited", "2023", "Da", "Db") + Source("NoYear", null, "Ea") + Source("Eight", "2024", "Fa", "Fb", "Fc", "Fd", "Fe", "Ff", "Fg", "Fh");
            var saved = new MemoryStream();
            using (var source = new MemoryStream(document.ToBytes())) source.CopyTo(saved);
            using (var zip = new System.IO.Compression.ZipArchive(saved, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
                foreach (var entry in zip.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToList()) {
                    string text;
                    using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
                    string changed = System.Text.RegularExpressions.Regex.Replace(text, @"<(\w+:)?Source .*</(\w+:)?Source>", sources, System.Text.RegularExpressions.RegexOptions.Singleline);
                    if (changed == text) continue;
                    using var writer = new StreamWriter(entry.Open());
                    writer.Write(changed);
                    writer.Flush();
                    writer.BaseStream.SetLength(writer.BaseStream.Position);
                }
            }
            saved.Position = 0;
            using WordDocument loaded = WordDocument.Load(saved);
            loaded.Fields[5].Text = "[Document Bibliography]";
            loaded.UpdateFields();
            Assert.Equal(new[] { "(Aa & Ab, 2024)", "(Ba, Bb, & Bc, 2024)", "(Ca, et al., 2024)", "(Da, Title of Same, 2024)", "(Ea)" },
                loaded.Fields.Take(5).Select(field => field.Text));
            string list = loaded.Fields[5].Text!;
            Assert.Contains("Aa, K., & Ab, K. (2024). Title of Two.", list);
            Assert.Contains("Ea, K. (n.d.). Title of NoYear.", list);
            Assert.Contains("Fa, K., Fb, K., Fc, K., Fd, K., Fe, K., Ff, K., . . . Fh, K. (2024).", list);

            static string Source(string tag, string? year, params string[] names) =>
                "<Source xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"><Tag>" + tag + "</Tag><SourceType>Book</SourceType><Author><Author><NameList>" +
                string.Concat(names.Select(name => "<Person><Last>" + name + "</Last><First>Kim</First></Person>")) +
                "</NameList></Author></Author><Title>Title of " + tag + "</Title>" + (year == null ? string.Empty : "<Year>" + year + "</Year>") + "</Source>";
        }

        [Fact]
        public void Test_BibliographyAndCitation() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "DocumentWithCitation.docx"))) {
                var src = new WordBibliographySource("S1", WordBibliographySourceType.Book) {
                    Title = "Sample Book",
                    Author = "John Doe",
                    Year = "2024"
                };
                document.AddBibliographySource(src);
                document.AddCitation(src.Tag!);
                document.Save();

                Assert.Single(document.BibliographySources);
                Assert.Single(document.Fields);
                Assert.Equal(WordFieldType.Citation, document.Fields[0].FieldType);
            }
        }

        [Fact]
        public void Test_FieldWithNewFormats() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldWithFormats.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var p1 = document.AddParagraph("Page as words: ").AddField(WordFieldType.Page, WordFieldFormat.CardText).Paragraph;
                var p2 = document.AddParagraph("Page ordinal: ").AddField(WordFieldType.Page, WordFieldFormat.Ordinal).Paragraph;
                var p3 = document.AddParagraph("Page hex: ").AddField(WordFieldType.Page, WordFieldFormat.Hex).Paragraph;
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(3, document.Fields.Count);
                Assert.Equal(new[] { WordFieldFormat.CardText, WordFieldFormat.MergeFormat }, document.Fields[0].FieldFormat);
                Assert.Equal(new[] { WordFieldFormat.Ordinal, WordFieldFormat.MergeFormat }, document.Fields[1].FieldFormat);
                Assert.Equal(new[] { WordFieldFormat.Hex, WordFieldFormat.MergeFormat }, document.Fields[2].FieldFormat);
            }
        }

        [Fact]
        public void Test_ComplexFieldWithMultipleQuotedSwitches_LoadsAllSwitches() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldMultipleQuotedSwitches.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var parameters = new List<string> {
                    "ANSWER",
                    "\"What is the answer?\"",
                    "\\d \"42\"",
                    "\\o \"Tooltip\""
                };

                document.AddParagraph().AddField(WordFieldType.Ask, advanced: true, parameters: parameters);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var field = Assert.Single(document.Fields);

                Assert.Equal(WordFieldType.Ask, field.FieldType);
                Assert.Equal(new[] { "ANSWER", "\"What is the answer?\"" }, field.FieldInstructions);
                Assert.Equal(new[] { "\\d \"42\"", "\\o \"Tooltip\"" }, field.FieldSwitches);
            }
        }

        [Fact]
        public void Test_FieldsInTables_AreReturnedFromDocumentAndHeaderFooterCollections() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldsInTables.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var bodyTable = document.AddTable(1, 1);
                bodyTable.Rows[0].Cells[0].Paragraphs[0].AddField(WordFieldType.Author, advanced: true);

                _ = document.PageSetup.Header;

                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                header.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddField(WordFieldType.Page, advanced: true);

                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                footer.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddField(WordFieldType.NumPages, advanced: true);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);

                Assert.Single(document.Fields);
                Assert.Equal(WordFieldType.Author, document.Fields[0].FieldType);

                Assert.Single(document.Sections[0].Fields);
                Assert.Equal(WordFieldType.Author, document.Sections[0].Fields[0].FieldType);

                Assert.Single(header.Fields);
                Assert.Equal(WordFieldType.Page, header.Fields[0].FieldType);

                Assert.Single(footer.Fields);
                Assert.Equal(WordFieldType.NumPages, footer.Fields[0].FieldType);
            }
        }

        [Fact]
        public void Test_FieldText_LoadsCombinedSimpleFieldResultFromMultipleRuns() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldTextMultipleRunsSimple.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph();
                paragraph.AddField(WordFieldType.Author);

                paragraph.Edit(paragraphXml => {
                    var simpleField = paragraphXml.Elements<SimpleField>().Single();
                    simpleField.RemoveAllChildren<Run>();
                    simpleField.Append(new Run(new Text("Alpha")));
                    simpleField.Append(new Run(new Text("Beta")));
                });

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var field = Assert.Single(document.Fields);

                Assert.Equal("AlphaBeta", field.Text);

                field.Text = "Merged";
                Assert.Equal("Merged", field.Text);
            }
        }

        [Fact]
        public void Test_FieldText_LoadsCombinedComplexFieldResultFromMultipleRuns() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldTextMultipleRunsComplex.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph();
                paragraph.AddField(WordFieldType.Author, advanced: true);

                paragraph.Edit(paragraphXml => {
                    var resultRun = paragraphXml.Elements<Run>().Single(run => run.Elements<Text>().Any());
                    resultRun.GetFirstChild<Text>()!.Text = "Alpha";
                    resultRun.InsertAfterSelf(new Run(new Text("Beta")));
                });

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var field = Assert.Single(document.Fields);

                Assert.Equal("AlphaBeta", field.Text);

                field.Text = "Merged";
                Assert.Equal("Merged", field.Text);
            }
        }

        [Fact]
        public void Test_ParagraphTextSetter_KeepsNestedComplexFieldInstructionsOutOfOuterResultRuns() {
            string filePath = Path.Combine(_directoryWithFiles, "FieldTextNestedComplexFieldResult.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph paragraph = document.AddParagraph();
                var runs = new List<Run> {
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" QUOTE ") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("Outer start ") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" AUTHOR ") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("Nested Author") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
                    new Run(new Text(" outer end") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End })
                };
                paragraph.Edit(p => p.Append(runs));
                List<OfficeXmlNode> runNodes = paragraph.ParagraphNode.Children(WordXml.W, "r").ToList();

                var fieldParagraph = WordParagraph.WrapField(document, paragraph.ParagraphNode, default,
                    runNodes.Skip(runNodes.Count - runs.Count).ToList());
                fieldParagraph.Text = "Merged";
                document.Save();
            }

            using WordprocessingDocument package = WordprocessingDocument.Open(filePath, false);
            var paragraphXml = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single();
            Assert.Contains(paragraphXml.Descendants<FieldCode>(), fieldCode => fieldCode.Text == " AUTHOR ");
            Assert.Contains(paragraphXml.Descendants<Text>(), text => text.Text == "Merged");
            Assert.Contains(paragraphXml.Descendants<Text>(), text => text.Text == "Nested Author");
            Assert.DoesNotContain(paragraphXml.Descendants<FieldCode>(), fieldCode => fieldCode.Text == "Merged");
        }

        [Fact]
        public void Test_ReadingOfFragmentedInstructions() {
            using WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "partitionedFieldInstructions.docx"));

            Assert.Equal(WordFieldType.XE, document.Fields[0].FieldType);
            Assert.Empty(document.Fields[0].FieldFormat);
            Assert.Equal("\"Introduction\"", document.Fields[0].FieldInstructions.First());

            Assert.Equal(WordFieldType.XE, document.Fields[1].FieldType);
            Assert.Empty(document.Fields[1].FieldFormat);
            Assert.Equal("\"Header 1\"", document.Fields[1].FieldInstructions.First());

            Assert.Equal(WordFieldType.Ask, document.Fields[2].FieldType);
            Assert.Equal(new[] { WordFieldFormat.MergeFormat }, document.Fields[2].FieldFormat);
            Assert.Equal("\"What is the weather today?\"", document.Fields[2].FieldInstructions.First());
            Assert.Equal("\\d \"fine\"", document.Fields[2].FieldSwitches.First());
        }
    }
}
