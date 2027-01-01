using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private string WriteRedlineBody(string name, string body, string? styles = null) {
            string path = Path.Combine(_directoryWithFiles, "compare_redline_review_" + name + ".docx");
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("x");
                document.Save();
            }
            RewriteRedlineTestPart(path, "word/document.xml", _ => $"<w:document {LinkMarkupNamespaces}><w:body>{body}<w:sectPr/></w:body></w:document>");
            if (styles != null) RewriteRedlineTestPart(path, "word/styles.xml", _ => $"<w:styles {LinkMarkupNamespaces}>{styles}</w:styles>");
            return path;
        }

        // Rejecting a deleted control puts it back before the control that followed it.
        [Fact]
        public void CompareRedlineRestoresADeletedControlBeforeTheControlAfterIt() {
            static string Control(string tag) => $"<w:sdt><w:sdtPr><w:tag w:val=\"{tag}\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>{tag}</w:t></w:r></w:p></w:sdtContent></w:sdt>";
            const string tail = "<w:p><w:r><w:t>Tail</w:t></w:r></w:p>";
            string source = WriteRedlineBody("controls_source", Control("Alpha") + Control("Beta") + tail);
            string target = WriteRedlineBody("controls_target", Control("Beta") + tail);
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Equal("AlphaBetaTail", rejected.MainDocumentPart!.Document!.Body!.InnerText);
        }

        // The row that starts the merge stands in a custom XML container; the deleted row below it still continues it.
        [Fact]
        public void CompareRedlineKeepsTheMergeOfADeletedRowBelowAWrappedRow() {
            static string Row(string merge, string text) => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/><w:vMerge{merge}/></w:tcPr><w:p/></w:tc>" +
                $"<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr>";
            static string Table(string rows) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:customXml w:element=\"row\">" +
                Row(" w:val=\"restart\"", "First row") + "</w:customXml>" + rows + "</w:tbl><w:p/>";
            string last = Row(string.Empty, "Last row of the table");
            string source = WriteRedlineBody("merge_source", Table(Row(string.Empty, "Removed words here") + last));
            string target = WriteRedlineBody("merge_target", Table(last));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Equal(3, rejected.MainDocumentPart!.Document!.Body!.Descendants<VerticalMerge>().Count());
        }

        // Two spaces inside the quotes make another property name.
        [Fact]
        public void CompareRedlineTracksAFieldWhoseQuotedNameDiffersInSpaces() {
            static string Field(string name) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> DOCPROPERTY \"{name}\" </w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>value</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
            string output = CompareLinkMarkup($"Old {Field("A  B")} here.", $"New {Field("A B")} here.", "body", "quotes", out _, out _);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Contains("\"A  B\"", rejected.MainDocumentPart!.Document!.Body!.InnerText);
        }

        // Accepting a change beside a locked field leaves the field as it is.
        [Theory]
        [InlineData("w:fldLock")]
        [InlineData("w:dirty")]
        public void AcceptingAChangeKeepsALinkFieldWithSettings(string setting) {
            string path = WriteRedlineBody("locked", "<w:p><w:ins w:id=\"1\" w:author=\"A\"><w:r><w:t>New </w:t></w:r></w:ins>" +
                $"<w:r><w:fldChar w:fldCharType=\"begin\" {setting}=\"1\"/></w:r><w:r><w:instrText>HYPERLINK \"https://example.com\"</w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>link</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
            using WordprocessingDocument accepted = WordprocessingDocument.Open(ResolveRedline(path, path, accept: true), false);
            Assert.Equal(3, accepted.MainDocumentPart!.Document!.Body!.Descendants<FieldChar>().Count());
        }

        // A style change is tracked only where the options ask for the formatting it changes.
        [Theory]
        [InlineData("all", 1, 1)]
        [InlineData("no run formatting", 0, 1)]
        [InlineData("no effective formatting", 0, 0)]
        [InlineData("pictures", 0, 0)]
        public void CompareRedlineTracksStyleChangesTheOptionsAskFor(string scenario, int runs, int paragraphs) {
            static string Styles(string settings) => "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>" + settings + "</w:style>";
            const string body = "<w:p><w:r><w:t>Text</w:t></w:r></w:p>";
            string source = WriteRedlineBody("style_source", body, Styles(string.Empty));
            string target = WriteRedlineBody("style_target", body, Styles("<w:pPr><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:b/></w:rPr>"));
            var options = new WordComparisonOptions();
            if (scenario == "no run formatting") options.CompareRunFormatting = false;
            if (scenario == "no effective formatting") options.CompareEffectiveFormatting = false;
            if (scenario == "pictures") options.IncludedScopes = new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.Image };
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output, options);
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Style style = Assert.Single(redline.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Elements<Style>());
            RunPropertiesChange[] runChanges = style.Descendants<RunPropertiesChange>().ToArray();
            ParagraphPropertiesChange[] paragraphChanges = style.Descendants<ParagraphPropertiesChange>().ToArray();
            Assert.Equal(runs, runChanges.Count(change => !change.Descendants<Bold>().Any()));
            Assert.Equal(paragraphs, paragraphChanges.Count(change => !change.Descendants<Justification>().Any()));
            // Word drops the settings of a half without a record when the change is rejected, so there are both or none.
            Assert.Equal(runChanges.Length, paragraphChanges.Length);
        }

        // A removed mark goes on acceptance, so it shows the original's formatting instead of a change to the edited one's.
        [Fact]
        public void CompareRedlineKeepsTheOriginalFormattingOnARemovedParagraphMark() {
            static string Line(string text) => $"<w:p><w:pPr><w:spacing w:line=\"480\" w:lineRule=\"auto\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
            string source = WriteRedlineBody("removed_mark_source", Line("Search terms used") + Line("Venous malformation") + "<w:p/>");
            string target = WriteRedlineBody("removed_mark_target", "<w:p><w:r><w:t>Search terms used</w:t></w:r></w:p>");
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            ParagraphProperties[] removed = redline.MainDocumentPart!.Document!.Body!.Descendants<ParagraphProperties>()
                .Where(properties => properties.ParagraphMarkRunProperties?.GetFirstChild<Deleted>() != null).ToArray();
            Assert.NotEmpty(removed);
            Assert.All(removed, properties => {
                Assert.Equal("480", properties.SpacingBetweenLines?.Line?.Value);
                Assert.Null(properties.ParagraphPropertiesChange);
            });
        }

        // The mark of a paragraph that stays sets the height of an empty line, so a change of it is tracked too.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareRedlineTracksTheFormattingOfAParagraphMarkThatStays(bool inCell) {
            string Body(string size, string text) {
                string line = $"<w:p><w:pPr><w:rPr><w:sz w:val=\"{size}\"/></w:rPr></w:pPr></w:p>";
                string lines = $"<w:p><w:r><w:t>{text} words here</w:t></w:r></w:p>{line}<w:p><w:r><w:t>After</w:t></w:r></w:p>";
                return inCell ? $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{lines}</w:tc></w:tr></w:tbl><w:p/>" : lines;
            }
            string source = WriteRedlineBody("mark_source", Body("20", "Old")), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("mark_target", Body("48", "New")), output, new WordComparisonOptions());
            foreach (bool accept in new[] { true, false }) {
                using WordprocessingDocument resolved = WordprocessingDocument.Open(ResolveRedline(output, output, accept), false);
                Assert.Equal(accept ? "48" : "20", Assert.Single(resolved.MainDocumentPart!.Document!.Body!.Descendants<ParagraphMarkRunProperties>()).GetFirstChild<FontSize>()!.Val!.Value);
            }
        }

        [Fact]
        public void CompareRedlineKeepsTheMarkFormattingOfARemovedLastCellParagraph() {
            static string Line(string text, string size) => $"<w:p><w:pPr><w:rPr><w:sz w:val=\"{size}\"/></w:rPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
            static string Cell(string lines) => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{lines}</w:tc></w:tr></w:tbl><w:p/>";
            string source = WriteRedlineBody("cell_mark_source", Cell(Line("First line", "20") + Line("Second entry", "40"))), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("cell_mark_target", Cell(Line("First line", "40"))), output, new WordComparisonOptions());
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Equal(new[] { "20", "40" }, rejected.MainDocumentPart!.Document!.Body!.Descendants<ParagraphMarkRunProperties>()
                .Select(mark => mark.GetFirstChild<FontSize>()!.Val!.Value!));
        }

        // The text of a comment can end in the paragraph before its reference; both are removed or added together.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineTracksACommentThatEndsAtTheStartOfTheNextParagraph(bool removed) {
            const string kept = "<w:p><w:r><w:t>Kept text</w:t></w:r></w:p>";
            string plain = WriteRedlineBody("comment_plain", kept);
            string commented = WriteRedlineBody("comment_marked", kept + "<w:p><w:commentRangeStart w:id=\"0\"/><w:r><w:t>Reviewed words</w:t></w:r></w:p>" +
                "<w:p><w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r><w:r><w:t>Following words</w:t></w:r></w:p>");
            using (WordprocessingDocument package = WordprocessingDocument.Open(commented, true)) {
                package.MainDocumentPart!.AddNewPart<WordprocessingCommentsPart>().Comments = new Comments(
                    new Comment(new Paragraph(new Run(new Text("Check this.")))) { Id = "0", Author = "Reviewer" });
            }
            string output = commented + ".out.docx";
            WordDocumentComparer.Compare(removed ? commented : plain, removed ? plain : commented, output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            CommentReference reference = Assert.Single(redline.MainDocumentPart!.Document!.Body!.Descendants<CommentReference>());
            Assert.IsType(removed ? typeof(DeletedRun) : typeof(InsertedRun), reference.Parent!.Parent);
            Paragraph paragraph = reference.Ancestors<Paragraph>().First();
            Assert.Same(reference.Parent, paragraph.Descendants<Run>().First());
        }

        // Word has no underline named "1", so an underline without a value goes back as it was written.
        [Fact]
        public void CompareRedlineKeepsAStyleUnderlineWithoutAValue() {
            static string Styles(string size) => $"<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:rPr><w:u/></w:rPr></w:style>" +
                $"<w:style w:type=\"paragraph\" w:styleId=\"Lead\"><w:name w:val=\"Lead\"/><w:basedOn w:val=\"Normal\"/><w:rPr><w:sz w:val=\"{size}\"/></w:rPr></w:style>";
            const string body = "<w:p><w:pPr><w:pStyle w:val=\"Lead\"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>";
            string source = WriteRedlineBody("underline_source", body, Styles("20"));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("underline_target", body, Styles("28")), output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            RunPropertiesChange change = Assert.Single(redline.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Descendants<RunPropertiesChange>());
            Assert.Null(Assert.Single(change.Descendants<Underline>()).Val);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineTracksTheFormattingOfTablesRowsAndCells(bool accept) {
            static string Table(int width, int height, string fill, params string[][] rows) =>
                $"<w:tbl><w:tblPr><w:tblW w:w=\"{width * 2}\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"{width}\"/><w:gridCol w:w=\"{width}\"/></w:tblGrid>" +
                string.Concat(rows.Select(cells => $"<w:tr><w:trPr><w:trHeight w:val=\"{height}\"/></w:trPr>" + string.Concat(cells.Select(text =>
                    $"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/><w:shd w:val=\"clear\" w:fill=\"{fill}\"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>")) + "</w:tr>")) + "</w:tbl><w:p/>";
            static string[] Formatting(string path) {
                using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
                Table table = Assert.Single(document.MainDocumentPart!.Document!.Body!.Elements<Table>());
                return table.Descendants().Where(node => node is TableProperties or TableGrid or TableRowProperties or TableCellProperties)
                    .Select(node => node.LocalName + string.Concat(node.Descendants().Select(child => child.LocalName + string.Concat(child.GetAttributes().Select(item => item.Value))))).ToArray();
            }
            string source = WriteRedlineBody("table_format_source", Table(2000, 300, "FF0000", new[] { "Item", "Amount" }, new[] { "Paper", "Twelve" }));
            // The added row and the added cell must not shift which row and cell gets its formatting back.
            string target = WriteRedlineBody("table_format_target", Table(3000, 600, "00FF00", new[] { "Item", "Amount" }, new[] { "Pencils", "Forty" }, new[] { "Paper", "Twelve" }));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions());
            Assert.Equal(Formatting(accept ? target : source), Formatting(ResolveRedline(output, output, accept)));
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(redline.MainDocumentPart!).Select(error => error.Description));
        }

        // Word's compare records nothing either when a cell only repeats the shading its table style gives it.
        [Theory]
        [InlineData("FF0000", "FF0000", 0)]
        [InlineData("00FF00", "FF0000", 1)]
        [InlineData("FF0000", "0000FF", 1)]
        public void CompareRedlineRecordsCellFormattingOnlyWhenTheCellLooksDifferent(string fill, string editedStyleFill, int expected) {
            static string Styles(string color) => $"<w:style w:type=\"table\" w:styleId=\"Red\"><w:name w:val=\"Red\"/><w:tcPr><w:shd w:val=\"clear\" w:fill=\"{color}\"/></w:tcPr></w:style>";
            static string Table(string cell) => "<w:tbl><w:tblPr><w:tblStyle w:val=\"Red\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>" +
                $"<w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/>{cell}</w:tcPr><w:p><w:r><w:t>Paper</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>";
            string source = WriteRedlineBody($"same_look_source_{fill}_{editedStyleFill}", Table($"<w:shd w:val=\"clear\" w:fill=\"{fill}\"/>"), Styles("FF0000")), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody($"same_look_target_{fill}_{editedStyleFill}", Table(""), Styles(editedStyleFill)), output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Equal(expected, redline.MainDocumentPart!.Document!.Descendants<TableCellPropertiesChange>().Count());
        }

        // The same words in another number of cells replace the row, while the table stays.
        [Fact]
        public void CompareRedlineGivesATableItsWidthBackWhenAllItsRowsAreReplaced() {
            static string Table(int width, string grid, params string[] cells) => $"<w:tbl><w:tblPr><w:tblW w:w=\"{width}\" w:type=\"dxa\"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid><w:tr>" +
                string.Concat(cells.Select(text => $"<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>")) + "</w:tr></w:tbl><w:p/>";
            string source = WriteRedlineBody("replaced_rows_source", Table(3000, "<w:gridCol w:w=\"3000\"/>", "A | B")), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("replaced_rows_target", Table(6000, "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"4000\"/>", "A", "B")), output, new WordComparisonOptions());
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Table table = Assert.Single(rejected.MainDocumentPart!.Document!.Body!.Elements<Table>());
            Assert.Equal(("A | B", "3000", "3000"), (Assert.Single(table.Elements<TableRow>()).InnerText, table.GetFirstChild<TableProperties>()!.TableWidth!.Width!.Value, Assert.Single(table.Descendants<GridColumn>()).Width!.Value));
        }

        [Fact]
        public void CompareRedlineGivesCellsBesideAnAddedCellTheirFormattingBack() {
            static string Row(string fill, params string[] cells) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>" + string.Concat(cells.Select(text =>
                $"<w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"{fill}\"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>")) + "</w:tr></w:tbl><w:p/>";
            string source = WriteRedlineBody("added_cell_source", Row("FF0000", "Item name", "Amount due")), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("added_cell_target", Row("00FF00", "Item name", "Colour", "Amount due")), output, new WordComparisonOptions());
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.All(rejected.MainDocumentPart!.Document!.Body!.Descendants<TableCell>().Where(cell => cell.InnerText.Length > 0),
                cell => Assert.Equal("FF0000", cell.TableCellProperties!.Shading!.Fill!.Value));
        }

        // What the comparison leaves out still decides which table, row and cell of the original belongs to which.
        [Theory]
        [InlineData("table")]
        [InlineData("row")]
        [InlineData("only row")]
        [InlineData("cell")]
        [InlineData("no cell")]
        public void CompareRedlineGivesCellsTheirFormattingBackBesideChangesItDoesNotTrack(string added) {
            static string Cell(string text, string fill) => $"<w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"{fill}\"/></w:tcPr><w:p>{(text.Length == 0 ? "" : $"<w:r><w:t>{text}</w:t></w:r>")}</w:p></w:tc>";
            static string Table(params string[] rows) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" + string.Concat(rows.Select(row => $"<w:tr>{row}</w:tr>")) + "</w:tbl><w:p/>";
            string first = Cell("First item name", "FF0000"), second = Cell("Second total amount", "0000FF"), third = Cell("Third closing remark", "00FF00");
            string recolored = Cell("First item name", "FFFFFF");
            (string old, string edited) = added switch {
                "table" => (Table(first) + Table(second), Table(third) + Table(recolored) + Table(second)),
                "row" => (Table(first, second, Cell("Dropped final line", "FFFF00")), Table(third, recolored, second)),
                "only row" => (Table(first, second), Table(third, recolored, second)),
                "no cell" => (Table(third + first + second), Table(recolored + second)),
                _ => (Table(first + second), Table(Cell("", "00FF00") + recolored + second))
            };
            var options = new WordComparisonOptions();
            if (added == "no cell") options.TrackTextFindings = false;
            else if (added != "cell") options.IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.TableCell };
            string source = WriteRedlineBody("untracked_source_" + added, old), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("untracked_target_" + added, edited), output, options);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            string FillOf(string text) => rejected.MainDocumentPart!.Document!.Body!.Descendants<TableCell>().Single(cell => cell.InnerText == text).TableCellProperties!.Shading!.Fill!.Value!;
            Assert.Equal(("FF0000", "0000FF"), (FillOf("First item name"), FillOf("Second total amount")));
        }

        [Fact]
        public void CompareRedlineSharesAListWhoseLevelsAreOverriddenInAnotherOrder() {
            string Write(string name, params int[] levels) {
                string path = WriteRedlineBody(name, "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Shared entry</w:t></w:r></w:p>");
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                (main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>()).Numbering = new Numbering(
                    new AbstractNum(new Level(new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%1." }) { LevelIndex = 0 }) { AbstractNumberId = 0 },
                    new NumberingInstance(levels.Select(level => (OpenXmlElement)new LevelOverride(new StartOverrideNumberingValue { Val = 5 + level }) { LevelIndex = level }).Prepend(new AbstractNumId { Val = 0 })) { NumberID = 1 });
                return path;
            }
            string source = Write("override_order_source", 0, 1), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, Write("override_order_target", 1, 0), output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Empty(redline.MainDocumentPart!.Document!.Descendants<ParagraphPropertiesChange>());
            Assert.Single(redline.MainDocumentPart.NumberingDefinitionsPart!.Numbering!.Elements<NumberingInstance>());
        }

        // The original's list only names a numbering style; the levels are in that style's own definition.
        [Theory]
        [InlineData(false, ")")]
        [InlineData(true, ")")]
        // Only the number the list starts at differs.
        [InlineData(true, ".")]
        public void CompareRedlineKeepsTheLevelsOfAListThatNamesANumberingStyle(bool sharesItsNumber, string suffix) {
            const string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>";
            static string Item(string text, int list) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
            static Level Letters(string text) => new(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.LowerLetter }, new LevelText { Val = text }) { LevelIndex = 0 };
            string Write(string name, string body, string extraStyles, params OpenXmlElement[] lists) {
                string path = WriteRedlineBody($"style_list_{name}_{sharesItsNumber}_{(suffix == "." ? "dot" : "bracket")}", body, styles + extraStyles);
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                (main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>()).Numbering = new Numbering(lists);
                return path;
            }
            string source = Write("source", Item("Shared entry", 1) + Item("Dropped entry", 1),
                "<w:style w:type=\"numbering\" w:styleId=\"Outline\"><w:name w:val=\"Outline\"/><w:pPr><w:numPr><w:numId w:val=\"2\"/></w:numPr></w:pPr></w:style>",
                new AbstractNum(new NumberingStyleLink { Val = "Outline" }) { AbstractNumberId = 0 }, new AbstractNum(new StyleLink { Val = "Outline" }, Letters("%1" + suffix)) { AbstractNumberId = 1 },
                new NumberingInstance(new AbstractNumId { Val = 0 }, new LevelOverride(new StartOverrideNumberingValue { Val = 5 }) { LevelIndex = 0 }) { NumberID = 1 }, new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 2 });
            int number = sharesItsNumber ? 1 : 3;
            string target = Write("target", Item("Shared entry", number), "", new AbstractNum(Letters("%1.")) { AbstractNumberId = 0 }, new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = number });
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions());
            using WordDocument rejected = WordDocument.Load(ResolveRedline(output, output, accept: false));
            Assert.Equal(new[] { (0, "e" + suffix), (0, "f" + suffix) }, WordDocumentTraversal.BuildListMarkers(rejected).Values);
        }

        // The second level belongs to the style, and neither the paragraph nor the style says so.
        [Theory]
        [InlineData(false, 2)]
        [InlineData(true, 2)]
        [InlineData(false, int.MaxValue)]
        public void CompareRedlineKeepsTheLevelAStyleHasInAListThatSharesItsNumber(bool fromBaseStyle, int unrelatedList) {
            const string reference = "<w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"1\"/></w:numPr>";
            string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
                $"<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:name w:val=\"Base\"/>{(fromBaseStyle ? $"<w:pPr>{reference}</w:pPr>" : "")}</w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Entry\"><w:name w:val=\"Entry\"/><w:basedOn w:val=\"Base\"/></w:style>";
            string Write(string name, NumberFormatValues format, params string[] items) {
                string path = WriteRedlineBody(name, string.Concat(items.Select(item => $"<w:p><w:pPr><w:pStyle w:val=\"Entry\"/>{(fromBaseStyle ? "" : reference)}</w:pPr><w:r><w:t>{item}</w:t></w:r></w:p>")), styles);
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                (main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>()).Numbering = new Numbering(
                    new AbstractNum(
                        new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = format }, new LevelText { Val = "%1" }) { LevelIndex = 0 },
                        new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = format }, new ParagraphStyleIdInLevel { Val = "Entry" }, new LevelText { Val = "%2" }) { LevelIndex = 1 }) { AbstractNumberId = 0 },
                    new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 1 }, new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = unrelatedList });
                return path;
            }
            string source = Write($"linked_level_source_{fromBaseStyle}_{unrelatedList}", NumberFormatValues.LowerLetter, "Shared entry", "Dropped entry"), output = source + ".out.docx";
            WordDocumentComparer.Compare(source, Write($"linked_level_target_{fromBaseStyle}_{unrelatedList}", NumberFormatValues.Decimal, "Shared entry"), output, new WordComparisonOptions());
            using WordDocument rejected = WordDocument.Load(ResolveRedline(output, output, accept: false));
            Assert.Equal(new[] { (1, "a"), (1, "b") }, WordDocumentTraversal.BuildListMarkers(rejected).Values);
        }

        // Both documents number their first list 1, one with bullets and one with numbers.
        [Theory]
        [InlineData(true, false)]
        [InlineData(false, false)]
        [InlineData(true, true)]
        [InlineData(false, true)]
        public void CompareRedlineKeepsListsApartThatShareANumber(bool accept, bool fromStyle) {
            const string reference = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";
            string Item(string text) => $"<w:p><w:pPr>{(fromStyle ? "<w:pStyle w:val=\"Entry\"/>" : reference)}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
            string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
                $"<w:style w:type=\"paragraph\" w:styleId=\"Entry\"><w:name w:val=\"Entry\"/><w:basedOn w:val=\"Normal\"/><w:pPr>{reference}</w:pPr></w:style>";
            string Write(string name, NumberFormatValues format, string label, string body) {
                string path = WriteRedlineBody(name, body, styles);
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                (main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>()).Numbering = new Numbering(
                    new AbstractNum(new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = format }, new LevelText { Val = label }) { LevelIndex = 0 }) { AbstractNumberId = 0 },
                    new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 1 });
                return path;
            }
            string source = Write($"lists_source_{fromStyle}", NumberFormatValues.Bullet, "o", Item("Shared entry") + Item("Dropped entry"));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, Write($"lists_target_{fromStyle}", NumberFormatValues.Decimal, "%1.", Item("Shared entry")), output, new WordComparisonOptions());
            using WordprocessingDocument resolved = WordprocessingDocument.Open(ResolveRedline(output, output, accept), false);
            MainDocumentPart part = resolved.MainDocumentPart!;
            List<Paragraph> items = part.Document!.Body!.Elements<Paragraph>().Where(paragraph => paragraph.InnerText.Length > 0).ToList();
            Assert.Equal(accept ? 1 : 2, items.Count);
            Assert.All(items, item => {
                NumberingProperties numbering = item.ParagraphProperties!.NumberingProperties ??
                    part.StyleDefinitionsPart!.Styles!.Elements<Style>().Single(style => style.StyleId == "Entry").StyleParagraphProperties!.NumberingProperties!;
                Numbering lists = part.NumberingDefinitionsPart!.Numbering!;
                NumberingInstance list = lists.Elements<NumberingInstance>().Single(node => node.NumberID!.Value == numbering.NumberingId!.Val!.Value);
                Level level = lists.Elements<AbstractNum>().Single(node => node.AbstractNumberId!.Value == list.AbstractNumId!.Val!.Value).Elements<Level>().Single();
                Assert.Equal(accept ? NumberFormatValues.Decimal : NumberFormatValues.Bullet, level.NumberingFormat!.Val!.Value);
            });
        }

        [Fact]
        public void CompareRedlineKeepsACommentInsideAChangedInlineControl() {
            static string Line(string content) => $"<w:p><w:sdt><w:sdtPr><w:tag w:val=\"Field\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt></w:p>";
            string source = WriteRedlineBody("control_comment_source", Line("<w:r><w:t xml:space=\"preserve\">Field  with </w:t></w:r><w:commentRangeStart w:id=\"0\"/><w:r><w:t>reviewed words</w:t></w:r>" +
                "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r><w:r><w:t xml:space=\"preserve\"> and more</w:t></w:r>"));
            using (WordprocessingDocument package = WordprocessingDocument.Open(source, true)) {
                package.MainDocumentPart!.AddNewPart<WordprocessingCommentsPart>().Comments = new Comments(
                    new Comment(new Paragraph(new Run(new Text("Check this.")))) { Id = "0", Author = "Reviewer" });
            }
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("control_comment_target", Line("<w:r><w:t>Something else</w:t></w:r>")), output, new WordComparisonOptions());
            foreach (bool accept in new[] { true, false }) {
                using WordprocessingDocument resolved = WordprocessingDocument.Open(ResolveRedline(output, output, accept), false);
                SdtRun control = resolved.MainDocumentPart!.Document!.Body!.Descendants<SdtRun>().Single();
                Assert.Equal(accept ? 0 : 1, control.Descendants<CommentReference>().Count());
                if (accept) continue;
                Assert.Equal("reviewed words", string.Concat(control.Descendants<Text>().Where(text =>
                    text.Ancestors<Run>().First() is var run && run.IsAfter(control.Descendants<CommentRangeStart>().Single()) && run.IsBefore(control.Descendants<CommentRangeEnd>().Single())).Select(text => text.Text)));
            }
        }

        [Fact]
        public void CompareRedlineKeepsACommentThatStartsAfterTheTextOfAnInlineControl() {
            static string Line(string content, string end) => $"<w:p><w:sdt><w:sdtPr><w:tag w:val=\"Field\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt><w:r><w:t xml:space=\"preserve\"> tail words</w:t></w:r>{end}</w:p>";
            string source = WriteCommentedBody("control_end_comment_source", 1, Line("<w:r><w:t>Field</w:t></w:r><w:commentRangeStart w:id=\"0\"/>", "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>"));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("control_end_comment_target", Line("<w:r><w:t>Other</w:t></w:r>", "")), output, new WordComparisonOptions());
            Assert.Equal(" tail words", Assert.Single(CommentedTexts(output)));
        }

        // The second comment starts after the control's text; the first one is only on the removed text.
        [Fact]
        public void CompareRedlineRemovesACommentWithItsTextBesideOneThatStartsAfterIt() {
            static string Marker(string kind, int id) => $"<w:commentRange{kind} w:id=\"{id}\"/>" + (kind == "End" ? $"<w:r><w:commentReference w:id=\"{id}\"/></w:r>" : "");
            static string Line(string content, string end) => $"<w:p><w:sdt><w:sdtPr><w:tag w:val=\"Field\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt><w:r><w:t xml:space=\"preserve\"> tail words</w:t></w:r>{end}</w:p>";
            string source = WriteCommentedBody("two_comments_source", 2, Line(Marker("Start", 0) + "<w:r><w:t>Field</w:t></w:r>" + Marker("Start", 1) + Marker("End", 0), Marker("End", 1)));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("two_comments_target", Line("<w:r><w:t>Other</w:t></w:r>", "")), output, new WordComparisonOptions());
            Assert.Equal(new[] { "Field", " tail words" }, CommentedTexts(output));
            Assert.Equal(new[] { " tail words" }, CommentedTexts(ResolveRedline(output, output, accept: true)));
        }

        [Fact]
        public void CompareRedlineKeepsACommentOnALineBreak() {
            static string Line(string start, string end) => $"<w:p><w:r><w:t>First line</w:t></w:r>{start}<w:r><w:br/></w:r>{end}</w:p>";
            string source = WriteCommentedBody("break_comment_source", 1, Line("<w:commentRangeStart w:id=\"0\"/>", "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>"));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("break_comment_target", Line("", "")), output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Body body = redline.MainDocumentPart!.Document!.Body!;
            Assert.True(body.Descendants<CommentRangeStart>().Single().IsBefore(body.Descendants<Break>().Single()));
        }

        private string WriteCommentedBody(string name, int comments, string body) {
            string path = WriteRedlineBody(name, body);
            using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
            package.MainDocumentPart!.AddNewPart<WordprocessingCommentsPart>().Comments = new Comments(Enumerable.Range(0, comments).Select(id =>
                new Comment(new Paragraph(new Run(new Text("Check this.")))) { Id = id.ToString(), Author = "Reviewer" }));
            return path;
        }

        /// <summary>The text each comment is on, in document order.</summary>
        private static string[] CommentedTexts(string path) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
            Body body = document.MainDocumentPart!.Document!.Body!;
            return body.Descendants<CommentRangeStart>().Select(start => string.Concat(body.Descendants<Run>().Where(run => run.IsAfter(start) &&
                run.IsBefore(body.Descendants<CommentRangeEnd>().Single(end => end.Id!.Value == start.Id!.Value))).Select(run => run.InnerText))).ToArray();
        }

        // Word leaves an empty bracket behind when it rejects one that has no formatting to hold the revision.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineFormatsTheFramesOfTrackedEquations(bool added) {
            const string text = "<w:p><w:r><w:t>Intro words</w:t></w:r></w:p>";
            const string equation = "<w:p><m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:d><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath></m:oMathPara></w:p>";
            string without = WriteRedlineBody("frame_without", text), with = WriteRedlineBody("frame_with", text + equation), output = with + ".out.docx";
            WordDocumentComparer.Compare(added ? without : with, added ? with : without, output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Equal("Cambria Math", Assert.Single(redline.MainDocumentPart!.Document!.Body!.Descendants<DocumentFormat.OpenXml.Math.ControlProperties>()).Descendants<RunFonts>().Single().Ascii!.Value);
        }

        // Notes are read in the order of their references; one that nothing refers to doesn't matter.
        [Fact]
        public void CompareFindsMovedParagraphsBesideNotesReferencedOutOfOrder() {
            static string Note(int id) => $"<w:footnote w:id=\"{id}\"><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Note {id}</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:footnote>";
            string Write(string name, string first, string second, string notes) {
                string path = WriteRedlineBody(name, $"<w:p><w:r><w:t>{first}</w:t></w:r></w:p><w:p><w:r><w:t>{second}</w:t></w:r></w:p>" +
                    "<w:p><w:r><w:footnoteReference w:id=\"2\"/></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>");
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                FootnotesPart part = package.MainDocumentPart!.FootnotesPart ?? package.MainDocumentPart.AddNewPart<FootnotesPart>();
                part.Footnotes = new Footnotes($"<w:footnotes {LinkMarkupNamespaces}>{notes}</w:footnotes>");
                return path;
            }
            string source = Write("notes_source", "One", "Two", Note(1) + Note(2));
            string target = Write("notes_target", "Two", "One", Note(1) + Note(2) + Note(3));
            Assert.Contains(WordDocumentComparer.Compare(source, target).Findings, finding => finding.Location == "document-order");
        }
    }
}
