using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
#if NET5_0_OR_GREATER
using System.Runtime.Versioning;
#endif
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Opens OfficeIMO-saved documents in desktop Word without repair, saves them back through Word and reloads
    /// Word's copy with OfficeIMO. Runs only when OFFICEIMO_RUN_OFFICE_SAVE_COM_VALIDATION=1.
    /// </summary>
    public partial class Word {
        private const string OfficeSaveComOutputEnv = "OFFICEIMO_OFFICE_SAVE_COM_OUTPUT";
        private const string OfficeSavePass = "pass";
        private const string OfficeSaveRepair = "repair";
        private const string OfficeSaveFail = "fail";
        private static readonly TimeSpan OfficeSaveComFileTimeout = TimeSpan.FromSeconds(90);
        private static readonly TimeSpan OfficeSaveComWorkerExitTimeout = TimeSpan.FromSeconds(30);
        private static readonly TimeSpan OfficeIdleWaitLimit = TimeSpan.FromMinutes(15);
        private static readonly TimeSpan OfficeIdlePollInterval = TimeSpan.FromSeconds(20);

        private sealed class OfficeSaveComResult {
            public OfficeSaveComResult(string name, string area, string path) {
                Name = name;
                Area = area;
                Path = path;
            }

            public string Name { get; }
            public string Area { get; }
            public string Path { get; }
            public string Status { get; set; } = OfficeSaveFail;
            public string Detail { get; set; } = string.Empty;
            public bool WordSaved { get; set; }
            public bool OfficeImoReloaded { get; set; }
            public string WordContent { get; set; } = string.Empty;
            /// <summary>The Word automation thread was still running after the timeout, so no further document may open.</summary>
            public bool WorkerStillRunning { get; set; }
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        [OfficeSaveComFact]
        [Trait("Category", "MicrosoftOfficeInteroperability")]
        public void OfficeSave_WordDocumentsOpenWithoutRepairAndResaveInDesktopWord() {
            Assert.True(IsWindowsPlatform(), "Desktop Word validation requires Windows.");
            Assert.True(IsWordComAvailable(), "Desktop Word validation requires Microsoft Word COM automation.");

            string outputDirectory = ResolveOfficeSaveOutputDirectory();
            List<(string Name, string Area, string Path, string Expected)> corpus = BuildOfficeSaveCorpus(outputDirectory);
            string controlPath = Path.Combine(outputDirectory, "control-dangling-relationship.docx");
            WriteDanglingRelationshipControl(controlPath);

            WaitForDesktopWordToBeIdle();

            // The control proves that this machine's Word reports a repair through the detection below.
            OfficeSaveComResult control = ValidateDocumentInDesktopWord("control-dangling-relationship", "calibration (expected repair)", controlPath, string.Empty);
            var results = new List<OfficeSaveComResult>();
            string? stoppedAfter = control.WorkerStillRunning ? control.Name : null;
            foreach ((string name, string area, string path, string expected) in corpus) {
                if (stoppedAfter != null) {
                    // A Word automation thread that could not be stopped may still drive Word; opening more documents
                    // could mix their results.
                    results.Add(new OfficeSaveComResult(name, area, path) {
                        Status = OfficeSaveFail,
                        Detail = "Not opened: Word automation for " + stoppedAfter + " could not be stopped."
                    });
                    continue;
                }

                OfficeSaveComResult result = ValidateDocumentInDesktopWord(name, area, path, expected);
                results.Add(result);
                if (result.WorkerStillRunning) stoppedAfter = name;
            }

            WriteOfficeSaveSummary(outputDirectory, results, control);
            RemovePassingOfficeSaveFiles(results, control);

            // Only a repair proves the detection works; a failure may come from activation, configuration or a timeout
            // before Word ever looked at the file.
            Assert.True(control.Status == OfficeSaveRepair,
                "The deliberately broken control document was classified as " + control.Status + " instead of repair, so repair detection was not calibrated: " + control.Detail);
            List<OfficeSaveComResult> failures = results.Where(result => result.Status != OfficeSavePass).ToList();
            Assert.True(failures.Count == 0,
                "Desktop Word did not accept every OfficeIMO document. Summary: " + Path.Combine(outputDirectory, "office-save-com-summary.md") + Environment.NewLine +
                string.Join(Environment.NewLine, failures.Select(result => result.Name + " [" + result.Status + "]: " + result.Detail)));
        }

        private static string ResolveOfficeSaveOutputDirectory() {
            string? configured = Environment.GetEnvironmentVariable(OfficeSaveComOutputEnv);
            string root = string.IsNullOrWhiteSpace(configured)
                ? Path.Combine(Path.GetTempPath(), "OfficeIMO-OfficeSaveCom")
                : configured!;
            // Word reports the opened document's absolute path, which the repair check compares with the fixture path.
            // Only the files this run writes are replaced; other documents in the folder are left alone.
            string directory = Path.GetFullPath(Path.Combine(root, "word", GetCurrentTargetFrameworkLabel()));
            Directory.CreateDirectory(directory);
            return directory;
        }

        private List<(string Name, string Area, string Path, string Expected)> BuildOfficeSaveCorpus(string directory) {
            var corpus = new List<(string Name, string Area, string Path, string Expected)>();
            string Add(string name, string area, string expected = "") {
                string path = Path.Combine(directory, name + ".docx");
                File.Delete(path);
                corpus.Add((name, area, path, expected));
                return path;
            }

            string stylesPath = Add("styles", "custom paragraph and character styles");
            using (WordDocument document = WordDocument.Create(stylesPath)) {
                WriteStyles(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("lists", "bulleted, numbered and multi-level lists", "ListParagraphs=9"))) {
                WriteLists(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("tables", "merged cells, borders, header row", "Tables=1"))) {
                WriteTables(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("headers-footers", "default/first/even headers and footers per section", "Sections=2"))) {
                WriteHeadersAndFooters(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("comments", "comments with replies", "Comments=4"))) {
                WriteComments(document);
                document.Save();
            }

            string trackedPath = Add("tracked-changes", "tracked insertions and deletions", "Revisions>=4");
            using (WordDocument document = WordDocument.Create(trackedPath)) {
                WriteTrackedChanges(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("images", "inline and floating images", "InlineShapes=1;Shapes=2"))) {
                WriteImages(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("fields", "PAGE, NUMPAGES, DATE, TOC and hyperlinks", "Fields>=4;Hyperlinks>=2"))) {
                WriteFields(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("sections", "orientation, columns and section breaks", "Sections=4"))) {
                WriteSections(document);
                document.Save();
            }

            using (WordDocument document = WordDocument.Create(Add("combined", "all areas in one document", "Comments=4;Revisions>=4;InlineShapes=1;Shapes=2;Sections=5;Tables=1;ListParagraphs=9;Hyperlinks>=2"))) {
                WriteStyles(document);
                WriteLists(document);
                WriteTables(document);
                WriteComments(document);
                WriteTrackedChanges(document);
                WriteImages(document);
                WriteFields(document);
                WriteHeadersAndFooters(document);
                WriteSections(document);
                document.Save();
            }

            string editedPath = Add("load-edit-save", "load, edit and save of an earlier OfficeIMO document", "Comments=1;Tables=1;ListParagraphs=1");
            File.Copy(stylesPath, editedPath, overwrite: true);
            using (WordDocument document = WordDocument.Load(editedPath)) {
                document.Paragraphs[0].Text = "Edited heading";
                document.AddParagraph("Paragraph added after reload").Bold = true;
                WordList list = document.AddList(WordListStyle.Bulleted);
                list.AddItem("Item added after reload");
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Added";
                document.AddParagraph("Comment target").AddComment("Added after reload", "Reviewer", "RV");
                document.Save();
            }

            string acceptedPath = Add("tracked-changes-accepted", "AcceptRevisions result", "Revisions=0");
            File.Copy(trackedPath, acceptedPath, overwrite: true);
            using (WordDocument document = WordDocument.Load(acceptedPath)) {
                document.AcceptRevisions();
                document.Save();
            }

            string rejectedPath = Add("tracked-changes-rejected", "RejectRevisions result", "Revisions=0");
            File.Copy(trackedPath, rejectedPath, overwrite: true);
            using (WordDocument document = WordDocument.Load(rejectedPath)) {
                document.RejectRevisions();
                document.Save();
            }

            string compareSource = Path.Combine(directory, "compare-input-source.docx");
            string compareTarget = Path.Combine(directory, "compare-input-target.docx");
            WriteComparisonInputs(compareSource, compareTarget);
            string comparedPath = Add("compare-tracked", "WordDocumentComparer tracked-changes output", "Revisions>=4;FormattingRevisions>=1");
            WordDocumentComparer.Compare(compareSource, compareTarget, comparedPath);
            WordDocumentComparer.Compare(compareSource, compareTarget, Add("compare-report", "WordDocumentComparer report output"),
                new WordComparisonOptions { OutputMode = WordComparisonOutputMode.Report });
            File.Delete(compareSource);
            File.Delete(compareTarget);

            // The comparer output also carries formatting revisions, which the hand-built tracked document cannot.
            string comparedAcceptedPath = Add("compare-tracked-accepted", "AcceptRevisions on comparer output", "Revisions=0");
            File.Copy(comparedPath, comparedAcceptedPath, overwrite: true);
            using (WordDocument document = WordDocument.Load(comparedAcceptedPath)) {
                document.AcceptRevisions();
                document.Save();
            }

            string comparedRejectedPath = Add("compare-tracked-rejected", "RejectRevisions on comparer output", "Revisions=0");
            File.Copy(comparedPath, comparedRejectedPath, overwrite: true);
            using (WordDocument document = WordDocument.Load(comparedRejectedPath)) {
                document.RejectRevisions();
                document.Save();
            }

            return corpus;
        }

        private static void WriteStyles(WordDocument document) {
            WordStyle body = document.Styles.Contains("ValidationBody")
                ? document.Styles["ValidationBody"]
                : document.Styles.AddParagraphStyle("ValidationBody", "Validation Body");
            body.FontFamily = "Georgia";
            body.SpacingAfter = OfficeLength.Points(6);
            body.ParagraphFillColor = OfficeColor.Parse("#FFF2CC");
            body.Borders.BottomStyle = WordBorderStyle.Single;
            body.Borders.BottomSize = OfficeLength.Points(1);

            WordStyle term = document.Styles.Contains("ValidationTerm")
                ? document.Styles["ValidationTerm"]
                : document.Styles.AddCharacterStyle("ValidationTerm", "Validation Term");
            term.Bold = true;
            term.Color = OfficeColor.Parse("#C00000");

            document.AddParagraph("Styles").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Body text in a custom paragraph style with ").Style(body)
                .AddText("a custom character style").CharacterStyle(term)
                .AddText(" inside it.");
            WordParagraph direct = document.AddParagraph("Direct formatting: ");
            direct.AddText("bold").Bold = true;
            direct.AddText(", ");
            direct.AddText("italic").Italic = true;
            direct.AddText(" and ");
            WordParagraph colored = direct.AddText("colored");
            colored.Color = OfficeColor.Parse("#1F4E79");
        }

        private static void WriteLists(WordDocument document) {
            document.AddParagraph("Lists").Style = WordParagraphStyles.Heading1;
            WordList bullets = document.AddList(WordListStyle.Bulleted);
            bullets.AddItem("First bullet");
            bullets.AddItem("Second bullet");
            bullets.AddItem("Nested bullet", 1);

            WordList numbers = document.AddList(WordListStyle.Numbered);
            numbers.AddItem("First number");
            numbers.AddItem("Second number");

            WordList outline = document.AddList(WordListStyle.Headings111);
            outline.AddItem("Level one");
            outline.AddItem("Level two", 1);
            outline.AddItem("Level three", 2);
            outline.AddItem("Back to level one");
        }

        private static void WriteTables(WordDocument document) {
            document.AddParagraph("Tables").Style = WordParagraphStyles.Heading1;
            WordTable table = document.AddTable(5, 4, WordTableStyle.TableGrid);
            table.RepeatHeaderRowAtTheTopOfEachPage = true;
            string[] headers = { "Region", "Q1", "Q2", "Notes" };
            for (int column = 0; column < headers.Length; column++) {
                table.Rows[0].Cells[column].Paragraphs[0].Text = headers[column];
                table.Rows[0].Cells[column].Paragraphs[0].Bold = true;
            }

            for (int row = 1; row < 5; row++) {
                for (int column = 0; column < 3; column++) {
                    table.Rows[row].Cells[column].Paragraphs[0].Text = "R" + row + "C" + column;
                }
            }

            table.Rows[1].Cells[3].Paragraphs[0].Text = "Vertically merged note";
            table.MergeCells(1, 3, 2, 1);
            table.Rows[4].Cells[0].Paragraphs[0].Text = "Horizontally merged total";
            table.MergeCells(4, 0, 1, 2);

            WordTableCellBorder borders = table.Rows[3].Cells[1].Borders;
            borders.TopStyle = WordBorderStyle.Double;
            borders.TopColor = OfficeColor.Parse("#FF0000");
            borders.TopSize = OfficeLength.Points(1.5);
            borders.LeftStyle = WordBorderStyle.Dotted;
            borders.LeftSize = OfficeLength.Points(1);
        }

        private static void WriteHeadersAndFooters(WordDocument document) {
            WordSection first = document.Sections[0];
            first.PageSetup.DifferentFirstPage = true;
            first.PageSetup.DifferentOddAndEvenPages = true;
            first.PageSetup.Header.AddParagraph("Section 1 default header");
            first.PageSetup.FirstPageHeader.AddParagraph("Section 1 first-page header");
            first.PageSetup.EvenPageHeader.AddParagraph("Section 1 even-page header");
            first.PageSetup.Footer.AddParagraph("Section 1 default footer ").AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
            first.PageSetup.FirstPageFooter.AddParagraph("Section 1 first-page footer");
            first.PageSetup.EvenPageFooter.AddParagraph("Section 1 even-page footer");
            document.AddParagraph("Header and footer page one");
            document.AddPageBreak();
            document.AddParagraph("Header and footer page two");

            WordSection second = document.AddSection(WordSectionBreakType.NextPage);
            second.PageSetup.Header.AddParagraph("Section 2 header");
            second.PageSetup.Footer.AddParagraph("Section 2 footer");
            document.AddParagraph("Second section with its own header and footer");
        }

        private static void WriteComments(WordDocument document) {
            document.AddParagraph("Comments").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Paragraph with a comment thread").AddComment("Top-level comment", "Author One", "AO");
            WordComment parent = document.Comments.Last();
            WordComment reply = parent.AddReply("First reply", "Author Two", "AT");
            reply.AddReply("Reply to the reply", "Author One", "AO");
            document.AddParagraph("Second commented paragraph").AddComment("Standalone comment", "Author Two", "AT");
        }

        private static void WriteTrackedChanges(WordDocument document) {
            document.AddParagraph("Tracked changes").Style = WordParagraphStyles.Heading1;
            WordParagraph paragraph = document.AddParagraph("Original text. ");
            paragraph.AddInsertedText("Inserted text. ", "Reviewer", new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc));
            paragraph.AddDeletedText("Deleted text. ", "Reviewer", new DateTime(2026, 1, 2, 3, 4, 6, DateTimeKind.Utc));
            paragraph.AddText("Trailing text.");
            WordParagraph second = document.AddParagraph();
            second.AddDeletedText("Fully deleted paragraph text", "Editor");
            WordParagraph third = document.AddParagraph();
            third.AddInsertedText("Fully inserted paragraph text", "Editor");
        }

        private void WriteImages(WordDocument document) {
            document.AddParagraph("Images").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Inline image: ")
                .AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeLength.Pixels(80), OfficeLength.Pixels(40));
            WordParagraph floating = document.AddParagraph("Floating image anchored to this paragraph with square wrapping.");
            floating.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeLength.Pixels(100), OfficeLength.Pixels(100),
                options: new WordImageOptions { Wrapping = WordImageTextWrapping.Square });
            WordImage image = floating.Image!;
            image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            image.HorizontalPositionOffset = OfficeLength.Emus(914400);
            image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
            image.VerticalPositionOffset = OfficeLength.Emus(228600);
            document.AddParagraph("Image behind text: ")
                .AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeLength.Pixels(60), OfficeLength.Pixels(30),
                    options: new WordImageOptions { Wrapping = WordImageTextWrapping.BehindText });
        }

        private static void WriteFields(WordDocument document) {
            document.AddTableOfContents();
            document.AddParagraph("Fields").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Field heading two").Style = WordParagraphStyles.Heading2;
            document.AddParagraph("Page ").AddField(WordFieldType.Page);
            document.AddParagraph("Pages ").AddField(WordFieldType.NumPages);
            document.AddParagraph("Date ").AddField(WordFieldType.Date);
            document.AddParagraph("External link: ").AddHyperlink("OfficeIMO", new Uri("https://github.com/EvotecIT/OfficeIMO"), new WordHyperlinkOptions { ApplyStyle = true });
            document.AddParagraph("Fields target").AddBookmark("FieldsTarget");
            document.AddParagraph("Internal link: ").AddBookmarkLink("jump to target", "FieldsTarget");
        }

        private static void WriteSections(WordDocument document) {
            document.AddParagraph("Portrait section text");
            WordSection landscape = document.AddSection(WordSectionBreakType.NextPage);
            landscape.PageSetup.Orientation = OfficePageOrientation.Landscape;
            document.AddParagraph("Landscape section text");
            WordSection columns = document.AddSection(WordSectionBreakType.Continuous);
            columns.ColumnCount = 2;
            columns.ColumnsSpace = OfficeLength.Points(18);
            for (int index = 0; index < 6; index++) {
                document.AddParagraph("Two-column text " + index);
            }

            WordSection odd = document.AddSection(WordSectionBreakType.OddPage);
            odd.PageSetup.Orientation = OfficePageOrientation.Portrait;
            document.AddParagraph("Odd-page section text");
        }

        private static void WriteComparisonInputs(string sourcePath, string targetPath) {
            using (WordDocument source = WordDocument.Create(sourcePath)) {
                source.AddParagraph("Comparison heading").Style = WordParagraphStyles.Heading1;
                source.AddParagraph("This sentence stays the same.");
                source.AddParagraph("This sentence will be removed.");
                source.AddParagraph("Plain words become bold.");
                source.AddParagraph("The quick brown fox jumps.");
                WordTable table = source.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "A";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "B";
                source.Save();
            }

            using (WordDocument target = WordDocument.Create(targetPath)) {
                target.AddParagraph("Comparison heading").Style = WordParagraphStyles.Heading1;
                target.AddParagraph("This sentence stays the same.");
                target.AddParagraph("Plain words become bold.").Bold = true;
                target.AddParagraph("The quick red fox leaps.");
                target.AddParagraph("This sentence was added.");
                WordTable table = target.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "A";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "B changed";
                target.Save();
            }
        }

        /// <summary>
        /// A minimal package whose hyperlink points at a relationship id that does not exist. Word refuses it without
        /// repair, which proves that the classification below reports repairs.
        /// </summary>
        private static void WriteDanglingRelationshipControl(string path) {
            using FileStream stream = File.Create(path);
            using var archive = new ZipArchive(stream, ZipArchiveMode.Create);
            void Write(string name, string content) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(content);
            }

            Write("[Content_Types].xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Write("_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Write("word/document.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body><w:p><w:hyperlink r:id=\"rId99\"><w:r><w:t>Dangling link</w:t></w:r></w:hyperlink></w:p></w:body></w:document>");
        }

        private static HashSet<int> GetDesktopWordProcessIds() {
            var ids = new HashSet<int>();
            foreach (Process process in Process.GetProcessesByName("WINWORD")) {
                using (process) {
                    ids.Add(process.Id);
                }
            }

            return ids;
        }

        private static void WaitForDesktopWordToBeIdle() {
            Stopwatch waited = Stopwatch.StartNew();
            while (GetDesktopWordProcessIds().Count > 0) {
                Assert.True(waited.Elapsed < OfficeIdleWaitLimit,
                    "Word stayed open for " + OfficeIdleWaitLimit.TotalMinutes + " minutes; this validation only runs while no other Word instance is open.");
                Thread.Sleep(OfficeIdlePollInterval);
            }
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        private static OfficeSaveComResult ValidateDocumentInDesktopWord(string name, string area, string path, string expected) {
            var result = new OfficeSaveComResult(name, area, path);
            string savedPath = Path.Combine(Path.GetDirectoryName(path)!, Path.GetFileNameWithoutExtension(path) + "-word-saved.docx");
            File.Delete(savedPath);
            int ownedProcessId = 0;

            var worker = new Thread(() => {
                object? word = null;
                object? documents = null;
                object? document = null;
                try {
                    // Word starts a new instance for each automation client, so the returned application is always
                    // this validation's own and is quit through COM. It is assigned before it is configured so cleanup
                    // reaches it even when configuration fails. Its process may be stopped only once the returned
                    // application is proved to run in it: a new WINWORD process alone could be one a user started.
                    HashSet<int> before = GetDesktopWordProcessIds();
                    word = ActivateWordComApplication();
                    string caption = "OfficeIMO save validation " + Guid.NewGuid().ToString("N");
                    bool captioned = false;
                    try {
                        SetComProperty(word, "Caption", caption);
                        captioned = true;
                    } catch (Exception ex) when (IsWordComFailure(ex)) {
                        // Without the caption the process cannot be proved, so it is only ever quit through COM.
                    }
                    int[] started = GetDesktopWordProcessIds().Where(id => !before.Contains(id)).ToArray();
                    int[] verified = captioned ? started.Where(id => ProcessHasWindowTitled(id, caption)).ToArray() : Array.Empty<int>();
                    if (verified.Length == 1) {
                        Volatile.Write(ref ownedProcessId, verified[0]);
                    }

                    ConfigureWordComApplication(word);

                    documents = GetComProperty(word, "Documents");
                    try {
                        document = OpenWordDocumentForValidation(documents!, path, openAndRepair: false);
                    } catch (Exception openFailure) when (IsWordComFailure(openFailure)) {
                        ClassifyRefusedDocument(documents!, path, DescribeWordComFailure(openFailure), result);
                        return;
                    }

                    string openedAs = (string)GetComProperty(document!, "FullName")!;
                    if (!string.Equals(openedAs, path, StringComparison.OrdinalIgnoreCase)) {
                        result.Status = OfficeSaveRepair;
                        result.Detail = "Word repaired the file and opened its content as '" + openedAs + "'.";
                        return;
                    }

                    result.WordContent = ReadWordContentCounts(document!);
                    string contentMismatch = CompareWordContentCounts(result.WordContent, expected);

                    InvokeCom(document!, "SaveAs2", savedPath, WdFormatXmlDocument);
                    result.WordSaved = true;
                    result.Status = contentMismatch.Length == 0 ? OfficeSavePass : OfficeSaveFail;
                    result.Detail = contentMismatch.Length == 0 ? string.Empty : "Word opened the file without repair but sees different content: " + contentMismatch;
                } catch (Exception ex) when (IsWordComFailure(ex)) {
                    result.Status = OfficeSaveFail;
                    result.Detail = "Word automation failed: " + DescribeWordComFailure(ex);
                } finally {
                    try {
                        CloseWordComDocument(document);
                    } catch (Exception ex) when (IsWordComFailure(ex)) {
                        result.Detail += " Close failed: " + DescribeWordComFailure(ex);
                    }

                    ReleaseComObject(document);
                    ReleaseComObject(documents);
                    if (word != null) {
                        try {
                            QuitWordComApplication(word);
                        } catch (Exception ex) when (IsWordComFailure(ex)) {
                            result.Detail += " Quit failed: " + DescribeWordComFailure(ex);
                        }
                    }

                    ReleaseComObject(word);
                }
            }) { IsBackground = true };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();

            OfficeSaveComResult outcome = result;
            if (!worker.Join(OfficeSaveComFileTimeout)) {
                // The hung worker may still write to its result; report a separate one.
                outcome = new OfficeSaveComResult(name, area, path) {
                    Status = OfficeSaveFail,
                    Detail = "Word did not finish within " + OfficeSaveComFileTimeout.TotalSeconds +
                        " seconds; a modal repair or error prompt is the usual cause."
                };
                string? stopFailure = StopOwnedWordProcess(Volatile.Read(ref ownedProcessId));
                if (stopFailure != null) outcome.Detail += " " + stopFailure;
                // Without a verified process ID (for example when activation itself hangs) nothing is stopped, so the
                // worker may outlive the timeout.
                if (!worker.Join(OfficeSaveComWorkerExitTimeout)) {
                    outcome.WorkerStillRunning = true;
                    outcome.Detail += " The Word automation thread was still running " + OfficeSaveComWorkerExitTimeout.TotalSeconds +
                        " seconds later, so validation stopped here.";
                    return outcome;
                }
            } else {
                string? stopFailure = StopOwnedWordProcess(Volatile.Read(ref ownedProcessId));
                if (stopFailure != null) {
                    outcome.Status = OfficeSaveFail;
                    outcome.Detail = (outcome.Detail + " " + stopFailure).Trim();
                }
            }

            if (outcome.Status == OfficeSavePass) {
                try {
                    using WordDocument reloaded = WordDocument.Load(savedPath, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
                    outcome.OfficeImoReloaded = reloaded.Paragraphs.Count > 0 || reloaded.Tables.Count > 0;
                    if (!outcome.OfficeImoReloaded) {
                        outcome.Status = OfficeSaveFail;
                        outcome.Detail = "OfficeIMO loaded Word's resave but found no body content.";
                    }
                } catch (Exception ex) {
                    outcome.Status = OfficeSaveFail;
                    outcome.Detail = "OfficeIMO could not load Word's resave: " + ex.GetType().Name + ": " + ex.Message;
                }
            }

            return outcome;
        }

        private static readonly string[] WordContentCollections = {
            "Paragraphs", "ListParagraphs", "Tables", "Sections", "Comments", "Revisions", "InlineShapes", "Shapes", "Fields", "Hyperlinks"
        };

        private static string ReadWordContentCounts(object document) {
            var counts = new List<string>();
            foreach (string collectionName in WordContentCollections) {
                object? collection = GetComProperty(document, collectionName);
                try {
                    counts.Add(collectionName + "=" + Convert.ToInt32(GetComProperty(collection!, "Count"), System.Globalization.CultureInfo.InvariantCulture));
                } finally {
                    ReleaseComObject(collection);
                }
            }

            counts.Add("FormattingRevisions=" + CountWordFormattingRevisions(document));
            return string.Join(";", counts);
        }

        /// <summary>
        /// Counts revisions Word reports as run, paragraph, table, section or style property changes
        /// (WdRevisionType 3, 8, 10, 11 and 12).
        /// </summary>
        private static int CountWordFormattingRevisions(object document) {
            object? revisions = GetComProperty(document, "Revisions");
            try {
                int total = Convert.ToInt32(GetComProperty(revisions!, "Count"), System.Globalization.CultureInfo.InvariantCulture);
                int formatting = 0;
                for (int index = 1; index <= total; index++) {
                    object? revision = InvokeCom(revisions!, "Item", index);
                    try {
                        int type = Convert.ToInt32(GetComProperty(revision!, "Type"), System.Globalization.CultureInfo.InvariantCulture);
                        if (type is 3 or 8 or 10 or 11 or 12) formatting++;
                    } finally {
                        ReleaseComObject(revision);
                    }
                }

                return formatting;
            } finally {
                ReleaseComObject(revisions);
            }
        }

        /// <summary>
        /// Compares what Word sees with the expectations ("Comments=4;Revisions>=3") written next to each fixture,
        /// so content Word silently drops while opening still fails the check.
        /// </summary>
        private static string CompareWordContentCounts(string actual, string expected) {
            if (expected.Length == 0) {
                return string.Empty;
            }

            Dictionary<string, int> counts = actual.Split(';')
                .Select(pair => pair.Split('='))
                .ToDictionary(pair => pair[0], pair => int.Parse(pair[1], System.Globalization.CultureInfo.InvariantCulture), StringComparer.Ordinal);
            var mismatches = new List<string>();
            foreach (string rule in expected.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                bool atLeast = rule.Contains(">=");
                string[] parts = rule.Split(new[] { ">=", "=" }, StringSplitOptions.None);
                int wanted = int.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture);
                int seen = counts[parts[0]];
                if (atLeast ? seen < wanted : seen != wanted) {
                    mismatches.Add(parts[0] + " expected " + (atLeast ? "at least " : string.Empty) + wanted + ", Word has " + seen);
                }
            }

            return string.Join("; ", mismatches);
        }

        private static object OpenWordDocumentForValidation(object documents, string path, bool openAndRepair) {
            object missing = Missing.Value;
            // FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
            // WritePasswordDocument, WritePasswordTemplate, Format, Encoding, Visible, OpenAndRepair.
            return InvokeCom(documents, "Open", path, false, true, false,
                missing, missing, false, missing, missing, missing, missing, false, openAndRepair)
                ?? throw new InvalidOperationException("Word returned no document.");
        }

        /// <summary>
        /// With alerts off, Word throws instead of prompting when a file needs repair. Asking for the repair tells a
        /// repairable file apart from one Word cannot open at all.
        /// </summary>
        private static void ClassifyRefusedDocument(object documents, string path, string openFailure, OfficeSaveComResult result) {
            object? repaired = null;
            try {
                repaired = OpenWordDocumentForValidation(documents, path, openAndRepair: true);
                result.Status = OfficeSaveRepair;
                result.Detail = "Word refused the file without repair (" + openFailure + ") and opened it with OpenAndRepair.";
            } catch (Exception repairFailure) when (IsWordComFailure(repairFailure)) {
                result.Status = OfficeSaveFail;
                result.Detail = "Word refused the file (" + openFailure + "); OpenAndRepair also failed (" + DescribeWordComFailure(repairFailure) + ").";
            } finally {
                try {
                    CloseWordComDocument(repaired);
                } catch (Exception ex) when (IsWordComFailure(ex)) {
                    result.Detail += " Close failed: " + DescribeWordComFailure(ex);
                }

                ReleaseComObject(repaired);
            }
        }

        private static bool IsWordComFailure(Exception ex) =>
            ex is COMException or InvalidOperationException or MissingMethodException or TargetInvocationException or InvalidCastException;

        /// <summary>
        /// Waits for the Word process this validation proved it started to exit and stops it when it hangs. Other
        /// Word processes are never touched. Returns why the process could not be stopped, or null.
        /// </summary>
        private static string? StopOwnedWordProcess(int processId) {
            if (processId == 0) {
                return null;
            }

            try {
                using Process process = Process.GetProcessById(processId);
                if (!process.WaitForExit(30000)) {
                    process.Kill();
                    process.WaitForExit(30000);
                }
                return null;
            } catch (ArgumentException) {
                return null; // Already exited.
            } catch (InvalidOperationException) {
                return null; // Already exited.
            } catch (Exception exception) when (exception is System.ComponentModel.Win32Exception or NotSupportedException) {
                return "Word process " + processId + " could not be stopped: " + exception.Message;
            }
        }

        /// <summary>Whether the process owns a top-level window, hidden or not, whose title contains the text.</summary>
        private static bool ProcessHasWindowTitled(int processId, string text) {
            bool found = false;
            EnumWindows((window, _) => {
                if (GetWindowThreadProcessId(window, out uint windowProcessId) == 0 || windowProcessId != (uint)processId) return true;
                var title = new StringBuilder(512);
                GetWindowText(window, title, title.Capacity);
                if (title.ToString().IndexOf(text, StringComparison.Ordinal) >= 0) {
                    found = true;
                    return false;
                }
                return true;
            }, IntPtr.Zero);
            return found;
        }

        private delegate bool EnumWindowsCallback(IntPtr window, IntPtr parameter);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool EnumWindows(EnumWindowsCallback callback, IntPtr parameter);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr window, StringBuilder text, int maxCount);

        private static void WriteOfficeSaveSummary(string directory, IReadOnlyList<OfficeSaveComResult> results, OfficeSaveComResult control) {
            var markdown = new StringBuilder();
            markdown.AppendLine("# OfficeIMO Word documents in desktop Word");
            markdown.AppendLine();
            markdown.AppendLine("Target framework: " + GetCurrentTargetFrameworkLabel());
            markdown.AppendLine();
            markdown.AppendLine("| Document | Area | Word open | Word resave | OfficeIMO reload | Word content | Detail |");
            markdown.AppendLine("| --- | --- | --- | --- | --- | --- | --- |");
            foreach (OfficeSaveComResult result in results.Concat(new[] { control })) {
                markdown.Append("| ").Append(result.Name)
                    .Append(" | ").Append(result.Area)
                    .Append(" | ").Append(result.Status)
                    .Append(" | ").Append(result.WordSaved ? "yes" : "no")
                    .Append(" | ").Append(result.OfficeImoReloaded ? "yes" : "no")
                    .Append(" | ").Append(result.WordContent.Replace(";", ", "))
                    .Append(" | ").Append(result.Detail.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " "))
                    .AppendLine(" |");
            }

            File.WriteAllText(Path.Combine(directory, "office-save-com-summary.md"), markdown.ToString(), new UTF8Encoding(false));

            var json = new StringBuilder();
            json.Append("{\"targetFramework\":").Append(JsonString(GetCurrentTargetFrameworkLabel())).Append(",\"documents\":[");
            bool first = true;
            foreach (OfficeSaveComResult result in results.Concat(new[] { control })) {
                if (!first) json.Append(',');
                first = false;
                json.Append("{\"name\":").Append(JsonString(result.Name))
                    .Append(",\"area\":").Append(JsonString(result.Area))
                    .Append(",\"control\":").Append(ReferenceEquals(result, control) ? "true" : "false")
                    .Append(",\"status\":").Append(JsonString(result.Status))
                    .Append(",\"wordSaved\":").Append(result.WordSaved ? "true" : "false")
                    .Append(",\"officeImoReloaded\":").Append(result.OfficeImoReloaded ? "true" : "false")
                    .Append(",\"wordContent\":").Append(JsonString(result.WordContent))
                    .Append(",\"detail\":").Append(JsonString(result.Detail))
                    .Append('}');
            }

            json.Append("]}");
            File.WriteAllText(Path.Combine(directory, "office-save-com-summary.json"), json.ToString(), new UTF8Encoding(false));
        }

        private static string JsonString(string value) {
            var builder = new StringBuilder(value.Length + 2);
            builder.Append('"');
            foreach (char character in value) {
                switch (character) {
                    case '"': builder.Append("\\\""); break;
                    case '\\': builder.Append("\\\\"); break;
                    case '\n': builder.Append("\\n"); break;
                    case '\r': builder.Append("\\r"); break;
                    case '\t': builder.Append("\\t"); break;
                    default:
                        if (character < ' ') {
                            builder.Append("\\u").Append(((int)character).ToString("x4"));
                        } else {
                            builder.Append(character);
                        }
                        break;
                }
            }

            return builder.Append('"').ToString();
        }

        /// <summary>
        /// Keeps the files Word rejected for diagnosis and removes the rest; the summaries stay.
        /// </summary>
        private static void RemovePassingOfficeSaveFiles(IEnumerable<OfficeSaveComResult> results, OfficeSaveComResult control) {
            foreach (OfficeSaveComResult result in results.Concat(new[] { control })) {
                string saved = Path.Combine(Path.GetDirectoryName(result.Path)!, Path.GetFileNameWithoutExtension(result.Path) + "-word-saved.docx");
                // A control whose worker is still running may yet open its file, so its files stay.
                bool completedControl = ReferenceEquals(result, control) && !control.WorkerStillRunning;
                if (result.Status == OfficeSavePass || completedControl) {
                    File.Delete(result.Path);
                    File.Delete(saved);
                }
            }
        }
    }
}
