using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        // The scoped DSL calls the same model methods as plain C#, so both must produce the same package.

        [Fact]
        public void Scope_DocumentWithHeaderFooterRunsListAndDataTable_MatchesPlainCalls() {
            var milestones = new[] {
                new { Phase = "Pilot", Owner = "Operations", Status = "At risk" },
                new { Phase = "Rollout", Owner = "Field", Status = "Planned" }
            };

            using WordDocument plain = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopePlain.docx"));
            plain.PageSetup.Header.AddParagraph("Weekly status").Style = WordParagraphStyles.Heading2;
            plain.PageSetup.Footer.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
            plain.AddHeading("Northwind migration", 1);
            WordParagraph status = plain.AddParagraph();
            status.AddText("Overall status: ");
            status.AddText("On track").Bold = true;
            WordList list = plain.AddList(WordListStyle.Bulleted);
            list.AddItem("Pilot complete");
            list.AddItem("Rollout next", 1);
            plain.AddTable(milestones);
            plain.AddPageBreak();
            plain.AddParagraph("Appendix");

            using WordDocument scoped = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeDsl.docx"), d => d
                .Header(h => h.Paragraph("Weekly status", p => p.Style(WordParagraphStyles.Heading2)))
                .Footer(f => f.PageNumber(new WordPageNumberOptions { IncludeTotalPages = true }))
                .Heading("Northwind migration", 1)
                .Paragraph(p => p.Text("Overall status: ").Text("On track", t => t.Bold()))
                .List(WordListStyle.Bulleted, l => l.Item("Pilot complete").Item("Rollout next", 1))
                .Table(milestones)
                .PageBreak()
                .Paragraph("Appendix"));

            AssertSamePackage(plain, scoped);
        }

        [Fact]
        public void Scope_TableBuilder_MatchesTableFilledByHand() {
            using WordDocument plain = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeTablePlain.docx"));
            WordTable table = plain.AddTable(3, 3, WordTableStyle.GridTable1Light);
            string[][] texts = {
                new[] { "Phase", "Owner", "Status" },
                new[] { "Pilot", "Operations", "At risk" },
                new[] { "Rollout", "Field", "" }
            };
            for (int r = 0; r < 3; r++) {
                for (int c = 0; c < 3; c++) {
                    if (texts[r][c].Length > 0) table.Rows[r].Cells[c].Paragraphs[0].Text = texts[r][c];
                }
            }
            table.Rows[0].RepeatHeaderRowAtTheTopOfEachPage = true;
            table.ConditionalFormattingFirstRow = true;
            table.Rows[1].Cells[2].ShadingFillColor = OfficeColor.Parse("#FEE2E2");
            table.Rows[2].Cells[2].AddParagraph("Planned").Italic = true;
            table.Title = "Milestones";

            using WordDocument scoped = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeTableDsl.docx"), d => d
                .Table(t => t
                    .Style(WordTableStyle.GridTable1Light)
                    .Header("Phase", "Owner", "Status")
                    .Row(r => r.Cell("Pilot").Cell("Operations").Cell("At risk", c => c.ShadingFillColor(OfficeColor.Parse("#FEE2E2"))))
                    .Row(r => r.Cell("Rollout").Cell("Field").Cell(c => c.Paragraph("Planned", configure: p => p.Italic())))
                    .Configure(tb => tb.Title("Milestones"))));

            AssertSamePackage(plain, scoped);
        }

        [Fact]
        public void Scope_SectionWithPageSetupAndOwnHeader_MatchesPlainCalls() {
            using WordDocument plain = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeSectionPlain.docx"));
            plain.AddParagraph("Portrait part");
            WordSection landscape = plain.AddSection(WordSectionBreakType.NextPage);
            landscape.PageSetup.Orientation = OfficePageOrientation.Landscape;
            landscape.PageSetup.FirstPageHeader.AddParagraph("First page only");
            landscape.AddParagraph("Landscape part").AddHyperlink(" (details)", new Uri("https://example.org/details"));

            using WordDocument scoped = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeSectionDsl.docx"), d => d
                .Paragraph("Portrait part")
                .Section(WordSectionBreakType.NextPage, s => s
                    .PageSetup(p => p
                        .Orientation(OfficePageOrientation.Landscape)
                        .FirstPageHeader(h => h.Paragraph("First page only")))
                    .Paragraph("Landscape part", p => p.Hyperlink(" (details)", new Uri("https://example.org/details")))));

            AssertSamePackage(plain, scoped);
        }

        [Fact]
        public void Scope_CreateWithCompose_LeavesSavingToTheCaller() {
            string filePath = Path.Combine(_directoryWithFiles, "ScopeNotSaved.docx");
            File.Delete(filePath);

            using (WordDocument document = WordDocument.Create(filePath, d => d.Paragraph("Draft"))) {
                Assert.False(File.Exists(filePath));
                document.Save();
            }

            using WordDocument loaded = WordDocument.Load(filePath);
            Assert.Equal("Draft", loaded.Paragraphs.Single().Text);
        }

        [Fact]
        public void Scope_ModelGivesPlainAccessInsideTheLambda() {
            WordParagraph? captured = null;
            using WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeModel.docx"), d => d
                .Paragraph(p => {
                    captured = p.Model;
                    p.Model.AddText("plain");
                }));

            Assert.NotNull(captured);
            Assert.Equal("plain", string.Concat(document.Paragraphs.Select(p => p.Text)));
        }

        [Fact]
        public void Scope_ComposeFailure_ReleasesTheDocumentWithoutSavingIt() {
            string filePath = Path.Combine(_directoryWithFiles, "ScopeComposeFailure.docx");
            File.Delete(filePath);
            WordDocument? captured = null;

            Assert.Throws<FormatException>(() => WordDocument.Create(filePath, d => {
                captured = d.Model;
                d.Paragraph("Partial");
                throw new FormatException("compose failed");
            }, new WordCreateOptions { PersistenceMode = DocumentPersistenceMode.SaveOnDispose }));

            Assert.True(captured!.IsDisposed);
            Assert.False(File.Exists(filePath));
        }

        [Fact]
        public void Scope_TableBuilder_RejectsCellsAddedFromACellCallback() {
            string filePath = Path.Combine(_directoryWithFiles, "ScopeLateCell.docx");

            InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => WordDocument.Create(filePath, d => d
                .Table(t => t.Row(r => r.Cell("A", _ => r.Cell("B"))))));

            Assert.Contains("final size", error.Message);
        }

        [Fact]
        public void Scope_PackageComparison_KeepsWhichRelationshipEachReferenceUses() {
            byte[] bound = RelationshipPackage(("Rhead00000000000a", "header1.xml"), ("Rfoot00000000000b", "footer1.xml"));
            byte[] sameBindingsOtherIds = RelationshipPackage(("Rfoot00000000000b", "header1.xml"), ("Rhead00000000000a", "footer1.xml"));
            byte[] swapped = RelationshipPackage(("Rhead00000000000a", "footer1.xml"), ("Rfoot00000000000b", "header1.xml"));

            Assert.Equal(OpenXmlComparableParts.Read(bound), OpenXmlComparableParts.Read(sameBindingsOtherIds));
            Assert.NotEqual(OpenXmlComparableParts.Read(bound)["word/document.xml"], OpenXmlComparableParts.Read(swapped)["word/document.xml"]);
        }

        // A document whose header reference uses the first relationship and whose footer reference uses the second.
        private static byte[] RelationshipPackage((string Id, string Target) header, (string Id, string Target) footer) {
            const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            using var stream = new MemoryStream();
            using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
                void Write(string path, string xml) {
                    using var writer = new StreamWriter(archive.CreateEntry(path).Open());
                    writer.Write(xml);
                }
                Write("word/document.xml", $"<w:document xmlns:w=\"{w}\" xmlns:r=\"{r}\"><w:body><w:sectPr>" +
                    $"<w:headerReference w:type=\"default\" r:id=\"{header.Id}\"/><w:footerReference w:type=\"default\" r:id=\"{footer.Id}\"/>" +
                    "</w:sectPr></w:body></w:document>");
                Write("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    $"<Relationship Id=\"{header.Id}\" Type=\"{r}/header\" Target=\"{header.Target}\"/>" +
                    $"<Relationship Id=\"{footer.Id}\" Type=\"{r}/header\" Target=\"{footer.Target}\"/></Relationships>");
            }
            return stream.ToArray();
        }

        private static void AssertSamePackage(WordDocument expected, WordDocument actual) =>
            OpenXmlComparableParts.AssertSame(expected.ToBytes(), actual.ToBytes(), RemoveRevisionIds);

        // Revision, paragraph and numbering ids are random per write.
        private static void RemoveRevisionIds(XDocument xml) {
            foreach (XElement element in xml.Descendants()) {
                element.Attributes().Where(a => a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)
                    || a.Name.LocalName is "paraId" or "textId").Remove();
                if (element.Name.LocalName == "nsid") element.Attributes().Remove();
            }
        }
    }
}
