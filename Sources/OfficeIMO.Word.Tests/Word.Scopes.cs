using System.IO.Compression;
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
            plain.PageSetup.Footer.AddPageNumber(includeTotalPages: true);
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
                .Footer(f => f.PageNumber(includeTotalPages: true))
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
            landscape.AddParagraph("Landscape part").AddHyperLink(" (details)", new Uri("https://example.org/details"));

            using WordDocument scoped = WordDocument.Create(Path.Combine(_directoryWithFiles, "ScopeSectionDsl.docx"), d => d
                .Paragraph("Portrait part")
                .Section(WordSectionBreakType.NextPage, s => s
                    .PageSetup(p => p
                        .Orientation(OfficePageOrientation.Landscape)
                        .FirstPageHeader(h => h.Paragraph("First page only")))
                    .Paragraph("Landscape part", p => p.HyperLink(" (details)", new Uri("https://example.org/details")))));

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

        private static void AssertSamePackage(WordDocument expected, WordDocument actual) {
            Dictionary<string, string> left = ReadXmlParts(expected.ToBytes());
            Dictionary<string, string> right = ReadXmlParts(actual.ToBytes());
            Assert.Equal(left.Keys.OrderBy(k => k, StringComparer.Ordinal), right.Keys.OrderBy(k => k, StringComparer.Ordinal));
            foreach (KeyValuePair<string, string> part in left) {
                Assert.True(part.Value == right[part.Key], $"Part {part.Key} differs.\nPlain: {part.Value}\nScoped: {right[part.Key]}");
            }
        }

        private static readonly System.Text.RegularExpressions.Regex RandomRelationshipId = new("^R[0-9a-f]{16}$");

        // XML parts of the package, without docProps (timestamps) and with the per-run revision ids removed.
        private static Dictionary<string, string> ReadXmlParts(byte[] package) {
            var parts = new Dictionary<string, string>(StringComparer.Ordinal);
            using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
            foreach (ZipArchiveEntry entry in archive.Entries) {
                if (!entry.FullName.EndsWith(".xml", StringComparison.Ordinal) && !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) continue;
                if (entry.FullName.StartsWith("docProps/", StringComparison.Ordinal)) continue;
                using Stream stream = entry.Open();
                XDocument xml = XDocument.Load(stream);
                foreach (XElement element in xml.Descendants()) {
                    element.Attributes().Where(a => a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)
                        || a.Name.LocalName is "paraId" or "textId").Remove();
                    // Relationship ids are random per part; the targets they point to are compared through the .rels parts.
                    foreach (XAttribute attribute in element.Attributes().Where(a => RandomRelationshipId.IsMatch(a.Value))) attribute.Value = "R";
                    // A list's numbering id is random too.
                    if (element.Name.LocalName == "nsid") element.Attributes().Remove();
                }
                // Relationship order carries no meaning, so compare relationships by target.
                if (xml.Root is { } root && root.Name.LocalName == "Relationships") {
                    root.ReplaceNodes(root.Elements().OrderBy(e => (string?)e.Attribute("Target"), StringComparer.Ordinal).ToList());
                }
                parts[entry.FullName] = xml.ToString(SaveOptions.DisableFormatting);
            }
            return parts;
        }
    }
}
