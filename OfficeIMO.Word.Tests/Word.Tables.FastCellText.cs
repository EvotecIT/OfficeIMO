using DocumentFormat.OpenXml;
using SdkWord = DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using static OfficeIMO.Word.OpenXml.WordXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void SetCellText_UpdatesGeneratedTableAndRoundTrips() {
            byte[] bytes;
            using (WordDocument document = WordDocument.Create()) {
                WordTable table = document.AddTable(2, 2);

                Assert.Same(table, table.SetCellText(0, 0, "Record", bold: true));
                table.SetCellText(0, 1, "Owner", bold: true)
                    .SetCellText(1, 0, "001")
                    .SetCellText(1, 1, "Operations");

                Assert.Equal("Record", table.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.True(table.Rows[0].Cells[0].Paragraphs[0].Bold);
                Assert.Equal("Operations", table.Rows[1].Cells[1].Paragraphs[0].Text);
                Assert.False(table.Rows[1].Cells[1].Paragraphs[0].Bold);

                bytes = document.ToBytes();
            }

            using WordDocument reloaded = WordDocument.Load(new MemoryStream(bytes, writable: false));
            WordTable savedTable = reloaded.Tables[0];
            Assert.Equal("Record", savedTable.Rows[0].Cells[0].Paragraphs[0].Text);
            Assert.True(savedTable.Rows[0].Cells[0].Paragraphs[0].Bold);
            Assert.Equal("Operations", savedTable.Rows[1].Cells[1].Paragraphs[0].Text);
        }

        [Fact]
        public void SetCellText_TracksRowChangesAndChecksBounds() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(2, 2);

            table.AddRow(2);
            table.SetCellText(2, 1, "Added");
            Assert.Equal("Added", table.Rows[2].Cells[1].Paragraphs[0].Text);

            table.Rows[0].Remove();
            table.SetCellText(0, 0, "Now first");
            Assert.Equal("Now first", table.Rows[0].Cells[0].Paragraphs[0].Text);

            Assert.Throws<ArgumentOutOfRangeException>(() => table.SetCellText(-1, 0, "x"));
            Assert.Throws<ArgumentOutOfRangeException>(() => table.SetCellText(0, -1, "x"));
            Assert.Throws<ArgumentOutOfRangeException>(() => table.SetCellText(2, 0, "x"));
            Assert.Throws<ArgumentOutOfRangeException>(() => table.SetCellText(0, 2, "x"));
        }

        [Fact]
        public void AddingATableKeepsTheTerminalBodyExtensionLast() {
            using WordDocument document = WordDocument.Create();
            OfficeXmlNode body = WordPackageXml.Main(document).Root.WChild("body");
            OfficeXmlNode section = body.WChild("sectPr");
            if (section.Exists) section.Remove();
            OfficeXmlNode extension = body.Append(body.CreateElement(W, "extLst"));
            extension.Append(extension.CreateElement(W, "tbl"));

            WordTable table = document.AddTable(1, 1);

            Assert.Equal(table.TableNode, Assert.Single(body.WElements("tbl")));
            Assert.Equal(extension, body.LastChild);
            Assert.True(extension.WChild("tbl").Exists);
        }

        [Fact]
        public void SetCellTextUsesRemainingRowAfterAnotherViewRemovesTheFirstRow() {
            using WordDocument document = WordDocument.Create();
            WordTable firstView = document.AddTable(2, 1);
            firstView.SetCellText(0, 0, "First").SetCellText(1, 0, "Second");
            WordTable otherView = Assert.Single(document.Tables);
            Assert.NotSame(firstView, otherView);

            otherView.FirstRow.Remove();
            firstView.SetCellText(0, 0, "Updated");

            Assert.Equal("Updated", Assert.Single(Assert.Single(otherView.Rows).Cells).Paragraphs[0].Text);
            Assert.Throws<ArgumentOutOfRangeException>(() => firstView.SetCellText(1, 0, "Outside"));
        }

        [Fact]
        public void SetCellTextClearsTheSelectedCompatibilityBranchAndKeepsOpaqueContent() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            OfficeXmlNode paragraph = table.FirstRow.Cells[0].CellNode.WChild("p");
            var choice = new AlternateContentChoice(new SdkWord.Run(new SdkWord.Text("Selected old text"))) { Requires = "w14" };
            choice.AddNamespaceDeclaration("w14", W14);
            var fallback = new AlternateContentFallback(new SdkWord.Run(new SdkWord.Text("Inactive text")));
            var opaqueExtension = new OpenXmlUnknownElement("w", "extLst", paragraph.NamespaceUri);
            opaqueExtension.Append(new SdkWord.Run(new SdkWord.Text("Extension text")));
            WordNodeXml.Edit<SdkWord.Paragraph>(document, paragraph, xml => xml.Append(new AlternateContent(choice, fallback), opaqueExtension));
            OfficeXmlNode extension = paragraph.LastChild;

            table.SetCellText(0, 0, "New text");

            SdkWord.Paragraph edited = WordNodeXml.Read<SdkWord.Paragraph>(paragraph);
            AlternateContent alternate = edited.Elements<AlternateContent>().Single();
            Assert.Equal(string.Empty, alternate.GetFirstChild<AlternateContentChoice>()!.InnerText);
            Assert.Equal("Inactive text", alternate.GetFirstChild<AlternateContentFallback>()!.InnerText);
            Assert.Equal("New text", Assert.Single(paragraph.WElements("r")).InnerText);
            Assert.Equal(extension, paragraph.LastChild);
            Assert.Equal("Extension text", paragraph.LastChild.InnerText);
        }

        [Fact]
        public void SetCellText_ReplacesExistingFirstParagraphWithoutChangingLaterParagraphs() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Paragraphs[0].AddText("Old text");
            cell.AddParagraph("Keep this paragraph");

            table.SetCellText(0, 0, "New text", bold: true);
            Assert.Equal("New text", cell.Paragraphs[0].Text);
            Assert.True(cell.Paragraphs[0].Bold);
            Assert.Equal("Keep this paragraph", cell.Paragraphs[1].Text);

            table.SetCellText(0, 0, "Final text");
            Assert.Equal("Final text", cell.Paragraphs[0].Text);
            Assert.False(cell.Paragraphs[0].Bold);
            Assert.Equal("Keep this paragraph", cell.Paragraphs[1].Text);
        }
    }
}
