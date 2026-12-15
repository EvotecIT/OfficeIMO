using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_TableConditionalFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordTable table = document.AddTable(3, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Status";

                table.Rows[1].Cells[0].Paragraphs[0].Text = "Task1";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Done";
                table.Rows[2].Cells[0].Paragraphs[0].Text = "Task2";
                table.Rows[2].Cells[1].Paragraphs[0].Text = "Pending";

                table.ConditionalFormatting(
                    "Status",
                    "Done",
                    WordTextMatchType.Equals,
                    matchFillColor: OfficeColor.Parse("92D050"),
                    noMatchFillColor: OfficeColor.Parse("FF0000"),
                    matchTextFormat: p => p.Bold(),
                    noMatchTextFormat: p => p.UnderlineStyle(OfficeTextDecorationStyle.Single));

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordTable table = document.Tables[0];
                Assert.Equal(OfficeColor.Parse("92D050"), table.Rows[1].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), table.Rows[2].Cells[1].ShadingFillColor);
                Assert.True(table.Rows[1].Cells[1].Paragraphs[0].Bold);
                Assert.Equal(OfficeTextDecorationStyle.Single, table.Rows[2].Cells[1].Paragraphs[0].UnderlineStyle);
            }
        }

        [Fact]
        public void Test_TableConditionalFormattingAdvanced() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalFormattingAdvanced.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordTable table = document.AddTable(5, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Status";

                table.Rows[1].Cells[0].Paragraphs[0].Text = "Task1";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Done";

                table.Rows[2].Cells[0].Paragraphs[0].Text = "Task2";
                table.Rows[2].Cells[1].Paragraphs[0].Text = "Pending";

                table.Rows[3].Cells[0].Paragraphs[0].Text = "Task3";
                table.Rows[3].Cells[1].Paragraphs[0].Text = "Skipped";

                table.Rows[4].Cells[0].Paragraphs[0].Text = "Task4";
                table.Rows[4].Cells[1].Paragraphs[0].Text = "Done";

                var builder = table.BeginConditionalFormatting();
                builder.AddRule(
                    "Status",
                    "Done",
                    WordTextMatchType.Equals,
                    Color.LightGreen,
                    Color.Black,
                    Color.LightPink,
                    Color.Black,
                    highlightColumns: new[] { "Name" },
                    matchTextFormat: p => p.Bold(),
                    noMatchTextFormat: p => p.UnderlineStyle(OfficeTextDecorationStyle.Single));

                builder.AddRule(
                    "Status",
                    "Pending",
                    WordTextMatchType.Equals,
                    Color.Yellow,
                    null,
                    highlightColumns: new[] { "Name" },
                    matchTextFormat: p => p.Italic());

                builder.AddRule(
                    new[] {
                        ("Status", "Done", WordTextMatchType.Equals),
                        ("Name", "Task4", WordTextMatchType.StartsWith)
                    },
                    matchAll: true,
                    Color.LightSkyBlue,
                    highlightColumns: new[] { "Name" },
                    matchTextFormat: p => {
                        p.Bold();
                        p.UnderlineStyle(OfficeTextDecorationStyle.Single);
                    });

                builder.Apply();

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordTable table = document.Tables[0];
                Assert.Equal(OfficeColor.Parse("90EE90"), table.Rows[1].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFFF00"), table.Rows[2].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFB6C1"), table.Rows[3].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("90EE90"), table.Rows[4].Cells[1].ShadingFillColor);

                Assert.Equal(OfficeColor.Parse("90EE90"), table.Rows[1].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFFF00"), table.Rows[2].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFB6C1"), table.Rows[3].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("87CEFA"), table.Rows[4].Cells[0].ShadingFillColor);

                Assert.True(table.Rows[1].Cells[1].Paragraphs[0].Bold);
                Assert.True(table.Rows[1].Cells[0].Paragraphs[0].Bold);
                Assert.True(table.Rows[2].Cells[1].Paragraphs[0].Italic);
                Assert.Equal(OfficeTextDecorationStyle.Single, table.Rows[3].Cells[1].Paragraphs[0].UnderlineStyle);
                Assert.True(table.Rows[4].Cells[0].Paragraphs[0].Bold);
                Assert.Equal(OfficeTextDecorationStyle.Single, table.Rows[4].Cells[0].Paragraphs[0].UnderlineStyle);
            }
        }
    }
}
