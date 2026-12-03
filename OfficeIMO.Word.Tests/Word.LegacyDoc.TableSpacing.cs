using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.LegacyDoc.Model;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_TableSpacing_DoesNotInsertBlankBeforeFollowingBodyParagraph(bool authoredBlank) {
        using WordDocument document = WordDocument.Create();
        document.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0].Text = "Cell";
        if (authoredBlank) document.AddParagraph();
        document.AddParagraph("After");
        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });

        // The main story is also consumed by Word; self-round-trip projection alone hid the extra paragraph.
        Assert.Equal("Cell\a\a" + (authoredBlank ? "\r" : "") + "After\r", ReadNativeTableSpacingStory(bytes));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Single(reopened.Tables);
        Assert.Equal(authoredBlank ? new[] { "", "After" } : new[] { "After" },
            WordPartXml.Body(reopened).Elements<Paragraph>().Select(p => p.InnerText));
        Assert.Equal("Cell", reopened.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text);
    }

    [Fact]
    public void LegacyDoc_TableSpacing_KeepsAdjacentTablesDistinctAndFinalBodyTerminator() {
        using WordDocument document = WordDocument.Create();
        document.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0].Text = "First";
        document.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0].Text = "Second";
        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.Equal("First\a\a\rSecond\a\a\r", ReadNativeTableSpacingStory(bytes));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(2, reopened.Tables.Count);
        Assert.Equal("First", reopened.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text);
        Assert.Equal("Second", reopened.Tables[1].Rows[0].Cells[0].Paragraphs[0].Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_TableSpacing_ManyBookmarksKeepTheFollowingBlockBoundary(bool nextIsTable) {
        using WordDocument document = WordDocument.Create();
        document.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0].Text = "First";
        if (nextIsTable) {
            WordTable second = document.AddTable(1, 1, WordTableStyle.TableGrid);
            second.Rows[0].Cells[0].Paragraphs[0].Text = "Second";
        } else {
            document.AddParagraph("After");
        }
        WordPartXml.EditBody(document, body => {
            // The block added last: the second table or the "After" paragraph.
            OpenXmlElement following = nextIsTable ? body.Elements<Table>().Last() : body.Elements<Paragraph>().Last();
            for (int i = 0; i < 256; i++) {
                var start = new BookmarkStart { Id = (i + 100).ToString(), Name = "Boundary" + i };
                body.InsertBefore(start, following);
                body.InsertAfter(new BookmarkEnd { Id = start.Id }, start);
            }
        });

        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.Equal(nextIsTable ? "First\a\a\rSecond\a\a\r" : "First\a\aAfter\r", ReadNativeTableSpacingStory(bytes));
        Assert.Equal(256, LegacyDocDocument.Load(bytes).Bookmarks.Count);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void LegacyDoc_TableSpacing_PreservesGridParagraphDefaultsAndDirectOverride(bool derivedStyle, bool directOverride) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        if (derivedStyle) {
            var style = new Style { Type = StyleValues.Table, StyleId = "DerivedGrid", CustomStyle = true };
            style.Append(new StyleName { Val = "Derived Grid" });
            style.Append(new BasedOn { Val = "TableGrid" });
            WordPartXml.EditStyles(document, styles => styles.Append(style));
            table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "DerivedGrid" });
        }
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "Grid";
        if (directOverride) paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        WordParagraph restored = Assert.Single(Assert.Single(reopened.Tables).Rows[0].Cells[0].Paragraphs);
        Assert.Equal(directOverride ? 120 : 0, checked((int?)(restored.LineSpacingAfter?.ToTwips())));
        Assert.Equal(240, restored.NativeLineSpacingValue);
        Assert.Equal(WordLineSpacingRule.Auto, restored.NativeLineSpacingRule);
    }

    private static string ReadNativeTableSpacingStory(byte[] bytes) {
        LegacyDocDocument model = LegacyDocDocument.Load(bytes);
        var streams = model.SourceCompoundFile!.Streams;
        byte[] word = streams["WordDocument"];
        Assert.True(LegacyDocFib.TryRead(word, out LegacyDocFib fib, out string? fibError), fibError);
        byte[] table = streams[fib.UsesOneTableStream ? "1Table" : "0Table"];
        Assert.True(LegacyDocPieceTable.TryRead(word, table, fib, 100000, out LegacyDocTextContent content, out string? textError), textError);
        return content.Text.Substring(0, fib.CcpText);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void LegacyDoc_TableSpacing_ParagraphStylePrecedesTableStyle(bool customTable, bool inheritedParagraph, bool directOverride) {
        using WordDocument document = WordDocument.Create();
        var paragraphStyle = new Style { Type = StyleValues.Paragraph, StyleId = "CellSpacing", CustomStyle = true };
        paragraphStyle.Append(new StyleName { Val = "Cell Spacing" }, new BasedOn { Val = "Normal" },
            new StyleParagraphProperties(new SpacingBetweenLines { After = "240", Line = "480", LineRule = LineSpacingRuleValues.Auto }));
        WordPartXml.EditStyles(document, styles => {
            styles.Append(paragraphStyle);
            if (inheritedParagraph) {
                styles.Append(new Style(new StyleName { Val = "Derived Cell" }, new BasedOn { Val = "CellSpacing" }) {
                    Type = StyleValues.Paragraph, StyleId = "DerivedCell", CustomStyle = true
                });
            }
        });
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        if (customTable) {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleName { Val = "Custom Cell Table" }, new BasedOn { Val = "TableNormal" },
                new StyleParagraphProperties(new SpacingBetweenLines { After = "0", Line = "240", LineRule = LineSpacingRuleValues.Auto })) {
                Type = StyleValues.Table, StyleId = "CustomCellTable", CustomStyle = true
            }));
            table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "CustomCellTable" });
        }
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "Styled cell";
        paragraph.Edit(p => {
            p.ParagraphProperties ??= new ParagraphProperties();
            p.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId { Val = inheritedParagraph ? "DerivedCell" : "CellSpacing" };
        });
        if (directOverride) {
            paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
            paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple((360) / 240D);
        }
        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        WordParagraph restored = Assert.Single(Assert.Single(reopened.Tables).Rows[0].Cells[0].Paragraphs);
        Assert.Equal(directOverride ? 120 : 240, checked((int?)(restored.LineSpacingAfter?.ToTwips())));
        Assert.Equal(directOverride ? 360 : 480, restored.NativeLineSpacingValue);
        Assert.Equal(WordLineSpacingRule.Auto, restored.NativeLineSpacingRule);
        Assert.Equal(inheritedParagraph ? "LegacyDocDerivedCell" : "LegacyDocCellSpacing", restored.StyleId);
    }

    [Theory]
    [InlineData(0, false, false)]
    [InlineData(1, false, false)]
    [InlineData(2, false, false)]
    [InlineData(3, false, false)]
    [InlineData(0, true, false)]
    [InlineData(3, true, false)]
    [InlineData(0, true, true)]
    public void LegacyDoc_TableSpacing_AdjacentTableBookmarksExcludeSeparator(int contentControlDepth, bool previousEndAfterNextStart, bool authoredBlank) {
        using WordDocument document = WordDocument.Create();
        WordTable first = document.AddTable(1, 1, WordTableStyle.TableGrid);
        first.Rows[0].Cells[0].Paragraphs[0].Text = "First";
        if (authoredBlank) document.AddParagraph();
        WordTable second = document.AddTable(1, 1, WordTableStyle.TableGrid);
        second.Rows[0].Cells[0].Paragraphs[0].Text = "Second";
        WordPartXml.EditBody(document, body => {
            Table firstTable = body.Elements<Table>().First();
            Table secondTable = body.Elements<Table>().ElementAt(1);
            body.InsertBefore(new BookmarkStart { Id = "61", Name = "FirstTable" }, firstTable);
            body.InsertAfter(new BookmarkEnd { Id = "61" }, firstTable);
            body.InsertBefore(new BookmarkStart { Id = "62", Name = "SecondTable" }, secondTable);
            body.InsertBefore(new BookmarkStart { Id = "63", Name = "BeforeSecond" }, secondTable);
            body.InsertBefore(new BookmarkEnd { Id = "63" }, secondTable);
            body.InsertAfter(new BookmarkEnd { Id = "62" }, secondTable);
            if (previousEndAfterNextStart) {
                var previousEnd = body.Elements<BookmarkEnd>().Single(end => end.Id?.Value == "61");
                previousEnd.Remove();
                body.InsertAfter(previousEnd, body.Elements<BookmarkStart>().Single(start => start.Id?.Value == "62"));
            }
            if (contentControlDepth == 3) {
                var content = new SdtContentBlock();
                foreach (var marker in body.ChildElements.Where(child => child is BookmarkStart start && start.Id?.Value != "61" ||
                    child is BookmarkEnd end && end.Id?.Value != "62").ToArray()) {
                    marker.Remove();
                    content.Append(marker);
                }
                body.InsertBefore(new SdtBlock(new SdtProperties(new SdtAlias { Val = "Leading markers" }), content), secondTable);
            }
            for (int depth = 0; depth < (contentControlDepth == 3 ? 0 : contentControlDepth); depth++) {
                var content = new SdtContentBlock();
                while (body.FirstChild is not null && body.FirstChild is not SectionProperties) {
                    var child = body.FirstChild;
                    child.Remove();
                    content.Append(child);
                }
                body.PrependChild(new SdtBlock(new SdtProperties(new SdtAlias { Val = "Tables" }), content));
            }
        });
        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        string story = ReadNativeTableSpacingStory(bytes);
        LegacyDocDocument model = LegacyDocDocument.Load(bytes);
        int secondStart = story.IndexOf("Second", System.StringComparison.Ordinal);
        Assert.Equal(secondStart, Assert.Single(model.Bookmarks, b => b.Name == "SecondTable").StartCharacter);
        var point = Assert.Single(model.Bookmarks, b => b.Name == "BeforeSecond");
        Assert.Equal(secondStart, point.StartCharacter);
        Assert.Equal(secondStart, point.EndCharacter);
        Assert.Equal("First\a\a".Length + (authoredBlank ? 1 : 0), Assert.Single(model.Bookmarks, b => b.Name == "FirstTable").EndCharacter);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(2, reopened.Tables.Count);
        Assert.Contains(reopened.Bookmarks, b => b.Name == "SecondTable");
        Assert.Contains(reopened.Tables[1].Rows[0].Cells[0].Paragraphs, p => p.Text == "Second");
    }
}
