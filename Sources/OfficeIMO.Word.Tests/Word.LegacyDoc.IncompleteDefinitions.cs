using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core;
using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Content a DOC file can hold although the document leaves part of its definition out.</summary>
public partial class Word {
    [Theory]
    [InlineData("Arial", "Verdana", "MS Mincho", "Times New Roman")]
    [InlineData(null, null, null, "Courier New")]
    [InlineData("Arial", null, "MS Mincho", null)]
    public void LegacyDoc_RunKeepsTheFontOfEachScript(string? ascii, string? highAnsi, string? eastAsia, string? complexScript) {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Scripts").EditRun(run => run.RunProperties = new RunProperties(new RunFonts {
            Ascii = ascii, HighAnsi = highAnsi, EastAsia = eastAsia, ComplexScript = complexScript
        }));

        using WordDocument reloaded = SaveAsDocAndReload(source);

        RunFonts fonts = Assert.Single(WordPartXml.Document(reloaded).Descendants<Run>()).RunProperties!.RunFonts!;
        Assert.Equal(ascii, fonts.Ascii?.Value);
        Assert.Equal(highAnsi, fonts.HighAnsi?.Value);
        Assert.Equal(eastAsia, fonts.EastAsia?.Value);
        Assert.Equal(complexScript, fonts.ComplexScript?.Value);
    }

    [Fact]
    public void LegacyDoc_ListKeepsTheLevelsItsDefinitionHas() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            AbstractNum definition = numbering.Elements<AbstractNum>().Single();
            foreach (Level level in definition.Elements<Level>().Where(level => level.LevelIndex!.Value > 1).ToList()) level.Remove();
            definition.Elements<Level>().Last().LevelText!.Val = "%1-%2)";
        });

        using WordDocument reloaded = SaveAsDocAndReload(source);

        Level[] levels = WordPartXml.Numbering(reloaded)!.Elements<AbstractNum>().Single().Elements<Level>().ToArray();
        Assert.Equal(9, levels.Length);
        Assert.Equal("%1-%2)", levels[1].LevelText?.Val?.Value);
        Assert.All(levels.Skip(2), level => {
            Assert.Equal(NumberFormatValues.None, level.NumberingFormat?.Val?.Value);
            Assert.True(string.IsNullOrEmpty(level.LevelText?.Val?.Value));
        });
    }

    [Fact]
    public void LegacyDoc_ParagraphWithAnUndefinedStyleIsNormal() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Contents");
        WordPartXml.EditDocument(source, document => document.Descendants<Paragraph>().First().ParagraphProperties =
            new ParagraphProperties(new ParagraphStyleId { Val = "StyleNobodyDefined" }));

        using WordDocument reloaded = SaveAsDocAndReload(source);

        WordParagraph paragraph = Assert.Single(reloaded.Paragraphs, item => item.Text == "Contents");
        Assert.True(paragraph.StyleId is null or "Normal");
    }

    [Fact]
    public void LegacyDoc_CommentNothingRefersToIsLeftOutAndReported() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Reviewed").AddComment("Reviewer", "R", "Orphaned remark");
        WordPartXml.EditDocument(source, document => {
            foreach (OpenXmlElement marker in document.Descendants()
                         .Where(item => item is CommentReference or CommentRangeStart or CommentRangeEnd).ToList()) marker.Remove();
        });
        Assert.Throws<OfficeConversionException>(() => source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));

        using WordDocument reloaded = SaveAsDocAndReload(source, OfficeLossPolicy.Report);

        Assert.Contains(reloaded.Paragraphs, item => item.Text == "Reviewed");
        Assert.Empty(reloaded.Comments);
    }

    [Fact]
    public void LegacyDoc_BookmarksThatReuseAnIdKeepTheirRanges() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("x");
        WordPartXml.EditDocument(source, document => document.Descendants<Paragraph>().First().InsertAfterSelf(new Paragraph(
            new BookmarkStart { Id = "1", Name = "First" }, new Run(new Text("One")), new BookmarkEnd { Id = "1" },
            new BookmarkStart { Id = "1", Name = "Second" }, new Run(new Text("Two")), new BookmarkEnd { Id = "1" })));

        using WordDocument reloaded = SaveAsDocAndReload(source);

        string[] marked = WordPartXml.Document(reloaded).Descendants<BookmarkStart>()
            .Select(start => start.Name!.Value + "=" + start.ElementsAfter().TakeWhile(item => item is not BookmarkEnd).Aggregate("", (text, item) => text + item.InnerText)).ToArray();
        Assert.Equal(new[] { "First=One", "Second=Two" }, marked);
    }

    [Fact]
    public void LegacyDoc_ListUsesALevelThatOnlyItsOverrideDefines() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            Level[] levels = numbering.Elements<AbstractNum>().Single().Elements<Level>().ToArray();
            var own = (Level)levels[1].CloneNode(true);
            own.LevelText!.Val = "(%2)";
            levels[1].Remove();
            numbering.Elements<NumberingInstance>().Single().Append(new LevelOverride(own) { LevelIndex = 1 });
        });
        WordPartXml.EditDocument(source, document => document.Descendants<NumberingProperties>().First().NumberingLevelReference = new NumberingLevelReference { Val = 1 });

        using WordDocument reloaded = SaveAsDocAndReload(source);

        Assert.Equal(1, WordPartXml.Document(reloaded).Descendants<NumberingProperties>().First().NumberingLevelReference?.Val?.Value);
        Assert.Contains(WordPartXml.Numbering(reloaded)!.Descendants<LevelOverride>(), item => item.GetFirstChild<Level>()?.LevelText?.Val?.Value == "(%2)");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_ListKeepsTheLevelsOfItsListStyle(bool throughStyleNumbering) {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            AbstractNum styled = numbering.Elements<AbstractNum>().Single();
            var linked = (AbstractNum)styled.CloneNode(true);
            linked.AbstractNumberId = styled.AbstractNumberId!.Value + 1;
            linked.RemoveAllChildren<Level>();
            linked.RemoveAllChildren<Nsid>();
            linked.Append(new NumberingStyleLink { Val = "Outline" });
            if (throughStyleNumbering) numbering.Append(new NumberingInstance(new AbstractNumId { Val = styled.AbstractNumberId.Value }) { NumberID = 90 });
            else styled.InsertBefore(new StyleLink { Val = "Outline" }, styled.GetFirstChild<Level>());
            styled.InsertAfterSelf(linked);
            numbering.Elements<NumberingInstance>().First().AbstractNumId!.Val = linked.AbstractNumberId.Value;
        });
        if (throughStyleNumbering) {
            WordPartXml.EditStyles(source, styles => styles.Append(new Style(new StyleName { Val = "Outline" },
                new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = 90 }))) { Type = StyleValues.Numbering, StyleId = "Outline" }));
        }
        string marker = WordPartXml.Numbering(source)!.Descendants<Level>().First().LevelText!.Val!.Value!;

        using WordDocument reloaded = SaveAsDocAndReload(source, OfficeLossPolicy.Report);

        Assert.Equal(marker, WordPartXml.Numbering(reloaded)!.Descendants<Level>().First().LevelText?.Val?.Value);
        Assert.Contains(WordPartXml.Document(reloaded).Descendants<NumberingId>(), id => id.Val?.Value > 0);
    }

    private static WordDocument SaveAsDocAndReload(WordDocument source, OfficeLossPolicy policy = OfficeLossPolicy.Fail) =>
        WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = policy })));
}
