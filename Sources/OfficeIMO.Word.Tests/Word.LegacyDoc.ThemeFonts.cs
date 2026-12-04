using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("body")]
    [InlineData("header")]
    [InlineData("footer")]
    [InlineData("footnote")]
    [InlineData("endnote")]
    [InlineData("comment")]
    public void LegacyDoc_ThemeFontsPreserveParagraphStylesAcrossStoriesAndRepeatedSaves(string story) {
        using WordDocument source = WordDocument.Create();
        ConfigureNativeThemeFonts(source);
        source.AddParagraph("Body control");
        WordParagraph paragraph = story switch {
            "body" => source.AddParagraph("Story heading"),
            "header" => source.PageSetup.Header.AddParagraph("Story heading"),
            "footer" => source.PageSetup.Footer.AddParagraph("Story heading"),
            "footnote" => source.AddParagraph("Reference").AddFootNote("Story heading").Paragraph.FootNote!.Paragraphs!.Single(item => item.Text == "Story heading"),
            "endnote" => source.AddParagraph("Reference").AddEndNote("Story heading").Paragraph.EndNote!.Paragraphs!.Single(item => item.Text == "Story heading"),
            _ => AddCharacterScaleComment(source)
        };
        paragraph.SetStyleId("Heading1");
        WordPartXml.EditStyles(source, styles => styles.Elements<Style>().Single(style => style.StyleId == "Heading1")
            .StyleRunProperties = new StyleRunProperties(NativeMajorThemeFonts(), new FontSize { Val = "32" }));
        string before = WordPartXml.Styles(source).OuterXml;
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        for (int save = 0; save < 2; save++) {
            using WordDocument loaded = WordDocument.Load(new MemoryStream(bytes));
            Style actual = WordPartXml.Styles(loaded).Elements<Style>().Single(style => style.StyleId == "Heading1");
            Assert.Equal("Courier New", actual.StyleRunProperties?.RunFonts?.Ascii?.Value);
            Assert.Equal("32", actual.StyleRunProperties?.FontSize?.Val?.Value);
            Assert.Empty(loaded.ValidateDocument());
            if (save == 0) bytes = loaded.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        }
        Assert.Equal(before, WordPartXml.Styles(source).OuterXml);
        Assert.Empty(source.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_ThemeFontsResolveDirectRunsAheadOfLiteralFallbacks(bool minor) {
        using WordDocument source = WordDocument.Create();
        ConfigureNativeThemeFonts(source);
        WordParagraph paragraph = source.AddParagraph("Direct theme font");
        RunFonts fonts = NativeMajorThemeFonts();
        if (minor) { fonts.AsciiTheme = ThemeFontValues.MinorAscii; fonts.HighAnsiTheme = ThemeFontValues.MinorHighAnsi; }
        paragraph.EditRun(runXml => runXml.RunProperties = new RunProperties(fonts));
        string before = paragraph.Xml().OuterXml;
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Equal(minor ? "Arial" : "Courier New", loaded.Paragraphs[0].RunXml()!.RunProperties?.RunFonts?.Ascii?.Value);
        Assert.Equal(before, paragraph.Xml().OuterXml);
        Assert.Empty(loaded.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_ThemeFontsResolveTableStyleAndConditionalRunFormatting(bool conditional) {
        using WordDocument source = WordDocument.Create();
        ConfigureNativeThemeFonts(source);
        Style style = new() { Type = StyleValues.Table, StyleId = "ThemeTable", CustomStyle = true };
        style.Append(new StyleName { Val = "Theme table" }, new BasedOn { Val = "TableNormal" });
        if (conditional) style.Append(new TableStyleProperties(new RunPropertiesBaseStyle(NativeMajorThemeFonts())) { Type = TableStyleOverrideValues.FirstRow });
        else style.StyleRunProperties = new StyleRunProperties(NativeMajorThemeFonts());
        WordPartXml.EditStyles(source, styles => styles.Append(style));
        WordTable table = source.AddTable(1, 1, WordTableStyle.TableNormal);
        table.Edit(tableXml => {
            tableXml.TableProperties!.TableStyle = new TableStyle { Val = "ThemeTable" };
            tableXml.TableProperties.TableLook = new TableLook { FirstRow = true, NoHorizontalBand = true, NoVerticalBand = true };
        });
        table.Rows[0].Cells[0].AddParagraph("Theme cell", removeExistingParagraphs: true);
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Run run = loaded.Tables[0].Xml().Descendants<Run>().Single(item => item.InnerText == "Theme cell");
        Assert.Equal("Courier New", run.RunProperties?.RunFonts?.Ascii?.Value);
        Assert.Empty(source.ValidateDocument());
        Assert.Empty(loaded.ValidateDocument());
    }

    [Fact]
    public void LegacyDoc_ThemeFontsSurviveDocumentDefaultStyleMaterialization() {
        using WordDocument source = WordDocument.Create();
        ConfigureNativeThemeFonts(source);
        WordPartXml.EditStyles(source, styles => {
            styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.AddChild(new CharacterScale { Val = 150L }, true);
            styles.DocDefaults.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines = new SpacingBetweenLines { After = "160" };
            styles.Append(new Style(new StyleName { Val = "Theme root" }, new StyleRunProperties(NativeMajorThemeFonts())) {
                Type = StyleValues.Paragraph, StyleId = "ThemeRoot", CustomStyle = true
            });
        });
        source.AddParagraph("Root theme font").SetStyleId("ThemeRoot");
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Style actual = WordPartXml.Styles(loaded).Elements<Style>()
            .Single(style => style.StyleName?.Val?.Value == "Theme root");
        Assert.Equal("Courier New", actual.StyleRunProperties?.RunFonts?.Ascii?.Value);
        Assert.Equal(150L, actual.StyleRunProperties?.CharacterScale?.Val?.Value);
        Assert.Equal("160", actual.StyleParagraphProperties?.SpacingBetweenLines?.After?.Value);
    }

    [Fact]
    public void LegacyDoc_ThemeFontsRetainTheSingleFamilyConstraint() {
        using WordDocument source = WordDocument.Create();
        ConfigureNativeThemeFonts(source);
        WordParagraph paragraph = source.AddParagraph("Different script families");
        RunFonts fonts = NativeMajorThemeFonts();
        fonts.HighAnsiTheme = ThemeFontValues.MinorHighAnsi;
        paragraph.EditRun(runXml => runXml.RunProperties = new RunProperties(fonts));
        Assert.Throws<NotSupportedException>(() => source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_ThemeFontsPreserveListLevelAndInstanceOverrideFonts(bool instanceOverride) {
        using WordDocument source = CreateNativeListDefinitionControl();
        ConfigureNativeThemeFonts(source);
        WordPartXml.EditNumbering(source, numbering => {
            Level level = numbering.Elements<AbstractNum>().Single().Elements<Level>().First();
            if (instanceOverride) {
                level = (Level)level.CloneNode(true);
                numbering.Elements<NumberingInstance>().Single().Append(new LevelOverride(level) { LevelIndex = 0 });
            }
            level.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(NativeMajorThemeFonts());
        });
        string before = WordPartXml.Numbering(source)!.OuterXml;
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Numbering actual = WordPartXml.Numbering(loaded)!;
        Level actualLevel = instanceOverride ? actual.Elements<NumberingInstance>().Single().Elements<LevelOverride>().Single().Level!
            : actual.Elements<AbstractNum>().Single().Elements<Level>().First();
        Assert.Equal("Courier New", actualLevel.NumberingSymbolRunProperties?.RunFonts?.Ascii?.Value);
        Assert.Equal(before, WordPartXml.Numbering(source)!.OuterXml);
        Assert.Empty(loaded.ValidateDocument());
    }

    private static void ConfigureNativeThemeFonts(WordDocument source) {
        WordPartXml.EditTheme(source, theme => {
            var scheme = theme.ThemeElements!.FontScheme!;
            scheme.MajorFont!.LatinFont!.Typeface = "Courier New";
            scheme.MinorFont!.LatinFont!.Typeface = "Arial";
        });
    }

    private static RunFonts NativeMajorThemeFonts() => new() {
        Ascii = "Times New Roman", HighAnsi = "Times New Roman",
        AsciiTheme = ThemeFontValues.MajorAscii, HighAnsiTheme = ThemeFontValues.MajorHighAnsi
    };
}
