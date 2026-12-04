using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, 100)]
    [InlineData(true, 100)]
    [InlineData(false, 150)]
    [InlineData(true, 150)]
    public void NativeDocCharacterScalePreservesFieldRunsUsingTheParagraphRootDefault(bool complex, int explicitWidth) {
        for (int story = 0; story < 4; story++) {
            using WordDocument source = WordDocument.Create();
            const string rootId = "FieldWidthRoot";
            WordPartXml.EditStyles(source, styles => {
                styles.DocDefaults ??= new DocDefaults();
                styles.DocDefaults.RunPropertiesDefault ??= new RunPropertiesDefault(new RunPropertiesBaseStyle());
                styles.DocDefaults.RunPropertiesDefault.RunPropertiesBaseStyle!.AddChild(new CharacterScale { Val = 150L }, true);
                Style normal = styles.Elements<Style>().Single(style => style.StyleId == "Normal");
                normal.StyleRunProperties ??= new StyleRunProperties();
                normal.StyleRunProperties.AddChild(new CharacterScale { Val = 100L }, true);
                styles.Append(new Style { Type = StyleValues.Paragraph, StyleId = rootId, CustomStyle = true,
                    StyleName = new StyleName { Val = rootId } });
            });
            WordParagraph[] paragraphs = CreateFieldFormattingStoryParagraphs(source);
            // WordParagraph equality compares content, so the story paragraphs are picked by index.
            foreach (int index in new[] { 0, story }.Distinct()) {
                paragraphs[index].Edit(paragraphXml => {
                    paragraphXml.ParagraphProperties ??= new ParagraphProperties();
                    paragraphXml.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId { Val = rootId };
                });
            }
            paragraphs[story].Edit(paragraphXml => {
                AppendSplitFormattingField(paragraphXml, complex, true, "FIRST", "SECOND");
                Run second = paragraphXml.Descendants<Run>().Single(run => run.InnerText == "SECOND");
                second.RunProperties!.AddChild(new CharacterScale { Val = explicitWidth }, true);
            });
            Assert.Empty(source.ValidateDocument());

            using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
            SimpleField field = Assert.Single(ReadFieldFormattingRoots(loaded).SelectMany(root => root.Descendants<SimpleField>()));
            Assert.Equal("FIRSTSECOND", field.InnerText);
            Run first = Assert.Single(field.Descendants<Run>(), run => run.InnerText == "FIRST");
            Run importedSecond = Assert.Single(field.Descendants<Run>(), run => run.InnerText == "SECOND");
            Assert.Equal(150L, Scale(first));
            Assert.Equal((long)explicitWidth, Scale(importedSecond));
            Assert.Empty(loaded.ValidateDocument());

            long Scale(Run run) {
                long? direct = run.RunProperties?.GetFirstChild<CharacterScale>()?.Val?.Value;
                if (direct.HasValue) return direct.Value;
                string styleId = run.Ancestors<Paragraph>().First().ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? "Normal";
                Styles importedStyles = WordPartXml.Styles(loaded);
                Style style = importedStyles.Elements<Style>().Single(value => value.StyleId == styleId);
                return style.StyleRunProperties?.GetFirstChild<CharacterScale>()?.Val?.Value
                    ?? importedStyles.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle?.GetFirstChild<CharacterScale>()?.Val?.Value ?? 100L;
            }
        }
    }

    [Theory]
    [InlineData(false, 100)]
    [InlineData(true, 100)]
    [InlineData(false, 150)]
    [InlineData(true, 150)]
    public void NativeDocCharacterScaleAcceptsEquivalentFieldDefaultsAcrossStories(bool complex, int width) {
        using WordDocument source = WordDocument.Create();
        if (width != 100) {
            WordPartXml.EditStyles(source, styles => {
                styles.DocDefaults ??= new DocDefaults();
                styles.DocDefaults.RunPropertiesDefault ??= new RunPropertiesDefault(new RunPropertiesBaseStyle());
                styles.DocDefaults.RunPropertiesDefault.RunPropertiesBaseStyle!.AddChild(new CharacterScale { Val = width }, true);
            });
        }
        WordParagraph[] paragraphs = CreateFieldFormattingStoryParagraphs(source);
        for (int index = 0; index < paragraphs.Length; index++) {
            int story = index;
            paragraphs[story].Edit(paragraphXml => {
                AppendSplitFormattingField(paragraphXml, complex, true, "FIRST" + story, "SECOND" + story);
                Run second = paragraphXml.Descendants<Run>().Single(run => run.InnerText == "SECOND" + story);
                second.RunProperties!.AddChild(new CharacterScale { Val = width }, true);
            });
        }
        string originalStyles = WordPartXml.Styles(source).OuterXml;
        Assert.Empty(source.ValidateDocument());
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        SimpleField[] fields = ReadFieldFormattingRoots(loaded)
            .SelectMany(root => root.Descendants<SimpleField>()).ToArray();
        for (int index = 0; index < paragraphs.Length; index++) {
            Assert.Contains(fields, field => field.InnerText == "FIRST" + index + "SECOND" + index);
        }
        Assert.Equal(originalStyles, WordPartXml.Styles(source).OuterXml);
        Assert.Empty(loaded.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeDocCharacterScaleFieldComparisonKeepsTableStylePrecedence(bool complex) {
        using WordDocument source = WordDocument.Create();
        const string tableStyleId = "FieldWidthTable";
        WordPartXml.EditStyles(source, styles => {
            styles.DocDefaults ??= new DocDefaults();
            styles.DocDefaults.RunPropertiesDefault ??= new RunPropertiesDefault(new RunPropertiesBaseStyle());
            styles.DocDefaults.RunPropertiesDefault.RunPropertiesBaseStyle!.AddChild(new CharacterScale { Val = 150L }, true);
            styles.Append(new Style {
                StyleId = tableStyleId, Type = StyleValues.Table, CustomStyle = true,
                StyleName = new StyleName { Val = tableStyleId },
                StyleRunProperties = new StyleRunProperties(new CharacterScale { Val = 125L })
            });
        });
        WordTable table = source.AddTable(1, 1, WordTableStyle.TableGrid);
        table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = tableStyleId });
        table.Rows[0].Cells[0].Paragraphs[0].Edit(paragraph => {
            AppendSplitFormattingField(paragraph, complex, true, "FIRST", "SECOND");
            paragraph.Descendants<Run>().Single(run => run.InnerText == "SECOND").RunProperties!
                .AddChild(new CharacterScale { Val = 125L }, true);
        });
        Assert.Empty(source.ValidateDocument());
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        SimpleField field = Assert.Single(WordPartXml.Document(loaded).Descendants<SimpleField>());
        Assert.Equal("FIRSTSECOND", field.InnerText);
        Assert.All(field.Descendants<Run>(), run => Assert.Equal(125L, run.RunProperties!.GetFirstChild<CharacterScale>()!.Val!.Value));
        Assert.Empty(loaded.ValidateDocument());
    }

    /// <summary>The roots of the stories that can hold fields: the body, headers, footers, footnotes and endnotes.</summary>
    private static IEnumerable<OpenXmlElement> ReadFieldFormattingRoots(WordDocument document) {
        yield return WordPartXml.Document(document);
        foreach (Header header in WordPartXml.Headers(document)) yield return header;
        foreach (Footer footer in WordPartXml.Footers(document)) yield return footer;
        yield return WordPartXml.Footnotes(document)!;
        yield return WordPartXml.Endnotes(document)!;
    }
}
