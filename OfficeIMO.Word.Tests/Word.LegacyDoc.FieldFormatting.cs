using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using OfficeIMO.Core.Internal;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void LegacyDoc_FieldCaches_PreserveFormattingAcrossStories(int story) {
        using var input = new MemoryStream(LegacyDocTestBuilder.CreateFieldCacheCarrier(story));
        using WordDocument imported = WordDocument.Load(input);
        using var output = new MemoryStream();
        imported.Save(output);
        output.Position = 0;
        using WordDocument reopened = WordDocument.Load(output);
        W.SimpleField field = Assert.Single(EnumerateFieldFormattingRoots(reopened).SelectMany(root => root.Descendants<W.SimpleField>()));
        W.Run first = Assert.Single(field.Descendants<W.Run>(), run => run.InnerText == "FIRST");
        W.Run second = Assert.Single(field.Descendants<W.Run>(), run => run.InnerText == "SECOND");
        Assert.Null(first.RunProperties?.Bold);
        Assert.NotNull(second.RunProperties?.Bold);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void LegacyDoc_FieldCaches_PreserveOverlappingRangePriority() {
        using var input = new MemoryStream(LegacyDocTestBuilder.CreateFieldCacheCarrier(0, overlapping: true));
        using WordDocument imported = WordDocument.Load(input);
        using var output = new MemoryStream();
        imported.Save(output);
        output.Position = 0;
        using WordDocument reopened = WordDocument.Load(output);
        W.SimpleField field = Assert.Single(WordPartXml.Document(reopened).Descendants<W.SimpleField>());
        Assert.Equal("FIRSTSECOND", field.InnerText);
        Assert.NotEmpty(field.Descendants<W.Italic>());
        Assert.Empty(field.Descendants<W.Bold>());
    }

    [Theory]
    [InlineData(" FILENAME ", "old.doc")]
    [InlineData(" STYLEREF \"Heading 1\" ", "Heading")]
    public void LegacyDoc_FieldTextReferences_SurviveNativeSaveAndEditableMigration(string instruction, string cachedText) {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Heading").Style = WordParagraphStyles.Heading1;
        source.AddParagraph().Edit(paragraphXml => paragraphXml.Append(new W.SimpleField(new W.Run(new W.Text(cachedText))) { Instruction = instruction }));
        source.PageSetup.Header.AddParagraph().Edit(paragraphXml => paragraphXml.Append(new W.SimpleField(new W.Run(new W.Text(cachedText))) { Instruction = instruction }));
        using var native = new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument imported = WordDocument.Load(native);
        using var output = new MemoryStream();
        imported.Save(output);
        output.Position = 0;
        using WordDocument reopened = WordDocument.Load(output);
        W.SimpleField body = Assert.Single(WordPartXml.Document(reopened).Descendants<W.SimpleField>());
        W.SimpleField header = Assert.Single(WordPartXml.Headers(reopened).SelectMany(part => part.Descendants<W.SimpleField>()));
        Assert.Equal(instruction, body.Instruction?.Value);
        Assert.Equal(cachedText, body.InnerText);
        Assert.Equal(instruction, header.Instruction?.Value);
        Assert.Equal(cachedText, header.InnerText);
        Assert.NotEmpty(imported.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
    }

    [Fact]
    public void LegacyDoc_FieldRunsRefreshInheritedVisibilityBetweenSaves() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph().Edit(paragraphXml => AppendSplitFormattingField(paragraphXml, complex: false, automaticColor: false, "FIRST", "SECOND"));
        using (WordDocument before = WordDocument.Load(new MemoryStream(source.ToBytes(WordFileFormat.Doc)))) {
            AssertFieldRunVisibility(before, "FIRST", "SECOND", false, false);
        }

        WordPartXml.EditStyles(source, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
            normal.StyleRunProperties ??= new W.StyleRunProperties();
            normal.StyleRunProperties.Vanish = new W.Vanish();
        });

        using WordDocument after = WordDocument.Load(new MemoryStream(source.ToBytes(WordFileFormat.Doc)));
        AssertFieldRunVisibility(after, "FIRST", "SECOND", true, false);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void LegacyDoc_FieldRunsWithEquivalentFormattingRemainSupported(bool complex, bool automaticColor) {
        using WordDocument source = WordDocument.Create();
        WordParagraph[] paragraphs = CreateFieldFormattingStoryParagraphs(source);
        for (int index = 0; index < paragraphs.Length; index++) {
            int story = index;
            paragraphs[index].Edit(paragraphXml => AppendSplitFormattingField(paragraphXml, complex, automaticColor, "FIRST" + story, "SECOND" + story));
        }
        Assert.Empty(source.ValidateDocument());

        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        W.SimpleField[] fields = EnumerateFieldFormattingRoots(reopened).SelectMany(root => root.Descendants<W.SimpleField>()).ToArray();
        for (int index = 0; index < paragraphs.Length; index++) {
            Assert.Contains(fields, field => field.InnerText == "FIRST" + index + "SECOND" + index);
        }
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_FieldRunsRetainInheritedAndExplicitVisibilityAcrossStories(bool complex) {
        for (int story = 0; story < 6; story++) {
            using WordDocument source = WordDocument.Create();
            WordPartXml.EditStyles(source, styles => {
                W.Style normal = styles.Elements<W.Style>().Single(style => style.StyleId?.Value == "Normal");
                normal.StyleRunProperties ??= new W.StyleRunProperties();
                normal.StyleRunProperties.Vanish = new W.Vanish();
            });
            CreateFieldFormattingStoryParagraphs(source)[story].Edit(paragraphXml => AppendSplitFormattingField(paragraphXml, complex, false, "HIDDEN", "VISIBLE"));
            Assert.Empty(source.ValidateDocument());
            using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
            AssertFieldRunVisibility(loaded, "HIDDEN", "VISIBLE", true, false);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_FieldRunsRetainInheritedTableVisibility(bool complex) {
        using WordDocument source = WordDocument.Create();
        const string styleId = "HiddenFieldTable";
        WordPartXml.EditStyles(source, styles => styles.Append(new W.Style {
            StyleId = styleId, Type = W.StyleValues.Table, CustomStyle = true,
            StyleName = new W.StyleName { Val = styleId },
            StyleRunProperties = new W.StyleRunProperties(new W.Vanish())
        }));
        WordTable table = source.AddTable(1, 1, WordTableStyle.TableGrid);
        table.Edit(tableXml => tableXml.GetFirstChild<W.TableProperties>()!.TableStyle = new W.TableStyle { Val = styleId });
        table.Rows[0].Cells[0].Paragraphs[0].Edit(paragraphXml => AppendSplitFormattingField(paragraphXml, complex, false, "HIDDEN", "VISIBLE"));
        Assert.Empty(source.ValidateDocument());
        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        AssertFieldRunVisibility(loaded, "HIDDEN", "VISIBLE", true, false);
    }

    private static void AssertFieldRunVisibility(WordDocument document, string firstText, string secondText, bool firstHidden, bool secondHidden) {
        W.SimpleField field = Assert.Single(EnumerateFieldFormattingRoots(document).SelectMany(root => root.Descendants<W.SimpleField>()));
        W.Run first = Assert.Single(field.Descendants<W.Run>(), run => run.InnerText == firstText);
        W.Run second = Assert.Single(field.Descendants<W.Run>(), run => run.InnerText == secondText);
        Assert.Equal(firstHidden, Hidden(first));
        Assert.Equal(secondHidden, Hidden(second));
        Assert.Empty(document.ValidateDocument());

        bool Hidden(W.Run run) {
            W.Vanish? value = run.RunProperties?.Vanish;
            if (value != null) return value.Val?.Value ?? true;
            W.Vanish? normal = WordPartXml.Styles(document).Elements<W.Style>()
                .Single(style => style.StyleId == "Normal").StyleRunProperties?.Vanish;
            return normal != null && (normal.Val?.Value ?? true);
        }
    }

    // Other test files append through the SDK elements this returns.
    private static W.Paragraph[] CreateFieldFormattingStories(WordDocument source) =>
        CreateFieldFormattingStoryParagraphs(source).Select(paragraph => paragraph._paragraph).ToArray();

    private static WordParagraph[] CreateFieldFormattingStoryParagraphs(WordDocument source) {
        _ = source.PageSetup.Header;
        WordParagraph notes = source.AddParagraph("References");
        WordParagraph footnote = notes.AddFootNote("Placeholder").Paragraph.FootNote!.Paragraphs![1];
        WordParagraph endnote = notes.AddEndNote("Placeholder").Paragraph.EndNote!.Paragraphs![1];
        return new[] {
            source.AddParagraph(), source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0],
            source.Sections[0].PageSetup.Header.AddParagraph(),
            source.Sections[0].PageSetup.Footer.AddParagraph(), footnote, endnote
        };
    }

    private static IEnumerable<OpenXmlPartRootElement> EnumerateFieldFormattingRoots(MainDocumentPart main) {
        yield return main.Document!;
        foreach (HeaderPart header in main.HeaderParts) yield return header.Header!;
        foreach (FooterPart footer in main.FooterParts) yield return footer.Footer!;
        yield return main.FootnotesPart!.Footnotes!;
        yield return main.EndnotesPart!.Endnotes!;
    }

    private static IEnumerable<OpenXmlPartRootElement> EnumerateFieldFormattingRoots(WordDocument document) {
        yield return WordPartXml.Document(document);
        foreach (W.Header header in WordPartXml.Headers(document)) yield return header;
        foreach (W.Footer footer in WordPartXml.Footers(document)) yield return footer;
        yield return WordPartXml.Footnotes(document)!;
        yield return WordPartXml.Endnotes(document)!;
    }

    private static void AppendSplitFormattingField(W.Paragraph paragraph, bool complex, bool automaticColor, string first, string second) {
        paragraph.RemoveAllChildren<W.Run>();
        var secondProperties = automaticColor
            ? new W.RunProperties(new W.Color { Val = "auto" })
            : new W.RunProperties(new W.Vanish { Val = false });
        var firstRun = new W.Run(new W.Text(first));
        var secondRun = new W.Run(secondProperties, new W.Text(second));
        if (complex) {
            paragraph.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.FieldCode(" DOCPROPERTY Title ")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                firstRun, secondRun, new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }));
        } else {
            paragraph.Append(new W.SimpleField(firstRun, secondRun) { Instruction = " DOCPROPERTY Title " });
        }
    }

    private static partial class LegacyDocTestBuilder {
        internal static byte[] CreateFieldCacheCarrier(int story, bool overlapping = false) {
            const string field = "\u0013 FILENAME \u0014FIRSTSECOND\u0015";
            byte[] input = story switch {
                0 => CreateSimpleDoc(field),
                1 => CreateSimpleDocWithHeaderFooterStories("Body", field, string.Empty),
                2 => CreateSimpleDocWithFootnoteStory("Body", field),
                _ => CreateSimpleDocWithEndnoteStory("Body", field)
            };
            OfficeCompoundFileReader.TryRead(input, out OfficeCompoundFile? compound, out _);
            byte[] main = compound!.Streams["WordDocument"];
            byte[] table = compound.Streams["1Table"];
            int textStart = (int)((uint)BitConverter.ToInt32(table, 15) & 0x3FFFFFFF) / 2;
            int textEnd = textStart + BitConverter.ToInt32(table, 9);
            int cache = System.Text.Encoding.ASCII.GetString(main).IndexOf("FIRSTSECOND", StringComparison.Ordinal);
            int page = (main.Length + 511) & ~511;
            Array.Resize(ref main, page + (overlapping ? 1024 : 512));
            int bin = table.Length;
            Array.Resize(ref table, bin + (overlapping ? 20 : 12));
            WriteInt32(table, bin, textStart);
            WriteInt32(table, bin + 4, overlapping ? cache + 5 : textEnd);
            if (overlapping) {
                WriteInt32(table, bin + 8, textEnd);
                WriteInt32(table, bin + 12, page / 512);
                WriteInt32(table, bin + 16, page / 512 + 1);
                WriteChpxFkp(main, page, new[] { cache, cache + 11 }, -1, 0);
                WriteChpxFkp(main, page + 512, new[] { cache + 5, cache + 11 }, 0, -1);
            } else {
                WriteInt32(table, bin + 8, page / 512);
                WriteChpxFkp(main, page, new[] { textStart, cache, cache + 5, cache + 11, textEnd }, 2, -1);
            }
            WriteInt32(main, 0xFA, bin);
            WriteInt32(main, 0xFE, overlapping ? 20 : 12);
            return OfficeCompoundFileWriter.Write(new[] {
                new OfficeCompoundStream("WordDocument", main), new OfficeCompoundStream("1Table", table)
            });
        }
    }
}
