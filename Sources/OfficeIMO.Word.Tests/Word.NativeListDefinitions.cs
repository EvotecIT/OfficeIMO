using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void NativeListDefinitions_SharedLevelTabsUseOneResolvedSnapshot() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            Level edited = numbering.Elements<AbstractNum>().Single().Elements<Level>().First();
            edited.PreviousParagraphProperties ??= new PreviousParagraphProperties();
            edited.PreviousParagraphProperties.Tabs = new Tabs(Enumerable.Range(1, 16)
                .Select(index => new TabStop { Val = TabStopValues.Left, Position = index * 240 }));
            NumberingInstance instance = numbering.Elements<NumberingInstance>().Single();
            for (int index = 1; index <= 128; index++) {
                numbering.Append(new NumberingInstance(new AbstractNumId { Val = instance.AbstractNumId!.Val!.Value }) {
                    NumberID = instance.NumberID!.Value + index
                });
            }
        });
        Numbering numbering = WordPartXml.Numbering(source)!;
        NumberingInstance first = numbering.Elements<NumberingInstance>().First();

        OfficeXmlNode root = source.GetNumberingNode(create: false);
        var definitions = WordDocumentTraversal.BuildListNumberingDefinitions(root,
            WordListNumberingResolver.GetCanonicalAbstractDefinitions(root));
        OfficeXmlNode snapshot = definitions[first.NumberID!.Value].Levels[0].LevelTabStops;
        const int w = OfficeXmlNamespaces.WordprocessingML;
        Assert.Equal(16, snapshot.Children(w, "tab").Count);
        // The snapshot is a copy, never the live level tabs it was resolved from.
        OfficeXmlNode liveTabs = root.Child(w, "abstractNum").Child(w, "lvl").Child(w, "pPr").Child(w, "tabs");
        Assert.True(liveTabs.Exists);
        Assert.NotEqual(liveTabs, snapshot);
        for (int index = 1; index <= 128; index++) {
            Assert.Equal(snapshot, definitions[first.NumberID.Value + index].Levels[0].LevelTabStops);
        }
    }

    [Fact]
    public void NativeListDefinitions_UnusedDefinitionsDoNotMultiplyInstanceSelectionWork() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            AbstractNum template = numbering.Elements<AbstractNum>().Single();
            NumberingInstance first = numbering.Elements<NumberingInstance>().Single();
            int abstractId = template.AbstractNumberId!.Value;
            for (int index = 1; index <= 256; index++) {
                var unused = (AbstractNum)template.CloneNode(true);
                unused.AbstractNumberId = abstractId + index;
                unused.Nsid?.Remove();
                numbering.InsertBefore(unused, first);
                numbering.Append(new NumberingInstance(new AbstractNumId { Val = abstractId }) {
                    NumberID = first.NumberID!.Value + index
                });
            }
        });

        using WordDocument restored = WordDocument.Load(new MemoryStream(source.ToBytes(WordFileFormat.Doc)));
        var markers = WordDocumentTraversal.BuildListMarkers(restored);
        Assert.Equal(new[] { "12.", "13." }, restored.Paragraphs.Where(p => p.Text is "First" or "Second")
            .Select(p => markers[p].Marker));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeListDefinitions_SharedAuthoredIdentityKeepsTheCanonicalSequence(bool differentFormatting) {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordList list = source.Lists.Single();
        list.AddItem("Third"); list.AddItem("Fourth");
        WordPartXml.EditNumbering(source, numbering => {
            NumberingInstance first = numbering.Elements<NumberingInstance>().Single();
            var definition = (AbstractNum)numbering.Elements<AbstractNum>().Single().CloneNode(true);
            definition.AbstractNumberId = 1;
            if (differentFormatting) {
                Level level = definition.Elements<Level>().First();
                level.StartNumberingValue!.Val = 7; level.LevelText!.Val = "%1)";
            }
            numbering.InsertBefore(definition, first);
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 2 });
        });
        source.Paragraphs.First(paragraph => paragraph.Text == "Third").Edit(p => p.ParagraphProperties!
            .NumberingProperties!.NumberingId!.Val = 2);
        string before = WordPartXml.Numbering(source)!.OuterXml;
        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        var markers = WordDocumentTraversal.BuildListMarkers(reopened);
        string[] names = { "First", "Second", "Third", "Fourth" };
        Assert.Equal(new[] { "12.", "13.", "14.", "15." }, names.Select(name => markers[reopened.Paragraphs.First(paragraph => paragraph.Text == name)].Marker));
        Assert.Equal(before, WordPartXml.Numbering(source)!.OuterXml);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void NativeListDefinitions_AbsentOptionalRestartAttributeSupportsNativeRewrite() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => numbering
            .Elements<AbstractNum>().Single().RemoveAttribute("restartNumberingAfterBreak", "http://schemas.microsoft.com/office/word/2012/wordml"));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        using WordDocument rewritten = WordDocument.Load(new MemoryStream(reopened.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Equal("12.", WordDocumentTraversal.BuildListMarkers(rewritten)[rewritten.Paragraphs.First(paragraph => paragraph.Text == "First")].Marker);
        Assert.Empty(rewritten.ValidateDocument());
    }

    [Fact]
    public void NativeListDefinitions_FormattingOnlyOverrideDoesNotCreateARestart() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            NumberingInstance instance = numbering.Elements<NumberingInstance>().Single();
            Level level = (Level)numbering.Elements<AbstractNum>().Single().Elements<Level>().First().CloneNode(true);
            level.StartNumberingValue!.Val = 5;
            level.LevelText!.Val = "%1)";
            instance.Append(new LevelOverride(level) { LevelIndex = 0 });
        });
        string before = WordPartXml.Numbering(source)!.OuterXml;
        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        NumberingInstance actual = WordPartXml.Numbering(reopened)!
            .Elements<NumberingInstance>().Single();
        LevelOverride actualOverride = Assert.Single(actual.Elements<LevelOverride>());
        Assert.Null(actualOverride.StartOverrideNumberingValue);
        Assert.Equal(12, actualOverride.Level!.StartNumberingValue!.Val!.Value);
        var markers = WordDocumentTraversal.BuildListMarkers(reopened);
        Assert.Equal("12)", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "First")].Marker);
        Assert.Equal("13)", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "Second")].Marker);
        Assert.Equal(before, WordPartXml.Numbering(source)!.OuterXml);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void NativeListDefinitions_SectionBreakRestartFailsBeforeWriting() {
        using WordDocument source = CreateNativeListDefinitionControl();
        source.Lists.Single().RestartNumberingAfterBreak = true;
        source.AddSection();
        string before = WordPartXml.Numbering(source)!.OuterXml;
        Assert.Throws<NotSupportedException>(() => source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        Assert.Equal(before, WordPartXml.Numbering(source)!.OuterXml);
    }

    [Fact]
    public void NativeListDefinitions_ExcessivePlaceholderCountFailsBeforeWriting() {
        using WordDocument source = CreateNativeListDefinitionControl();
        source.Lists.Single().Numbering.Levels[0].LevelText = "%1/%1";
        Assert.Throws<NotSupportedException>(() => source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
    }

    [Fact]
    public void NativeListDefinitions_ExcessiveNativePlaceholderCountReportsLoss() {
        using WordDocument source = CreateNativeListDefinitionControl();
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error), error);
        byte[] word = compound!.Streams["WordDocument"], table = (byte[])compound.Streams["1Table"].Clone();
        int level = BitConverter.ToInt32(word, 0x2E2) + BitConverter.ToInt32(word, 0x2E6);
        int text = level + 28 + table[level + 24] + table[level + 25] + 2;
        table[level + 7] = 2; // A second valid-position placeholder exceeds level zero's native count limit.
        table[text + 2] = 0; table[text + 3] = 0;
        byte[] altered = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { ["1Table"] = table });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(altered));
        Assert.Contains(reopened.LegacyDocUnsupportedFeatures, item => item.Kind == OfficeIMO.Word.LegacyDoc.Model.LegacyDocUnsupportedFeatureKind.Numbering);
    }

    [Theory]
    [InlineData("instance")]
    [InlineData("level")]
    [InlineData("override")]
    public void NativeListDefinitions_SavingMissingListReferenceFailsBeforeProducingNativeBytes(string missing) {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            if (missing == "instance") {
                numbering.RemoveAllChildren<NumberingInstance>();
            } else {
                foreach (Level level in numbering.Elements<AbstractNum>().Single().Elements<Level>().Skip(1).ToArray()) level.Remove();
                if (missing == "override") numbering.Elements<NumberingInstance>().Single()
                    .Append(new LevelOverride(new StartOverrideNumberingValue { Val = 1 }) { LevelIndex = 1 });
            }
        });
        if (missing == "level") source.Paragraphs.First(paragraph => paragraph.Text == "First")
            .Edit(p => p.ParagraphProperties!.NumberingProperties!.NumberingLevelReference!.Val = 1);
        string before = WordPartXml.Numbering(source)!.OuterXml;
        Assert.Throws<NotSupportedException>(() => source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        Assert.Equal(before, WordPartXml.Numbering(source)!.OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeListDefinitions_MissingOrMalformedTablesReportNumberingLoss(bool malformed) {
        using WordDocument source = CreateNativeListDefinitionControl();
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error), error);
        byte[] word = (byte[])compound!.Streams["WordDocument"].Clone();
        BitConverter.GetBytes(malformed ? 29 : 0).CopyTo(word, 0x2E6);
        if (!malformed) BitConverter.GetBytes(0).CopyTo(word, 0x2EE);
        byte[] altered = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { ["WordDocument"] = word });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(altered));
        Assert.Contains(reopened.LegacyDocUnsupportedFeatures, item => item.Kind == OfficeIMO.Word.LegacyDoc.Model.LegacyDocUnsupportedFeatureKind.Numbering);
        Assert.Throws<NotSupportedException>(() => reopened.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
    }

    [Theory]
    [InlineData("bullet", "•", "•")]
    [InlineData("lowerRoman", "xii.", "xiii.")]
    [InlineData("none", "", "")]
    public void NativeListDefinitions_NativeFormatsRetainTheirMarkers(string formatName, string first, string second) {
        using WordDocument source = CreateNativeListDefinitionControl();
        NumberFormatValues format = formatName == "bullet" ? NumberFormatValues.Bullet
            : formatName == "none" ? NumberFormatValues.None : NumberFormatValues.LowerRoman;
        WordPartXml.EditNumbering(source, numbering => {
            Level level = numbering.Elements<AbstractNum>().Single().Elements<Level>().First();
            level.NumberingFormat = new NumberingFormat { Val = format };
            if (format == NumberFormatValues.Bullet || format == NumberFormatValues.None)
                level.LevelText = new LevelText { Val = first };
        });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Level actual = WordPartXml.Numbering(reopened)!
            .Elements<AbstractNum>().First().Elements<Level>().First();
        Assert.Equal(format, actual.NumberingFormat!.Val!.Value);
        var markers = WordDocumentTraversal.BuildListMarkers(reopened);
        Assert.Equal(first, markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "First")].Marker);
        Assert.Equal(second, markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "Second")].Marker);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeListDefinitions_LevelPropertyLengthExcludesParagraphPagePadding(bool enabled) {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => numbering.Elements<AbstractNum>().Single()
            .Elements<Level>().First().PreviousParagraphProperties = new PreviousParagraphProperties(new ContextualSpacing { Val = enabled }));
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error), error);
        byte[] word = compound!.Streams["WordDocument"], table = compound.Streams["1Table"];
        int firstLevel = BitConverter.ToInt32(word, 0x2E2) + BitConverter.ToInt32(word, 0x2E6);
        Assert.Equal(3, table[firstLevel + 25]);
        Assert.Equal((byte)(enabled ? 1 : 0), table[firstLevel + 30]);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Level level = WordPartXml.Numbering(reopened)!
            .Elements<AbstractNum>().First().Elements<Level>().First();
        Assert.Equal(enabled, level.PreviousParagraphProperties!.GetFirstChild<ContextualSpacing>()!.Val!.Value);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(1)]
    [InlineData(9)]
    public void NativeListDefinitions_ExplicitInstanceStartOverridesAbstractStart(int levelCount) {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => {
            NumberingInstance edited = numbering.Elements<NumberingInstance>().Single();
            for (int level = 0; level < levelCount; level++)
                edited.Append(new LevelOverride(new StartOverrideNumberingValue { Val = 1 }) { LevelIndex = level });
        });
        string before = WordPartXml.Numbering(source)!.Elements<NumberingInstance>().Single().OuterXml;
        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        var markers = WordDocumentTraversal.BuildListMarkers(reopened);
        Assert.Equal("1.", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "First")].Marker);
        Assert.Equal("2.", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "Second")].Marker);
        Assert.Equal(before, WordPartXml.Numbering(source)!.Elements<NumberingInstance>().Single().OuterXml);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void NativeListDefinitions_SparseInstanceIdsKeepTheirParagraphReferences() {
        using WordDocument source = CreateNativeListDefinitionControl();
        WordPartXml.EditNumbering(source, numbering => numbering.Elements<NumberingInstance>().Single().NumberID = 7);
        foreach (WordParagraph paragraph in source.Paragraphs.Where(paragraph => paragraph.Text == "First" || paragraph.Text == "Second"))
            paragraph.Edit(p => p.ParagraphProperties!.NumberingProperties!.NumberingId!.Val = 7);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        var markers = WordDocumentTraversal.BuildListMarkers(reopened);
        Assert.Equal("12.", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "First")].Marker);
        Assert.Equal("13.", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "Second")].Marker);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void NativeListDefinitions_SaveAndImportPreserveAbstractStart() {
        using WordDocument source = CreateNativeListDefinitionControl();
        string numberingBefore = WordPartXml.Numbering(source)!.OuterXml;
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        var markers = WordDocumentTraversal.BuildListMarkers(reopened);
        Assert.Equal("12.", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "First")].Marker);
        Assert.Equal("13.", markers[reopened.Paragraphs.First(paragraph => paragraph.Text == "Second")].Marker);
        Assert.Equal(numberingBefore, WordPartXml.Numbering(source)!.OuterXml);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void NativeListDefinitions_SaveWritesDefinitionAndInstanceTables() {
        using WordDocument source = CreateNativeListDefinitionControl();
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error), error);
        byte[] word = compound!.Streams["WordDocument"], table = compound.Streams["1Table"];
        int listsOffset = BitConverter.ToInt32(word, 0x2E2), listsLength = BitConverter.ToInt32(word, 0x2E6);
        int instancesOffset = BitConverter.ToInt32(word, 0x2EA), instancesLength = BitConverter.ToInt32(word, 0x2EE);
        Assert.True(listsLength >= 30, "Native Word paragraphs need a real PlfLst definition.");
        Assert.True(listsOffset >= 0 && listsOffset <= table.Length - listsLength);
        Assert.Equal(1, BitConverter.ToUInt16(table, listsOffset));
        Assert.True(instancesLength >= 24, "Native Word list indices need a matching PlfLfo instance.");
        Assert.True(instancesOffset >= 0 && instancesOffset <= table.Length - instancesLength);
        Assert.Equal(1u, BitConverter.ToUInt32(table, instancesOffset));
        Assert.Equal(BitConverter.ToInt32(table, listsOffset + 2), BitConverter.ToInt32(table, instancesOffset + 4));
    }

    private static WordDocument CreateNativeListDefinitionControl() {
        WordDocument document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Numbered);
        list.Numbering.Levels[0].StartNumberingValue = 12;
        list.AddItem("First"); list.AddItem("Second");
        // Isolate the native codec contract from the separate fresh-DOCX-list precedence fix.
        WordPartXml.EditNumbering(document, numbering => numbering
            .Elements<NumberingInstance>().Single().RemoveAllChildren<LevelOverride>());
        return document;
    }
}
