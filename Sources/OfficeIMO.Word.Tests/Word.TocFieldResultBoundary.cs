using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordTocFieldResultBoundaryTests {
    [Theory]
    [InlineData("headings", 0)]
    [InlineData("headings", 1)]
    [InlineData("figures", 0)]
    [InlineData("figures", 1)]
    [InlineData("index", 0)]
    [InlineData("index", 1)]
    public void CustomEmptyMessageSurvivesRepeatedRefreshAndReopen(string kind, int headings) {
        using var output = new MemoryStream();
        WordTableOfContents retained;
        using (WordDocument document = WordDocument.Create()) {
            var contents = document.AddTableOfContents();
            retained = document.TableOfContents!;
            for (int index = 0; index < headings; index++) {
                document.AddParagraph("Chapter").Style(WordParagraphStyle.Heading1);
                if (kind == "figures") document.AddParagraph("Figure ").Edit(markup => markup.Append(
                    new SimpleField(new Run(new Text("1"))) { Instruction = " SEQ Figure " }, new Run(new Text(" Chapter"))));
                if (kind == "index") document.AddParagraph("Chapter ").Edit(markup => markup.Append(
                    new SimpleField(new Run(new Text(string.Empty))) { Instruction = " XE \"Chapter\" " }));
            }
            Action refresh = () => {
                if (kind == "figures") contents.RefreshCaptionList(new WordCaptionListRefreshOptions { SequenceIdentifier = "Figure" });
                else if (kind == "index") contents.RefreshIndex();
                else contents.Refresh();
            };
            refresh();
            contents.TextNoContent = "Nothing to list yet";
            if (headings == 0) Assert.Contains("Nothing to list yet", Assert.Single(document.InspectFields(), item => item.FieldType == (kind == "index" ? WordFieldType.Index : WordFieldType.TOC)).ResultText);
            refresh();
            refresh();
            Assert.Equal("Nothing to list yet", contents.TextNoContent);
            contents.TextNoContent = "No chapters available";
            document.Save(output);
        }
        Assert.Equal("No chapters available", retained.TextNoContent);
        output.Position = 0;
        using var reopened = WordDocument.Load(output);
        Assert.Equal("No chapters available", reopened.TableOfContents!.TextNoContent);
        if (kind == "figures") reopened.TableOfContents.RefreshCaptionList(new WordCaptionListRefreshOptions { SequenceIdentifier = "Figure" });
        else if (kind == "index") reopened.TableOfContents.RefreshIndex();
        else reopened.TableOfContents.Refresh();
        var field = Assert.Single(reopened.InspectFields(), item => item.FieldType == (kind == "index" ? WordFieldType.Index : WordFieldType.TOC));
        Assert.Contains(headings == 0 ? "No chapters available" : "Chapter", field.ResultText);
        Assert.True(reopened.IsWordSchemaValid(), string.Join("; ", reopened.ValidateDocument()));
        WordTableOfContents detached = reopened.TableOfContents!;
        reopened.Dispose();
        Assert.Equal("No chapters available", detached.TextNoContent);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void RepeatedRefreshAndLevelChangesPreserveNestedPageReferences(int headings) {
        using var document = WordDocument.Create();
        var contents = document.AddTableOfContents();
        for (int index = 0; index < headings; index++) {
            document.AddParagraph("Chapter " + index).Style(WordParagraphStyle.Heading1);
        }
        contents.Refresh();
        string instruction = Assert.Single(document.InspectFields(), field => field.FieldType == WordFieldType.TOC).InstructionText;
        for (int pass = 0; pass < 3; pass++) {
            contents.Refresh();
            Assert.Equal(instruction, Assert.Single(document.InspectFields(), field => field.FieldType == WordFieldType.TOC).InstructionText);
        }
        string[] pageReferences = document.InspectFields().Where(field => field.FieldType == WordFieldType.PageRef)
            .Select(field => field.InstructionText).ToArray();
        Assert.Equal(headings, pageReferences.Length);
        contents.Levels(1, 2);
        Assert.Equal(pageReferences, document.InspectFields().Where(field => field.FieldType == WordFieldType.PageRef)
            .Select(field => field.InstructionText).ToArray());
        Assert.Contains("\\o \"1-2\"", Assert.Single(document.InspectFields(), field => field.FieldType == WordFieldType.TOC).InstructionText);
    }

    [Theory]
    [InlineData("save", "Summary", "Evidence")]
    [InlineData("headings", "Summary", "Evidence")]
    [InlineData("figures", "Boundary caption", "")]
    [InlineData("index", "Boundary topic", "")]
    public void SavedGeneratedEntriesBelongToTheFieldResult(string kind, string first, string second) {
        using var output = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            WordTableOfContents contents = document.AddTableOfContents(minLevel: 1, maxLevel: 1);
            contents.Text = "Contents";
            document.AddParagraph("Summary").Style(WordParagraphStyle.Heading1);
            document.AddPageBreak();
            document.AddParagraph("Evidence").Style(WordParagraphStyle.Heading1);
            if (kind == "headings") { contents.Refresh(); }
            if (kind == "figures") {
                document.AddParagraph("Figure ").Edit(markup => markup.Append(
                    new SimpleField(new Run(new Text("1"))) { Instruction = " SEQ Figure " },
                    new Run(new Text(" Boundary caption"))));
                contents.RefreshCaptionList(new WordCaptionListRefreshOptions { SequenceIdentifier = "Figure" });
            }
            if (kind == "index") {
                document.AddParagraph("Topic ").Edit(markup => markup.Append(
                    new SimpleField(new Run(new Text(string.Empty))) { Instruction = " XE \"Boundary topic\" " }));
                contents.RefreshIndex();
            }
            document.Save(output);
        }
        output.Position = 0;
        using WordDocument reopened = WordDocument.Load(output);
        Assert.NotEmpty(reopened.TableOfContents!.TextNoContent);
        WordFieldInfo field = Assert.Single(reopened.InspectFields(), item =>
            item.InstructionText.TrimStart().StartsWith(kind == "index" ? "INDEX" : "TOC", StringComparison.Ordinal));
        foreach (string entry in new[] { first, second }.Where(value => value.Length > 0)) {
            Assert.Contains(entry, field.ResultText);
            Assert.Equal(1, field.ResultText.Split(new[] { entry }, StringSplitOptions.None).Length - 1);
        }
        Assert.True(reopened.IsWordSchemaValid(), string.Join("; ", reopened.ValidateDocument()));
    }
}
