using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.IWork;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkEverydayNativeExportTests {
    [Fact]
    public void Pages_16_reconstructs_native_running_story_tabs_in_saved_Docx() {
        const string fixture = "pages-positioned-running-stories-v16";
        VerifyManifest(fixture + ".json");
        var source = IWorkSourceDocument.Load(Corpus("native-exports/" + fixture + ".pages"));
        using var result = source.ToWordResult(new() { Mode = IWorkConversionMode.EditableOnly });
        result.Report.RequireCompleteEditableReconstruction();
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "IWORK_PAGES_HEADER_FOOTER_TEXT_FLOW_APPROXIMATED"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        using var output = new MemoryStream();
        result.Value.Save(output);
        output.Position = 0;
        using var saved = WordprocessingDocument.Open(output, false);
        using var apple = WordprocessingDocument.Open(Corpus("native-exports/" + fixture + ".docx"), false);

        AssertStory(saved.MainDocumentPart!.HeaderParts.Single().Header!.Elements<W.Paragraph>(),
            apple.MainDocumentPart!.HeaderParts.Single().Header!.Elements<W.Paragraph>(),
            ["HeaderLeft", "\t", "HeaderCenter", "\t", "HeaderRight"]);
        AssertStory(saved.MainDocumentPart.FooterParts.Single().Footer!.Elements<W.Paragraph>(),
            apple.MainDocumentPart.FooterParts.Single().Footer!.Elements<W.Paragraph>(),
            ["\t", "FooterCenter", "\t", "FooterRight"]);
    }

    private static void AssertStory(IEnumerable<W.Paragraph> saved, IEnumerable<W.Paragraph> apple, string[] expected) {
        W.Paragraph nativeLine = Assert.Single(apple, line => line.Descendants<W.Text>().Any(text => text.Text.Length > 0));
        W.Paragraph savedLine = Assert.Single(saved, line => line.Descendants<W.Text>().Any(text => text.Text.Length > 0));
        Assert.Equal(expected, StoryFragments(nativeLine));
        Assert.Equal(expected, StoryFragments(savedLine));
        Assert.Equal(StoryTabs(nativeLine), StoryTabs(savedLine));
    }

    private static string[] StoryFragments(W.Paragraph line) => line.Descendants()
        .Where(element => element is W.Text { Text.Length: > 0 } or W.TabChar)
        .Select(element => element is W.Text text ? text.Text : "\t").ToArray();

    private static (W.TabStopValues Alignment, int Position)[] StoryTabs(W.Paragraph line) => line.Descendants<W.TabStop>()
        .Where(tab => tab.Val?.Value == W.TabStopValues.Center || tab.Val?.Value == W.TabStopValues.Right)
        .Select(tab => (tab.Val!.Value, tab.Position!.Value)).ToArray();
}
