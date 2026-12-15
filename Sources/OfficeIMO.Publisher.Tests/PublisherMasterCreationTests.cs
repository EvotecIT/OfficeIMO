using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherMasterCreationTests {
    [Theory]
    [InlineData("MultipleMasters/native-multiplemasters.pub", false)]
    [InlineData("TwoPageMaster/native-twopagemaster.pub", true)]
    [InlineData("GeneratedMultipleMasters/generated-multiplemasters.pub", false)]
    [InlineData("GeneratedMultipleMasters/native-normalized.pub", false)]
    [InlineData("GeneratedTwoPageMaster/generated-twopagemaster.pub", true)]
    [InlineData("GeneratedTwoPageMaster/native-normalized.pub", true)]
    public void Master_definitions_and_direct_assignments_survive_repeated_text_and_bounds_source_saves(string fixture, bool paired) {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/" + fixture));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherMasterPageSide?[] sides = paired
            ? new PublisherMasterPageSide?[] { PublisherMasterPageSide.Single, PublisherMasterPageSide.Left, PublisherMasterPageSide.Right }
            : new PublisherMasterPageSide?[] { PublisherMasterPageSide.Single, PublisherMasterPageSide.Single };
        uint[] masters = document.MasterPages.Select(page => page.Id).ToArray();
        uint?[] assignments = { masters[0], masters[1], masters[paired ? 2 : 0] };
        var original = document.MasterPages.Concat(document.Pages).SelectMany(page => page.TextFrames).ToDictionary(frame => frame.Id);
        var masterFrames = document.MasterPages.SelectMany(page => page.TextFrames).Select(frame => frame.Id).ToHashSet();
        Assert.Equal(sides, document.MasterPages.Select(page => page.MasterSide));
        Assert.Equal(assignments, document.Pages.Select(page => page.MasterPageId));
        Assert.All(document.Pages, page => Assert.Single(page.TextFrames));
        Assert.All(document.MasterPages, page => Assert.Single(page.TextFrames));

        for (int iteration = 0; iteration < 2; iteration++) {
            var oldMasters = document.MasterPages;
            foreach (PublisherTextFrame frame in document.MasterPages.Concat(document.Pages).SelectMany(page => page.TextFrames).ToArray()) {
                document.SetTextFrameBounds(frame.Id, OfficeLength.Points(frame.XPoints + 6), OfficeLength.Points(frame.YPoints + 12), OfficeLength.Points(frame.WidthPoints), OfficeLength.Points(frame.HeightPoints));
                if (!masterFrames.Contains(frame.Id)) continue;
                OfficeRichTextParagraph paragraph = document.TextStories.Single(story => story.Id == frame.StoryId).Paragraphs.Single();
                OfficeRichTextRun run = paragraph.Runs.Single();
                document.ReplaceStoryParagraphs(frame.StoryId, new[] {
                    new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(run.Text + (iteration == 0 ? " updated" : " restored"),
                        run.FontSize, run.Color, run.Bold, run.Italic, run.Underline, run.FontFamily, run.Strikethrough,
                        run.BackgroundColor, run.UnderlineStyle, run.StrikethroughStyle, run.Baseline, run.ParagraphIndent).WithLanguageId(run.LanguageId) },
                        paragraph.Alignment, paragraph.LineSpacing, paragraph.Margins, paragraph.Indent).WithTabStops(paragraph.TabStops)
                });
            }
            byte[] savedBytes = document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report }, out PublisherSaveReport saveReport);
            Assert.False(saveReport.HasErrors);
            PublisherNativeWritingTests.AssertPreservedStorage(source, savedBytes, "Quill/QuillSub/CONTENTS", "Escher/EscherStm");
            PublisherDocument reopened = PublisherDocument.Load(savedBytes);
            Assert.Equal(masters, reopened.MasterPages.Select(page => page.Id));
            Assert.Equal(sides, reopened.MasterPages.Select(page => page.MasterSide));
            Assert.Equal(assignments, reopened.Pages.Select(page => page.MasterPageId));
            Assert.Equal(document.TextStories.Select(story => story.Text), reopened.TextStories.Select(story => story.Text));
            var frames = reopened.MasterPages.Concat(reopened.Pages).SelectMany(page => page.TextFrames).ToDictionary(frame => frame.Id);
            Assert.Equal(original.Keys.OrderBy(id => id), frames.Keys.OrderBy(id => id));
            foreach (var entry in original) {
                Assert.Equal(entry.Value.XPoints + (iteration + 1) * 6, frames[entry.Key].XPoints, 6);
                Assert.Equal(entry.Value.YPoints + (iteration + 1) * 12, frames[entry.Key].YPoints, 6);
                Assert.Equal(entry.Value.WidthPoints, frames[entry.Key].WidthPoints); Assert.Equal(entry.Value.HeightPoints, frames[entry.Key].HeightPoints);
            }
            Assert.All(reopened.Pages, page => Assert.Single(page.TextFrames));
            Assert.All(reopened.MasterPages, page => Assert.Single(page.TextFrames));
            Assert.Equal(sides, oldMasters.Select(page => page.MasterSide));
            source = savedBytes;
            document = reopened;
        }
    }
}
