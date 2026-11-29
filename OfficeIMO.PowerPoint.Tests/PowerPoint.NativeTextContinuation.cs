using System.Text;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointNativeTextContinuationTests {
    [Fact]
    public void HeldRunEditsTheContinuationThatNowOwnsIt() {
        using var document = PowerPointDocument.Create();
        PowerPointTextRun held;
        var uri = new Uri("https://example.test/continuation");
        using (var materialization = new PowerPointLayoutMaterialization(document)) {
            var body = new PowerPointLayoutNativeText(materialization.CreateTextBody());
            for (int index = 1; index <= 30; index++) {
                body.Box.AddParagraph($"Checkpoint {index:D2} links the control to its owner and evidence.");
            }
            held = body.Box.AddParagraph().AddText("Before relocation");
            held.SetHyperlink(uri);
            body.Freeze();
            var plan = new PowerPointContentPlanSlide("Live authoring", new PowerPointLayoutBlock[] {
                new PowerPointLayoutText(body.Box.Text) { NativeBody = body }
            }, PowerPointLayout.Auto);
            var options = PowerPointCompositionOptions.FromDesign(PowerPointDeckDesign.FromBrand("#008C95", "continued-content"));
            options.ApplyTheme = false;
            materialization.Complete(plan, options);
        }

        held.Text = "After relocation";
        byte[] saved = document.ToBytes();
        Assert.False(document.IsSdkLoaded);

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.True(reopened.Slides.Count > 1);
        Assert.DoesNotContain(reopened.Slides[0].TextBoxes, box => box.Text.Contains("After relocation", StringComparison.Ordinal));
        PowerPointTextRun persisted = Assert.Single(reopened.Slides.Skip(1)
            .SelectMany(slide => slide.TextBoxes).SelectMany(box => box.Paragraphs)
            .SelectMany(paragraph => paragraph.Runs), run => run.Text == "After relocation");
        Assert.Equal(uri, persisted.Hyperlink);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void OverflowingNativeParagraphContinuesAtSentenceOrWordBreaksWithoutLosingText(bool sentences) {
        var source = new StringBuilder();
        for (int index = 1; index <= 70; index++) {
            source.Append(sentences
                ? $"Finding {index:D2} traces the control to its owner and evidence. "
                : $"item{index:D2} control owner evidence{(index % 5 == 0 ? "  " : " ")}");
        }
        string text = source.ToString().TrimEnd();

        using var document = PowerPointDocument.Create();
        using (var materialization = new PowerPointLayoutMaterialization(document)) {
            var body = new PowerPointLayoutNativeText(materialization.CreateTextBody());
            PowerPointParagraph paragraph = body.Box.AddParagraph();
            paragraph.ClearInlineContent();
            paragraph.AddText(text);
            body.Freeze();
            var plan = new PowerPointContentPlanSlide("Continuation", new PowerPointLayoutBlock[] {
                new PowerPointLayoutText(text) { NativeBody = body }
            }, PowerPointLayout.Auto);
            materialization.Complete(plan, PowerPointCompositionOptions.FromDesign(
                PowerPointDeckDesign.FromBrand("#008C95", "native-continuation")));
        }

        string[] pieces = document.Slides
            .Select(slide => Assert.Single(slide.TextBoxes, box => box.Text.Contains(sentences ? "Finding" : "item")).Text)
            .ToArray();
        Assert.True(pieces.Length > 1, "The paragraph must overflow one slide.");
        Assert.Equal(text, string.Concat(pieces));
        Assert.False(document.IsSdkLoaded);
        foreach (string piece in pieces.Take(pieces.Length - 1)) {
            Assert.True(char.IsWhiteSpace(piece[piece.Length - 1]), "A continuation piece must end at a break: '" + piece + "'.");
            if (sentences) Assert.EndsWith(". ", piece, StringComparison.Ordinal);
        }
    }
}
