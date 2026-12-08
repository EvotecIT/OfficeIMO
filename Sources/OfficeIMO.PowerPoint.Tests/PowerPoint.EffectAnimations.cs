using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointEffectAnimationTests {
    [Fact]
    public void Exit_and_emphasis_effects_and_trigger_sequences_save_as_powerpoint_timing() {
        using var stream = new MemoryStream();
        uint removable;
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
            PowerPointAutoShape button = slide.AddShape(OfficePresetShapeType.Ellipse);
            slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Spin, new PowerPointTimelineOptions { DurationMilliseconds = 2000 });
            slide.AddExitAnimation(target, PowerPointExitEffect.Fade, new PowerPointTimelineOptions { Start = PowerPointTimelineStart.AfterPrevious });
            var trigger = new PowerPointTimelineOptions { Trigger = button };
            slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Pulse, trigger);
            slide.AddExitAnimation(target, PowerPointExitEffect.Wipe,
                new PowerPointTimelineOptions { Trigger = button, Start = PowerPointTimelineStart.AfterPrevious, DelayMilliseconds = 250 });
            removable = slide.AddExitAnimation(target, PowerPointExitEffect.Zoom, trigger).TimingId;
            Assert.Throws<ArgumentException>(() => presentation.AddSlide().AddExitAnimation(target, PowerPointExitEffect.Fade));
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointAnimationReport report = reopened.InspectAnimations();
            Assert.Contains(report.Nodes, node => node.PresetClass == "emph" && node.PresetId == "8");
            Assert.Contains(report.Nodes, node => node.PresetClass == "exit" && node.PresetId == "10");
            Assert.True(reopened.Slides[0].RemoveAnimation(removable));
            Assert.DoesNotContain(reopened.InspectAnimations().Nodes, node => node.PresetId == "53");
            reopened.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        P.Slide slidePart = oracle.PresentationPart!.SlideParts.First().Slide;
        P.CommonTimeNode sequence = Assert.Single(slidePart.Descendants<P.CommonTimeNode>(), node => node.NodeType?.Value == P.TimeNodeValues.InteractiveSequence);
        uint buttonId = slidePart.Descendants<P.Shape>().ElementAt(1).NonVisualShapeProperties!.NonVisualDrawingProperties!.Id!.Value;
        Assert.Equal(buttonId.ToString(), sequence.StartConditionList!.Descendants<P.ShapeTarget>().Single().ShapeId!.Value);
        // One click group: the pulse, then the wipe 250 ms after it ends; the removed zoom left no empty group behind.
        P.ParallelTimeNode clickGroup = Assert.Single(sequence.ChildTimeNodeList!.Elements<P.ParallelTimeNode>());
        P.ParallelTimeNode[] afterGroups = clickGroup.CommonTimeNode!.ChildTimeNodeList!.Elements<P.ParallelTimeNode>().ToArray();
        Assert.Equal(2, afterGroups.Length);
        Assert.Equal("750", afterGroups[1].CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value);
        // Untriggered effects form the main sequence: the spin waits for a click and the fade follows it in the same click.
        P.CommonTimeNode main = Assert.Single(slidePart.Descendants<P.CommonTimeNode>(), node => node.NodeType?.Value == P.TimeNodeValues.MainSequence);
        P.ParallelTimeNode mainClick = Assert.Single(main.ChildTimeNodeList!.Elements<P.ParallelTimeNode>());
        Assert.Equal("indefinite", mainClick.CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value);
        P.ParallelTimeNode[] mainSteps = mainClick.CommonTimeNode.ChildTimeNodeList!.Elements<P.ParallelTimeNode>().ToArray();
        Assert.Equal(new[] { "0", "2000" }, mainSteps.Select(step => step.CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value));
        Assert.Contains(slidePart.Descendants<P.SetBehavior>(), set => set.Descendants<P.AttributeName>().Any(name => name.Text == "style.visibility"));
    }
}
