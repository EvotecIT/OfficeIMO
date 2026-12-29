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
        Assert.Equal("500", Delay(afterGroups[1]));
        Assert.Equal("250", Delay(Owners(afterGroups[1]).Single()));
        // Untriggered effects form the main sequence: the spin waits for a click and the fade follows it in the same click.
        P.CommonTimeNode main = Assert.Single(slidePart.Descendants<P.CommonTimeNode>(), node => node.NodeType?.Value == P.TimeNodeValues.MainSequence);
        P.ParallelTimeNode mainClick = Assert.Single(main.ChildTimeNodeList!.Elements<P.ParallelTimeNode>());
        Assert.Equal("indefinite", mainClick.CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value);
        P.ParallelTimeNode[] mainSteps = mainClick.CommonTimeNode.ChildTimeNodeList!.Elements<P.ParallelTimeNode>().ToArray();
        Assert.Equal(new[] { "0", "2000" }, mainSteps.Select(step => step.CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value));
        Assert.Contains(slidePart.Descendants<P.SetBehavior>(), set => set.Descendants<P.AttributeName>().Any(name => name.Text == "style.visibility"));
    }

    // A 500 ms spin, then a fade with a 300 ms delay: the delay sits on the fade alone, in the main and in a trigger sequence.
    [Theory]
    [InlineData(PowerPointTimelineStart.OnClick, false, 2, "0")]
    [InlineData(PowerPointTimelineStart.WithPrevious, false, 1, "0")]
    [InlineData(PowerPointTimelineStart.AfterPrevious, false, 1, "500")]
    [InlineData(PowerPointTimelineStart.OnClick, true, 2, "0")]
    [InlineData(PowerPointTimelineStart.WithPrevious, true, 1, "0")]
    [InlineData(PowerPointTimelineStart.AfterPrevious, true, 1, "500")]
    public void An_effect_delay_applies_once_whatever_starts_the_effect(PowerPointTimelineStart start, bool triggered, int clickGroups, string groupDelay) {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
            PowerPointAutoShape? button = triggered ? slide.AddShape(OfficePresetShapeType.Ellipse) : null;
            slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Spin, new PowerPointTimelineOptions { DurationMilliseconds = 500, Trigger = button });
            slide.AddExitAnimation(target, PowerPointExitEffect.Fade, new PowerPointTimelineOptions { Start = start, DelayMilliseconds = 300, Trigger = button });
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        P.Slide slidePart = oracle.PresentationPart!.SlideParts.First().Slide;
        P.TimeNodeValues type = triggered ? P.TimeNodeValues.InteractiveSequence : P.TimeNodeValues.MainSequence;
        P.CommonTimeNode sequence = Assert.Single(slidePart.Descendants<P.CommonTimeNode>(), node => node.NodeType?.Value == type);
        P.ParallelTimeNode[] clicks = sequence.ChildTimeNodeList!.Elements<P.ParallelTimeNode>().ToArray();
        Assert.Equal(clickGroups, clicks.Length);
        P.ParallelTimeNode fadeGroup = clicks.SelectMany(click => click.CommonTimeNode!.ChildTimeNodeList!.Elements<P.ParallelTimeNode>())
            .Single(group => Owners(group).Any(owner => owner.CommonTimeNode!.PresetClass?.Value == P.TimeNodePresetClassValues.Exit));
        Assert.Equal(groupDelay, Delay(fadeGroup));
        P.ParallelTimeNode fade = Owners(fadeGroup).Single(owner => owner.CommonTimeNode!.PresetClass?.Value == P.TimeNodePresetClassValues.Exit);
        Assert.Equal("300", Delay(fade));
        Assert.Equal("0", Delay(Owners(clicks[0].CommonTimeNode!.ChildTimeNodeList!.Elements<P.ParallelTimeNode>().First()).First()));
    }

    // An effect that starts after the previous one follows that effect's length and removal, and removing the last
    // effect leaves no empty timing list behind.
    [Fact]
    public void After_previous_effects_follow_duration_changes_and_removals() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
            PowerPointTimelineAction spin = slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Spin, new PowerPointTimelineOptions { DurationMilliseconds = 500 });
            PowerPointTimelineAction fade = slide.AddExitAnimation(target, PowerPointExitEffect.Fade, new PowerPointTimelineOptions { Start = PowerPointTimelineStart.AfterPrevious });
            Assert.True(slide.SetAnimationDuration(spin.TimingId, 2000));
            Assert.Equal("2000", Delay(FadeGroup(presentation)));
            Assert.True(slide.RemoveAnimation(spin.TimingId));
            Assert.Equal("0", Delay(FadeGroup(presentation)));
            Assert.True(slide.RemoveAnimation(fade.TimingId));
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Assert.Empty(oracle.PresentationPart!.SlideParts.Single().Slide.Descendants<P.ChildTimeNodeList>());
    }

    // A new exit duration moves the step that hides the shape; a transparency emphasis lets the shape's own opacity
    // return when it ends; and a triggered rotation leaves no empty trigger group behind when it is removed.
    [Fact]
    public void Effect_timing_follows_edits_and_removals_leave_valid_timing() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
            PowerPointAutoShape button = slide.AddShape(OfficePresetShapeType.Ellipse);
            PowerPointTimelineAction fade = slide.AddExitAnimation(target, PowerPointExitEffect.Fade);
            // A duration below the 2 ms minimum and back keeps the hide step at the end.
            Assert.True(slide.SetAnimationDuration(fade.TimingId, 1));
            Assert.True(slide.SetAnimationDuration(fade.TimingId, 2000));
            slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Transparency);
            PowerPointTimelineAction rotation = slide.AddRotationAnimation(target, 90, new PowerPointTimelineOptions { Trigger = button });
            slide.AddRotationAnimation(target, 45, new PowerPointTimelineOptions { Trigger = button });
            Assert.True(slide.RemoveAnimation(rotation.TimingId));
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        P.Slide slidePart = oracle.PresentationPart!.SlideParts.Single().Slide;
        P.SetBehavior hide = slidePart.Descendants<P.SetBehavior>().Single(set => set.InnerXml.Contains("style.visibility"));
        Assert.Equal("1999", hide.CommonBehavior!.CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value);
        Assert.Equal("2000", slidePart.Descendants<P.AnimateEffect>().First().CommonBehavior!.CommonTimeNode!.Duration!.Value);
        P.SetBehavior opacity = slidePart.Descendants<P.SetBehavior>().Single(set => set.InnerXml.Contains("style.opacity"));
        Assert.Equal(P.TimeNodeFillValues.Remove, opacity.CommonBehavior!.CommonTimeNode!.Fill!.Value);
        Assert.All(slidePart.Descendants<P.ChildTimeNodeList>(), list => Assert.True(list.HasChildren));
        Assert.Single(slidePart.Descendants<P.AnimateRotation>());
    }

    // An effect that can't get every timing id it needs is refused before any of its timing nodes is added.
    [Fact]
    public void An_effect_without_enough_timing_ids_leaves_the_timing_unchanged() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
        slide.AddRotationAnimation(target, 90);
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
        string xml = System.Text.RegularExpressions.Regex.Replace(part.ReadXml(), "<p:cTn id=\"1\"", "<p:cTn id=\"4294967294\"");
        part.ReplaceXml(xml);

        PowerPointSlide edited = presentation.Slides[0];
        PowerPointAutoShape shape = edited.Shapes.OfType<PowerPointAutoShape>().Single();
        Assert.Throws<InvalidOperationException>(() => edited.AddRotationAnimation(shape, 45));
        Assert.Throws<InvalidOperationException>(() => edited.AddExitAnimation(shape, PowerPointExitEffect.Fade));
        Assert.Equal(xml, part.ReadXml());

        // Four free ids are enough for an action, its effect and the two groups that place it in the sequence.
        part.ReplaceXml(xml.Replace("<p:cTn id=\"4294967294\"", "<p:cTn id=\"4294967291\""));
        edited = presentation.Slides[0];
        Assert.Equal(4294967292U, edited.AddRotationAnimation(edited.Shapes.OfType<PowerPointAutoShape>().Single(), 45).TimingId);
    }

    // A pulse's duration is its whole swing, when added and when changed; a trigger's later effects each wait for their
    // own click; an edit that would run past the longest timeline time, or a trigger no longer on the slide, is refused.
    [Fact]
    public void Effect_timing_keeps_pulses_trigger_clicks_and_limits() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
        PowerPointTimelineAction pulse = slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Pulse);
        var after = new PowerPointTimelineOptions { Start = PowerPointTimelineStart.AfterPrevious };
        slide.AddExitAnimation(target, PowerPointExitEffect.Fade, after);
        Assert.True(slide.SetAnimationDuration(pulse.TimingId, 800));
        Assert.Equal("800", Delay(FadeGroup(presentation)));
        slide.AddExitAnimation(target, PowerPointExitEffect.Fade, after);

        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
        string xml = part.ReadXml();
        Assert.Throws<ArgumentOutOfRangeException>(() => slide.SetAnimationDuration(pulse.TimingId, uint.MaxValue - 200));
        Assert.Equal(xml, part.ReadXml());

        PowerPointAutoShape button = slide.AddShape(OfficePresetShapeType.Ellipse);
        var triggered = new PowerPointTimelineOptions { Trigger = button };
        slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Spin, triggered);
        slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Spin, triggered);
        string timing = part.ReadXml();
        string interactive = timing.Substring(timing.IndexOf("interactiveSeq", StringComparison.Ordinal));
        var clickDelays = System.Text.RegularExpressions.Regex.Matches(interactive, "<p:par><p:cTn id=\"\\d+\" fill=\"hold\"><p:stCondLst><p:cond delay=\"([^\"]+)\"")
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).ToList();
        Assert.Equal("0", clickDelays[0]);
        Assert.Contains("indefinite", clickDelays.Skip(1));

        button.Remove();
        Assert.Throws<ArgumentException>(() => slide.AddEmphasisAnimation(target, PowerPointEmphasisEffect.Spin, triggered));
    }

    private static P.ParallelTimeNode FadeGroup(PowerPointDocument presentation) {
        using var copy = new MemoryStream();
        presentation.Save(copy);
        copy.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(copy, false);
        P.ParallelTimeNode group = oracle.PresentationPart!.SlideParts.Single().Slide.Descendants<P.ParallelTimeNode>()
            .Single(node => node.CommonTimeNode!.ChildTimeNodeList?.Elements<P.ParallelTimeNode>()
                .Any(owner => owner.CommonTimeNode!.PresetClass?.Value == P.TimeNodePresetClassValues.Exit) == true);
        return (P.ParallelTimeNode)group.CloneNode(true);
    }

    private static IEnumerable<P.ParallelTimeNode> Owners(P.ParallelTimeNode group) =>
        group.CommonTimeNode!.ChildTimeNodeList!.Elements<P.ParallelTimeNode>();

    private static string Delay(P.ParallelTimeNode node) =>
        node.CommonTimeNode!.StartConditionList!.Elements<P.Condition>().Single().Delay!.Value!;
}
