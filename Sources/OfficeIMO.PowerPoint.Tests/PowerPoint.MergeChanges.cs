using System;
using System.IO;
using System.Linq;
using OfficeIMO.PowerPoint;
using Xunit;
using Kind = OfficeIMO.PowerPoint.PowerPointComparisonChangeKind;
using Scope = OfficeIMO.PowerPoint.PowerPointComparisonScope;

namespace OfficeIMO.Tests;

public class PowerPointMergeChangesTests {
    private static readonly byte[] OnePixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    [Fact]
    public void ComparePresentation_ReportsSlidesShapesAndNotes() {
        byte[] source = Deck();
        byte[] target = Edit(source, deck => {
            Box(deck, 0, "First").Text = "First, edited";
            Box(deck, 0, "Second").Left = OfficeLength.Centimeters(9);
            deck.Slides[1].AddTextBox("New").Name = "Added box";
            deck.Slides[1].Notes.Text = "Say this";
            deck.MoveSlide(2, 0);
            deck.AddSlide().AddTextBox("Brand new slide");
        });
        PowerPointComparisonResult result = Compare(source, target);

        Assert.True(result.HasChanges);
        PowerPointComparisonFinding text = Assert.Single(result.Findings, finding => finding.SourceText == "First");
        Assert.Equal((Scope.Shape, Kind.Modified, 1, 2, "First", "First, edited"), (text.Scope, text.ChangeKind, text.SourceSlide, text.TargetSlide, text.ShapeName, text.TargetText));
        Assert.Single(result.Findings, finding => finding is { Scope: Scope.Shape, ChangeKind: Kind.Modified, ShapeName: "Second" });
        Assert.Single(result.Findings, finding => finding is { Scope: Scope.Shape, ChangeKind: Kind.Inserted, ShapeName: "Added box", TargetText: "New" });
        Assert.Single(result.Findings, finding => finding is { Scope: Scope.Notes, TargetText: "Say this" });
        Assert.Single(result.Findings, finding => finding is { Scope: Scope.Slide, ChangeKind: Kind.Moved, SourceSlide: 3, TargetSlide: 1 });
        Assert.Single(result.Findings, finding => finding is { Scope: Scope.Slide, ChangeKind: Kind.Inserted, SourceSlide: null, TargetSlide: 4 });
        Assert.Equal(6, result.Findings.Count);

        Assert.Single(Compare(target, source).Findings, finding => finding is { Scope: Scope.Slide, ChangeKind: Kind.Deleted, SourceSlide: 4, TargetSlide: null });
        Assert.False(Compare(source, Edit(source, _ => { })).HasChanges);
    }

    [Fact]
    public void MergeChanges_KeepsBothPeoplesWork() {
        byte[] ancestor = Deck();
        byte[] local = Edit(ancestor, deck => {
            Box(deck, 0, "First").Text = "Mine";
            deck.Slides[0].AddTextBox("My box").Name = "Mine box";
            deck.AddSlide().AddTextBox("My slide");
        });
        byte[] incoming = Edit(ancestor, deck => {
            Box(deck, 0, "Second").Text = "Theirs";
            deck.Slides[0].AddImage(OnePixel).Name = "Their picture";
            deck.Slides[1].Notes.Text = "Their notes";
            deck.AddSlide().AddImage(OnePixel);
            deck.RemoveSlide(2);
        });

        byte[] bytes = Merge(ancestor, local, incoming);
        using PowerPointDocument merged = Open(bytes);
        Assert.Equal("Mine", Box(merged, 0, "First").Text);
        Assert.Equal("Theirs", Box(merged, 0, "Second").Text);
        Assert.Contains(merged.Slides[0].Shapes, shape => shape.Name == "Mine box");
        Assert.Equal(OnePixel, merged.Slides[0].Images.Single(image => image.Name == "Their picture").ToBytes());
        Assert.Equal("Their notes", merged.Slides[1].Notes.Text);
        Assert.Equal(4, merged.Slides.Count);
        Assert.Contains(merged.Slides[2].TextBoxes, box => box.Text == "My slide");
        Assert.Single(merged.Slides[3].Images);
        Assert.Empty(merged.ValidateDocument());
        foreach (PowerPointSlide slide in merged.Slides) Assert.Equal(slide.Shapes.Count, slide.Shapes.Select(shape => shape.Id).Distinct().Count());

        // The order of the two people changes nothing but the order of additions, and nobody's change twice.
        using PowerPointDocument mirrored = Open(Merge(ancestor, incoming, local));
        Assert.Equal(4, mirrored.Slides.Count);
        Assert.Equal("Mine", Box(mirrored, 0, "First").Text);
        Assert.False(Compare(local, Merge(ancestor, local, ancestor)).HasChanges);
        Assert.False(Compare(incoming, Merge(ancestor, ancestor, incoming)).HasChanges);
        Assert.False(Compare(local, Merge(ancestor, local, local)).HasChanges);
    }

    [Fact]
    public void MergeChanges_ListsEveryConflictAndNamesIt() {
        byte[] ancestor = Deck();
        byte[] local = Edit(ancestor, deck => {
            Box(deck, 0, "First").Text = "Mine";
            deck.RemoveSlide(1);
        });
        byte[] incoming = Edit(ancestor, deck => {
            Box(deck, 0, "First").Text = "Theirs";
            deck.Slides[1].AddTextBox("On a slide that is gone");
        });
        OfficeMergeConflict[] conflicts = Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, local, incoming)).Conflicts.ToArray();

        OfficeMergeConflict text = Assert.Single(conflicts, conflict => conflict.Kind == OfficeMergeConflictKind.BothChanged);
        Assert.Equal(("slide 1, shape \"First\"", "First", "Mine", "Theirs"), (text.Location, text.Ancestor, text.Local, text.Incoming));
        Assert.Equal("slide 2", Assert.Single(conflicts, conflict => conflict.Kind == OfficeMergeConflictKind.DeletedAndChanged).Location);
        Assert.Equal(2, conflicts.Length);
    }

    [Fact]
    public void MergeChanges_GivesASlideOneTransitionAndOneBackground() {
        byte[] ancestor = Deck();
        byte[] fade = Edit(ancestor, deck => deck.Slides[0].Transition = PowerPointSlideTransition.Fade);
        byte[] background = Edit(ancestor, deck => deck.Slides[0].BackgroundColor = OfficeColor.Red);
        using (PowerPointDocument merged = Open(Merge(ancestor, fade, background))) {
            Assert.Equal((PowerPointSlideTransition.Fade, OfficeColor.Red), (merged.Slides[0].Transition, merged.Slides[0].BackgroundColor));
            Assert.Empty(merged.ValidateDocument());
        }
        byte[] wipe = Edit(ancestor, deck => deck.Slides[0].Transition = PowerPointSlideTransition.PushLeft), blue = Edit(ancestor, deck => deck.Slides[0].BackgroundColor = OfficeColor.Blue);
        Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, fade, wipe));
        Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, background, blue));
    }

    [Fact]
    public void MergeChanges_JoinsFirstNotesAndProperties() {
        byte[] ancestor = Deck();
        byte[] local = Edit(ancestor, deck => {
            deck.Slides[0].Notes.Text = "My notes";
            deck.Properties.Title = "My title";
        });
        byte[] incoming = Edit(ancestor, deck => {
            deck.Slides[1].Notes.Text = "Their notes";
            deck.Properties.Subject = "Their subject";
        });
        byte[] bytes = Merge(ancestor, local, incoming);
        using PowerPointDocument merged = Open(bytes);
        Assert.Equal(("My notes", "Their notes"), (merged.Slides[0].Notes.Text, merged.Slides[1].Notes.Text));
        Assert.Equal(("My title", "Their subject"), (merged.Properties.Title, merged.Properties.Subject));
        Assert.Empty(merged.ValidateDocument());
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(bytes));
        Assert.Single(package.Entries, entry => entry.FullName.StartsWith("ppt/notesMasters/notesMaster", StringComparison.Ordinal));
        Assert.Equal("property \"title\"", Assert.Single(Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, local, Edit(ancestor, deck => deck.Properties.Title = "Theirs"))).Conflicts).Location);
    }

    private static byte[] Deck() => Edit(null, deck => {
        for (int number = 1; number <= 3; number++) {
            PowerPointSlide slide = deck.AddSlide();
            slide.AddTextBox("First").Name = "First";
            slide.AddTextBox("Second").Name = "Second";
        }
    });

    private static PowerPointTextBox Box(PowerPointDocument deck, int slide, string name) => deck.Slides[slide].TextBoxes.Single(box => box.Name == name);

    private static PowerPointDocument Open(byte[] deck) => PowerPointDocument.Load(new MemoryStream(deck));

    private static byte[] Edit(byte[]? source, Action<PowerPointDocument> edit) {
        using PowerPointDocument deck = source == null ? PowerPointDocument.Create() : Open(source);
        edit(deck);
        return deck.ToBytes();
    }

    private static PowerPointComparisonResult Compare(byte[] source, byte[] target) {
        using PowerPointDocument older = Open(source), newer = Open(target);
        return older.ComparePresentation(newer);
    }

    private static byte[] Merge(byte[] ancestor, byte[] local, byte[] incoming) {
        using PowerPointDocument start = PowerPointDocument.Load(new MemoryStream(ancestor), new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }), mine = Open(local), theirs = Open(incoming);
        using PowerPointDocument merged = mine.MergeChanges(start, theirs);
        return merged.ToBytes();
    }
}
