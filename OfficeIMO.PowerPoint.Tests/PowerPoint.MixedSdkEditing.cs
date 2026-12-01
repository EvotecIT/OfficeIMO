using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointMixedSdkEditingTests {
    [Fact]
    public void SavedEditsFromAnotherProducerRemainEditable() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        presentation.Slides[0].TextBoxes.Single().Text = "Edited by OfficeIMO";
        presentation.AddSlide().AddTextBox("Added by OfficeIMO");
        presentation.ReplaceAll("Third", "Last");

        using var imported = PowerPointPackageFixture.LoadEdited(presentation, package => {
            SlidePart first = FirstSlidePart(package);
            first.Slide.Descendants<A.Text>().Single(text => text.Text == "Edited by OfficeIMO").Text = "Edited by the producer";
            package.PackageProperties.Title = "Title set by the producer";
        });
        imported.Slides[1].TextBoxes.Single().Text = "Second, edited after import";
        imported.Slides[3].AddTextBox("Added after import");

        using var reopened = PowerPointDocument.Load(new MemoryStream(imported.ToBytes()));
        Assert.Equal(new[] { "Edited by the producer", "Second, edited after import", "Last slide", "Added by OfficeIMO|Added after import" },
            reopened.Slides.Select(slide => string.Join("|", slide.TextBoxes.Select(box => box.Text))));
        Assert.Equal("Title set by the producer", reopened.Properties.Title);
    }

    [Fact]
    public void AddingAnotherSlideKeepsEditsToTheExistingSlide() {
        byte[] saved;
        using (var presentation = PowerPointDocument.Create(new MemoryStream())) {
            PowerPointTextBox box = presentation.AddSlide().AddTextBox("Created");
            box.Bold = true;

            box.AltText = "Description";

            box.Text = "Created, then edited";
            presentation.AddSlide().AddTextBox("Second");
            saved = presentation.ToBytes();
        }

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        PowerPointTextBox first = reopened.Slides[0].TextBoxes.Single();
        Assert.Equal("Created, then edited", first.Text);
        Assert.True(first.Bold);
        Assert.Equal("Description", first.AltText);
        Assert.Equal("Second", reopened.Slides[1].TextBoxes.Single().Text);
    }

    [Fact]
    public void SlideShapeAndRunReferencesRemainEditableAfterSaving() {
        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            PowerPointSlide slide = presentation.Slides[1];
            PowerPointTextBox box = slide.TextBoxes.Single();
            PowerPointTextRun run = box.Paragraphs[0].Runs[0];

            _ = presentation.ToBytes();
            run.Italic = true;
            box.Name = "Renamed after saving";
            slide.Hidden = true;
            saved = presentation.ToBytes();
        }

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        PowerPointTextBox reread = reopened.Slides[1].TextBoxes.Single();
        Assert.True(reread.Paragraphs[0].Runs[0].Italic);
        Assert.Equal("Renamed after saving", reread.Name);
        Assert.True(reopened.Slides[1].Hidden);
    }

    [Fact]
    public void EditingAddingAndRemovingSlidesKeepsTheRemainingTextInOrder() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        presentation.Slides[0].TextBoxes.Single().Text = "Edited";
        presentation.AddSlide().AddTextBox("Added");
        presentation.RemoveSlide(1);
        using var saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));

        Assert.Equal(new[] { "Edited", "Third slide", "Added" }, saved.Slides.Select(slide => slide.TextBoxes.Single().Text));
    }

    private static SlidePart FirstSlidePart(PresentationDocument document) {
        PresentationPart part = document.PresentationPart!;
        P.SlideId first = part.Presentation!.SlideIdList!.Elements<P.SlideId>().First();
        return (SlidePart)part.GetPartById(first.RelationshipId!.Value!);
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.AddSlide().AddTextBox("First slide");
        presentation.AddSlide().AddTextBox("Second slide");
        presentation.AddSlide().AddTextBox("Third slide");
        return presentation.ToBytes();
    }
}
