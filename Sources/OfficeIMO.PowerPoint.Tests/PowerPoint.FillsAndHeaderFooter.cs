using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Tests.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointFillAndHeaderFooterTests {
    [Fact]
    public void Gradient_pattern_and_picture_fills_round_trip_on_shapes_text_boxes_and_cells() {
        byte[] png = PdfPngTestImages.CreateRgbPng(255, 0, 0);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle);
            shape.Fill = new PowerPointGradientFill(new[] {
                new PowerPointGradientStop(0D, OfficeColor.Parse("FF0000")),
                new PowerPointGradientStop(0.5D, OfficeColor.Parse("00FF00")),
                new PowerPointGradientStop(1D, OfficeColor.Parse("0000FF"))
            }, PowerPointGradientType.Linear, 90D);
            PowerPointTextBox box = slide.AddTextBox("Pattern");
            box.Fill = new PowerPointPatternFill(PowerPointPatternType.DarkDownwardDiagonal, OfficeColor.Parse("112233"), OfficeColor.Parse("FFFFFF"));
            PowerPointAutoShape pictured = slide.AddShape(OfficePresetShapeType.Ellipse);
            pictured.Fill = new PowerPointPictureFill(png, OfficeImageFormat.Png) { Tile = true, Transparency = 0.25D };
            PowerPointTable table = slide.AddTable(2, 2);
            table.GetCell(0, 0).Fill = new PowerPointGradientFill(new[] {
                new PowerPointGradientStop(0D, OfficeColor.Parse("FFFFFF")), new PowerPointGradientStop(1D, OfficeColor.Parse("000000"))
            }, PowerPointGradientType.Circle);
            table.GetCell(1, 1).Fill = new PowerPointPictureFill(png, OfficeImageFormat.Png);
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointSlide slide = reopened.Slides[0];
            var gradient = Assert.IsType<PowerPointGradientFill>(slide.Shapes.OfType<PowerPointAutoShape>().First().Fill);
            Assert.Equal(3, gradient.Stops.Count);
            Assert.Equal(0.5D, gradient.Stops[1].Position);
            Assert.Equal("00FF00", gradient.Stops[1].Color.ToRgbHex());
            Assert.Equal(90D, gradient.Angle);
            var pattern = Assert.IsType<PowerPointPatternFill>(slide.TextBoxes.Single(box => box.Text == "Pattern").Fill);
            Assert.Equal(PowerPointPatternType.DarkDownwardDiagonal, pattern.Pattern);
            Assert.Equal("112233", pattern.Foreground.ToRgbHex());
            var picture = Assert.IsType<PowerPointPictureFill>(slide.Shapes.OfType<PowerPointAutoShape>().Last().Fill);
            Assert.Equal(png, picture.ImageBytes);
            Assert.True(picture.Tile);
            Assert.Equal(0.25D, picture.Transparency, 3);
            PowerPointTable table = slide.Tables.Single();
            Assert.Equal(PowerPointGradientType.Circle, Assert.IsType<PowerPointGradientFill>(table.GetCell(0, 0).Fill).Type);
            Assert.Equal(PowerPointFillKind.Picture, table.GetCell(1, 1).Fill!.Kind);
            Assert.Null(table.GetCell(0, 1).Fill);

            // Replacing the only picture fill removes its image once nothing uses it.
            slide.Shapes.OfType<PowerPointAutoShape>().Last().Fill = PowerPointFill.NoFill;
            table.GetCell(1, 1).Fill = null;
            Assert.Equal(PowerPointFillKind.None, slide.Shapes.OfType<PowerPointAutoShape>().Last().Fill!.Kind);
            reopened.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart slidePart = oracle.PresentationPart!.SlideParts.Single();
        Assert.Empty(slidePart.ImageParts);
        A.GradientFill fill = slidePart.Slide.Descendants<P.Shape>().First().ShapeProperties!.GetFirstChild<A.GradientFill>()!;
        Assert.Equal(5400000, fill.GetFirstChild<A.LinearGradientFill>()!.Angle!.Value);
    }

    [Fact]
    public void Slide_header_footer_settings_add_read_and_remove_placeholders() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            presentation.AddSlide();
            presentation.ApplyHeaderFooter(new PowerPointHeaderFooter {
                ShowFooter = true, FooterText = "Quarterly review", ShowDate = true, DateText = "December 2026", ShowSlideNumber = true
            });
            presentation.Slides[1].HeaderFooter = new PowerPointHeaderFooter { ShowSlideNumber = true };
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointHeaderFooter first = reopened.Slides[0].HeaderFooter;
            Assert.True(first.ShowFooter);
            Assert.Equal("Quarterly review", first.FooterText);
            Assert.True(first.ShowDate);
            Assert.Equal("December 2026", first.DateText);
            Assert.True(first.ShowSlideNumber);
            PowerPointHeaderFooter second = reopened.Slides[1].HeaderFooter;
            Assert.False(second.ShowFooter);
            Assert.False(second.ShowDate);
            Assert.True(second.ShowSlideNumber);
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart slide = oracle.PresentationPart!.SlideParts.First(part => part.Slide.InnerText.Contains("Quarterly"));
        var number = slide.Slide.Descendants<A.Field>().Single(field => field.Type == "slidenum");
        Assert.Equal("1", number.Text!.Text);
        P.HeaderFooter? masterFlags = oracle.PresentationPart.SlideMasterParts.First().SlideMaster.GetFirstChild<P.HeaderFooter>();
        Assert.NotNull(masterFlags);
        Assert.False(masterFlags!.Header!.Value);
    }

    [Fact]
    public void Notes_and_handout_settings_create_masters_and_update_existing_notes_pages() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.Notes.Text = "Speaker notes";
            presentation.NotesHeaderFooter = new PowerPointHeaderFooter {
                ShowHeader = true, HeaderText = "Draft", ShowSlideNumber = true, ShowFooter = false, ShowDate = true
            };
            presentation.HandoutHeaderFooter = new PowerPointHeaderFooter {
                ShowHeader = true, HeaderText = "Handout", ShowFooter = true, FooterText = "Confidential", ShowSlideNumber = true
            };
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointHeaderFooter notes = reopened.NotesHeaderFooter;
            Assert.True(notes.ShowHeader);
            Assert.Equal("Draft", notes.HeaderText);
            Assert.False(notes.ShowFooter);
            Assert.True(notes.ShowDate);
            Assert.Null(notes.DateText);
            PowerPointHeaderFooter handout = reopened.HandoutHeaderFooter;
            Assert.Equal("Handout", handout.HeaderText);
            Assert.Equal("Confidential", handout.FooterText);
            Assert.False(handout.ShowDate);
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Assert.NotNull(oracle.PresentationPart!.HandoutMasterPart?.ThemePart);
        Assert.NotNull(oracle.PresentationPart.Presentation.HandoutMasterIdList);
        NotesSlidePart notesPart = oracle.PresentationPart.SlideParts.Single().NotesSlidePart!;
        Assert.Contains(notesPart.NotesSlide.Descendants<P.PlaceholderShape>(), placeholder => placeholder.Type?.Value == P.PlaceholderValues.Header);
        Assert.DoesNotContain(notesPart.NotesSlide.Descendants<P.PlaceholderShape>(), placeholder => placeholder.Type?.Value == P.PlaceholderValues.Footer);
    }
}
