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
            shape.Fill = OfficeShapeFill.LinearGradient(90D, OfficeColor.Parse("FF0000"), OfficeColor.Parse("00FF00"), OfficeColor.Parse("0000FF"));
            PowerPointTextBox box = slide.AddTextBox("Pattern");
            box.Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.DarkDownwardDiagonal, OfficeColor.Parse("112233"), OfficeColor.Parse("FFFFFF"));
            PowerPointAutoShape pictured = slide.AddShape(OfficePresetShapeType.Ellipse);
            pictured.Fill = OfficeShapeFill.Picture(png, "image/png", tile: true, opacity: 0.75D);
            PowerPointTable table = slide.AddTable(2, 2);
            table.GetCell(0, 0).Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Circle, new[] {
                new OfficeGradientStop(0D, OfficeColor.Parse("FFFFFF")), new OfficeGradientStop(1D, OfficeColor.Parse("000000"))
            });
            table.GetCell(1, 1).Fill = OfficeShapeFill.Picture(png, "image/png");
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointSlide slide = reopened.Slides[0];
            OfficeShapeFill gradient = slide.Shapes.OfType<PowerPointAutoShape>().First().Fill!;
            Assert.Equal(OfficeShapeFillKind.LinearGradient, gradient.Kind);
            Assert.Equal(3, gradient.GradientStops.Count);
            Assert.Equal(0.5D, gradient.GradientStops[1].Offset);
            Assert.Equal("00FF00", gradient.GradientStops[1].Color.ToRgbHex());
            Assert.Equal(90D, gradient.GradientAngleDegrees);
            OfficeShapeFill pattern = slide.TextBoxes.Single(box => box.Text == "Pattern").Fill!;
            Assert.Equal(OfficePresetPatternType.DarkDownwardDiagonal, pattern.Pattern);
            Assert.Equal("112233", pattern.Color.ToRgbHex());
            OfficeShapeFill picture = slide.Shapes.OfType<PowerPointAutoShape>().Last().Fill!;
            Assert.Equal(png, picture.ImageBytes);
            Assert.True(picture.Tile);
            Assert.Equal(0.75D, picture.Opacity!.Value, 3);
            PowerPointTable table = slide.Tables.Single();
            Assert.Equal(OfficeGradientPathShape.Circle, table.GetCell(0, 0).Fill!.GradientPath);
            Assert.Equal(OfficeShapeFillKind.Picture, table.GetCell(1, 1).Fill!.Kind);
            Assert.Null(table.GetCell(0, 1).Fill);

            // Replacing the only picture fill removes its image once nothing uses it.
            slide.Shapes.OfType<PowerPointAutoShape>().Last().Fill = OfficeShapeFill.None;
            table.GetCell(1, 1).Fill = null;
            Assert.Equal(OfficeShapeFillKind.None, slide.Shapes.OfType<PowerPointAutoShape>().Last().Fill!.Kind);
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
    public void Solid_and_no_fill_replace_a_picture_fill_and_its_image() {
        byte[] png = PdfPngTestImages.CreateRgbPng(255, 0, 0);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle);
            shape.Fill = OfficeShapeFill.Picture(png, "image/png");
            PowerPointTable table = slide.AddTable(1, 2);
            table.GetCell(0, 0).Fill = OfficeShapeFill.Picture(PdfPngTestImages.CreateRgbPng(0, 255, 0));
            table.GetCell(0, 1).Fill = OfficeShapeFill.Picture(PdfPngTestImages.CreateRgbPng(0, 0, 255));

            shape.FillColor = OfficeColor.Parse("336699");
            table.GetCell(0, 0).FillColor = OfficeColor.Parse("FFFFFF");
            table.GetCell(0, 1).NoFill = true;
            Assert.Equal(OfficeShapeFillKind.Solid, shape.Fill!.Kind);
            Assert.Equal("336699", shape.Fill.Color.ToRgbHex());
            Assert.True(table.GetCell(0, 1).NoFill);
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Assert.Empty(oracle.PresentationPart!.SlideParts.Single().ImageParts);
    }

    [Fact]
    public void Fills_the_model_cant_fully_describe_keep_their_details_when_assigned_back() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointAutoShape patterned = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        PowerPointAutoShape pictured = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        PowerPointAutoShape shaded = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        patterned.Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.DarkDownwardDiagonal, OfficeColor.Parse("112233"), OfficeColor.Parse("FFFFFF"));
        pictured.Fill = OfficeShapeFill.Picture(PdfPngTestImages.CreateRgbPng(255, 0, 0));
        shaded.Fill = OfficeShapeFill.LinearGradient(0D, OfficeColor.Parse("112233"), OfficeColor.Parse("FFFFFF"));
        Edit(presentation, 1, "<a:fgClr>.*?</a:fgClr>", "<a:fgClr><a:schemeClr val=\"accent1\"><a:alpha val=\"50000\"/></a:schemeClr></a:fgClr>");
        Edit(presentation, 2, "<a:stretch>", "<a:srcRect l=\"10000\" r=\"20000\"/><a:stretch>");
        Edit(presentation, 3, " rotWithShape=\"1\"", "");

        // A pattern in a transformed theme colour is still a local fill: it reads as its closest description, not as
        // inherited, and assigning it back keeps the markup. Another slide gets the description.
        OfficeShapeFill pattern = presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().Fill!;
        Assert.Equal(OfficeShapeFillKind.Pattern, pattern.Kind);
        presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().Fill = pattern;
        Assert.Contains("<a:alpha val=\"50000\"", Xml(presentation, 1));

        // A cropped picture keeps its crop when only its transparency changes.
        PowerPointAutoShape picture = presentation.Slides[1].Shapes.OfType<PowerPointAutoShape>().Single();
        OfficeShapeFill fill = picture.Fill!;
        picture.Fill = OfficeShapeFill.Picture(fill.ImageBytes!, fill.ImageContentType, fill.Tile, opacity: 0.5D);
        Assert.Contains("<a:srcRect l=\"10000\" r=\"20000\"", Xml(presentation, 2));
        Assert.Contains("alphaModFix", Xml(presentation, 2));

        // DrawingML rotates a gradient with its shape unless it says otherwise; a gradient written back keeps its scaling
        // and the focus of a path gradient. Raw edits replace the slide's shapes, so each step reads the shape again.
        Assert.True(Shape(presentation, 2).Fill!.RotateWithShape);
        Edit(presentation, 3, "scaled=\"(0|false)\"", "scaled=\"1\"");
        Shape(presentation, 2).Fill = Shape(presentation, 2).Fill;
        Assert.Contains("scaled=\"1\"", Xml(presentation, 3));
        Shape(presentation, 2).Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Circle,
            new[] { new OfficeGradientStop(0, OfficeColor.Parse("112233")), new OfficeGradientStop(1, OfficeColor.Parse("FFFFFF")) });
        Edit(presentation, 3, "<a:fillToRect [^>]*/>", "<a:fillToRect l=\"100000\" t=\"100000\"/>");
        Shape(presentation, 2).Fill = Shape(presentation, 2).Fill;
        Assert.Contains("<a:fillToRect l=\"100000\" t=\"100000\"", Xml(presentation, 3));
        Assert.Empty(presentation.ValidateWithSchema());
    }

    // An approximated picture fill keeps its picture and effects when restored after another fill removed it; a part of
    // another presentation with the same name gets the description instead.
    [Fact]
    public void An_approximated_picture_fill_is_restored_with_its_picture_in_its_own_presentation_only() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        using PowerPointDocument other = PowerPointDocument.Create(new MemoryStream());
        PowerPointAutoShape shape = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        PowerPointAutoShape elsewhere = other.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        byte[] png = PdfPngTestImages.CreateRgbPng(255, 0, 0);
        shape.Fill = OfficeShapeFill.Picture(png, "image/png");
        Edit(presentation, 1, "(<a:blip [^>]*)/>", "$1><a:grayscl/></a:blip>");

        OfficeShapeFill saved = Shape(presentation, 0).Fill!;
        Assert.Equal(OfficeShapeFillKind.Picture, saved.Kind);
        Shape(presentation, 0).Fill = OfficeShapeFill.None;
        Assert.DoesNotContain("blip", Xml(presentation, 1));
        Shape(presentation, 0).Fill = saved;
        Assert.Contains("<a:grayscl", Xml(presentation, 1));
        string id = System.Text.RegularExpressions.Regex.Match(Xml(presentation, 1), "r:embed=\"([^\"]+)\"").Groups[1].Value;
        PowerPointPackageRelationship image = presentation.GetPackagePart("/ppt/slides/slide1.xml")!.Relationships.Single(relationship => relationship.Id == id);
        Assert.Equal(png, presentation.GetPackagePart(image.TargetPartName!)!.ReadBytes());
        // Another presentation gets the picture without the effect it can't describe.
        elsewhere.Fill = saved;
        Assert.DoesNotContain("<a:grayscl", other.GetPackagePart("/ppt/slides/slide1.xml")!.ReadXml());
        Assert.Contains("blip", other.GetPackagePart("/ppt/slides/slide1.xml")!.ReadXml());
    }

    // Values the model reads must be the values the markup holds, and markup it can't hold stays when a fill is assigned back.
    [Fact]
    public void Fills_read_percent_values_and_keep_colour_transforms_rotation_and_extensions_they_cant_model() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle).Fill = OfficeShapeFill.Solid(OfficeColor.Parse("FF0000"));
        presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle).Fill =
            OfficeShapeFill.LinearGradient(0D, OfficeColor.Parse("112233"), OfficeColor.Parse("FFFFFF"));
        presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle).Fill =
            OfficeShapeFill.Picture(PdfPngTestImages.CreateRgbPng(255, 0, 0), opacity: 0.5D);

        // An absolute luminance makes the red black; the colour can't be modelled, so the fill is kept as written.
        Edit(presentation, 1, "<a:srgbClr val=\"FF0000\"\\s*/>", "<a:srgbClr val=\"FF0000\"><a:lum val=\"0\"/></a:srgbClr>");
        Assert.Equal("FF0000", Shape(presentation, 0).Fill!.Color.ToRgbHex());
        Shape(presentation, 0).Fill = Shape(presentation, 0).Fill;
        Assert.Contains("<a:lum val=\"0\"", Xml(presentation, 1));

        Edit(presentation, 2, "pos=\"100000\"", "pos=\"100%\"");
        Assert.Equal(1D, Shape(presentation, 1).Fill!.GradientStops[1].Offset);

        Edit(presentation, 3, "amt=\"50000\"", "amt=\"50%\"");
        Edit(presentation, 3, " rotWithShape=\"(1|true)\"", " rotWithShape=\"0\"");
        OfficeShapeFill picture = Shape(presentation, 2).Fill!;
        Assert.Equal(0.5D, picture.Opacity!.Value, 3);
        Shape(presentation, 2).Fill = OfficeShapeFill.Picture(picture.ImageBytes!, picture.ImageContentType, picture.Tile, opacity: 0.75D);
        Assert.Matches("rotWithShape=\"(0|false)\"", Xml(presentation, 3));

        // The resolution its tiles are sized by stays too; two transparencies compose, which one value can't hold.
        Edit(presentation, 3, "<a:blipFill ", "<a:blipFill dpi=\"150\" ");
        Shape(presentation, 2).Fill = Shape(presentation, 2).Fill;
        Assert.Contains("dpi=\"150\"", Xml(presentation, 3));
        Edit(presentation, 3, "(<a:alphaModFix [^>]*/>)", "$1$1");
        Assert.Null(Shape(presentation, 2).Fill!.Opacity);
        Edit(presentation, 3, "(<a:alphaModFix [^>]*/>)\\1", "$1");

        // A picture with an extension, such as its SVG version, keeps it.
        Edit(presentation, 3, "</a:blip>", "<a:extLst><a:ext uri=\"{96DAC541-7B7A-43D3-8B79-37D633B846F1}\"/></a:extLst></a:blip>");
        Assert.Equal(OfficeShapeFillKind.Picture, Shape(presentation, 2).Fill!.Kind);
        Shape(presentation, 2).Fill = Shape(presentation, 2).Fill;
        Assert.Contains("96DAC541", Xml(presentation, 3));
    }

    private static PowerPointAutoShape Shape(PowerPointDocument presentation, int slide) =>
        presentation.Slides[slide].Shapes.OfType<PowerPointAutoShape>().Single();

    private static string Xml(PowerPointDocument presentation, int slide) =>
        presentation.GetPackagePart("/ppt/slides/slide" + slide + ".xml")!.ReadXml();

    private static void Edit(PowerPointDocument presentation, int slide, string pattern, string replacement) {
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide" + slide + ".xml")!;
        string xml = part.ReadXml();
        string edited = System.Text.RegularExpressions.Regex.Replace(xml, pattern, replacement);
        Assert.NotEqual(xml, edited);
        part.ReplaceXml(edited);
    }

    [Fact]
    public void A_slide_footer_leaves_the_layout_settings_for_later_slides_and_read_only_decks_refuse_edits() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.ApplyHeaderFooter(new PowerPointHeaderFooter());
            PowerPointSlide slide = presentation.AddSlide();
            // The layout has no footer placeholder yet, so the slide's footer adds one there.
            PowerPointPackagePart layout = presentation.GetPackagePart(slide.Layout!.PartRef.Name)!;
            layout.ReplaceXml(System.Text.RegularExpressions.Regex.Replace(layout.ReadXml(),
                "<p:sp>(?:(?!</p:sp>).)*?type=\"ftr\".*?</p:sp>", "", System.Text.RegularExpressions.RegexOptions.Singleline));
            slide.HeaderFooter = new PowerPointHeaderFooter { ShowFooter = true, FooterText = "Only here" };
            Assert.True(slide.HeaderFooter.ShowFooter);
            Assert.False(presentation.AddSlide().HeaderFooter.ShowFooter);

            // Shapes in compatibility branches are saved too, so the placeholder takes an id after theirs.
            PowerPointSlide branched = presentation.AddSlide();
            PowerPointPackagePart part = presentation.GetPackagePart(branched.PartRef.Name)!;
            part.ReplaceXml(part.ReadXml().Replace("</p:spTree>",
                "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"p14\">"
                + "<p:sp><p:nvSpPr><p:cNvPr id=\"40\" name=\"Branch\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></mc:Choice></mc:AlternateContent></p:spTree>"));
            presentation.Slides[2].HeaderFooter = new PowerPointHeaderFooter { ShowSlideNumber = true };
            Assert.Contains("id=\"41\"", part.ReadXml());
            presentation.Save();
        }

        stream.Position = 0;
        using PowerPointDocument readOnly = PowerPointDocument.Load(stream, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        Assert.Throws<InvalidOperationException>(() => readOnly.Slides[0].HeaderFooter = new PowerPointHeaderFooter());
        Assert.Throws<InvalidOperationException>(() => readOnly.ApplyHeaderFooter(new PowerPointHeaderFooter()));
        Assert.Throws<InvalidOperationException>(() => readOnly.NotesHeaderFooter = new PowerPointHeaderFooter());
        Assert.True(readOnly.Slides[0].HeaderFooter.ShowFooter);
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
            // Setting it again rewrites the placeholders added the first time.
            presentation.Slides[0].HeaderFooter = presentation.Slides[0].HeaderFooter;
            presentation.AddSlide();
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
            // A slide added afterwards takes the presentation's settings, as in PowerPoint.
            PowerPointHeaderFooter added = reopened.Slides[2].HeaderFooter;
            Assert.True(added.ShowFooter);
            Assert.Equal("Quarterly review", added.FooterText);
            Assert.Equal("December 2026", added.DateText);
            Assert.True(added.ShowSlideNumber);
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
    public void Footer_placeholders_join_the_slide_shapes_and_keep_drawing_ids_unique() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox first = slide.AddTextBox("First");
            slide.HeaderFooter = new PowerPointHeaderFooter { ShowFooter = true, FooterText = "Footer", ShowSlideNumber = true };
            Assert.Contains(slide.TextBoxes, box => box.PlaceholderType == PowerPointPlaceholderType.Footer);
            Assert.Contains(slide.TextBoxes, box => ReferenceEquals(box, first));
            slide.AddTextBox("Second");
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        uint[] ids = oracle.PresentationPart!.SlideParts.Single().Slide.Descendants<P.NonVisualDrawingProperties>().Select(properties => properties.Id!.Value).ToArray();
        Assert.Equal(ids.Length, ids.Distinct().Count());
    }

    [Fact]
    public void Header_footer_settings_reach_slides_added_on_layouts_no_slide_used_before() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.ApplyHeaderFooter(new PowerPointHeaderFooter { ShowFooter = true, FooterText = "Footer", ShowDate = true, DateText = "Fixed" });
        // Clearing the fixed date brings back the automatic one for slides added later.
        presentation.ApplyHeaderFooter(new PowerPointHeaderFooter { ShowFooter = true, FooterText = "Footer", ShowDate = true });
        int lastLayout = presentation.SlideMasters[0].Layouts.Count - 1;

        PowerPointHeaderFooter added = presentation.AddSlide(0, lastLayout).HeaderFooter;
        Assert.True(added.ShowFooter);
        Assert.Equal("Footer", added.FooterText);
        Assert.True(added.ShowDate);
        Assert.Null(added.DateText);
    }

    // A layout's compatibility branches are saved too, so its new footer placeholder takes an id after theirs.
    [Fact]
    public void A_layout_footer_placeholder_takes_a_free_id_and_index() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointPackagePart layout = presentation.GetPackagePart(slide.Layout!.PartRef.Name)!;
        string xml = System.Text.RegularExpressions.Regex.Replace(layout.ReadXml(),
            "<p:sp>(?:(?!</p:sp>).)*?type=\"ftr\".*?</p:sp>", "", System.Text.RegularExpressions.RegexOptions.Singleline);
        // Another placeholder already holds the footer's usual index, 10.
        xml = new System.Text.RegularExpressions.Regex("(<p:ph [^>]*)idx=\"\\d+\"").Replace(xml, "$1idx=\"10\"", 1);
        layout.ReplaceXml(xml.Replace("</p:spTree>",
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"p14\">"
            + "<p:sp><p:nvSpPr><p:cNvPr id=\"90\" name=\"Branch\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></mc:Choice></mc:AlternateContent></p:spTree>"));

        presentation.ApplyHeaderFooter(new PowerPointHeaderFooter { ShowFooter = true, FooterText = "Footer" });
        Assert.Matches("<p:cNvPr id=\"91\" name=\"Footer", layout.ReadXml());
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(layout.ReadXml(), "idx=\"10\""));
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
