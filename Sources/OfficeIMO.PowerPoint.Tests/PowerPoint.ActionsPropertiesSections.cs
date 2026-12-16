using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointActionsPropertiesSectionsTests {
    private static void EditEntry(MemoryStream stream, string name, Func<string, string> edit) {
        using var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true);
        System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry(name)!;
        string xml;
        using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
        string edited = edit(xml);
        Assert.NotEqual(xml, edited);
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(name).Open());
        writer.Write(edited);
    }

    [Fact]
    public void Click_and_hover_actions_round_trip_and_clean_up_relationships() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide first = presentation.AddSlide();
            PowerPointSlide second = presentation.AddSlide();
            PowerPointAutoShape next = first.AddShape(OfficePresetShapeType.Rectangle);
            next.ClickAction = PowerPointAction.NextSlide();
            next.HoverAction = PowerPointAction.EndShow();
            PowerPointAutoShape program = first.AddShape(OfficePresetShapeType.Rectangle);
            program.ClickAction = PowerPointAction.RunProgram(@"C:\Tools\report.exe");
            PowerPointAction macro = PowerPointAction.RunMacro("Module1.ShowTotals");
            macro.Tooltip = "Totals";
            program.HoverAction = macro;
            PowerPointAutoShape jump = first.AddShape(OfficePresetShapeType.Rectangle);
            jump.ClickAction = PowerPointAction.GoToSlide(second);
            jump.HoverAction = PowerPointAction.LastSlide();
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointAutoShape[] shapes = reopened.Slides[0].Shapes.OfType<PowerPointAutoShape>().ToArray();
            Assert.Equal(PowerPointActionKind.NextSlide, shapes[0].ClickAction!.Kind);
            Assert.Equal(PowerPointActionKind.EndShow, shapes[0].HoverAction!.Kind);
            Assert.Equal(PowerPointActionKind.RunProgram, shapes[1].ClickAction!.Kind);
            Assert.Equal(@"C:\Tools\report.exe", shapes[1].ClickAction!.Target);
            PowerPointAction macro = shapes[1].HoverAction!;
            Assert.Equal(PowerPointActionKind.RunMacro, macro.Kind);
            Assert.Equal("Module1.ShowTotals", macro.Target);
            Assert.Equal("Totals", macro.Tooltip);
            Assert.Equal(PowerPointActionKind.Slide, shapes[2].ClickAction!.Kind);
            Assert.Equal("#slide-2", shapes[2].ClickAction!.Target);
            Assert.Equal(PowerPointActionKind.LastSlide, shapes[2].HoverAction!.Kind);

            // Replacing the program action drops its relationship; clearing a hover action leaves the click one.
            shapes[1].ClickAction = PowerPointAction.PreviousSlide();
            shapes[0].HoverAction = null;
            Assert.Null(shapes[0].HoverAction);
            Assert.Equal(PowerPointActionKind.NextSlide, shapes[0].ClickAction!.Kind);
            reopened.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart slide = oracle.PresentationPart!.SlideParts.First(part => part.Slide.Descendants<A.HyperlinkOnClick>().Any());
        Assert.Empty(slide.HyperlinkRelationships);
        Assert.Contains(slide.Slide.Descendants<A.HyperlinkOnClick>(), link => link.Action == "ppaction://hlinkshowjump?jump=previousslide");
        Assert.Single(slide.Slide.Descendants<A.HyperlinkOnHover>(), link => link.Action == "ppaction://macro?name=Module1.ShowTotals");
    }

    [Fact]
    public void Actions_read_back_can_be_assigned_again_unchanged() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide first = presentation.AddSlide();
            presentation.AddSlide();
            PowerPointSlide third = presentation.AddSlide();
            PowerPointAutoShape jump = first.AddShape(OfficePresetShapeType.Rectangle);
            jump.ClickAction = PowerPointAction.GoToSlide(third);
            PowerPointAutoShape mail = first.AddShape(OfficePresetShapeType.Rectangle);
            mail.HoverAction = PowerPointAction.OpenHyperlink(new Uri("https://example.com/"));
            PowerPointAutoShape chime = first.AddShape(OfficePresetShapeType.Rectangle).ClickStopsSound();
            presentation.Save();
        }

        // A target the runtime can't parse, and an interaction that only stops sounds.
        EditEntry(stream, "ppt/slides/_rels/slide1.xml.rels", xml => xml.Replace("Target=\"https://example.com/\"", "Target=\"mailto:one@\""));

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointSlide first = reopened.Slides[0];
            PowerPointShape[] shapes = first.Shapes.ToArray();
            PowerPointAction jump = shapes[0].ClickAction!;
            reopened.MoveSlide(2, 1);
            jump.Tooltip = "Third";
            shapes[0].ClickAction = jump;
            Assert.Equal("#slide-2", shapes[0].ClickAction!.Target);

            PowerPointAction mail = shapes[1].HoverAction!;
            Assert.Equal("mailto:one@", mail.Target);
            shapes[1].HoverAction = mail;
            Assert.Equal("mailto:one@", shapes[1].HoverAction!.Target);

            PowerPointAction chime = shapes[2].ClickAction!;
            Assert.Null(chime.Target);
            chime.Tooltip = "Quiet";
            shapes[2].ClickAction = chime;
            Assert.Equal(true, shapes[2].ClickAction!.StopPreviousSound);
            reopened.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument saved = PowerPointDocument.Load(stream)) {
            PowerPointShape[] shapes = saved.Slides[0].Shapes.ToArray();
            Assert.Equal("#slide-2", shapes[0].ClickAction!.Target);
            Assert.Equal("Third", shapes[0].ClickAction!.Tooltip);
            Assert.Equal("Quiet", shapes[2].ClickAction!.Tooltip);
        }
        Assert.Contains("Target=\"mailto:one@\"", ReadEntry(stream, "ppt/slides/_rels/slide1.xml.rels"));
    }

    private static string ReadEntry(MemoryStream stream, string name) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(stream.ToArray()), System.IO.Compression.ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry(name)!.Open());
        return reader.ReadToEnd();
    }

    [Fact]
    public void Custom_properties_keep_their_types_and_can_be_removed() {
        var stamp = new DateTime(2026, 12, 8, 10, 30, 0, 123, DateTimeKind.Utc);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            presentation.CustomProperties.Set("Client", new OfficeCustomProperty("Contoso"));
            presentation.CustomProperties.Set("Revision", new OfficeCustomProperty(3));
            presentation.CustomProperties.Set("Budget", new OfficeCustomProperty(1250.5D));
            presentation.CustomProperties.Set("Approved", new OfficeCustomProperty(true));
            presentation.CustomProperties.Set("Reviewed", new OfficeCustomProperty(stamp));
            presentation.CustomProperties.Set("Draft", new OfficeCustomProperty("yes"));
            // Property text spells a character as _xHHHH_, so text that contains such a token itself is escaped.
            presentation.CustomProperties.Set("Code", new OfficeCustomProperty("keep _x0041_"));
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            OfficeCustomPropertyCollection properties = reopened.CustomProperties;
            Assert.Equal(7, properties.Count);
            Assert.Equal("keep _x0041_", properties["Code"].Value);
            Assert.Equal("Contoso", properties["client"].Value);
            Assert.Equal(3, properties["Revision"].Value);
            Assert.Equal(1250.5D, properties["Budget"].Value);
            Assert.Equal(true, properties["Approved"].Value);
            Assert.Equal(stamp, properties["Reviewed"].Value);
            Assert.True(properties.Remove("Draft"));
            Assert.False(properties.ContainsKey("Draft"));
            properties.Set("Revision", new OfficeCustomProperty(4));
            reopened.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Properties custom = oracle.CustomFilePropertiesPart!.Properties;
        Assert.Equal(6, custom.Elements<CustomDocumentProperty>().Count());
        Assert.Equal("keep _x005F_x0041_", custom.Elements<CustomDocumentProperty>().Single(property => property.Name == "Code").VTLPWSTR!.Text);
        CustomDocumentProperty revision = custom.Elements<CustomDocumentProperty>().Single(property => property.Name == "Revision");
        Assert.Equal("4", revision.VTInt32!.Text);
        Assert.Equal(custom.Elements<CustomDocumentProperty>().Count(), custom.Elements<CustomDocumentProperty>().Select(p => p.PropertyId!.Value).Distinct().Count());
    }

    [Fact]
    public void Custom_properties_refuse_text_xml_cannot_hold_and_keep_the_slides_already_read() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle);

        presentation.CustomProperties.Set("Client", new OfficeCustomProperty("A & B"));
        Assert.Same(slide, presentation.Slides[0]);
        Assert.Equal(0, slide.Index);
        presentation.Slides[0].AddRotationAnimation(shape, 90);

        Assert.Throws<ArgumentException>(() => presentation.CustomProperties.Set("Client", new OfficeCustomProperty("bad\u0000value")));
        Assert.Throws<ArgumentException>(() => presentation.CustomProperties.Set("bad\u0000name", new OfficeCustomProperty("value")));
        Assert.Equal("A & B", presentation.CustomProperties["Client"].Value);
        presentation.Save();
    }

    [Fact]
    public void A_custom_properties_relationship_to_a_missing_part_gets_that_part() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            presentation.Save();
        }
        EditEntry(stream, "_rels/.rels", xml => xml.Replace("</Relationships>",
            "<Relationship Id=\"rMissing\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/missing.xml\"/></Relationships>"));

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            Assert.Empty(reopened.CustomProperties);
            reopened.CustomProperties.Set("Client", new OfficeCustomProperty("Contoso"));
            reopened.CustomProperties.Set("Revision", new OfficeCustomProperty(2));
            Assert.Equal(2, reopened.CustomProperties.Count);
            reopened.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            Assert.Equal("Contoso", reopened.CustomProperties["Client"].Value);
        }
    }

    [Fact]
    public void Text_columns_set_count_and_spacing() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointTextBox box = presentation.AddSlide().AddTextBox("Columns");
            box.TextColumnCount = 3;
            // Column spacing has no upper bound short of the attribute's range: 24 inches is valid on a wide slide.
            box.TextColumnSpacing = OfficeLength.Emus(21945600);
            Assert.Equal(21945600L, box.TextColumnSpacing!.Value.ToEmus());
            box.TextColumnSpacing = OfficeLength.Points(18);
            Assert.Throws<ArgumentOutOfRangeException>(() => box.TextColumnCount = 17);
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointTextBox box = reopened.Slides[0].TextBoxes.Single();
            Assert.Equal(3, box.TextColumnCount);
            Assert.Equal(18D, box.TextColumnSpacing!.Value.ToPoints(), 3);
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        A.BodyProperties body = oracle.PresentationPart!.SlideParts.Single().Slide.Descendants<A.BodyProperties>().First();
        Assert.Equal(3, body.ColumnCount!.Value);
        Assert.Equal(228600, body.ColumnSpacing!.Value);
    }

    [Fact]
    public void Sections_move_with_their_slides_and_remove_by_merging_or_deleting() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            for (int index = 0; index < 5; index++) presentation.AddSlide().AddTextBox("S" + index);
            presentation.AddSection("Intro", 0);
            presentation.AddSection("Body", 2);
            presentation.AddSection("End", 4);

            Assert.True(presentation.MoveSection("End", 0));
            Assert.Equal(new[] { "S4", "S0", "S1", "S2", "S3" }, presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
            Assert.Equal(new[] { "End", "Intro", "Body" }, presentation.GetSections().Select(section => section.Name));

            Assert.True(presentation.RemoveSection("intro"));
            PowerPointSectionInfo end = presentation.GetSections().First();
            Assert.Equal(new[] { 0, 1, 2 }, end.SlideIndices);

            Assert.True(presentation.RemoveSection("Body", removeSlides: true));
            Assert.Equal(new[] { "S4", "S0", "S1" }, presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
            Assert.False(presentation.MoveSection("Missing", 0));
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Assert.Equal(3, oracle.PresentationPart!.SlideParts.Count());
        Assert.Equal(3, oracle.PresentationPart.Presentation.SlideIdList!.Elements<P.SlideId>().Count());
    }

    // A section whose only entry names no slide would be dropped rather than moved, so the move is refused before the
    // section list changes; a move keeps comments between the slide entries.
    [Fact]
    public void Moving_a_section_keeps_slide_list_markup_and_refuses_a_section_with_no_slides() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        for (int index = 0; index < 3; index++) presentation.AddSlide().AddTextBox("S" + index);
        presentation.AddSection("First", 0);
        presentation.AddSection("Drafts", 1);
        presentation.AddSection("Last", 2);
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/presentation.xml")!;
        string xml = part.ReadXml();
        string drafts = System.Text.RegularExpressions.Regex.Match(xml, "<(\\w+:)?section [^>]*name=\"Drafts\".*?</\\1section>").Value;
        string stale = System.Text.RegularExpressions.Regex.Replace(drafts, "(<(\\w+:)?sldId [^>]*id=\")\\d+", "${1}999");
        string slideEntry = System.Text.RegularExpressions.Regex.Matches(xml, "<p:sldId [^>]*/>")[1].Value;
        part.ReplaceXml(xml.Replace(drafts, stale).Replace(slideEntry, "<!--second slide-->" + slideEntry));

        Assert.Throws<ArgumentException>(() => presentation.MoveSection("Drafts", 0));
        Assert.Contains("name=\"Drafts\"", part.ReadXml());

        // Moving another section first gives the unsectioned slide to the last section that has slides.
        Assert.True(presentation.MoveSection("Last", 0));
        Assert.Equal(new[] { "S2", "S1", "S0" }, presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
        Assert.Contains("<!--second slide-->", part.ReadXml());
    }

    // A slide listed twice in a section is removed once, leaving the next slide, which another section holds, in place.
    [Fact]
    public void Removing_a_section_that_lists_a_slide_twice_removes_only_its_own_slides() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        for (int index = 0; index < 3; index++) presentation.AddSlide().AddTextBox("S" + index);
        presentation.AddSection("First", 0);
        presentation.AddSection("Second", 1);
        presentation.AddSection("Third", 2);
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/presentation.xml")!;
        string xml = part.ReadXml();
        string second = System.Text.RegularExpressions.Regex.Match(xml, "<(\\w+:)?section [^>]*name=\"Second\".*?</\\1section>").Value;
        string entry = System.Text.RegularExpressions.Regex.Match(second, "<(\\w+:)?sldId [^>]*/>").Value;
        part.ReplaceXml(xml.Replace(second, second.Replace(entry, entry + entry)));

        Assert.True(presentation.RemoveSection("Second", removeSlides: true));
        Assert.Equal(new[] { "S0", "S2" }, presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
    }

    // Removing both slides empties a custom show whose id can't be read, though removing either one alone wouldn't:
    // the section's slides are checked together, so none is removed.
    [Fact]
    public void Removing_a_section_checks_its_slides_together_before_removing_any() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        for (int index = 0; index < 3; index++) presentation.AddSlide().AddTextBox("S" + index);
        presentation.AddSection("Keep", 0);
        presentation.AddSection("Drop", 1);
        presentation.AddCustomShow("Show", new[] { presentation.Slides[1], presentation.Slides[2] });
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/presentation.xml")!;
        string xml = part.ReadXml();
        string edited = System.Text.RegularExpressions.Regex.Replace(xml, "(<p:custShow [^>]*id=\")\\d+\"", "${1}x\"");
        Assert.NotEqual(xml, edited);
        part.ReplaceXml(edited);

        Assert.Throws<InvalidDataException>(() => presentation.RemoveSection("Drop", removeSlides: true));
        Assert.Equal(new[] { "S0", "S1", "S2" }, presentation.Slides.Select(slide => slide.TextBoxes.Single().Text));
    }
}
