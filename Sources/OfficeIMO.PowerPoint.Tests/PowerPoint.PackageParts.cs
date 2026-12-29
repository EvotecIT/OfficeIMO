using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointPackagePartTests {
    private const string CustomXmlRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";

    [Fact]
    public void Lists_parts_and_package_relationships_without_infrastructure_parts() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.AddSlide();

        IReadOnlyList<PowerPointPackagePart> parts = presentation.PackageParts;
        Assert.Contains(parts, part => part.Name == "/ppt/presentation.xml" && part.IsXml);
        Assert.DoesNotContain(parts, part => part.Name.EndsWith(".rels", StringComparison.Ordinal) || part.Name == "/[Content_Types].xml");
        PowerPointPackageRelationship main = Assert.Single(presentation.PackageRelationships, relationship => relationship.TargetPartName == "/ppt/presentation.xml");
        Assert.False(main.IsExternal);
        Assert.Null(presentation.GetPackagePart("/ppt/missing.xml"));
        Assert.Null(presentation.GetPackagePart("/_rels/.rels"));
    }

    [Fact]
    public void Replacing_slide_xml_changes_what_the_model_reads_and_saves() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide().AddTextBox("Before");
            presentation.Save();
            PowerPointPackagePart slidePart = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
            string xml = slidePart.ReadXml();
            Assert.Contains(">Before<", xml);

            slidePart.ReplaceXml(xml.Replace(">Before<", ">After<"));

            Assert.Equal("After", presentation.Slides[0].TextBoxes.Single().Text);
            Assert.Throws<ArgumentException>(() => slidePart.ReplaceXml("<p:sld"));
            presentation.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart slide = oracle.PresentationPart!.SlideParts.Single();
        Assert.Contains("After", slide.Slide.InnerText);
    }

    [Fact]
    public void Added_part_with_relationship_and_replaced_bytes_survive_save_and_reload() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            PowerPointPackagePart presentationPart = presentation.GetPackagePart("/ppt/presentation.xml")!;
            Assert.Throws<ArgumentException>(() => presentation.AddPackagePart("/customXml/item9.xml", "application/xml",
                Encoding.UTF8.GetBytes("<broken"), CustomXmlRelationship, presentationPart));

            PowerPointPackagePart added = presentation.AddPackagePart("/customXml/item9.xml", "application/xml",
                Encoding.UTF8.GetBytes("<data><value>1</value></data>"), CustomXmlRelationship, presentationPart);
            Assert.Throws<InvalidOperationException>(() => presentation.AddPackagePart("/customXml/item9.xml", "application/xml",
                Encoding.UTF8.GetBytes("<data/>"), CustomXmlRelationship, presentationPart));
            added.ReplaceXml("<data><value>2</value></data>");
            PowerPointPackagePart binary = presentation.AddPackagePart("/ppt/embeddings/blob.bin", "application/octet-stream",
                new byte[] { 1, 2, 3 }, "http://example.com/relationships/blob");
            binary.ReplaceBytes(new byte[] { 4, 5 });
            string external = presentationPart.AddExternalRelationship(new Uri("https://example.com/"), "http://example.com/relationships/link");
            Assert.True(presentationPart.RemoveRelationship(external));
            Assert.False(presentationPart.RemoveRelationship(external));
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointPackagePart presentationPart = reopened.GetPackagePart("/ppt/presentation.xml")!;
            PowerPointPackageRelationship link = Assert.Single(presentationPart.Relationships, relationship => relationship.Type == CustomXmlRelationship);
            Assert.Equal("/customXml/item9.xml", link.TargetPartName);
            Assert.Contains("<value>2</value>", reopened.GetPackagePart("/customXml/item9.xml")!.ReadXml());
            Assert.Equal(new byte[] { 4, 5 }, reopened.GetPackagePart("/ppt/embeddings/blob.bin")!.ToBytes());
            Assert.Contains(reopened.PackageRelationships, relationship => relationship.TargetPartName == "/ppt/embeddings/blob.bin");
            Assert.DoesNotContain(presentationPart.Relationships, relationship => relationship.IsExternal);
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Assert.Single(oracle.PresentationPart!.Parts, pair => pair.OpenXmlPart.Uri.OriginalString == "/customXml/item9.xml");
    }

    [Fact]
    public void Replaced_bytes_are_copied_and_xml_reads_in_its_declared_encoding() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.AddSlide();
        PowerPointPackagePart part = presentation.AddPackagePart("/customXml/item9.xml", "application/xml",
            Encoding.UTF8.GetBytes("<data/>"), CustomXmlRelationship, presentation.GetPackagePart("/ppt/presentation.xml"));

        byte[] content = Encoding.UTF8.GetBytes("<data>one</data>");
        part.ReplaceBytes(content);
        content[6] = (byte)'<';
        Assert.Equal("<data>one</data>", part.ReadXml());

        // UTF-16 without a byte order mark, named only by the declaration.
        part.ReplaceBytes(new UnicodeEncoding(bigEndian: false, byteOrderMark: false).GetBytes("<?xml version=\"1.0\" encoding=\"utf-16\"?><data>é</data>"));
        Assert.EndsWith("<data>é</data>", part.ReadXml());
    }

    [Fact]
    public void Raw_part_names_and_declarations_stay_consistent_with_the_package() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.AddSlide();
        Assert.Null(presentation.GetPackagePart("/%5Frels/.rels"));
        Assert.Throws<ArgumentException>(() => presentation.AddPackagePart("/customXml/item#1.xml", "application/xml",
            Encoding.UTF8.GetBytes("<data/>"), CustomXmlRelationship));

        PowerPointPackagePart part = presentation.AddPackagePart("/customXml/item9.xml", "application/xml",
            Encoding.GetEncoding("ISO-8859-1").GetBytes("<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?><data>é</data>"), CustomXmlRelationship);
        string xml = part.ReadXml();
        Assert.EndsWith("<data>é</data>", xml);
        part.ReplaceXml(xml);
        Assert.EndsWith("<data>é</data>", part.ReadXml());
        Assert.Contains("encoding=\"UTF-8\"", part.ReadXml());
    }

    [Fact]
    public void Raw_xml_reads_respect_the_character_limit_of_the_load_settings() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            presentation.AddPackagePart("/customXml/item9.xml", "application/xml",
                Encoding.UTF8.GetBytes("<data>" + new string('x', 5000) + "</data>"), CustomXmlRelationship);
            presentation.Save();
        }

        stream.Position = 0;
        using PowerPointDocument limited = PowerPointDocument.Load(stream, new PowerPointLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 4096 }
        });
        Assert.Throws<InvalidDataException>(() => limited.GetPackagePart("/customXml/item9.xml")!.ReadXml());
    }

    [Fact]
    public void Slides_with_more_than_ten_thousand_shapes_and_sixteen_million_characters_load_unless_the_source_is_untrusted() {
        const int count = 10_050;
        string text = new string('x', 1700);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("first");
            PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
            string xml = part.ReadXml();
            int start = xml.IndexOf("<p:sp>", StringComparison.Ordinal), end = xml.IndexOf("</p:sp>", StringComparison.Ordinal) + "</p:sp>".Length;
            string shape = xml.Substring(start, end - start).Replace("first", text);
            var all = new StringBuilder(xml.Substring(0, start), xml.Length + shape.Length * count);
            for (int index = 0; index < count; index++) all.Append(shape);
            part.ReplaceXml(all.Append(xml, end, xml.Length - end).ToString());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument loaded = PowerPointDocument.Load(stream)) Assert.Equal(count, loaded.Slides[0].Shapes.Count);
        stream.Position = 0;
        var limit = Assert.Throws<System.Xml.XmlException>(() => {
            using PowerPointDocument untrusted = PowerPointDocument.Load(stream, PowerPointLoadOptions.UntrustedDefaults);
            _ = untrusted.Slides[0].Shapes.Count;
        });
        Assert.Contains("MaxCharactersInDocument", limit.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void The_character_limit_of_a_load_applies_to_the_text_of_smartart() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, new[] { "Plan", new string('x', 300_000) });
            presentation.Save();
        }

        stream.Position = 0;
        using PowerPointDocument limited = PowerPointDocument.Load(stream, new PowerPointLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 200_000 }
        });
        PowerPointSmartArt smartArt = Assert.IsType<PowerPointSmartArt>(Assert.Single(limited.Slides[0].Shapes));
        Assert.Contains("MaxCharactersInDocument", Assert.Throws<System.Xml.XmlException>(() => smartArt.GetNodeTexts()).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void An_image_added_after_its_part_was_replaced_gets_its_own_content() {
        byte[] red = PdfPngTestImages.CreateRgbPng(255, 0, 0), blue = PdfPngTestImages.CreateRgbPng(0, 0, 255);
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddShape(OfficePresetShapeType.Rectangle).Fill = OfficeShapeFill.Picture(red, "image/png");
        PowerPointPackagePart image = Assert.Single(presentation.PackageParts, part => part.ContentType == "image/png");
        image.ReplaceBytes(blue);

        PowerPointAutoShape second = presentation.Slides[0].AddShape(OfficePresetShapeType.Ellipse);
        second.Fill = OfficeShapeFill.Picture(red, "image/png");
        Assert.Equal(red, second.Fill!.ImageBytes);
    }

    // Adding a part and its relationship changes no slide content, so slides and shapes a caller holds keep working.
    // Raw reads return what a save writes: the compatibility branches a load projected for the model, and the slide count
    // of a presentation part replaced after a slide was added.
    [Fact]
    public void Raw_reads_and_saved_properties_follow_the_content_a_save_writes() {
        using PowerPointDocument source = PowerPointDocument.Create();
        source.AddSlide().Transition = PowerPointSlideTransition.Morph;
        using (PowerPointDocument projected = PowerPointDocument.Load(new MemoryStream(source.ToBytes()), new PowerPointLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2013
            }
        })) {
            Assert.Equal(PowerPointSlideTransition.Fade, projected.Slides[0].Transition);
            Assert.Contains("AlternateContent", projected.GetPackagePart("/ppt/slides/slide1.xml")!.ReadXml());
        }

        using var stream = new MemoryStream();
        byte[] saved = source.ToBytes();
        stream.Write(saved, 0, saved.Length);
        stream.Position = 0;
        using (PowerPointDocument presentation = PowerPointDocument.Load(stream)) {
            presentation.AddSlide();
            PowerPointPackagePart part = presentation.GetPackagePart("/ppt/presentation.xml")!;
            part.ReplaceXml(part.ReadXml());
            presentation.Save();
        }
        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        Assert.Equal(2, oracle.PresentationPart!.SlideParts.Count());
        Assert.Equal("2", oracle.ExtendedFilePropertiesPart!.Properties.Slides!.Text);
    }

    [Fact]
    public void Slides_held_by_a_caller_keep_working_after_a_part_is_added() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.AddSlide();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle);
        presentation.AddPackagePart("/customXml/item9.xml", "application/xml", System.Text.Encoding.UTF8.GetBytes("<data/>"),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml");
        Assert.Equal(1, slide.Index);
        Assert.Same(slide, presentation.Slides[1]);
        Assert.Contains(shape, presentation.Slides[1].Shapes);
    }
}
