using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Tests.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointGeometryPasswordPosterTests {
    [Fact]
    public void Setting_one_adjustment_stores_the_others_with_their_defaults() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointAutoShape star = presentation.AddSlide().AddShape(OfficePresetShapeType.Star5);
        star.SetAdjustmentValue("adj", 30000);
        Assert.Equal(new[] { ("adj", 30000L), ("hf", 105146L), ("vf", 110557L) }, star.AdjustmentValues.Select(item => (item.Key, item.Value)));
        star.SetAdjustmentValue("vf", 50000);
        star.SetAdjustmentValue("adj", null);
        Assert.Equal(new[] { ("adj", 19098L), ("hf", 105146L), ("vf", 50000L) }, star.AdjustmentValues.Select(item => (item.Key, item.Value)));
        star.SetAdjustmentValue("vf", null);
        Assert.Empty(star.AdjustmentValues);
        // PowerPoint doesn't open a file whose shape has an adjustment of another shape.
        Assert.Throws<ArgumentException>(() => star.SetAdjustmentValue("adj1", 1));
    }

    [Fact]
    public void Custom_geometry_reads_back_and_preset_adjustments_round_trip() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape rounded = slide.AddShape(OfficePresetShapeType.RoundRectangle);
            Assert.Empty(rounded.AdjustmentValues);
            rounded.SetAdjustmentValue("adj", 30000);
            PowerPointAutoShape arrow = slide.AddShape(OfficePresetShapeType.Rectangle);
            arrow.CustomGeometry(OfficeShape.Path(200, 100,
                OfficePathCommand.MoveTo(0, 0), OfficePathCommand.LineTo(200, 50), OfficePathCommand.LineTo(0, 100), OfficePathCommand.Close()));
            Assert.Throws<InvalidOperationException>(() => arrow.SetAdjustmentValue("adj", 1));
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointAutoShape[] shapes = reopened.Slides[0].Shapes.OfType<PowerPointAutoShape>().ToArray();
            Assert.Equal(30000L, shapes[0].AdjustmentValues["adj"]);
            Assert.Null(shapes[0].CustomGeometry);
            OfficeShape geometry = shapes[1].CustomGeometry!;
            Assert.Null(shapes[1].ShapeType);
            Assert.Equal(new[] { OfficePathCommandKind.MoveTo, OfficePathCommandKind.LineTo, OfficePathCommandKind.LineTo, OfficePathCommandKind.Close },
                geometry.PathCommands.Select(command => command.Kind));
            // The tip sits at the right edge, half way down, whatever the stored coordinate space.
            Assert.Equal(geometry.Width, geometry.PathCommands[1].Point.X, 6);
            Assert.Equal(geometry.Height / 2D, geometry.PathCommands[1].Point.Y, 6);

            shapes[0].SetAdjustmentValue("adj", null);
            Assert.Empty(shapes[0].AdjustmentValues);
            reopened.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        A.PresetGeometry preset = oracle.PresentationPart!.SlideParts.Single().Slide.Descendants<A.PresetGeometry>().First();
        Assert.Empty(preset.AdjustValueList!.Elements<A.ShapeGuide>());
    }

    [Fact]
    public void Arcs_in_custom_geometry_read_as_curves_ending_where_powerpoint_ends_them() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointAutoShape shape = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        shape.CustomGeometry(OfficeShape.Path(100, 100, OfficePathCommand.MoveTo(0, 50), OfficePathCommand.LineTo(100, 50)));
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
        // A half circle of radius 50 from the left middle, over the top, to the right middle.
        string xml = part.ReadXml();
        string arc = System.Text.RegularExpressions.Regex.Replace(xml, "<a:lnTo>.*?</a:lnTo>",
            "<a:arcTo wR=\"50000\" hR=\"50000\" stAng=\"10800000\" swAng=\"10800000\"/>");
        Assert.NotEqual(xml, arc);
        part.ReplaceXml(arc);

        OfficeShape geometry = presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().CustomGeometry!;
        Assert.All(geometry.PathCommands.Skip(1), command => Assert.Equal(OfficePathCommandKind.CubicBezierTo, command.Kind));
        OfficePoint end = geometry.PathCommands.Last().Point;
        Assert.Equal(100000D, end.X, 3);
        Assert.Equal(50000D, end.Y, 3);
        Assert.Equal(OfficeFillRule.NonZero, geometry.FillRule);
    }

    // On an ellipse the arc angles are directions from the centre, not the ellipse's parametric angles.
    [Theory]
    [InlineData(-2700000, 27639.32, 72360.68, 1)]
    [InlineData(21600000, 0D, 50000D, 4)]
    public void Elliptical_arcs_end_in_the_direction_their_angles_give(int sweep, double x, double y, int segments) {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointAutoShape shape = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        shape.CustomGeometry(OfficeShape.Path(100, 100, OfficePathCommand.MoveTo(0, 50), OfficePathCommand.LineTo(100, 50)));
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
        part.ReplaceXml(System.Text.RegularExpressions.Regex.Replace(part.ReadXml(), "<a:lnTo>.*?</a:lnTo>",
            "<a:arcTo wR=\"50000\" hR=\"25000\" stAng=\"10800000\" swAng=\"" + sweep + "\"/>"));

        OfficeShape geometry = presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().CustomGeometry!;
        Assert.Equal(segments, geometry.PathCommands.Count - 1);
        OfficePoint end = geometry.PathCommands.Last().Point;
        Assert.Equal(x, end.X, 1);
        Assert.Equal(y, end.Y, 1);
    }

    [Fact]
    public void Even_odd_geometry_whose_hole_nonzero_would_fill_is_refused() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointAutoShape shape = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        // Two squares wound the same way: even-odd leaves a hole, nonzero fills it.
        OfficeShape ring = OfficeShape.Path(100, 100,
            OfficePathCommand.MoveTo(0, 0), OfficePathCommand.LineTo(100, 0), OfficePathCommand.LineTo(100, 100), OfficePathCommand.LineTo(0, 100), OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(25, 25), OfficePathCommand.LineTo(75, 25), OfficePathCommand.LineTo(75, 75), OfficePathCommand.LineTo(25, 75), OfficePathCommand.Close());
        Assert.Throws<NotSupportedException>(() => shape.CustomGeometry(ring));
        Assert.Null(shape.CustomGeometry);
        ring.FillRule = OfficeFillRule.NonZero;
        shape.CustomGeometry(ring);
        Assert.NotNull(shape.CustomGeometry);

        // A curved loop traced twice is empty under even-odd and filled under nonzero; a plain curved outline is the same under both.
        OfficePathCommand[] loop = {
            OfficePathCommand.CubicBezierTo(new OfficePoint(100, 0), new OfficePoint(100, 100), new OfficePoint(50, 100)),
            OfficePathCommand.CubicBezierTo(new OfficePoint(0, 100), new OfficePoint(0, 0), new OfficePoint(50, 0))
        };
        OfficeShape twice = OfficeShape.Path(100, 100, new[] { OfficePathCommand.MoveTo(50, 0) }.Concat(loop).Concat(loop).Append(OfficePathCommand.Close()).ToArray());
        Assert.Throws<NotSupportedException>(() => shape.CustomGeometry(twice));
        // Drawing on after a close starts a second contour from the first one's start: two overlapping triangles.
        OfficeShape reopened = OfficeShape.Path(100, 100,
            OfficePathCommand.MoveTo(0, 0), OfficePathCommand.LineTo(100, 0), OfficePathCommand.LineTo(100, 100), OfficePathCommand.Close(),
            OfficePathCommand.LineTo(50, 25), OfficePathCommand.LineTo(0, 100), OfficePathCommand.Close());
        Assert.Throws<NotSupportedException>(() => shape.CustomGeometry(reopened));
        shape.CustomGeometry(OfficeShape.Path(100, 100, new[] { OfficePathCommand.MoveTo(50, 0) }.Concat(loop).Append(OfficePathCommand.Close()).ToArray()));
        Assert.All(shape.CustomGeometry!.PathCommands.Skip(1).Take(2), command => Assert.Equal(OfficePathCommandKind.CubicBezierTo, command.Kind));
    }

    [Fact]
    public void Fluent_geometry_edits_are_saved_and_unholdable_outlines_are_refused() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointAutoShape shape = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        Assert.Throws<InvalidOperationException>(() => PowerPointAutoShapeFluent.CustomGeometry(shape, geometry => { }));
        shape.CustomGeometry(OfficeShape.Path(200, 100,
            OfficePathCommand.MoveTo(0, 0), OfficePathCommand.LineTo(200, 50), OfficePathCommand.LineTo(0, 100), OfficePathCommand.Close()));
        // Twice the coordinate space puts the tip half way across the shape.
        PowerPointAutoShapeFluent.CustomGeometry(shape, geometry => geometry.Width *= 2);
        OfficeShape edited = shape.CustomGeometry!;
        Assert.Equal(0.5D, edited.PathCommands[1].Point.X / edited.Width, 6);

        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
        string xml = part.ReadXml();
        string path = System.Text.RegularExpressions.Regex.Match(xml, "<a:path .*?</a:path>").Value;
        part.ReplaceXml(xml.Replace(path, path.Replace("<a:path ", "<a:path fill=\"none\" ")));
        Assert.Throws<NotSupportedException>(() => presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().CustomGeometry);
        // DrawingML fills each path on its own, which one path can't hold.
        part.ReplaceXml(xml.Replace(path, path + path));
        Assert.Throws<NotSupportedException>(() => presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().CustomGeometry);
    }

    [Fact]
    public void Password_to_modify_is_set_verified_and_removed() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            Assert.False(presentation.HasModifyPassword);
            presentation.ModifyPassword("Secret#1");
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            Assert.True(reopened.HasModifyPassword);
            Assert.True(reopened.VerifyModifyPassword("Secret#1"));
            Assert.False(reopened.VerifyModifyPassword("secret#1"));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        stream.Position = 0;
        using (PresentationDocument oracle = PresentationDocument.Open(stream, false)) {
            P.ModificationVerifier verifier = oracle.PresentationPart!.Presentation.ModificationVerifier!;
            Assert.Equal("SHA-512", verifier.AlgorithmName!.Value);
            Assert.Equal(100000U, verifier.SpinValue!.Value);
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            Assert.Throws<ArgumentException>(() => reopened.ModifyPassword(""));
            Assert.True(reopened.VerifyModifyPassword("Secret#1"));
            reopened.ModifyPassword(null);
            Assert.False(reopened.HasModifyPassword);
            Assert.False(reopened.VerifyModifyPassword("Secret#1"));
        }
    }

    [Fact]
    public void Password_to_modify_hashes_at_most_255_characters_without_a_byte_order_mark() {
        string longPassword = new string('x', 255);
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.AddSlide();
        presentation.ModifyPassword("\uFEFF" + longPassword + "tail");
        Assert.True(presentation.VerifyModifyPassword(longPassword));
        Assert.False(presentation.VerifyModifyPassword(new string('x', 254)));

        // A document asking for billions of iterations is refused instead of hashed.
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/presentation.xml")!;
        part.ReplaceXml(System.Text.RegularExpressions.Regex.Replace(part.ReadXml(), "spinValue=\"\\d+\"", "spinValue=\"2147483647\""));
        Assert.Throws<NotSupportedException>(() => presentation.VerifyModifyPassword(longPassword));
    }

    // Connection sites are in the shape's own coordinates, so a new outline keeps them for glued connectors.
    [Fact]
    public void A_new_freeform_outline_keeps_the_connection_sites() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointAutoShape shape = presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle);
        OfficeShape triangle = OfficeShape.Path(100, 100, OfficePathCommand.MoveTo(0, 100), OfficePathCommand.LineTo(50, 0), OfficePathCommand.LineTo(100, 100), OfficePathCommand.Close());
        triangle.FillRule = OfficeFillRule.NonZero;
        shape.CustomGeometry(triangle);
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
        string xml = part.ReadXml();
        string sites = xml.Replace("<a:pathLst>", "<a:cxnLst><a:cxn ang=\"0\"><a:pos x=\"0\" y=\"0\"/></a:cxn><a:cxn ang=\"0\"><a:pos x=\"9144\" y=\"9144\"/></a:cxn></a:cxnLst><a:pathLst>");
        Assert.NotEqual(xml, sites);
        part.ReplaceXml(sites);

        PowerPointAutoShape reread = presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single();
        Assert.Equal(2, reread.ConnectionSites.Count);
        reread.CustomGeometry(reread.CustomGeometry!);
        Assert.Equal(2, presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>().Single().ConnectionSites.Count);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    // PowerPoint's default verifier form: cryptAlgorithmSid, spinCount, saltData and hashData, hashed as the ISO form is.
    [Fact]
    public void Password_to_modify_in_the_legacy_verifier_form_is_verified() {
        byte[] salt = Enumerable.Range(1, 16).Select(value => (byte)value).ToArray();
        byte[] hash;
        using (var sha = System.Security.Cryptography.SHA512.Create()) {
            hash = sha.ComputeHash(salt.Concat(System.Text.Encoding.Unicode.GetBytes("Secret#1")).ToArray());
            for (int iteration = 0; iteration < 1000; iteration++) hash = sha.ComputeHash(hash.Concat(BitConverter.GetBytes(iteration)).ToArray());
        }
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.AddSlide();
        presentation.ModifyPassword("placeholder");
        PowerPointPackagePart part = presentation.GetPackagePart("/ppt/presentation.xml")!;
        part.ReplaceXml(System.Text.RegularExpressions.Regex.Replace(part.ReadXml(), "<p:modifyVerifier [^>]*/>",
            "<p:modifyVerifier cryptProviderType=\"rsaAES\" cryptAlgorithmClass=\"hash\" cryptAlgorithmType=\"typeAny\" cryptAlgorithmSid=\"14\" spinCount=\"1000\" saltData=\""
            + Convert.ToBase64String(salt) + "\" hashData=\"" + Convert.ToBase64String(hash) + "\"/>"));
        Assert.True(presentation.VerifyModifyPassword("Secret#1"));
        Assert.False(presentation.VerifyModifyPassword("Secret#2"));
        // CryptoAPI's id 3 is MD5, which older PowerPoint versions wrote.
        byte[] md5;
        using (var algorithm = System.Security.Cryptography.MD5.Create()) {
            md5 = algorithm.ComputeHash(salt.Concat(System.Text.Encoding.Unicode.GetBytes("Secret#1")).ToArray());
            for (int iteration = 0; iteration < 1000; iteration++) md5 = algorithm.ComputeHash(md5.Concat(BitConverter.GetBytes(iteration)).ToArray());
        }
        part.ReplaceXml(part.ReadXml().Replace("cryptAlgorithmSid=\"14\"", "cryptAlgorithmSid=\"3\"")
            .Replace(Convert.ToBase64String(hash), Convert.ToBase64String(md5)));
        Assert.True(presentation.VerifyModifyPassword("Secret#1"));
        part.ReplaceXml(part.ReadXml().Replace("cryptAlgorithmSid=\"3\"", "cryptAlgorithmSid=\"2\""));
        Assert.Throws<NotSupportedException>(() => presentation.VerifyModifyPassword("Secret#1"));
    }

    [Fact]
    public void Video_poster_frame_reads_and_is_replaced_without_touching_the_video() {
        byte[] video = { 0, 0, 0, 24, 102, 116, 121, 112, 109, 112, 52, 50, 0, 0, 0, 0, 109, 112, 52, 50, 105, 115, 111, 109 };
        byte[] red = PdfPngTestImages.CreateRgbPng(255, 0, 0);
        byte[] blue = PdfPngTestImages.CreateRgbPng(0, 0, 255);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide().AddVideo(new MemoryStream(video), "video/mp4", "mp4", posterImage: new MemoryStream(red));
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointMedia media = reopened.Slides[0].Shapes.OfType<PowerPointMedia>().Single();
            Assert.Equal(red, media.PosterImage.ToBytes());
            media.ReplacePosterImage(new MemoryStream(blue));
            reopened.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointMedia media = reopened.Slides[0].Shapes.OfType<PowerPointMedia>().Single();
            Assert.Equal(blue, media.PosterImage.ToBytes());
            Assert.Equal(video, media.ToBytes());
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart slide = oracle.PresentationPart!.SlideParts.Single();
        Assert.Equal(blue, ReadAll(Assert.Single(slide.ImageParts).GetStream()));
    }

    private static byte[] ReadAll(Stream source) {
        using var copy = new MemoryStream();
        source.CopyTo(copy);
        return copy.ToArray();
    }
}
