using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.IWork.Internal;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.IWork.Tests;

public sealed class IWorkKeynoteImageWritingTests {
    [Fact]
    public void Image_creation_matches_the_Apple_qualified_graph_and_exported_PowerPoint() {
        byte[] expected = File.ReadAllBytes(Fixture("keynote-created-images-v15.4.key"));
        Assert.Equal(expected, ImageExample().ToBytes());
        using var converted = IWorkSourceDocument.Load(new MemoryStream(expected), IWorkDocumentKind.Keynote).ToPowerPointResult(new IWorkConversionOptions { Mode = IWorkConversionMode.EditableOnly });
        converted.Report.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream(); converted.Value.Save(output); output.Position = 0;
        using var saved = PowerPointDocument.Load(output);
        using var apple = PowerPointDocument.Load(Fixture("keynote-created-images-v15.4.pptx"));
        Assert.Equal(3, saved.Slides.Count); Assert.Empty(saved.ValidateDocument());
        for (int i = 0; i < 3; i++) {
            Assert.Equal(apple.Slides[i].Shapes.Select(shape => shape.GetType()),
                saved.Slides[i].Shapes.Select(shape => shape.GetType()));
            PowerPointImage actual = Assert.Single(saved.Slides[i].Images);
            PowerPointImage oracle = Assert.Single(apple.Slides[i].Images);
            Assert.Equal(oracle.GetImageBytes(), actual.GetImageBytes());
            Assert.Equal(oracle.AltText, actual.AltText);
            Assert.Equal(oracle.Left.ToEmus(), actual.Left.ToEmus()); Assert.Equal(oracle.Top.ToEmus(), actual.Top.ToEmus());
            Assert.Equal(oracle.Width.ToEmus(), actual.Width.ToEmus()); Assert.Equal(oracle.Height.ToEmus(), actual.Height.ToEmus());
        }
    }

    [Fact]
    public void Apple_saved_image_edit_keeps_pixels_stacking_and_description_after_reopen() {
        IWorkKeynoteProjection original = IWorkSourceDocument.Load(Fixture("keynote-created-images-v15.4.key")).ReadKeynote();
        string editedPath = Fixture("keynote-created-images-edited-v15.4.key");
        IWorkKeynoteProjection edited = IWorkSourceDocument.Load(editedPath).ReadKeynote();
        Assert.Equal(3, edited.Slides.Count);
        for (int i = 0; i < 3; i++) {
            Assert.Equal(original.Slides[i].Drawables.Select(drawable => drawable.Kind),
                edited.Slides[i].Drawables.Select(drawable => drawable.Kind));
            IWorkImageAsset expected = Assert.Single(original.Slides[i].Images);
            IWorkImageAsset actual = Assert.Single(edited.Slides[i].Images);
            Assert.Equal(expected.GetBytes(), actual.GetBytes());
            Assert.Equal(expected.AccessibilityDescription, actual.AccessibilityDescription);
            Assert.Equal(i == 2 ? 80 : 60, actual.Geometry!.LeftPoints);
            Assert.Equal(expected.Geometry!.TopPoints, actual.Geometry.TopPoints);
            Assert.Equal(expected.Geometry.WidthPoints, actual.Geometry.WidthPoints);
            Assert.Equal(expected.Geometry.HeightPoints, actual.Geometry.HeightPoints);
        }
        using var converted = IWorkSourceDocument.Load(editedPath, IWorkDocumentKind.Keynote).ToPowerPointResult(new IWorkConversionOptions { Mode = IWorkConversionMode.EditableOnly });
        converted.Report.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream(); converted.Value.Save(output); output.Position = 0;
        using var reopened = PowerPointDocument.Load(output);
        Assert.Empty(reopened.ValidateDocument());
        Assert.Equal(80 * 12700, reopened.Slides[2].Images.Single().Left.ToEmus());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Native_images_keep_payload_geometry_description_and_mixed_stacking_in_saved_PowerPoint(bool jpeg) {
        byte[] imageBytes = ImageBytes(jpeg);
        var document = IWorkKeynoteDocument.Create(320, 240);
        IWorkKeynoteSlideBuilder slide = document.AddSlide();
        slide.AddText("BEHIND", 10, 10, 280, 60);
        IWorkKeynoteImage added = slide.AddImage(imageBytes, 20, 40, 120, 80, "Native image 😀");
        slide.AddText("IN FRONT", 30, 50, 240, 60);
        slide.AddImage(imageBytes, 160, 40, 80, 120);
        byte[] package = document.ToBytes();
        Assert.Equal(package, document.ToBytes());
        Assert.Equal(jpeg ? "image/jpeg" : "image/png", added.MediaType);
        Assert.Equal(24, added.PixelWidth); Assert.Equal(16, added.PixelHeight);
        IWorkSourceDocument source = IWorkSourceDocument.Load(new MemoryStream(package));
        IWorkWireMessage metadata = IWorkProtobuf.Parse(Assert.Single(source.Records,
            record => record.MessageType == 11006).GetPayload(), new IWorkLoadOptions());
        IWorkWireMessage resource = Assert.Single(metadata.GetRepeatedMessages(4));
        // A single native resource must register the image attributes and every placement.
        IWorkWireMessage? imageAttributes = resource.GetMessage(10)?.GetMessage(100);
        Assert.NotNull(imageAttributes);
        Assert.Equal(24, imageAttributes.GetMessage(1)!.GetFloat(1));
        Assert.Equal(16, imageAttributes.GetMessage(1)!.GetFloat(2));
        Assert.Equal(0UL, imageAttributes.GetUnsigned(3));
        IWorkWireMessage component = Assert.Single(metadata.GetRepeatedMessages(3));
        IWorkWireMessage reference = Assert.Single(component.GetRepeatedMessages(7));
        Assert.Equal(resource.GetUnsigned(1), reference.GetUnsigned(1));
        Assert.Single(source.Entries, entry => entry.Path.StartsWith("Data/", StringComparison.Ordinal));
        IWorkKeynoteProjection projection = source.ReadKeynote();
        Assert.Empty(projection.SourceDeclarationIssues);
        IWorkKeynoteSlide sourceSlide = Assert.Single(projection.Slides);
        Assert.Equal(new[] { IWorkKeynoteDrawableKind.TextBox, IWorkKeynoteDrawableKind.Image,
            IWorkKeynoteDrawableKind.TextBox, IWorkKeynoteDrawableKind.Image }, sourceSlide.Drawables.Select(d => d.Kind));
        Assert.Equal(sourceSlide.Images.Select(item => item.SourceIdentity!.RecordIdentifier),
            reference.GetRepeatedMessages(2).Select(item => item.GetUnsigned(1)!.Value));
        IWorkImageAsset image = sourceSlide.Images[0];
        Assert.Equal(imageBytes, image.GetBytes());
        Assert.Equal("Native image 😀", image.AccessibilityDescription);
        Assert.Equal(20, image.Geometry!.LeftPoints); Assert.Equal(40, image.Geometry.TopPoints);
        Assert.Equal(120, image.Geometry.WidthPoints); Assert.Equal(80, image.Geometry.HeightPoints);
        Assert.False(image.HasMask);
        using var converted = IWorkSourceDocument.Load(new MemoryStream(package), IWorkDocumentKind.Keynote).ToPowerPointResult(new IWorkConversionOptions { Mode = IWorkConversionMode.EditableOnly });
        converted.Report.RequireCompleteEditableReconstruction();
        using var saved = new MemoryStream(); converted.Value.Save(saved); saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        Assert.Empty(reopened.ValidateDocument());
        PowerPointShape[] shapes = reopened.Slides[0].Shapes.ToArray();
        Assert.Equal(4, shapes.Length);
        Assert.IsType<PowerPointTextBox>(shapes[0]); Assert.IsType<PowerPointImage>(shapes[1]);
        Assert.IsType<PowerPointTextBox>(shapes[2]); Assert.IsType<PowerPointImage>(shapes[3]);
        Assert.Equal("Native image 😀", shapes[1].AltText);
        using var zip = new ZipArchive(new MemoryStream(saved.ToArray()));
        Assert.Contains(zip.Entries, entry => entry.FullName.StartsWith("ppt/media/", StringComparison.Ordinal)
            && Read(entry).SequenceEqual(imageBytes));
    }

    [Fact]
    public void Added_image_bytes_are_snapshots_and_invalid_images_do_not_mutate_the_slide() {
        var document = IWorkKeynoteDocument.Create(); IWorkKeynoteSlideBuilder slide = document.AddSlide();
        byte[] input = ImageBytes(false), expected = (byte[])input.Clone();
        IWorkKeynoteImage image = slide.AddImage(input, 0, 0, 100, 100);
        Array.Clear(input); Array.Clear(image.GetBytes());
        Assert.Equal(expected, image.GetBytes());
        Assert.Throws<ArgumentException>(() => slide.AddImage(expected.Take(expected.Length - 5).ToArray(), 0, 0, 100, 100));
        Assert.Throws<ArgumentException>(() => slide.AddImage(new byte[] { 71, 73, 70, 56, 57, 97 }, 0, 0, 100, 100));
        Assert.Throws<ArgumentOutOfRangeException>(() => slide.AddImage(expected, 950, 0, 100, 100));
        Assert.Throws<ArgumentOutOfRangeException>(() => slide.AddImage(expected, 0, 0, float.NaN, 100));
        Assert.Single(slide.Images);
        Assert.Throws<NotSupportedException>(() => ((IList<IWorkKeynoteImage>)slide.Images).Clear());
        Assert.Equal(expected, Assert.Single(IWorkSourceDocument.Load(new MemoryStream(document.ToBytes()))
            .ReadKeynote().Slides[0].Images).GetBytes());
    }

    [Fact]
    public void Image_descriptions_enforce_normalized_limits_without_mutating_on_rejection() {
        var slide = IWorkKeynoteDocument.Create().AddSlide();
        byte[] bytes = ImageBytes(false);
        Assert.Throws<ArgumentException>(() => slide.AddImage(bytes, 0, 0, 100, 100, new string('x', 4097)));
        Assert.Throws<ArgumentException>(() => slide.AddImage(bytes, 0, 0, 100, 100, new string('x', 8193)));
        Assert.Throws<System.Text.EncoderFallbackException>(() => slide.AddImage(bytes, 0, 0, 100, 100, "invalid\uD800"));
        Assert.Empty(slide.Images);
        string maximumCrLf = string.Concat(Enumerable.Repeat("\r\n", 4096));
        Assert.Equal(new string('\n', 4096), slide.AddImage(bytes, 0, 0, 100, 100, maximumCrLf).AccessibilityDescription);
    }

    [Theory]
    [InlineData("count")]
    [InlineData("encoded")]
    [InlineData("decoded")]
    [InlineData("package")]
    public void Aggregate_image_limits_reject_before_stream_or_existing_file_mutation(string boundary) {
        byte[] payload = ImageBytes(false);
        var document = IWorkKeynoteDocument.Create(); var slide = document.AddSlide();
        slide.AddImage(payload, 0, 0, 100, 100); slide.AddImage(payload, 100, 0, 100, 100);
        var limits = new IWorkKeynoteSaveOptions();
        switch (boundary) {
            case "count": limits.MaxImages = 1; break;
            case "encoded": limits.MaxEncodedImageBytes = payload.Length; break;
            case "decoded": limits.MaxDecodedImageBytes = 24 * 16 * 4; break;
            case "package": limits.MaxPackageBytes = payload.Length; break;
        }
        byte[] sentinel = { 9, 8, 7 };
        using var stream = new MemoryStream(); stream.Write(sentinel);
        Assert.Throws<InvalidDataException>(() => document.Save(stream, limits)); Assert.Equal(sentinel, stream.ToArray());
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-KeynoteImages-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string path = Path.Combine(folder, "existing.key"); File.WriteAllBytes(path, sentinel);
            Assert.Throws<InvalidDataException>(() => document.Save(path, overwrite: true, options: limits));
            Assert.Equal(sentinel, File.ReadAllBytes(path)); Assert.Single(Directory.GetFiles(folder));
        } finally { Directory.Delete(folder, recursive: true); }
    }

    [Fact]
    public void Precancelled_image_validation_leaves_the_builder_and_destination_untouched() {
        var document = IWorkKeynoteDocument.Create(); var slide = document.AddSlide();
        using var cancel = new CancellationTokenSource(); cancel.Cancel();
        Assert.Throws<OperationCanceledException>(() => slide.AddImage(ImageBytes(false), 0, 0, 100, 100,
            cancellationToken: cancel.Token));
        Assert.Empty(slide.Images);
        slide.AddImage(ImageBytes(false), 0, 0, 100, 100);
        using var output = new MemoryStream();
        Assert.Throws<OperationCanceledException>(() => document.Save(output, cancellationToken: cancel.Token));
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public void Native_identity_includes_image_payload_and_mixed_object_order() {
        IWorkKeynoteDocument Make(bool changed, bool front) {
            var document = IWorkKeynoteDocument.Create(); var slide = document.AddSlide();
            if (!front) slide.AddText("LABEL", 0, 0, 100, 100);
            slide.AddImage(ImageBytes(false, changed), 0, 0, 100, 100);
            if (front) slide.AddText("LABEL", 0, 0, 100, 100);
            return document;
        }
        byte[] original = Make(false, false).ToBytes();
        Assert.Equal(original, Make(false, false).ToBytes());
        string Identity(byte[] package) {
            using var zip = new ZipArchive(new MemoryStream(package));
            return System.Text.Encoding.ASCII.GetString(Read(zip.GetEntry("Metadata/DocumentIdentifier")!));
        }
        Assert.NotEqual(Identity(original), Identity(Make(true, false).ToBytes()));
        Assert.NotEqual(Identity(original), Identity(Make(false, true).ToBytes()));
    }

    internal static byte[] ImageBytes(bool jpeg, bool changed = false) {
        var raster = new OfficeRasterImage(24, 16, changed ? new OfficeColor(0, 255, 0) : new OfficeColor(255, 0, 0));
        return jpeg ? OfficeJpegCodec.Encode(raster) : OfficePngWriter.Encode(raster);
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory,
        "Documents", "IWorkCorpus", "native-exports", name);

    private static IWorkKeynoteDocument ImageExample() {
        // The writer's model includes encoded bytes. Core's valid PNG encodings can
        // differ across runtimes, so this oracle uses the same accepted inputs.
        byte[] png = File.ReadAllBytes(Fixture("keynote-created-images-opaque.png"));
        byte[] alpha = File.ReadAllBytes(Fixture("keynote-created-images-alpha.png"));
        byte[] jpeg = File.ReadAllBytes(Fixture("keynote-created-images-jpeg.jpg"));
        var document = IWorkKeynoteDocument.Create();
        var first = document.AddSlide("F3F7FC");
        first.AddText("Native PNG — image behind text", 60, 30, 840, 60, "Helvetica Neue", 32, "003366");
        first.AddText("Covered source label", 100, 200, 500, 60, "Arial", 28);
        first.AddImage(png, 60, 110, 480, 320, "Opaque four-color PNG 😀");
        first.AddText("TEXT IN FRONT", 100, 220, 400, 60, "Arial", 32, "FFFFFF");
        var second = document.AddSlide("003366");
        second.AddText("Native alpha PNG", 60, 30, 840, 60, "Helvetica Neue", 32, "FFFFFF");
        second.AddImage(alpha, 60, 120, 480, 320, "Transparent, half-alpha, opaque purple");
        second.AddRichText(new[] { new IWorkTextRunData("0% / 50% / ", "Arial", 28, "FFFFFF"),
            new IWorkTextRunData("100% alpha", "Arial", 28, "FFD700", bold: true) }, 60, 450, 840, 60);
        var third = document.AddSlide();
        third.AddText("Native JPEG", 60, 30, 840, 60, "Helvetica Neue", 32, "003366");
        third.AddImage(jpeg, 60, 120, 600, 240, "Four-color JPEG, intentionally stretched frame");
        third.AddText("JPEG / stretched frame", 60, 400, 840, 60, "Times New Roman", 28);
        return document;
    }

    private static byte[] Read(ZipArchiveEntry entry) {
        using var input = entry.Open(); using var output = new MemoryStream(); input.CopyTo(output); return output.ToArray();
    }
}
