using System.Security.Cryptography;
using OfficeIMO;
using OfficeIMO.IWork;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.IWork;

internal static partial class NativeKeynoteWriterSmoke {
    private const string ImageAcceptedSha256 = "5523DBE029B9A508D2BF3E3AD1A54C6266AC6C3BDDF8F23D6051FCC5F1E2F765";

    private static void RunImages() {
        IWorkKeynoteDocument document = CreateImageExample();
        byte[] bytes = document.ToBytes();
        Require(Convert.ToHexString(SHA256.HashData(bytes)) == ImageAcceptedSha256,
            "NativeAOT image graph differs from the independently decoded and Apple-opened package.");
        Require(bytes.SequenceEqual(document.ToBytes()), "NativeAOT image graph is nondeterministic.");
        IWorkDocument source = IWorkDocument.Load(bytes);
        IWorkKeynoteProjection projection = source.ReadKeynote();
        Require(projection.Slides.Count == 3 && projection.Slides.All(slide => slide.Images.Count == 1),
            "NativeAOT image readback is incomplete.");
        Require(!source.Records.Any(record => record.Identifier is 71 or 72),
            "NativeAOT graph uses Apple's reserved metadata identities.");
        Require(projection.Slides[0].Drawables.Select(drawable => drawable.Kind).SequenceEqual(new[] {
            IWorkKeynoteDrawableKind.TextBox, IWorkKeynoteDrawableKind.TextBox,
            IWorkKeynoteDrawableKind.Image, IWorkKeynoteDrawableKind.TextBox
        }), "NativeAOT text/image insertion order differs.");
        using var converted = IWorkDocument.Load(new MemoryStream(bytes), new() { ExpectedKind = IWorkDocumentKind.Keynote }).ConvertToPowerPoint(new IWorkConversionOptions { Mode = IWorkConversionMode.EditableOnly });
        converted.Report.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream(); converted.Value.Save(output); output.Position = 0;
        using var saved = PowerPointDocument.Load(output);
        Require(saved.Slides.Count == 3 && !saved.ValidateDocument().Any(), "NativeAOT image PPTX did not save/reopen correctly.");
        for (int i = 0; i < 3; i++) {
            PowerPointImage picture = saved.Slides[i].Images.Single();
            IWorkImageAsset image = projection.Slides[i].Images.Single();
            Require(picture.ToBytes().SequenceEqual(image.ToBytes()) && picture.AltText == image.AltText,
                "NativeAOT saved image lost its payload or accessibility description.");
        }
        using var unchanged = new MemoryStream(new byte[] { 9, 8, 7 });
        try {
            document.Save(unchanged, new IWorkKeynoteSaveOptions { MaxImages = 2 });
            throw new InvalidOperationException("NativeAOT image-count budget was not enforced.");
        } catch (OfficeLimitExceededException) { }
        Require(unchanged.ToArray().SequenceEqual(new byte[] { 9, 8, 7 }), "NativeAOT image-budget failure changed the destination.");
        Console.WriteLine($"PASS | native Keynote images | {ImageAcceptedSha256} | {bytes.Length} bytes | PNG alpha/JPEG, reserved metadata identities, stacking, deterministic creation, saved/reopened PPTX and image limits");
    }

    private static IWorkKeynoteDocument CreateImageExample() {
        byte[] png = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "created-opaque.png"));
        byte[] alpha = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "created-alpha.png"));
        byte[] jpeg = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "created-jpeg.jpg"));
        var document = IWorkKeynoteDocument.Create();
        var first = document.AddSlide(OfficeColor.Parse("F3F7FC"));
        first.AddText("Native PNG — image behind text", OfficeLength.Points(60), OfficeLength.Points(30), OfficeLength.Points(840), OfficeLength.Points(60), "Helvetica Neue", OfficeLength.Points(32), OfficeColor.Parse("003366"));
        first.AddText("Covered source label", OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(500), OfficeLength.Points(60), "Arial", OfficeLength.Points(28));
        first.AddImage(png, new OfficeRect(OfficeLength.Points(60), OfficeLength.Points(110), OfficeLength.Points(480), OfficeLength.Points(320)), new IWorkImageOptions { AltText = "Opaque four-color PNG 😀" });
        first.AddText("TEXT IN FRONT", OfficeLength.Points(100), OfficeLength.Points(220), OfficeLength.Points(400), OfficeLength.Points(60), "Arial", OfficeLength.Points(32), OfficeColor.Parse("FFFFFF"));
        var second = document.AddSlide(OfficeColor.Parse("003366"));
        second.AddText("Native alpha PNG", OfficeLength.Points(60), OfficeLength.Points(30), OfficeLength.Points(840), OfficeLength.Points(60), "Helvetica Neue", OfficeLength.Points(32), OfficeColor.Parse("FFFFFF"));
        second.AddImage(alpha, new OfficeRect(OfficeLength.Points(60), OfficeLength.Points(120), OfficeLength.Points(480), OfficeLength.Points(320)), new IWorkImageOptions { AltText = "Transparent, half-alpha, opaque purple" });
        second.AddRichText(new[] { new IWorkTextRunData("0% / 50% / ", "Arial", OfficeLength.Points(28), OfficeColor.Parse("FFFFFF")),
            new IWorkTextRunData("100% alpha", "Arial", OfficeLength.Points(28), OfficeColor.Parse("FFD700"), bold: true) }, OfficeLength.Points(60), OfficeLength.Points(450), OfficeLength.Points(840), OfficeLength.Points(60));
        var third = document.AddSlide();
        third.AddText("Native JPEG", OfficeLength.Points(60), OfficeLength.Points(30), OfficeLength.Points(840), OfficeLength.Points(60), "Helvetica Neue", OfficeLength.Points(32), OfficeColor.Parse("003366"));
        third.AddImage(jpeg, new OfficeRect(OfficeLength.Points(60), OfficeLength.Points(120), OfficeLength.Points(600), OfficeLength.Points(240)), new IWorkImageOptions { AltText = "Four-color JPEG, intentionally stretched frame" });
        third.AddText("JPEG / stretched frame", OfficeLength.Points(60), OfficeLength.Points(400), OfficeLength.Points(840), OfficeLength.Points(60), "Times New Roman", OfficeLength.Points(28));
        return document;
    }
}
