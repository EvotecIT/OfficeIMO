using System.Security.Cryptography;
using OfficeIMO;
using OfficeIMO.IWork;

internal static partial class NativeKeynoteWriterSmoke {
    // Exact bytes of the independently decoded, Apple-opened three-slide fixture.
    private const string AcceptedSha256 = "8E25C78B8FFF278DFF256515D6D1A7B171F7C313F82EBCD841457C527F87D6A1";

    internal static void Run() {
        IWorkKeynoteDocument document = CreateAcceptedModel();
        byte[] bytes = document.ToBytes();
        Require(Convert.ToHexString(SHA256.HashData(bytes)) == AcceptedSha256,
            "NativeAOT writer differs from the independently accepted package.");
        Require(bytes.SequenceEqual(document.ToBytes()), "NativeAOT writer is nondeterministic.");
        using var stream = new MemoryStream();
        document.Save(stream);
        Require(stream.CanWrite && stream.ToArray().SequenceEqual(bytes), "Stream save differs or closed the caller stream.");

        IWorkKeynoteProjection projection = IWorkDocument.Load(bytes).ReadKeynote();
        Require(projection.HasEditableContent && projection.Slides.Count == 3
            && projection.SlideSize is { } slideSize && slideSize.Width == OfficeLength.Points(960) && slideSize.Height == OfficeLength.Points(540), "NativeAOT writer/readback is incomplete.");
        Require(projection.Slides[0].BackgroundColor?.ToRgbHex() == "E6F2FF"
            && projection.Slides[1].BackgroundColor?.ToRgbHex() == "FFE6D9"
            && projection.Slides[2].BackgroundColor?.ToRgbHex() == "FFFFFF", "Written backgrounds differ.");
        Require(projection.Slides[0].TextBoxes.Count == 2 && projection.Slides[1].TextBoxes.Count == 1
            && projection.Slides[2].TextBoxes.Count == 0, "Written text boxes or blank slide differ.");
        Require(projection.Slides[0].TextBoxes[0].Content.PlainText == "OfficeIMO native Keynote\nCreated without a template\n"
            && projection.Slides[0].TextBoxes[1].Content.PlainText == "Times New Roman — 24 pt\n"
            && projection.Slides[1].TextBoxes[0].Content.PlainText == "Zażółć gęślą jaźń\nA😀B — café\n",
            "Written Unicode text or paragraph boundaries differ.");
        Require(projection.Slides[1].TextBoxes[0].Content.Paragraphs[0].Runs[0].Style.Color?.ToRgbHex() == "003366",
            "Written text fill differs.");

        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-Keynote-Aot-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "created.key");
            document.Save(path);
            Require(bytes.SequenceEqual(File.ReadAllBytes(path)), "NativeAOT atomic path save differs.");
            try { document.Save(path, new IWorkKeynoteSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }); throw new InvalidOperationException("Existing path was replaced."); }
            catch (IOException) { }
            Require(bytes.SequenceEqual(File.ReadAllBytes(path)), "Failed replacement changed the existing path.");
            using var cancelled = new CancellationTokenSource();
            cancelled.Cancel();
            try {
                document.Save(path, cancellationToken: cancelled.Token);
                throw new InvalidDataException("Pre-cancelled path save completed.");
            } catch (OperationCanceledException) { }
            Require(bytes.SequenceEqual(File.ReadAllBytes(path)), "Cancelled path save changed existing bytes.");
        } finally { Directory.Delete(directory, recursive: true); }

        Console.WriteLine($"PASS | native Keynote creation | {AcceptedSha256} | {bytes.Length} bytes | deterministic Unicode model, byte/stream/path saves, readback and cancellation");
        RunRichText();
        RunImages();
        RunTables();
    }

    private static IWorkKeynoteDocument CreateAcceptedModel() {
        var document = IWorkKeynoteDocument.Create();
        var first = document.AddSlide(OfficeColor.Parse("E6F2FF"));
        first.AddText("OfficeIMO native Keynote\nCreated without a template", OfficeLength.Points(60), OfficeLength.Points(100), OfficeLength.Points(840), OfficeLength.Points(150), fontSize: OfficeLength.Points(40));
        first.AddText("Times New Roman — 24 pt", OfficeLength.Points(60), OfficeLength.Points(300), OfficeLength.Points(800), OfficeLength.Points(80), "Times New Roman", OfficeLength.Points(24), OfficeColor.Parse("003366"));
        document.AddSlide(OfficeColor.Parse("FFE6D9")).AddText("Zażółć gęślą jaźń\nA😀B — café", OfficeLength.Points(60), OfficeLength.Points(100), OfficeLength.Points(840), OfficeLength.Points(260), fontSize: OfficeLength.Points(40), color: OfficeColor.Parse("003366"));
        document.AddSlide();
        return document;
    }

    private static void Require(bool condition, string message) {
        if (!condition) throw new InvalidOperationException(message);
    }
}
