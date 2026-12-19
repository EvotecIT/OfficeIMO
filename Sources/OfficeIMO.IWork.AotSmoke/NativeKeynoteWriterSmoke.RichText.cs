using System.Security.Cryptography;
using OfficeIMO;
using OfficeIMO.IWork;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.IWork;

internal static partial class NativeKeynoteWriterSmoke {
    private const string RichAcceptedSha256 = "AA1A3834B31716024420F37B808AE0E8A164BD5BFDCC59719C0B17F5CC1F6654";

    private static void RunRichText() {
        var document = IWorkKeynoteDocument.Create();
        document.AddSlide().AddRichText(new[] {
            new IWorkTextRunData("Plain ", "Helvetica Neue"),
            new IWorkTextRunData("bold", "Helvetica Neue", bold: true),
            new IWorkTextRunData(" ", "Helvetica Neue"),
            new IWorkTextRunData("italic", "Helvetica Neue", italic: true),
            new IWorkTextRunData(" ", "Helvetica Neue"),
            new IWorkTextRunData("underlined", "Helvetica Neue", underline: true),
            new IWorkTextRunData(".", "Helvetica Neue")
        }, OfficeLength.Points(60), OfficeLength.Points(100), OfficeLength.Points(840), OfficeLength.Points(150));
        document.AddSlide(OfficeColor.Parse("E6F2FF")).AddRichText(new[] {
            new IWorkTextRunData("Bold 😀", "Arial", OfficeLength.Points(32), OfficeColor.Parse("003366"), bold: true, italic: true,
                underline: true, strikethrough: true),
            new IWorkTextRunData(" plain", "Arial", OfficeLength.Points(24)),
            new IWorkTextRunData("\r\nItalic", "Times New Roman", OfficeLength.Points(30), OfficeColor.Parse("008000"), italic: true),
            new IWorkTextRunData("\nZażółć — café", "Arial", OfficeLength.Points(24), OfficeColor.Parse("660066"))
        }, OfficeLength.Points(60), OfficeLength.Points(80), OfficeLength.Points(840), OfficeLength.Points(250));
        document.AddSlide();
        byte[] bytes = document.ToBytes();
        Require(Convert.ToHexString(SHA256.HashData(bytes)) == RichAcceptedSha256,
            "NativeAOT rich runs differ from the independently decoded and Apple-opened package.");
        Require(bytes.SequenceEqual(document.ToBytes()), "NativeAOT rich runs are nondeterministic.");
        IWorkTextContent content = IWorkDocument.Load(bytes).ReadKeynote().Slides[1].TextBoxes.Single().Content;
        Require(content.PlainText == "Bold 😀 plain\nItalic\nZażółć — café\n", "NativeAOT rich text lost Unicode or paragraph boundaries.");
        IWorkTextRun[] runs = content.Paragraphs.SelectMany(paragraph => paragraph.Runs).ToArray();
        IWorkTextStyle first = runs.Single(run => run.Text == "Bold 😀").Style;
        IWorkTextStyle reset = runs.Single(run => run.Text == " plain").Style;
        Require(first.Bold == true && first.Italic == true && first.Underline == true && first.Strikethrough == true,
            "NativeAOT rich run lost decoration.");
        Require(reset.Bold == false && reset.Italic == false && reset.Underline == false && reset.Strikethrough == false
            && reset.FontSize?.ToPoints() == 24 && reset.Color?.ToRgbHex() == "000000", "NativeAOT plain run failed to reset formatting.");
        using var converted = IWorkDocument.Load(new MemoryStream(bytes), new() { ExpectedKind = IWorkDocumentKind.Keynote }).ConvertToPowerPoint(new IWorkConversionOptions { Mode = IWorkConversionMode.EditableOnly });
        converted.Report.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream(); converted.Value.Save(output); output.Position = 0;
        using var saved = PowerPointDocument.Load(output);
        Require(saved.Slides.Count == 3 && !saved.ValidateDocument().Any(), "NativeAOT rich-run PPTX did not save/reopen correctly.");
        PowerPointTextRun savedReset = saved.Slides[1].TextBoxes.Single().Paragraphs.SelectMany(paragraph => paragraph.Runs)
            .Single(run => run.Text == " plain");
        Require(!savedReset.Bold && !savedReset.Italic && !savedReset.Underline && !savedReset.Strikethrough,
            "NativeAOT saved PPTX inherited earlier character decoration.");
        using var unchanged = new MemoryStream(new byte[] { 9, 8, 7 });
        try {
            document.Save(unchanged, new IWorkKeynoteSaveOptions { MaxTextRuns = 10 });
            throw new InvalidOperationException("NativeAOT character-run budget was not enforced.");
        } catch (OfficeLimitExceededException) { }
        Require(unchanged.ToArray().SequenceEqual(new byte[] { 9, 8, 7 }), "NativeAOT run-budget failure changed the destination.");
        Console.WriteLine($"PASS | native Keynote rich runs | {RichAcceptedSha256} | {bytes.Length} bytes | UTF-16 ranges, decoration resets, deterministic creation, saved/reopened PPTX and run limits");
    }
}
