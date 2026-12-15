using System.Security.Cryptography;
using OfficeIMO.IWork;
using OfficeIMO.Word.IWork;
using OfficeIMO.Word;

internal static class NativePagesListCounterSmoke {
    internal static void Run() {
        Verify("pages-list-continuation.pages", "4696FF27D21DB00E93D7A7985ABA09C22F5F483BF714CE97C680E1A5528A4D53");
        Verify("pages-list-marker-size-roundtrip.pages", "C74495F1952ADB4B0CE431F2FC72EC311D7C7CF9AE770696699C7AA4DF7BFB83");
        Console.WriteLine("PASS | native Pages decimal levels and continuation"
            + " | original and Apple-saved DOCX reimport, parent resets, explicit restarts, plain-text gaps,"
            + " strict DOCX save/reopen, evaluated counters, 11-point markers and 12-point body defaults");
    }

    private static void Verify(string fixture, string expectedHash) {
        string path = Path.Combine(AppContext.BaseDirectory, fixture);
        Require(Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))) == expectedHash, "Native list fixture changed.");
        using var result = IWorkSourceDocument.Load(path, new() { ExpectedKind = IWorkDocumentKind.Pages }).ConvertToWord(new() { Mode = IWorkConversionMode.EditableOnly });
        result.Report.RequireCompleteEditableReconstruction();
        var source = result.Projection.Body.Paragraphs;
        Require(result.Projection.Body.IsFormattingComplete
            && source.Select(paragraph => paragraph.ListNumber).SequenceEqual(new int?[] {
                null, 7, 8, null, 9, 1, 2, 10, 1, 5, 6, null, 7, 11, 3, 4 }),
            "Native decimal levels, parent resets or resumed counters differ.");
        using var saved = new MemoryStream(); result.Value.Save(saved); saved.Position = 0;
        using (var traversalStream = new MemoryStream(saved.ToArray()))
        using (var reopened = WordDocument.Load(traversalStream)) {
            Require(WordDocumentTraversal.BuildListIndices(reopened).Values.Select(value => value.Index)
                .SequenceEqual(source.Where(paragraph => paragraph.ListNumber.HasValue)
                    .Select(paragraph => paragraph.ListNumber!.Value)),
                "Saved DOCX changed evaluated list counters.");
        }
        using var package = new SmokeOpenXmlPackage(saved);
        var w = SmokeOpenXmlPackage.Word;
        var paragraphs = package.Body.Elements(w + "p").ToArray();
        Require(paragraphs.Select(SmokeOpenXmlPackage.Text).SequenceEqual(source.Select(paragraph => paragraph.Text)),
            "Saved DOCX changed native list text or paragraph order.");
        for (int index = 0; index < paragraphs.Length; index++) {
            if (source[index].ListLevel < 0) continue;
            var properties = paragraphs[index].Element(w + "pPr")!;
            var numbering = properties.Element(w + "numPr")!;
            var indentation = properties.Element(w + "ind")!;
            int level = source[index].ListLevel;
            Require((int?)numbering.Element(w + "ilvl")?.Attribute(w + "val") == level
                && (string?)indentation.Attribute(w + "left") == (level == 0 ? "330" : "690")
                && (string?)indentation.Attribute(w + "hanging") == "330", "DOCX list level or hanging geometry differs.");
            Require((string?)properties.Element(w + "rPr")?.Element(w + "sz")?.Attribute(w + "val") == "24"
                && paragraphs[index].Elements(w + "r").All(run =>
                    (string?)run.Element(w + "rPr")?.Element(w + "sz")?.Attribute(w + "val") == "24"),
                "DOCX leading run or paragraph mark changed the 12-point body size used for marker scaling.");
            int id = (int)numbering.Element(w + "numId")!.Attribute(w + "val")!;
            var font = package.NumberingLevel(id, level).Element(w + "rPr")!;
            Require((string?)font.Element(w + "sz")?.Attribute(w + "val") == "22"
                && (string?)font.Element(w + "rFonts")?.Attribute(w + "ascii") == "Calibri",
                "DOCX changed native marker font declarations.");
        }
        Require(Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))) == expectedHash, "List conversion changed source bytes.");
    }

    private static void Require(bool condition, string message) {
        if (!condition) throw new InvalidOperationException(message);
    }
}
