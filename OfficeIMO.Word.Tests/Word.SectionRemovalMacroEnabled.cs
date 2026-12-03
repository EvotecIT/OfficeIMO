using System.Text.RegularExpressions;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void RemoveSection_MacroEnabledDocumentKeepsListsTheBodyStillUses() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            _ = document.Sections[0].PageSetup.Header;
            document.Sections[0].PageSetup.GetHeader(WordHeaderFooterType.Default)!.AddParagraph().SetText("Removed header");
            document.AddParagraph("Removed");
            WordSection kept = document.AddSection();
            _ = kept.PageSetup.Header;
            kept.PageSetup.GetHeader(WordHeaderFooterType.Default)!.AddParagraph().SetText("Kept header");
            kept.AddParagraph("Kept").AddList(WordListStyle.Bulleted).AddItem("Kept item");
            bytes = document.ToBytes();
        }
        string numberingId = Regex.Match(PackageEntries.ReadText(bytes, "word/document.xml"), "<w:numId w:val=\"(\\d+)\"").Groups[1].Value;
        Assert.NotEqual("", numberingId);
        // The removed section's header uses the list the remaining body uses, and the package is a DOCM.
        bytes = PackageEntries.RewriteAll(bytes, (name, xml) => name switch {
            "[Content_Types].xml" => xml.Replace("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                "application/vnd.ms-word.document.macroEnabled.main+xml"),
            _ when name.StartsWith("word/header", StringComparison.Ordinal) && xml.Contains("Removed header") =>
                Regex.Replace(xml, "<w:p( [^>]*)?>", match => match.Value +
                    "<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"" + numberingId + "\"/></w:numPr></w:pPr>"),
            _ => null
        });

        byte[] saved;
        using (WordDocument loaded = WordDocument.Load(new MemoryStream(bytes))) {
            loaded.Sections[0].RemoveSection();
            saved = loaded.ToBytes();
        }

        Assert.True(PackageEntries.Exists(saved, "word/numbering.xml"));
        Assert.Contains("<w:num w:numId=\"" + numberingId + "\"", PackageEntries.ReadText(saved, "word/numbering.xml"));
    }
}
