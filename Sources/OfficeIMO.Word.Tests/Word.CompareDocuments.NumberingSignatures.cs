using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private const string SignatureWordNamespace = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        private const string SignatureCompatibilityNamespace = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"";
        private const string SignatureWord2012Namespace = "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"";
        private const string SignatureDurableIdNamespace = "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\"";

        // Numbering as Word writes it: a picture bullet, an extension attribute on the definition, run fonts with the
        // hint last, a level whose format sits in alternate content, a start override and an override that redefines
        // its level. The instance id is filled in from the document.
        private const string SignatureNumbering =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:numbering " + SignatureWordNamespace + " " + SignatureCompatibilityNamespace +
            " xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" " + SignatureWord2012Namespace + " " + SignatureDurableIdNamespace +
            " mc:Ignorable=\"w14 w15 w16cid\">" +
            "<w:numPicBullet w:numPicBulletId=\"0\"><w:pict/></w:numPicBullet>" +
            "<w:abstractNum w:abstractNumId=\"3\" w15:restartNumberingAfterBreak=\"0\">" +
            "<w:nsid w:val=\"1A2B3C4D\"/><w:multiLevelType w:val=\"hybridMultilevel\"/><w:tmpl w:val=\"04090001\"/>" +
            "<w:lvl w:ilvl=\"0\" w:tplc=\"04090001\"><w:start w:val=\"1\"/><w:numFmt w:val=\"bullet\"/><w:lvlPicBulletId w:val=\"0\"/>" +
            "<w:lvlText w:val=\"o\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>" +
            "<w:rPr><w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\" w:hint=\"default\"/></w:rPr></w:lvl>" +
            "<w:lvl w:ilvl=\"1\" w:tplc=\"04090019\" w:tentative=\"1\"><w:start w:val=\"1\"/>" +
            "<mc:AlternateContent><mc:Choice Requires=\"w14\"><w:numFmt w:val=\"custom\" w:format=\"001, 002, 003, ...\"/></mc:Choice>" +
            "<mc:Fallback><w:numFmt w:val=\"decimal\"/></mc:Fallback></mc:AlternateContent>" +
            "<w:lvlText w:val=\"%2.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"360\"/></w:pPr></w:lvl>" +
            "</w:abstractNum>" +
            "<w:num w:numId=\"{0}\" w16cid:durableId=\"12345\"><w:abstractNumId w:val=\"3\"/>" +
            "<w:lvlOverride w:ilvl=\"1\"><w:startOverride w:val=\"5\"/></w:lvlOverride>" +
            "<w:lvlOverride w:ilvl=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"4\"/><w:numFmt w:val=\"decimal\"/></w:lvl></w:lvlOverride></w:num>" +
            "</w:numbering>";

        private const string SignatureSecondLevelContent =
            "<w:start w:val=\"1\" />" +
            "<mc:AlternateContent " + SignatureCompatibilityNamespace + "><mc:Choice Requires=\"w14\"><w:numFmt w:val=\"custom\" w:format=\"001, 002, 003, ...\" /></mc:Choice>" +
            "<mc:Fallback><w:numFmt w:val=\"decimal\" /></mc:Fallback></mc:AlternateContent>" +
            "<w:lvlText w:val=\"%2.\" /><w:lvlJc w:val=\"left\" /><w:pPr><w:ind w:left=\"1440\" w:hanging=\"360\" /></w:pPr></w:lvl>";

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareStructureListTextCarriesTheNumberingDefinitionMarkup(bool compareGeneratedIds) {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_numbering_signature_source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "compare_numbering_signature_target.docx");
            string numberId = CreateNumberingSignatureDocument(sourcePath, "Second item");
            CreateNumberingSignatureDocument(targetPath, "Second item changed");

            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareGeneratedIds = compareGeneratedIds
            });

            // Generated ids read as zero unless they are compared; the definition loses its nsid, tmpl and tplc values,
            // known attributes come first in their schema order, and each prefix is declared where it is first used.
            string instanceId = compareGeneratedIds ? numberId : "0";
            string abstractId = compareGeneratedIds ? "3" : "0";
            string instance =
                "<w:num w:numId=\"" + instanceId + "\" w16cid:durableId=\"12345\" " + SignatureDurableIdNamespace + " " + SignatureWordNamespace + ">" +
                "<w:abstractNumId w:val=\"" + abstractId + "\" />" +
                "<w:lvlOverride w:ilvl=\"1\"><w:startOverride w:val=\"5\" /></w:lvlOverride>" +
                "<w:lvlOverride w:ilvl=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"4\" /><w:numFmt w:val=\"decimal\" /></w:lvl></w:lvlOverride></w:num>";
            string definition =
                "<w:abstractNum w:abstractNumId=\"" + abstractId + "\" w15:restartNumberingAfterBreak=\"0\" " + SignatureWord2012Namespace + " " + SignatureWordNamespace + ">" +
                "<w:multiLevelType w:val=\"hybridMultilevel\" />" +
                "<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\" /><w:numFmt w:val=\"bullet\" /><w:lvlPicBulletId w:val=\"0\" />" +
                "<w:lvlText w:val=\"o\" /><w:lvlJc w:val=\"left\" /><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\" /></w:pPr>" +
                "<w:rPr><w:rFonts w:hint=\"default\" w:ascii=\"Symbol\" w:hAnsi=\"Symbol\" /></w:rPr></w:lvl>" +
                "<w:lvl w:ilvl=\"1\" w:tentative=\"1\">" + SignatureSecondLevelContent +
                "</w:abstractNum>";
            string level = "<w:lvl w:ilvl=\"1\" w:tentative=\"1\" " + SignatureWordNamespace + ">" + SignatureSecondLevelContent;
            string levelOverride = "<w:lvlOverride w:ilvl=\"1\" " + SignatureWordNamespace + "><w:startOverride w:val=\"5\" /></w:lvlOverride>";

            WordComparisonFinding list = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.List && finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal(
                "numId=" + numberId + "; level=1; text=Second item; numbering=" + string.Join("|", instance, definition, level, levelOverride),
                list.SourceText);
        }

        private static string CreateNumberingSignatureDocument(string path, string secondItem) {
            using (WordDocument document = WordDocument.Create(path)) {
                WordList list = document.AddList(WordListStyle.Bulleted);
                list.AddItem("First item");
                list.AddItem(secondItem, 1);
                document.Save();
            }

            using ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Update);
            string body;
            using (var reader = new StreamReader(archive.GetEntry("word/document.xml")!.Open())) body = reader.ReadToEnd();
            string numberId = Regex.Match(body, "<w:numId w:val=\"(\\d+)\"").Groups[1].Value;
            archive.GetEntry("word/numbering.xml")!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/numbering.xml").Open(), new UTF8Encoding(false));
            writer.Write(SignatureNumbering.Replace("{0}", numberId));
            return numberId;
        }
    }
}
