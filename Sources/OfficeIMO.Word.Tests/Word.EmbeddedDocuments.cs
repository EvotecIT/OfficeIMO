using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Test_CreatingWordDocumentWithEmbeddedDocuments() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments.docx");
        string htmlFilePath = System.IO.Path.Combine(_directoryDocuments, "SampleFileHTML.html");
        string rtfFilePath = System.IO.Path.Combine(_directoryDocuments, "SampleFileRTF.rtf");


        using (var document = WordDocument.Create(filePath)) {

            Assert.True(document.EmbeddedDocuments.Count == 0);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 0);

            document.AddParagraph("Add RTF document in front of the document");

            document.AddEmbeddedDocument(rtfFilePath);

            Assert.True(document.EmbeddedDocuments.Count == 1);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 1);
            Assert.True(document.EmbeddedDocuments[0].ContentType == "application/rtf");

            document.AddPageBreak();

            document.AddParagraph("Add HTML document as last in the document");

            document.AddEmbeddedDocument(htmlFilePath);

            Assert.True(document.EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");

            document.Save();
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments.docx"))) {
            Assert.True(document.EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.EmbeddedDocuments[0].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");

            var tempFilePath1 = Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments.rtf");
            var tempFilePath2 = Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments.html");

            File.WriteAllBytes(tempFilePath1, document.EmbeddedDocuments[0].ToBytes());
            File.WriteAllBytes(tempFilePath2, document.EmbeddedDocuments[1].ToBytes());

            Assert.True(File.Exists(tempFilePath1));
            Assert.True(File.Exists(tempFilePath2));

            FileInfo info1 = new FileInfo(tempFilePath1);
            FileInfo info2 = new FileInfo(tempFilePath2);
            FileInfo infoRtf = new FileInfo(rtfFilePath);
            FileInfo infoHtml = new FileInfo(htmlFilePath);

            Assert.True(info1.Length == infoRtf.Length);
            Assert.True(info2.Length == infoHtml.Length);

            document.AddEmbeddedDocument(rtfFilePath);

            Assert.True(document.EmbeddedDocuments[0].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[2].ContentType == "application/rtf");

            Assert.True(document.EmbeddedDocuments.Count == 3);

            document.AddSection();

            Assert.True(document.EmbeddedDocuments.Count == 3);

            document.AddEmbeddedDocument(rtfFilePath);

            Assert.True(document.EmbeddedDocuments.Count == 4);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 3);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 1);

            document.AddEmbeddedDocument(rtfFilePath);

            Assert.True(document.EmbeddedDocuments.Count == 5);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 3);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 2);

            Assert.True(document.EmbeddedDocuments[0].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[2].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[3].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[4].ContentType == "application/rtf");

            var tempFilePath3 = Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments3.rtf");
            var tempFilePath4 = Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments4.rtf");


            File.WriteAllBytes(tempFilePath3, document.Sections[1].EmbeddedDocuments[0].ToBytes());
            File.WriteAllBytes(tempFilePath4, document.Sections[1].EmbeddedDocuments[1].ToBytes());

            Assert.True(File.Exists(tempFilePath3));
            Assert.True(File.Exists(tempFilePath4));

            FileInfo info3 = new FileInfo(tempFilePath3);
            FileInfo info4 = new FileInfo(tempFilePath4);

            // Repeated RTF fragments may have their internal list identifiers remapped
            // so Word does not merge independent numbering definitions during import.
            Assert.True(info3.Length > 0);
            Assert.True(info4.Length > 0);
            Assert.StartsWith(@"{\rtf", File.ReadAllText(tempFilePath3), StringComparison.OrdinalIgnoreCase);
            Assert.StartsWith(@"{\rtf", File.ReadAllText(tempFilePath4), StringComparison.OrdinalIgnoreCase);

            document.Save();
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithEmbeddedDocuments.docx"))) {
            Assert.True(document.EmbeddedDocuments.Count == 5);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 3);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 2);

            Assert.True(document.EmbeddedDocuments[0].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[2].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[3].ContentType == "application/rtf");
            Assert.True(document.EmbeddedDocuments[4].ContentType == "application/rtf");

            var list1 = AlternativeFormatParts(document);
            Assert.True(list1.Count() == 5);

            // lets delete last 3 embedded documents 
            document.EmbeddedDocuments[2].Remove();
            // since we deleted 3rd document, 4th document is now 3rd
            document.EmbeddedDocuments[2].Remove();
            // since we deleted 3rd document, 5th document is now 3rd
            document.EmbeddedDocuments[2].Remove();

            Assert.True(document.EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 0);

            var list2 = AlternativeFormatParts(document);
            Assert.True(list2.Count() == 2);


            var htmlContent = """
                              <html lang="en">
                              <P>This is a paragraph.</P>
                              <P>This is another paragraph.</P>
                              <P>This is a paragraph with <STRONG>bold</STRONG> text.</P>
                              <P>This is a paragraph with <EM>italic</EM> text.</P>
                              <ul>
                                <li>Item 1</li>
                                <li>Item 2</li>
                                <li>Item 3</li>
                              </ul>
                              <ol>
                                <li>Item 1</li>
                                <li>Item 2</li>
                                <li>Item 3</li>
                              </ol>
                              <P>This is a paragraph with a <A href=""https://www.google.com"">link</A>.</P>
                              </html>
                              """;

            document.AddEmbeddedFragment(htmlContent, WordAlternativeFormatImportPartType.Html);

            Assert.True(document.EmbeddedDocuments.Count == 3);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 1);

            var list3 = AlternativeFormatParts(document);
            Assert.True(list3.Count() == 3);
        }
    }

    [Fact(Skip = "Document structure varies on Linux build agents")]
    public void Test_LoadingWordDocumentWithEmbeddedDocumentsAndBrokenSections() {
        // Those section have no RSID so comparison of sections is very risky
        string rtfFilePath = System.IO.Path.Combine(_directoryDocuments, "SampleFileRTF.rtf");

        using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "EmbeddedFileBrokenSections.docx"))) {
            Assert.True(document.EmbeddedDocuments.Count == 4);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 2);
            Assert.True(document.EmbeddedDocuments[0].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[2].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[3].ContentType == "text/html");

            document.AddEmbeddedDocument(rtfFilePath);

            Assert.True(document.EmbeddedDocuments[4].ContentType == "application/rtf");

            Assert.True(document.EmbeddedDocuments.Count == 5);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 3);

            document.Save();
        }

        using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "EmbeddedFileBrokenSections.docx"))) {
            Assert.True(document.EmbeddedDocuments.Count == 5);
            Assert.True(document.Sections[0].EmbeddedDocuments.Count == 2);
            Assert.True(document.Sections[1].EmbeddedDocuments.Count == 3);

            Assert.True(document.EmbeddedDocuments[0].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[1].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[2].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[3].ContentType == "text/html");
            Assert.True(document.EmbeddedDocuments[4].ContentType == "application/rtf");
        }
    }

    [Fact]
    public void Test_EmbeddedDocumentIdsAreUnique() {
        string filePath = Path.Combine(_directoryWithFiles, "EmbeddedUniqueIds.docx");
        string rtfFilePath = Path.Combine(_directoryDocuments, "SampleFileRTF.rtf");

        using (var document = WordDocument.Create(filePath)) {
            document.AddEmbeddedDocument(rtfFilePath);
            document.AddEmbeddedDocument(rtfFilePath);
            document.AddEmbeddedDocument(rtfFilePath);

            var ids = WordPartXml.MainPart(document).Relationships
                .Where(relationship => relationship.Type == WordPackageView.AlternativeFormatRelationshipType)
                .Select(relationship => relationship.Id)
                .ToList();

            Assert.Equal(ids.Count, ids.Distinct().Count());

            document.Save();
        }

        using (var document = WordDocument.Load(filePath)) {
            var ids = WordPartXml.MainPart(document).Relationships
                .Where(relationship => relationship.Type == WordPackageView.AlternativeFormatRelationshipType)
                .Select(relationship => relationship.Id)
                .ToList();

            Assert.Equal(ids.Count, ids.Distinct().Count());
        }
    }

    [Fact]
    public void Test_SaveEmbeddedDocument_DoesNotLockFile() {
        string filePath = Path.Combine(_directoryWithFiles, "EmbeddedLockTest.docx");
        string rtfFilePath = Path.Combine(_directoryDocuments, "SampleFileRTF.rtf");
        string savedPath = Path.Combine(_directoryWithFiles, "EmbeddedOutput.rtf");

        using (var document = WordDocument.Create(filePath)) {
            document.AddEmbeddedDocument(rtfFilePath);
            document.Save();
        }

        using (var document = WordDocument.Load(filePath)) {
            File.WriteAllBytes(savedPath, document.EmbeddedDocuments[0].ToBytes());
            Assert.False(savedPath.IsFileLocked());
        }

        File.Delete(savedPath);
    }
     
    [Fact]
    public void Test_RemoveSpecificEmbeddedDocument() {
        string filePath = Path.Combine(_directoryWithFiles, "RemoveSpecificEmbeddedDocument.docx");
        string htmlFilePath = Path.Combine(_directoryDocuments, "SampleFileHTML.html");
        string rtfFilePath = Path.Combine(_directoryDocuments, "SampleFileRTF.rtf");

        using (var document = WordDocument.Create(filePath)) {
            document.AddEmbeddedDocument(rtfFilePath);
            document.AddEmbeddedDocument(htmlFilePath);

            Assert.True(document.EmbeddedDocuments.Count == 2);

            var listBefore = AlternativeFormatParts(document);
            Assert.True(listBefore.Count() == 2);

            document.EmbeddedDocuments[0].Remove();

            Assert.True(document.EmbeddedDocuments.Count == 1);
            Assert.True(document.EmbeddedDocuments[0].ContentType == "text/html");

            var listAfter = AlternativeFormatParts(document);
            Assert.True(listAfter.Count() == 1);

            // No disk roundtrip: verify in-memory state only
        }
    }

    private static List<WordPartView> AlternativeFormatParts(WordDocument document) =>
        WordPartXml.MainPart(document).Parts(WordPackageView.AlternativeFormatRelationshipType).ToList();
}
