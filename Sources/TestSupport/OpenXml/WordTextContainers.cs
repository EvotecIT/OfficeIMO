using System.IO;
using System.IO.Compression;
using System.Linq;

namespace OfficeIMO.TestSupport;

/// <summary>
/// A Word document with one word in each container that can hold text. Every word is named after its container, so the
/// list of missing words says which one an output leaves out.
/// </summary>
internal static class WordTextContainers {
    private const string Namespaces = " xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\""
        + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
        + " xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string WordContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    internal const string Equation = "InEquation";
    internal const string NestedTable = "InNestedTable";
    internal const string HeaderTable = "InHeaderTable";

    internal static readonly string[] HeaderWords = { "InHeader", HeaderTable, "InHeaderControl" };

    private static readonly string[] BodyWords = {
        "InDirectionOverride", "InDirectionEmbedding", "InSmartTag", "InInlineCustomXml", "InFieldStart", "InFieldEnd", "InLinkedField", "InSplitLink",
        "InBlockCustomXml", "InBlockControl", "InCell", NestedTable, "AfterNestedTable", "InCellControl", "InMergedCell", "AfterMergedCell", "InListOfFigures", "InIndex", Equation, "InRuby", "InRubyField", "AfterCustomMark",
        "InFootnote", "InFootnoteTable", "InFootnoteControl", "InCellFootnote", "InCellEndnote", "InEndnote", "InNoteAfterMark"
    };

    /// <summary>The words of the body, notes and headers that <paramref name="output"/> does not contain.</summary>
    internal static string[] Missing(string output) =>
        BodyWords.Concat(HeaderWords).Where(word => !System.Text.RegularExpressions.Regex.IsMatch(output, word + @"(?![A-Za-z])")).ToArray();

    internal static byte[] Create() {
        string body =
            Paragraph("<w:bdo w:val=\"ltr\">" + Run("InDirectionOverride") + "</w:bdo>")
            + Paragraph("<w:dir w:val=\"ltr\">" + Run("InDirectionEmbedding") + "</w:dir>")
            + Paragraph("<w:smartTag w:uri=\"urn:test\" w:element=\"place\">" + Run("InSmartTag") + "</w:smartTag>")
            + Paragraph("<w:customXml w:uri=\"urn:test\" w:element=\"item\">" + Run("InInlineCustomXml") + "</w:customXml>")
            + Paragraph(FieldCharacter("begin") + "<w:r><w:instrText>QUOTE</w:instrText></w:r>" + FieldCharacter("separate") + Run("InFieldStart"))
            + Paragraph(Run("InFieldEnd") + FieldCharacter("end"))
            + Paragraph("<w:hyperlink w:anchor=\"Target\">" + FieldCharacter("begin") + "<w:r><w:instrText>QUOTE</w:instrText></w:r>"
                + FieldCharacter("separate") + Run("InLinkedField") + "</w:hyperlink>")
            + Paragraph(FieldCharacter("end"))
            + Paragraph(FieldCharacter("begin") + "<w:hyperlink w:anchor=\"Target\"><w:r><w:instrText>QUOTE</w:instrText></w:r>"
                + FieldCharacter("separate") + Run("InSplitLink") + "</w:hyperlink>" + FieldCharacter("end"))
            + "<w:customXml w:uri=\"urn:test\" w:element=\"block\">" + Paragraph(Run("InBlockCustomXml")) + "</w:customXml>"
            + Control("InBlockControl")
            + Table(Paragraph(Run("InCell")) + Table(Paragraph(Run(NestedTable))) + Paragraph(Run("AfterNestedTable")) + Control("InCellControl"))
            + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>"
            + "<w:tr>" + Cell("InMergedCell", span: 2) + Cell("AfterMergedCell") + "</w:tr><w:tr>" + Cell("A") + Cell("B")
            + "<w:tc><w:tcPr/>" + Paragraph(Run("C") + "<w:r><w:footnoteReference w:id=\"2\"/><w:endnoteReference w:id=\"2\"/></w:r>") + "</w:tc></w:tr></w:tbl>"
            + "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/></w:docPartObj></w:sdtPr><w:sdtContent>"
            + Paragraph(FieldCharacter("begin") + "<w:r><w:instrText>TOC \\h \\c \"Figure\"</w:instrText></w:r>" + FieldCharacter("separate")
                + Run("InListOfFigures, 1") + FieldCharacter("end")) + "</w:sdtContent></w:sdt>"
            + Paragraph(FieldCharacter("begin") + "<w:r><w:instrText>INDEX \\h \"A\"</w:instrText></w:r>" + FieldCharacter("separate")
                + Run("InIndex, 2") + FieldCharacter("end"))
            + Paragraph(Run("Area ") + "<m:oMath><m:r><m:t>" + Equation + "</m:t></m:r></m:oMath>")
            + Paragraph("<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>a</w:t></w:r></w:rt><w:rubyBase>" + Run("InRuby ") + "<w:fldSimple w:instr=\" QUOTE \">"
                + Run("InRubyField") + "</w:fldSimple></w:rubyBase></w:ruby></w:r>")
            // The endnote has a custom mark, so its text starts without a reference mark of its own.
            + Paragraph(Run("Notes") + "<w:r><w:footnoteReference w:id=\"1\"/></w:r><w:r><w:endnoteReference w:id=\"1\" w:customMarkFollows=\"1\"/><w:t>*</w:t><w:footnoteReference w:id=\"3\"/></w:r>" + Run("AfterCustomMark"))
            + "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/>"
            + "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>";

        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            Add(archive, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + ContentType("document", "document.main+xml") + ContentType("header1", "header+xml")
                + ContentType("footnotes", "footnotes+xml") + ContentType("endnotes", "endnotes+xml") + "</Types>");
            Add(archive, "_rels/.rels", RelationshipList(Relationship("rId1", "officeDocument", "word/document.xml")));
            Add(archive, "word/_rels/document.xml.rels", RelationshipList(Relationship("rIdHeader", "header", "header1.xml")
                + Relationship("rIdFootnotes", "footnotes", "footnotes.xml") + Relationship("rIdEndnotes", "endnotes", "endnotes.xml")));
            Add(archive, "word/document.xml", "<w:document" + Namespaces + "><w:body>" + body + "</w:body></w:document>");
            Add(archive, "word/header1.xml", "<w:hdr" + Namespaces + ">" + Paragraph(Run("InHeader"))
                + "<w:customXml w:uri=\"urn:test\" w:element=\"block\">" + Table(Paragraph(Run(HeaderTable))) + "</w:customXml>" + Control("InHeaderControl") + "</w:hdr>");
            Add(archive, "word/footnotes.xml", "<w:footnotes" + Namespaces + "><w:footnote w:id=\"1\">"
                + Paragraph("<w:r><w:footnoteRef/></w:r>" + Run("InFootnote")) + Table(Paragraph(Run("InFootnoteTable")))
                + Control("InFootnoteControl") + "</w:footnote><w:footnote w:id=\"2\">"
                + Paragraph("<w:r><w:footnoteRef/></w:r>" + Run("InCellFootnote")) + "</w:footnote><w:footnote w:id=\"3\">" + Paragraph(Run("InNoteAfterMark")) + "</w:footnote></w:footnotes>");
            Add(archive, "word/endnotes.xml", "<w:endnotes" + Namespaces + "><w:endnote w:id=\"1\">" + Paragraph(Run("InEndnote"))
                + "</w:endnote><w:endnote w:id=\"2\">" + Paragraph(Run("InCellEndnote")) + "</w:endnote></w:endnotes>");
        }
        return stream.ToArray();
    }

    private static string Run(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static string FieldCharacter(string type) => "<w:r><w:fldChar w:fldCharType=\"" + type + "\"/></w:r>";

    private static string Paragraph(string content) => "<w:p>" + content + "</w:p>";

    private static string Control(string text) => "<w:sdt><w:sdtPr/><w:sdtContent>" + Paragraph(Run(text)) + "</w:sdtContent></w:sdt>";

    private static string Cell(string text, int span = 1) =>
        "<w:tc><w:tcPr><w:gridSpan w:val=\"" + span + "\"/></w:tcPr>" + Paragraph(Run(text)) + "</w:tc>";

    private static string Table(string cell) =>
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>"
        + cell + Paragraph(string.Empty) + "</w:tc></w:tr></w:tbl>";

    private static string ContentType(string part, string type) =>
        "<Override PartName=\"/word/" + part + ".xml\" ContentType=\"" + WordContentType + type + "\"/>";

    private static string RelationshipList(string relationships) =>
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + relationships + "</Relationships>";

    private static string Relationship(string id, string type, string target) =>
        "<Relationship Id=\"" + id + "\" Type=\"" + Relationships + type + "\" Target=\"" + target + "\"/>";

    private static void Add(ZipArchive archive, string name, string xml) {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open());
        writer.Write(xml);
    }
}
