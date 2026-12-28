using System.IO.Compression;
using System.Text;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        // Hand-built from the ISO/IEC 29500-1 Strict schemas and relationship types: Word for Mac cannot save Strict, so
        // there is no Word-produced file to start from. It holds the value forms only Strict uses: w:jc start and end,
        // percentages written with a percent sign in WordprocessingML widths and DrawingML, and dates with an offset
        // or a fraction of a second.
        private const string StrictW = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        private const string StrictA = "http://purl.oclc.org/ooxml/drawingml/main";
        private const string StrictR = "http://purl.oclc.org/ooxml/officeDocument/relationships";

        private static byte[] CreateHandBuiltStrictDocument() {
            var parts = new Dictionary<string, string> {
                ["[Content_Types].xml"] =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                    "<Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/>" +
                    "<Override PartName=\"/word/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>" +
                    "</Types>",
                ["_rels/.rels"] =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"" + StrictR + "/officeDocument\" Target=\"word/document.xml\"/>" +
                    "</Relationships>",
                ["word/_rels/document.xml.rels"] =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"" + StrictR + "/comments\" Target=\"comments.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"" + StrictR + "/theme\" Target=\"theme/theme1.xml\"/>" +
                    "</Relationships>",
                ["word/document.xml"] =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<w:document xmlns:w=\"" + StrictW + "\" xmlns:r=\"" + StrictR + "\" w:conformance=\"strict\"><w:body>" +
                    "<w:p><w:pPr><w:spacing w:before=\"36pt\"/><w:ind w:start=\"1.27cm\"/><w:jc w:val=\"start\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"14pt\"/></w:rPr><w:t>Leading edge</w:t></w:r></w:p>" +
                    "<w:p><w:pPr><w:jc w:val=\"end\"/></w:pPr><w:commentRangeStart w:id=\"0\"/><w:r><w:t>Trailing edge</w:t></w:r>" +
                    "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r></w:p>" +
                    "<w:p><w:ins w:id=\"1\" w:author=\"Reviewer\" w:date=\"2026-03-04T05:06:07+02:00\"><w:r><w:t>Inserted</w:t></w:r></w:ins></w:p>" +
                    "<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w=\"50%\" w:type=\"pct\"/><w:jc w:val=\"start\"/></w:tblPr>" +
                    "<w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid>" +
                    "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"25%\" w:type=\"pct\"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
                    "<w:p><w:sdt><w:sdtPr><w:date w:fullDate=\"2026-03-04T00:00:00Z\"><w:dateFormat w:val=\"yyyy-MM-dd\"/></w:date></w:sdtPr>" +
                    "<w:sdtContent><w:r><w:t>2026-03-04</w:t></w:r></w:sdtContent></w:sdt></w:p>" +
                    "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>" +
                    "</w:body></w:document>",
                ["word/comments.xml"] =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<w:comments xmlns:w=\"" + StrictW + "\">" +
                    "<w:comment w:id=\"0\" w:author=\"Reviewer\" w:initials=\"R\" w:date=\"2026-03-04T05:06:07.5Z\"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment>" +
                    "</w:comments>",
                ["word/theme/theme1.xml"] =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<a:theme xmlns:a=\"" + StrictA + "\" name=\"Strict\"><a:themeElements>" +
                    "<a:clrScheme name=\"50%\">" +
                    "<a:dk1><a:srgbClr val=\"000000\"/></a:dk1><a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1>" +
                    "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>" +
                    "<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>" +
                    "<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3><a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>" +
                    "<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>" +
                    "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink></a:clrScheme>" +
                    "<a:fontScheme name=\"Strict\"><a:majorFont><a:latin typeface=\"Calibri Light\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>" +
                    "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>" +
                    "<a:fmtScheme name=\"Strict\">" +
                    "<a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
                    "<a:solidFill><a:schemeClr val=\"phClr\"><a:lumMod val=\"75%\"/><a:alpha val=\"62.5%\"/></a:schemeClr></a:solidFill>" +
                    "<a:solidFill><a:scrgbClr r=\"25%\" g=\"50%\" b=\"75%\"/></a:solidFill></a:fillStyleLst>" +
                    "<a:lnStyleLst><a:ln w=\"6350\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
                    "<a:ln w=\"12700\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
                    "<a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>" +
                    "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>" +
                    "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
                    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>" +
                    "</a:themeElements></a:theme>"
            };
            using var output = new MemoryStream();
            using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (KeyValuePair<string, string> part in parts) {
                    using Stream entry = archive.CreateEntry(part.Key).Open();
                    byte[] bytes = new UTF8Encoding(false).GetBytes(part.Value);
                    entry.Write(bytes, 0, bytes.Length);
                }
            }
            return output.ToArray();
        }

        [Fact]
        public void StrictDocument_ReadsStrictValueForms() {
            using WordDocument document = WordDocument.Load(new MemoryStream(CreateHandBuiltStrictDocument()));

            Assert.Equal(OfficeAlignment.Left, document.Paragraphs[0].Alignment);
            Assert.Equal(OfficeAlignment.Right, document.Paragraphs[1].Alignment);
            // Strict lengths can carry their unit.
            Assert.Equal(36D, document.Paragraphs[0].SpacingBefore!.Value.ToPoints(), 6);
            Assert.Equal(36D, document.Paragraphs[0].IndentStart!.Value.ToPoints(), 6);
            Assert.Equal(14D, document.Paragraphs[0].FontSize!.Value.ToPoints(), 6);

            WordTable table = Assert.Single(document.Tables);
            Assert.Equal(OfficeHorizontalAlignment.Right, table.Alignment);
            Assert.Equal(50D, table.Width!.Value.PercentValue!.Value, 6);

            WordComment comment = Assert.Single(document.Comments);
            Assert.Equal(new DateTime(2026, 3, 4, 5, 6, 7, 500, DateTimeKind.Utc), comment.Created!.Value.ToUniversalTime());

            WordRevisionInfo revision = Assert.Single(document.InspectReview().Revisions);
            Assert.Equal(new DateTime(2026, 3, 4, 3, 6, 7, DateTimeKind.Utc), revision.DateTime!.Value.ToUniversalTime());

            WordDatePicker picker = Assert.Single(document.DatePickers);
            Assert.Equal(new DateTime(2026, 3, 4), picker.Date!.Value.Date);
        }

        [Fact]
        public void StrictDocument_SavesTransitionalValueForms() {
            byte[] saved;
            using (WordDocument document = WordDocument.Load(new MemoryStream(CreateHandBuiltStrictDocument()))) {
                using var output = new MemoryStream();
                document.Save(output);
                saved = output.ToArray();
            }

            using var archive = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
            string body = ReadStrictEntry(archive, "word/document.xml");
            string theme = ReadStrictEntry(archive, "word/theme/theme1.xml");
            Assert.DoesNotContain("purl.oclc.org", body, StringComparison.Ordinal);
            Assert.DoesNotContain("conformance", body, StringComparison.Ordinal);
            Assert.Contains("<w:jc w:val=\"left\" />", body.Replace("\"/>", "\" />"), StringComparison.Ordinal);
            Assert.Contains("<w:tblW w:w=\"2500\" w:type=\"pct\"", body, StringComparison.Ordinal);
            Assert.Contains("<w:tcW w:w=\"1250\" w:type=\"pct\"", body, StringComparison.Ordinal);
            Assert.Contains("<w:jc w:val=\"right\" />", body.Replace("\"/>", "\" />"), StringComparison.Ordinal);
            // Table justification stays logical, so a right-to-left table keeps its start edge.
            Assert.Contains("<w:jc w:val=\"start\" />", body.Replace("\"/>", "\" />"), StringComparison.Ordinal);
            Assert.Contains("<a:lumMod val=\"75000\"", theme, StringComparison.Ordinal);
            Assert.Contains("<a:alpha val=\"62500\"", theme, StringComparison.Ordinal);
            Assert.Contains("<a:scrgbClr r=\"25000\" g=\"50000\" b=\"75000\"", theme, StringComparison.Ordinal);
            Assert.Contains("<a:clrScheme name=\"50%\"", theme, StringComparison.Ordinal);

            // The SDK, as an independent reader, opens the saved package as an ordinary Transitional document.
            using var reopened = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(saved), false);
            Assert.Equal(4, reopened.MainDocumentPart!.Document!.Body!.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().Count());
        }

        [Fact]
        public void StrictDocument_ReadsStrictValuesInPartsRewrittenWithTransitionalNamespaces() {
            byte[] mixed = CreateHandBuiltStrictDocument();
            using (var stream = new MemoryStream()) {
                stream.Write(mixed, 0, mixed.Length);
                using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
                    string xml = ReadStrictEntry(archive, "word/document.xml")
                        .Replace(StrictW, "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
                        .Replace(StrictR, "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
                        .Replace("w:start=\"1.27cm\"", "w:left=\"1.27cm\"");
                    archive.GetEntry("word/document.xml")!.Delete();
                    using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
                    writer.Write(xml);
                }
                mixed = stream.ToArray();
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(mixed));

            Assert.Equal(14D, document.Paragraphs[0].FontSize!.Value.ToPoints(), 2);
            Assert.Equal(36D, document.Paragraphs[0].IndentStart!.Value.ToPoints(), 1);
            Assert.Equal("Note", Assert.Single(document.Comments).Text);
        }

        private static string ReadStrictEntry(ZipArchive archive, string name) {
            using var reader = new StreamReader(archive.GetEntry(name)!.Open(), Encoding.UTF8);
            return reader.ReadToEnd();
        }
    }
}
