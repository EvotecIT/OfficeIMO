using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private string WriteRedlineBody(string name, string body, string? styles = null) {
            string path = Path.Combine(_directoryWithFiles, "compare_redline_review_" + name + ".docx");
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("x");
                document.Save();
            }
            RewriteRedlineTestPart(path, "word/document.xml", _ => $"<w:document {LinkMarkupNamespaces}><w:body>{body}<w:sectPr/></w:body></w:document>");
            if (styles != null) RewriteRedlineTestPart(path, "word/styles.xml", _ => $"<w:styles {LinkMarkupNamespaces}>{styles}</w:styles>");
            return path;
        }

        // Rejecting a deleted control puts it back before the control that followed it.
        [Fact]
        public void CompareRedlineRestoresADeletedControlBeforeTheControlAfterIt() {
            static string Control(string tag) => $"<w:sdt><w:sdtPr><w:tag w:val=\"{tag}\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>{tag}</w:t></w:r></w:p></w:sdtContent></w:sdt>";
            const string tail = "<w:p><w:r><w:t>Tail</w:t></w:r></w:p>";
            string source = WriteRedlineBody("controls_source", Control("Alpha") + Control("Beta") + tail);
            string target = WriteRedlineBody("controls_target", Control("Beta") + tail);
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Equal("AlphaBetaTail", rejected.MainDocumentPart!.Document!.Body!.InnerText);
        }

        // The row that starts the merge stands in a custom XML container; the deleted row below it still continues it.
        [Fact]
        public void CompareRedlineKeepsTheMergeOfADeletedRowBelowAWrappedRow() {
            static string Row(string merge, string text) => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/><w:vMerge{merge}/></w:tcPr><w:p/></w:tc>" +
                $"<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr>";
            static string Table(string rows) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:customXml w:element=\"row\">" +
                Row(" w:val=\"restart\"", "First row") + "</w:customXml>" + rows + "</w:tbl><w:p/>";
            string last = Row(string.Empty, "Last row of the table");
            string source = WriteRedlineBody("merge_source", Table(Row(string.Empty, "Removed words here") + last));
            string target = WriteRedlineBody("merge_target", Table(last));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Equal(3, rejected.MainDocumentPart!.Document!.Body!.Descendants<VerticalMerge>().Count());
        }

        // Two spaces inside the quotes make another property name.
        [Fact]
        public void CompareRedlineTracksAFieldWhoseQuotedNameDiffersInSpaces() {
            static string Field(string name) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> DOCPROPERTY \"{name}\" </w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>value</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
            string output = CompareLinkMarkup($"Old {Field("A  B")} here.", $"New {Field("A B")} here.", "body", "quotes", out _, out _);
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, output, accept: false), false);
            Assert.Contains("\"A  B\"", rejected.MainDocumentPart!.Document!.Body!.InnerText);
        }

        // Accepting a change beside a locked field leaves the field as it is.
        [Theory]
        [InlineData("w:fldLock")]
        [InlineData("w:dirty")]
        public void AcceptingAChangeKeepsALinkFieldWithSettings(string setting) {
            string path = WriteRedlineBody("locked", "<w:p><w:ins w:id=\"1\" w:author=\"A\"><w:r><w:t>New </w:t></w:r></w:ins>" +
                $"<w:r><w:fldChar w:fldCharType=\"begin\" {setting}=\"1\"/></w:r><w:r><w:instrText>HYPERLINK \"https://example.com\"</w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>link</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
            using WordprocessingDocument accepted = WordprocessingDocument.Open(ResolveRedline(path, path, accept: true), false);
            Assert.Equal(3, accepted.MainDocumentPart!.Document!.Body!.Descendants<FieldChar>().Count());
        }

        // A style change is tracked only where the options ask for the formatting it changes.
        [Theory]
        [InlineData("all", 1, 1)]
        [InlineData("no run formatting", 0, 1)]
        [InlineData("no effective formatting", 0, 0)]
        [InlineData("pictures", 0, 0)]
        public void CompareRedlineTracksStyleChangesTheOptionsAskFor(string scenario, int runs, int paragraphs) {
            static string Styles(string settings) => "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>" + settings + "</w:style>";
            const string body = "<w:p><w:r><w:t>Text</w:t></w:r></w:p>";
            string source = WriteRedlineBody("style_source", body, Styles(string.Empty));
            string target = WriteRedlineBody("style_target", body, Styles("<w:pPr><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:b/></w:rPr>"));
            var options = new WordComparisonOptions();
            if (scenario == "no run formatting") options.CompareRunFormatting = false;
            if (scenario == "no effective formatting") options.CompareEffectiveFormatting = false;
            if (scenario == "pictures") options.IncludedScopes = new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.Image };
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, target, output, options);
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            string styles = redline.MainDocumentPart!.StyleDefinitionsPart!.Styles!.OuterXml;
            Assert.Equal(runs, styles.Split(new[] { "<w:rPrChange" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(paragraphs, styles.Split(new[] { "<w:pPrChange" }, StringSplitOptions.None).Length - 1);
        }

        // Word has no underline named "1", so an underline without a value goes back as it was written.
        [Fact]
        public void CompareRedlineKeepsAStyleUnderlineWithoutAValue() {
            static string Styles(string size) => $"<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:rPr><w:u/></w:rPr></w:style>" +
                $"<w:style w:type=\"paragraph\" w:styleId=\"Lead\"><w:name w:val=\"Lead\"/><w:basedOn w:val=\"Normal\"/><w:rPr><w:sz w:val=\"{size}\"/></w:rPr></w:style>";
            const string body = "<w:p><w:pPr><w:pStyle w:val=\"Lead\"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>";
            string source = WriteRedlineBody("underline_source", body, Styles("20"));
            string output = source + ".out.docx";
            WordDocumentComparer.Compare(source, WriteRedlineBody("underline_target", body, Styles("28")), output, new WordComparisonOptions());
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            RunPropertiesChange change = Assert.Single(redline.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Descendants<RunPropertiesChange>());
            Assert.Null(Assert.Single(change.Descendants<Underline>()).Val);
        }

        // Notes are read in the order of their references; one that nothing refers to doesn't matter.
        [Fact]
        public void CompareFindsMovedParagraphsBesideNotesReferencedOutOfOrder() {
            static string Note(int id) => $"<w:footnote w:id=\"{id}\"><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Note {id}</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:footnote>";
            string Write(string name, string first, string second, string notes) {
                string path = WriteRedlineBody(name, $"<w:p><w:r><w:t>{first}</w:t></w:r></w:p><w:p><w:r><w:t>{second}</w:t></w:r></w:p>" +
                    "<w:p><w:r><w:footnoteReference w:id=\"2\"/></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>");
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                FootnotesPart part = package.MainDocumentPart!.FootnotesPart ?? package.MainDocumentPart.AddNewPart<FootnotesPart>();
                part.Footnotes = new Footnotes($"<w:footnotes {LinkMarkupNamespaces}>{notes}</w:footnotes>");
                return path;
            }
            string source = Write("notes_source", "One", "Two", Note(1) + Note(2));
            string target = Write("notes_target", "Two", "One", Note(1) + Note(2) + Note(3));
            Assert.Contains(WordDocumentComparer.Compare(source, target).Findings, finding => finding.Location == "document-order");
        }
    }
}
