using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private const string SmartArtExtensionUri = "{6F0E8D7C-1B2A-4C3D-9E8F-0A1B2C3D4E5F}";

        [Fact]
        public void Test_SmartArt_IgnoresRelationshipIdsInsideDrawingExtensions() {
            string filePath = Path.Combine(_directoryWithFiles, "SmartArtExtensionRelIds.docx");
            using (var document = WordDocument.Create(filePath)) {
                document.AddSmartArt(WordSmartArtType.BasicProcess).SetNodeText(0, "Kept");
                document.Save();
            }

            // A dgm:relIds in an extension of the drawing properties names parts that do not exist. Reading it
            // instead of the graphic data's relIds would lose the diagram's text and type.
            RewritePart(filePath, "word/document.xml", xml => Regex.Replace(xml, "(<wp:docPr [^>]*?)\\s*/>",
                "$1><a:extLst xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:ext uri=\"" + SmartArtExtensionUri + "\">" +
                "<vendor:payload xmlns:vendor=\"urn:fixture:diagram-extension\"><a:graphicData uri=\"urn:fixture:shadow-diagram\" /></vendor:payload>" +
                "<dgm:relIds xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                "r:dm=\"rIdMissing1\" r:lo=\"rIdMissing2\" r:qs=\"rIdMissing3\" r:cs=\"rIdMissing4\" />" +
                "</a:ext></a:extLst></wp:docPr>", RegexOptions.None, TimeSpan.FromSeconds(5)));

            using (var document = WordDocument.Load(filePath)) {
                WordSmartArt smartArt = Assert.Single(document.SmartArts);
                Assert.Equal("Kept", smartArt.GetNodeText(0));
                smartArt.SetNodeText(0, "Edited");
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.Equal("Edited", Assert.Single(document.SmartArts).GetNodeText(0));
            }
        }

        [Fact]
        public void Test_SmartArt_PersistedLayoutIgnoresShapesInsideExtensions() {
            string filePath = Path.Combine(_directoryWithFiles, "SmartArtExtensionShapes.docx");
            int expected;
            using (var document = WordDocument.Create(filePath)) {
                WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.CustomSmartArt1);
                expected = smartArt.GetPersistedLayoutShapes().Count;
                document.Save();
            }
            Assert.True(expected > 0);

            // A copy of a laid-out shape inside the shape tree's extension list is not part of the layout.
            RewritePart(filePath, part => part.IndexOf("diagrams/drawing", StringComparison.Ordinal) >= 0, xml => {
                Match shape = Regex.Match(xml, "<dsp:sp .*?</dsp:sp>", RegexOptions.Singleline, TimeSpan.FromSeconds(5));
                Assert.True(shape.Success);
                return xml.Replace("</dsp:spTree>",
                    "<dsp:extLst><a:ext uri=\"" + SmartArtExtensionUri + "\"><dsp:spTree>" + shape.Value + "</dsp:spTree>" + shape.Value +
                    "</a:ext></dsp:extLst></dsp:spTree>");
            });

            using var loaded = WordDocument.Load(filePath);
            Assert.Equal(expected, Assert.Single(loaded.SmartArts).GetPersistedLayoutShapes().Count);
        }

        private static void RewritePart(string filePath, string partName, Func<string, string> rewrite) =>
            RewritePart(filePath, name => name == partName, rewrite);

        private static void RewritePart(string filePath, Func<string, bool> match, Func<string, string> rewrite) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry entry = archive.Entries.Single(e => match(e.FullName));
            string name = entry.FullName;
            string xml;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) xml = reader.ReadToEnd();
            string updated = rewrite(xml);
            Assert.NotEqual(xml, updated);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(updated);
        }
    }

    public sealed partial class WordDocumentSettingsRoundTripTests {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void SmartArtBulkReplacementSurvivesAReadDuringTextEnumeration(bool formatted) {
            using WordDocument document = WordDocument.Create();
            WordSmartArt diagram = document.AddSmartArt(WordSmartArtType.BasicProcess);
            diagram.SetNodeText(0, "Original");
            Assert.Empty(document.OpenXmlSdkFallbacks);

            if (formatted) diagram.ReplaceTexts(Texts(), bold: true, italic: false, underline: false);
            else diagram.ReplaceTexts(Texts());

            Assert.Equal("Replacement", diagram.GetNodeText(0));
            using var saved = new MemoryStream(document.ToBytes());
            using WordDocument reopened = WordDocument.Load(saved);
            Assert.Equal("Replacement", Assert.Single(reopened.SmartArts).GetNodeText(0));

            IEnumerable<string> Texts() {
                Assert.False(document.HasMacros);
                yield return "Replacement";
            }
        }

        [Fact]
        public void SmartArtInARetainedFieldResultRemainsReadableAcrossPackageHandoff() {
            using WordDocument document = WordDocument.Create();
            WordSmartArt diagram = document.AddSmartArt(WordSmartArtType.BasicProcess);
            diagram.SetNodeText(0, "Field result");
            OfficeXmlNode drawing = diagram.DrawingNode;
            OfficeXmlNode run = drawing.Ancestor(WordXml.W, "r");
            OfficeXmlNode paragraph = run.Parent;
            OfficeXmlNode begin = paragraph.InsertBefore(paragraph.CreateElement(WordXml.W, "r"), run);
            begin.Append(Marker("begin"));
            run.InsertBefore(Marker("separate"), drawing);
            paragraph.Append(paragraph.CreateElement(WordXml.W, "r")).Append(Marker("end"));

            WordParagraph held = Assert.Single(document.Paragraphs.Single(p => p.ParagraphNode == paragraph).GetRuns());
            Assert.True(held.IsSmartArt);
            Assert.Empty(document.OpenXmlSdkFallbacks);
            Assert.False(document.HasMacros);
            Assert.True(held.IsSmartArt);
            Assert.Equal("Field result", held.SmartArt!.GetNodeText(0));

            OfficeXmlNode Marker(string type) {
                OfficeXmlNode marker = run.CreateElement(WordXml.W, "fldChar");
                marker.SetAttribute(WordXml.W, "fldCharType", type);
                return marker;
            }
        }

        [Fact]
        public void SmartArtRetainsBodyAndHeaderHandlesOnAnAuthoredFixture() {
            using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
            EditPart(fixture, "word/document.xml", root => {
                XElement paragraph = root.Element(W + "body")!.Elements(W + "p").First();
                paragraph.Add(new XElement(Mc + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "w14", W14),
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "choice", "kept")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "fallback", "kept"))));
            });
            using WordDocument document = WordDocument.Load(fixture);
            WordSmartArt body = document.AddSmartArt(WordSmartArtType.BasicProcess);
            WordSmartArt header = document.PageSetup.Header.AddParagraph().AddSmartArt(WordSmartArtType.CustomSmartArt1);
            document.AddSection();
            body.AddNode("Pending body node");
            header.SetNodeText(0, "Pending header node");
            Assert.Contains(header.GetPersistedLayoutShapes(), shape => shape.Text == "Pending header node");
            Assert.Empty(document.OpenXmlSdkFallbacks);

            using var saved = new MemoryStream(document.ToBytes());
            using WordDocument reopened = WordDocument.Load(saved);
            Assert.Empty(document.OpenXmlSdkFallbacks);
            WordSmartArt imported = Assert.Single(reopened.SmartArts);
            Assert.Equal("Pending body node", imported.GetNodeText(imported.NodeCount - 1));
            WordSmartArt importedHeader = Assert.Single(reopened.PageSetup.Header.SmartArts);
            Assert.Equal("Pending header node", importedHeader.GetNodeText(0));
            imported.SetNodeText(0, "Edited after reopening");
            Assert.Equal("Edited after reopening", imported.GetNodeText(0));
            Assert.Empty(reopened.OpenXmlSdkFallbacks);
            Assert.Equal(new[] { "choice", "fallback" }, WordPackageView.For(reopened).Main!.Root.DescendantElements(excludeUnknownContent: false)
                .Where(node => node.NamespaceUri == Custom.NamespaceName).Select(node => node.LocalName));
        }
    }
}
