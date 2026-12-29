using DocumentFormat.OpenXml.Drawing.Diagrams;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        public static IEnumerable<object[]> SmartArtTypesWithLayouts() {
            yield return new object[] { WordSmartArtType.BasicProcess, "urn:microsoft.com/office/officeart/2005/8/layout/process1" };
            yield return new object[] { WordSmartArtType.Hierarchy, "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1" };
            yield return new object[] { WordSmartArtType.Cycle, "urn:microsoft.com/office/officeart/2005/8/layout/cycle2" };
            yield return new object[] { WordSmartArtType.PictureOrgChart, "urn:microsoft.com/office/officeart/2005/8/layout/pictureorgchart" };
            yield return new object[] { WordSmartArtType.ContinuousBlockProcess, "urn:microsoft.com/office/officeart/2005/8/layout/process6" };
            yield return new object[] { WordSmartArtType.CustomSmartArt1, "urn:microsoft.com/office/officeart/2005/8/layout/default" };
            yield return new object[] { WordSmartArtType.CustomSmartArt2, "urn:microsoft.com/office/officeart/2005/8/layout/cycle2" };
        }

        private const string SmartArtDiagramDataContentType = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml";
        private const string SmartArtDiagramLayoutContentType = "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml";
        private const string SmartArtDiagramColorsContentType = "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml";
        private const string SmartArtDiagramStyleContentType = "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml";

        [Fact]
        public void Test_AddSmartArt() {
            string filePath = Path.Combine(_directoryWithFiles, "SmartArtDocument.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddSmartArt(WordSmartArtType.BasicProcess);
                WordPartView mainPart = WordPartXml.MainPart(document);
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Data)));
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Layout)));
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Style)));
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Colors)));
                Assert.Single(document.SmartArts);
                Assert.Single(document.Sections[0].SmartArts);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordPartView mainPart = WordPartXml.MainPart(document);
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Data)));
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Layout)));
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Style)));
                Assert.Single(mainPart.Parts(WordPartView.DiagramRelationship(WordDiagramPartKind.Colors)));
                Assert.Single(document.SmartArts);
                Assert.Single(document.Sections[0].SmartArts);
            }
        }

        [Fact]
        public void Test_SmartArt_Retrieval_After_Load() {
            string filePath = Path.Combine(_directoryWithFiles, "SmartArtRetrieve.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddSmartArt(WordSmartArtType.Hierarchy);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.SmartArts);
                Assert.Single(document.Sections[0].SmartArts);
                Assert.Single(document.ParagraphsSmartArts);
            }
        }

        [Fact]
        public void Test_SmartArt_Text_Edit_Persists() {
            string filePath = Path.Combine(_directoryWithFiles, "SmartArtEdit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var sa = document.AddSmartArt(WordSmartArtType.BasicProcess);
                // Debug: ensure the SmartArt data part contains at least 1 editable node
                var main = WordPackageXml.Main(document);
                var rel = sa.DrawingXml().Descendants<DocumentFormat.OpenXml.Drawing.Diagrams.RelationshipIds>().First();
                var dataPart = main.GetPartById(rel.DataPart!)!;
                Assert.Equal(SmartArtDiagramDataContentType, dataPart.ContentType);
                {
                    var xdoc = WordPackageXml.XDocument(dataPart);
                    var dgm = (System.Xml.Linq.XNamespace)"http://schemas.openxmlformats.org/drawingml/2006/diagram";
                    var a = (System.Xml.Linq.XNamespace)"http://schemas.openxmlformats.org/drawingml/2006/main";
                    var nodePts = xdoc.Descendants(dgm + "pt").Where(p => p.Attribute("type") == null && (p.Element(dgm + "t") != null || p.Element(dgm + "txBody") != null)).ToList();
                    var paras = nodePts.Select(p => (p.Element(dgm + "t") ?? p.Element(dgm + "txBody"))?.Element(a + "p")).Where(p => p != null).ToList();
                    if (paras.Count < 1) {
                        var debugDir = Path.Combine(_directoryWithFiles, "_debug");
                        Directory.CreateDirectory(debugDir);
                        var outPath = Path.Combine(debugDir, "diagram.xml");
                        File.WriteAllText(outPath, xdoc.ToString());
                        Assert.True(paras.Count >= 1, $"Expected at least 1 node paragraph, got {paras.Count}. Data written to: {outPath}");
                    }
                }
                sa.SetNodeText(0, "Hello");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var sa = document.SmartArts.Single();
                Assert.Equal("Hello", sa.GetNodeText(0));
            }
        }

        [Theory]
        [InlineData(OfficeDiagramKind.Process, "lin")]
        [InlineData(OfficeDiagramKind.ContinuousBlockProcess, "lin")]
        [InlineData(OfficeDiagramKind.Cycle, "cycle")]
        [InlineData(OfficeDiagramKind.Hierarchy, "hierChild")]
        [InlineData(OfficeDiagramKind.PictureOrgChart, "hierChild")]
        public void SmartArtLabelsReplaceTheirPlaceholdersAndTheLayoutHasAnAlgorithm(OfficeDiagramKind kind, string algorithm) {
            using WordDocument document = WordDocument.Create();
            WordSmartArt art = document.AddSmartArt(kind);
            art.ReplaceTexts(Enumerable.Range(1, art.NodeCount).Select(index => "Step " + index));
            if (art.CanModifyNodes) art.AddNode("Last");

            using WordprocessingDocument saved = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            MainDocumentPart main = saved.MainDocumentPart!;
            Assert.DoesNotContain(main.DiagramDataParts.Single().DataModelRoot!.Descendants<PropertySet>(), set => set.Placeholder?.Value == true);
            LayoutDefinition layout = main.DiagramLayoutDefinitionParts.Single().LayoutDefinition!;
            Assert.Equal(algorithm, layout.Descendants<Algorithm>().First().Type!.InnerText);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(saved));
        }

        [Theory]
        [MemberData(nameof(SmartArtTypesWithLayouts))]
        public void Test_SmartArt_Relationships_For_Each_Type(object typeValue, string expectedLayoutUid) {
            var type = (WordSmartArtType)typeValue;
            string filePath = Path.Combine(_directoryWithFiles, $"SmartArt_{type}.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var smartArt = document.AddSmartArt(type);
                var mainPart = WordPackageXml.Main(document);
                var rel = smartArt.DrawingXml().Descendants<RelationshipIds>().First();

                Assert.False(string.IsNullOrEmpty(rel.LayoutPart));
                Assert.False(string.IsNullOrEmpty(rel.ColorPart));
                Assert.False(string.IsNullOrEmpty(rel.StylePart));
                Assert.False(string.IsNullOrEmpty(rel.DataPart));

                var layoutPart = mainPart.GetPartById(rel.LayoutPart!)!;
                var colorsPart = mainPart.GetPartById(rel.ColorPart!)!;
                var stylePart = mainPart.GetPartById(rel.StylePart!)!;
                var dataPart = mainPart.GetPartById(rel.DataPart!)!;
                Assert.Equal(SmartArtDiagramLayoutContentType, layoutPart.ContentType);
                Assert.Equal(SmartArtDiagramColorsContentType, colorsPart.ContentType);
                Assert.Equal(SmartArtDiagramStyleContentType, stylePart.ContentType);
                Assert.Equal(SmartArtDiagramDataContentType, dataPart.ContentType);

                Assert.Equal(expectedLayoutUid, WordPartXml.ReadPart(layoutPart, xml => new LayoutDefinition(xml))?.UniqueId?.Value);
                Assert.NotNull(WordPartXml.ReadPart(colorsPart, xml => new ColorsDefinition(xml)));
                Assert.NotNull(WordPartXml.ReadPart(stylePart, xml => new StyleDefinition(xml)));
                Assert.True(dataPart.ReadBytes().Length > 0);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var smartArt = document.SmartArts.Single();
                var mainPart = WordPackageXml.Main(document);
                var rel = smartArt.DrawingXml().Descendants<RelationshipIds>().First();
                var layoutPart = mainPart.GetPartById(rel.LayoutPart!)!;

                Assert.Equal(SmartArtDiagramLayoutContentType, layoutPart.ContentType);
                Assert.Equal(expectedLayoutUid, WordPartXml.ReadPart(layoutPart, xml => new LayoutDefinition(xml))?.UniqueId?.Value);
            }
        }
    }
}

namespace OfficeIMO.Tests {
    internal static class WordSmartArtTestExtensions {
        /// <summary>The SmartArt's drawing as the SDK types parse it, without moving the document onto the SDK.</summary>
        internal static DocumentFormat.OpenXml.Wordprocessing.Drawing DrawingXml(this WordSmartArt smartArt) =>
            WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(smartArt.DrawingNode);
    }
}
