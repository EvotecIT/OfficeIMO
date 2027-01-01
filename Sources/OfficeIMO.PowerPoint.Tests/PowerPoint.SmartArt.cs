using System.Diagnostics;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Drawing.Diagrams;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointSmartArtTests {
        [Fact]
        public void CanAddSmartArtAndEditNodeText() {
            string filePath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointSmartArt smartArt = slide.AddSmartArt();

                    Assert.Equal(PowerPointShapeContentType.SmartArt, smartArt.ShapeContentType);
                    Assert.Single(smartArt.NodeTexts);
                    smartArt.NodeTexts[0] = "OfficeIMO-native process";
                    Assert.Equal("OfficeIMO-native process", smartArt.NodeTexts[0]);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.Single();
                    Assert.Single(slidePart.DiagramDataParts);
                    Assert.Single(slidePart.DiagramLayoutDefinitionParts);
                    Assert.Single(slidePart.DiagramStyleParts);
                    Assert.Single(slidePart.DiagramColorsParts);

                    GraphicFrame frame = slidePart.Slide.Descendants<GraphicFrame>().Single();
                    RelationshipIds relationships = frame.Graphic!.GraphicData!.GetFirstChild<RelationshipIds>()!;
                    Assert.False(string.IsNullOrWhiteSpace(relationships.LayoutPart));
                    Assert.False(string.IsNullOrWhiteSpace(relationships.StylePart));
                    Assert.False(string.IsNullOrWhiteSpace(relationships.ColorPart));
                    Assert.False(string.IsNullOrWhiteSpace(relationships.DataPart));

                    DiagramLayoutDefinitionPart layoutPart =
                        (DiagramLayoutDefinitionPart)slidePart.GetPartById(relationships.LayoutPart!);
                    Assert.Equal("urn:microsoft.com/office/officeart/2005/8/layout/process1",
                        layoutPart.LayoutDefinition!.UniqueId!.Value);
                }

                using (PowerPointDocument reloaded = PowerPointDocument.Load(filePath)) {
                    PowerPointSmartArt smartArt = Assert.IsType<PowerPointSmartArt>(reloaded.Slides[0].Shapes.Single());
                    Assert.Equal("OfficeIMO-native process", smartArt.NodeTexts[0]);
                    Assert.Single(reloaded.Slides[0].SmartArts);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Theory]
        [InlineData(long.MaxValue, 0L)]
        [InlineData(long.MinValue, 0L)]
        [InlineData(0L, long.MaxValue)]
        [InlineData(0L, long.MinValue)]
        public void AddSmartArtRejectsOffsetsOutsideDrawingRangeBeforeMutation(
            long left, long top) {
            string filePath = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();

                    Assert.Throws<ArgumentOutOfRangeException>(() =>
                        slide.AddSmartArt(OfficeDiagramKind.Process, new[] { "Plan", "Build" }, new OfficeRect(OfficeIMO.OfficeLength.Emus(left), OfficeIMO.OfficeLength.Emus(top), OfficeIMO.OfficeLength.Emus(5486400L), OfficeIMO.OfficeLength.Emus(3200400L))));

                    Assert.Empty(slide.Shapes);
                    presentation.Save();
                }

                using PresentationDocument document =
                    PresentationDocument.Open(filePath, false);
                SlidePart slidePart = document.PresentationPart!
                    .SlideParts.Single();
                Assert.Empty(slidePart.DiagramDataParts);
                Assert.Empty(slidePart.DiagramLayoutDefinitionParts);
                Assert.Empty(slidePart.DiagramStyleParts);
                Assert.Empty(slidePart.DiagramColorsParts);
                Assert.Empty(slidePart.Slide.Descendants<GraphicFrame>());
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void ImportedSmartArtPreservesEveryNodeParagraphInSemanticExports() {
            string filePath = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(filePath)) {
                    PowerPointSmartArt authored = presentation.AddSlide()
                        .AddSmartArt();
                    authored.NodeTexts[0] = "First paragraph";
                    presentation.Save();
                }

                using (PresentationDocument document =
                       PresentationDocument.Open(filePath, true)) {
                    DiagramDataPart dataPart = document.PresentationPart!
                        .SlideParts.Single().DiagramDataParts.Single();
                    XDocument data;
                    using (Stream input = dataPart.GetStream(
                               FileMode.Open, FileAccess.Read)) {
                        data = XDocument.Load(input);
                    }
                    XNamespace dgm =
                        "http://schemas.openxmlformats.org/drawingml/2006/diagram";
                    XNamespace a =
                        "http://schemas.openxmlformats.org/drawingml/2006/main";
                    XElement textBody = data.Descendants(dgm + "pt")
                        .Where(point => point.Attribute("type") == null)
                        .Select(point => point.Element(dgm + "t")
                            ?? point.Element(dgm + "txBody"))
                        .First(body => body != null)!;
                    XElement firstParagraph = textBody.Elements(a + "p")
                        .Single();
                    XElement firstRun = firstParagraph.Elements(a + "r")
                        .Single();
                    firstRun.AddAfterSelf(new XElement(a + "br"),
                        new XElement(a + "r",
                            new XElement(a + "t", "After break")));
                    textBody.Add(new XElement(a + "p",
                        new XElement(a + "r",
                            new XElement(a + "t", "Second paragraph")),
                        new XElement(a + "endParaRPr",
                            new XAttribute("lang", "en-US"))));
                    using Stream output = dataPart.GetStream(
                        FileMode.Create, FileAccess.Write);
                    data.Save(output);
                }

                using PowerPointDocument imported =
                    PowerPointDocument.Load(filePath);
                PowerPointSmartArt smartArt = Assert.Single(
                    imported.Slides[0].SmartArts);
                Assert.Single(smartArt.NodeTexts);
                Assert.Equal("First paragraph\nAfter break\nSecond paragraph",
                    smartArt.NodeTexts[0]);
                Assert.Equal("First paragraph\nAfter break\nSecond paragraph",
                    Assert.Single(smartArt.NodeTexts));
                Assert.True(smartArt.TryGetOfficeDiagramSnapshot(
                    out OfficeDiagramSnapshot snapshot));
                Assert.Equal("First paragraph\nAfter break\nSecond paragraph",
                    Assert.Single(snapshot.Nodes));

                OfficeImageExportResult svg = imported.Slides[0].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
                // The font decides where lines wrap, so the words are read across the lines.
                string svgText = string.Join(" ", string.Join(" ", XDocument.Parse(Encoding.UTF8.GetString(svg.Bytes))
                    .DescendantNodes().OfType<XText>().Select(text => text.Value)).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
                Assert.Contains("First paragraph", svgText,
                    StringComparison.Ordinal);
                Assert.Contains("After break", svgText,
                    StringComparison.Ordinal);
                Assert.Contains("Second paragraph", svgText,
                    StringComparison.Ordinal);

                smartArt.NodeTexts[0] = "Replacement";
                Assert.Equal("Replacement", smartArt.NodeTexts[0]);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void ImportedSmartArtUsesConnectionOrderForSemanticNodes() {
            string filePath = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, new[] { "First", "Second", "Third" });
                    presentation.Save();
                }

                using (PresentationDocument document =
                       PresentationDocument.Open(filePath, true)) {
                    DiagramDataPart dataPart = document.PresentationPart!
                        .SlideParts.Single().DiagramDataParts.Single();
                    XDocument data;
                    using (Stream input = dataPart.GetStream(
                               FileMode.Open, FileAccess.Read)) {
                        data = XDocument.Load(input);
                    }
                    XNamespace dgm =
                        "http://schemas.openxmlformats.org/drawingml/2006/diagram";
                    XElement pointList = data.Descendants(dgm + "ptLst")
                        .Single();
                    XElement[] nodes = pointList.Elements(dgm + "pt")
                        .Where(point => point.Attribute("type") == null)
                        .ToArray();
                    for (int index = nodes.Length - 1; index >= 0; index--) {
                        XElement node = nodes[index];
                        node.Remove();
                        pointList.Add(node);
                    }
                    using Stream output = dataPart.GetStream(
                        FileMode.Create, FileAccess.Write);
                    data.Save(output);
                }

                using PowerPointDocument imported =
                    PowerPointDocument.Load(filePath);
                PowerPointSmartArt smartArt = Assert.Single(
                    imported.Slides[0].SmartArts);
                Assert.Equal(new[] { "First", "Second", "Third" },
                    smartArt.NodeTexts);
                Assert.Equal("First", smartArt.NodeTexts[0]);
                smartArt.NodeTexts[0] = "Updated first";
                Assert.Equal("Updated first", smartArt.NodeTexts[0]);
                Assert.True(smartArt.TryGetOfficeDiagramSnapshot(
                    out OfficeDiagramSnapshot snapshot));
                Assert.Equal(new[] { "Updated first", "Second", "Third" },
                    snapshot.Nodes);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void ImportedSmartArtWithATopologyOfItsOwnIsDrawnByItsDefinition() {
            string filePath = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Hierarchy, new[] { "Root", "Child", "Grandchild" });
                    presentation.Save();
                }

                using (PresentationDocument document =
                       PresentationDocument.Open(filePath, true)) {
                    DiagramDataPart dataPart = document.PresentationPart!
                        .SlideParts.Single().DiagramDataParts.Single();
                    XDocument data;
                    using (Stream input = dataPart.GetStream(
                               FileMode.Open, FileAccess.Read)) {
                        data = XDocument.Load(input);
                    }
                    XNamespace dgm =
                        "http://schemas.openxmlformats.org/drawingml/2006/diagram";
                    XElement[] nodePoints = data.Descendants(dgm + "pt")
                        .Where(point => point.Attribute("type") == null)
                        .ToArray();
                    string childId = (string)nodePoints[1]
                        .Attribute("modelId")!;
                    string grandchildId = (string)nodePoints[2]
                        .Attribute("modelId")!;
                    XElement grandchildConnection = data
                        .Descendants(dgm + "cxn")
                        .Single(connection => string.Equals(
                            (string?)connection.Attribute("destId"),
                            grandchildId, StringComparison.Ordinal));
                    grandchildConnection.SetAttributeValue("srcId", childId);
                    using Stream output = dataPart.GetStream(
                        FileMode.Create, FileAccess.Write);
                    data.Save(output);
                }

                using PowerPointDocument imported =
                    PowerPointDocument.Load(filePath);
                PowerPointSmartArt smartArt = Assert.Single(
                    imported.Slides[0].SmartArts);
                Assert.False(smartArt.TryGetOfficeDiagramSnapshot(out _));

                OfficeImageExportResult svg = imported.Slides[0].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
                Assert.DoesNotContain(svg.Diagnostics, diagnostic =>
                    diagnostic.Message.Contains("semantic node data",
                        StringComparison.OrdinalIgnoreCase));
                Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape drawing, out string? reason), reason);
                double TopOf(string text) => drawing.Shapes.OfType<PowerPointTextBox>().Single(shape => shape.Text == text).Top.ToPoints();
                Assert.True(TopOf("Root") < TopOf("Child") && TopOf("Child") < TopOf("Grandchild"));
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

#if POWERPOINT_PERFORMANCE_EVIDENCE
        [Fact]
#else
        [Fact(Skip = "Opt-in measurement: build with PowerPointPerformanceEvidence=true.")]
#endif
        [Trait("Category", "Performance")]
        public void ImportedSmartArtRejectsLargeUnrepresentableTopologyWithoutQuadraticScan() {
            string filePath = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");
            const int extraNodeCount = 20000;

            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, new[] { "Original" });
                    presentation.Save();
                }

                using (PresentationDocument document =
                       PresentationDocument.Open(filePath, true)) {
                    DiagramDataPart dataPart = document.PresentationPart!
                        .SlideParts.Single().DiagramDataParts.Single();
                    XDocument data;
                    using (Stream input = dataPart.GetStream(
                               FileMode.Open, FileAccess.Read)) {
                        data = XDocument.Load(input);
                    }
                    XNamespace dgm =
                        "http://schemas.openxmlformats.org/drawingml/2006/diagram";
                    XNamespace a =
                        "http://schemas.openxmlformats.org/drawingml/2006/main";
                    XElement pointList = data.Descendants(dgm + "ptLst").Single();
                    for (int index = 0; index < extraNodeCount; index++) {
                        pointList.Add(new XElement(dgm + "pt",
                            new XAttribute("modelId", "hostile-" + index),
                            new XElement(dgm + "t",
                                new XElement(a + "p",
                                    new XElement(a + "r",
                                        new XElement(a + "t", "x"))))));
                    }
                    using Stream output = dataPart.GetStream(
                        FileMode.Create, FileAccess.Write);
                    data.Save(output);
                }

                using PowerPointDocument imported =
                    PowerPointDocument.Load(filePath);
                PowerPointSmartArt smartArt = Assert.Single(
                    imported.Slides[0].SmartArts);
                Stopwatch stopwatch = Stopwatch.StartNew();

                Assert.False(smartArt.TryGetOfficeDiagramSnapshot(out _));

                stopwatch.Stop();
                Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10),
                    $"Topology rejection took {stopwatch.Elapsed}.");
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

#if POWERPOINT_PERFORMANCE_EVIDENCE
        [Trait("Category", "Performance")]
#endif
        [Fact]
        public void ImportedSmartArtOrdersDeepConnectedTopologyWithoutRecursiveStackGrowth() {
            string filePath = Path.Combine(Path.GetTempPath(),
                Guid.NewGuid() + ".pptx");
            const int extraNodeCount = 20000;

            try {
                using (PowerPointDocument presentation =
                       PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddSmartArt(OfficeDiagramKind.Process, new[] { "Original" });
                    presentation.Save();
                }

                using (PresentationDocument document =
                       PresentationDocument.Open(filePath, true)) {
                    DiagramDataPart dataPart = document.PresentationPart!
                        .SlideParts.Single().DiagramDataParts.Single();
                    XDocument data;
                    using (Stream input = dataPart.GetStream(
                               FileMode.Open, FileAccess.Read)) {
                        data = XDocument.Load(input);
                    }
                    XNamespace dgm =
                        "http://schemas.openxmlformats.org/drawingml/2006/diagram";
                    XNamespace a =
                        "http://schemas.openxmlformats.org/drawingml/2006/main";
                    XElement pointList = data.Descendants(dgm + "ptLst").Single();
                    XElement connectionList = data.Descendants(dgm + "cxnLst").Single();
                    string previousNodeId = (string?)pointList.Elements(dgm + "pt")
                        .Single(point => point.Attribute("type") == null)
                        .Attribute("modelId")
                        ?? throw new InvalidOperationException(
                            "Generated SmartArt node has no model identifier.");

                    for (int index = 0; index < extraNodeCount; index++) {
                        string nodeId = "deep-node-" + index;
                        pointList.Add(new XElement(dgm + "pt",
                            new XAttribute("modelId", nodeId),
                            new XElement(dgm + "t",
                                new XElement(a + "p",
                                    new XElement(a + "r",
                                        new XElement(a + "t", "Node " + index))))));
                        connectionList.Add(new XElement(dgm + "cxn",
                            new XAttribute("modelId", "deep-connection-" + index),
                            new XAttribute("type", "parOf"),
                            new XAttribute("srcId", previousNodeId),
                            new XAttribute("destId", nodeId),
                            new XAttribute("srcOrd", index),
                            new XAttribute("destOrd", 0)));
                        previousNodeId = nodeId;
                    }
                    using Stream output = dataPart.GetStream(
                        FileMode.Create, FileAccess.Write);
                    data.Save(output);
                }

                using PowerPointDocument imported =
                    PowerPointDocument.Load(filePath);
                PowerPointSmartArt smartArt = Assert.Single(
                    imported.Slides[0].SmartArts);
#if POWERPOINT_PERFORMANCE_EVIDENCE
                Stopwatch stopwatch = Stopwatch.StartNew();
#endif
                Assert.Equal("Node 19999", smartArt.NodeTexts[extraNodeCount]);
#if POWERPOINT_PERFORMANCE_EVIDENCE
                stopwatch.Stop();
                Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10),
                    $"Deep topology ordering took {stopwatch.Elapsed}.");
#endif
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }
    }
}
