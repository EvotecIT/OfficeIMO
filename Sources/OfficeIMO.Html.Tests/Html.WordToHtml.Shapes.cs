using AngleSharp.Dom;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // Word shapes and shape groups were dropped from HTML without a diagnostic.
        [Fact]
        public void Test_WordToHtml_VmlShapeBesideTextIsDrawnAsAnImageInItsParagraph() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Before ").AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(50), new WordShapeOptions { FillColor = OfficeColor.Parse("#FF0000"), Vml = true });
            var diagnostics = new List<string>();

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            }));

            IElement paragraph = Assert.Single(body.Children);
            Assert.Equal("Before", paragraph.TextContent.Trim());
            IElement image = Assert.Single(paragraph.QuerySelectorAll("img"));
            Assert.Equal("133", image.GetAttribute("width"));
            Assert.Equal("67", image.GetAttribute("height"));
            string svg = DecodeSvgImage(image);
            Assert.Contains("<rect", svg, StringComparison.Ordinal);
            Assert.Contains("fill=\"#FF0000\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("word-shape-rendered-as-image", diagnostics);
        }

        [Fact]
        public void Test_WordToHtml_DrawingShapeKeepsItsGeometryAndFill() {
            using WordDocument document = WordDocument.Create();
            WordShape shape = document.AddParagraph().AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Points(80), OfficeLength.Points(40));
            shape.FillColor = OfficeColor.Parse("#00AA00");

            string svg = DecodeSvgImage(Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img")));

            Assert.Contains("<ellipse", svg, StringComparison.Ordinal);
            Assert.Contains("fill=\"#00AA00\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_AnchoredShapeWithSquareWrappingFloatsBesideItsParagraph() {
            using WordDocument document = WordDocument.Create();
            WordShape shape = document.AddParagraph("Wrapped text.").AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(80), OfficeLength.Points(40));
            shape.FillColor = OfficeColor.Parse("#336699");
            WordWrapTextImage.Write(shape.ShapeDrawingNode, WordTextWrapping.Square, nullAllowedOnInline: false);
            shape.ShapeDrawingNode.Child(WordXml.Wp, "anchor").Child(WordXml.Wp, "positionH").Child(WordXml.Wp, "align").SetInnerText("right");

            IElement image = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img"));

            Assert.Contains("float:right", image.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_VmlLineIsDrawnBetweenItsEnds() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddLine(OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(120), OfficeLength.Points(0),
                OfficeColor.Parse("#0000FF"), OfficeLength.Points(2));

            string svg = DecodeSvgImage(Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img")));

            Assert.Contains("stroke=\"#0000FF\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("stroke-width=\"2\"", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_ShapeGroupIsOneDrawingOfItsShapesAtTheirPlaces() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Group: ").AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(30)) {
                    FillColor = OfficeColor.Parse("#0000FF")
                },
                new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(70), OfficeLength.Points(10), OfficeLength.Points(40), OfficeLength.Points(40)) {
                    FillColor = OfficeColor.Parse("#FFFF00")
                },
            });

            IElement paragraph = Assert.Single(ParseBody(document.ToHtml()).Children);
            IElement image = Assert.Single(paragraph.QuerySelectorAll("img"));
            string svg = DecodeSvgImage(image);

            Assert.Equal("147", image.GetAttribute("width"));
            Assert.Contains("<rect x=\"0\" y=\"0\" width=\"60\" height=\"30\" fill=\"#0000FF\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("<ellipse cx=\"90\" cy=\"30\" rx=\"20\" ry=\"20\" fill=\"#FFFF00\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ShapeGroupTextBoxIsLaidOverTheDrawingAsDocumentText() {
            using WordDocument document = WordDocument.Create();
            WordShapeGroup group = document.AddParagraph("Anchor text.").AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(100), OfficeLength.Points(40)),
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(50), OfficeLength.Points(80), OfficeLength.Points(30)),
            });
            var labelledShape = group.DrawingNode.DescendantElements(WordXml.Wps, "wsp").Last();
            var bodyProperties = labelledShape.Elements(WordXml.Wps, "bodyPr").First();
            var textBox = labelledShape.InsertBefore(labelledShape.CreateElement(WordXml.Wps, "txbx", "wps"), bodyProperties);
            var run = textBox.Append(textBox.CreateElement(WordXml.W, "txbxContent"))
                .Append(textBox.CreateElement(WordXml.W, "p"))
                .Append(textBox.CreateElement(WordXml.W, "r"));
            run.Append(run.CreateElement(WordXml.W, "rPr")).Append(run.CreateElement(WordXml.W, "b"));
            run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("Label");

            IElement body = ParseBody(document.ToHtml());

            Assert.Equal(new[] { "p", "div" }, body.Children.Select(_ => _.LocalName).ToArray());
            Assert.Equal("Anchor text.", body.Children[0].TextContent);
            IElement groupBlock = body.Children[1];
            Assert.Equal("officeimo-shape-group", groupBlock.ClassName);
            Assert.StartsWith("position:relative;width:100pt;height:80pt", groupBlock.GetAttribute("style"), StringComparison.Ordinal);
            Assert.NotNull(groupBlock.QuerySelector("img"));
            IElement label = Assert.Single(groupBlock.QuerySelectorAll("div.officeimo-textbox"));
            Assert.StartsWith("position:absolute;left:20pt;top:50pt;width:80pt;height:30pt", label.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Label", label.QuerySelector("p > strong")?.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_VmlPolygonWithoutAStoredSizeIsDrawnAtItsPoints() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddPolygon("10,10 60,10 60,40 10,40", OfficeColor.Parse("#FF0000"), OfficeColor.Parse("#000000"));

            IElement image = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img"));
            string svg = DecodeSvgImage(image);

            Assert.Contains("<path", svg, StringComparison.Ordinal);
            Assert.Contains("fill=\"#FF0000\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Equal("68", image.GetAttribute("width"));
        }

        [Fact]
        public void Test_WordToHtml_VmlPolylineAlongOneLineIsDrawnAsItsOutline() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Before").AddPolygon("0,0 10,0 20,0", OfficeColor.Parse("#FFFFFF"), OfficeColor.Parse("#0000FF"));

            IElement paragraph = Assert.Single(ParseBody(document.ToHtml()).Children);
            string svg = DecodeSvgImage(Assert.Single(paragraph.QuerySelectorAll("img")));

            Assert.Equal("Before", paragraph.TextContent.Trim());
            Assert.Contains("stroke=\"#0000FF\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_ShapeGroupChildEndingAtTheGroupEdgeIsDrawn() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Emus(83336), OfficeLength.Emus(12700)) {
                    FillColor = OfficeColor.Parse("#00FF00")
                },
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Emus(83336), OfficeLength.Zero, OfficeLength.Emus(166674), OfficeLength.Emus(12700)) {
                    FillColor = OfficeColor.Parse("#FF0000")
                },
            });

            string svg = DecodeSvgImage(Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img")));

            Assert.Contains("fill=\"#FF0000\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_RotatedShapeGroupTurnsAsAWhole() {
            using WordDocument document = WordDocument.Create();
            WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(60), OfficeLength.Points(30)) {
                    FillColor = OfficeColor.Parse("#0000FF")
                },
                new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(70), OfficeLength.Zero, OfficeLength.Points(30), OfficeLength.Points(30)),
            });
            group.DrawingNode.DescendantElements(WordXml.Wpg, "grpSpPr").First().Child(WordXml.A, "xfrm").SetInt64Attribute("rot", 5400000L);

            IElement image = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img"));

            Assert.Contains("transform:rotate(90deg)", image.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_NestedRotatedShapeGroupTurnsItsTextBoxesAboutItsCenter() {
            using WordDocument document = WordDocument.Create();
            WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(100), OfficeLength.Points(20)),
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(20)),
            });
            // Both shapes move into a nested group with the same frame, turned a quarter turn about its center (50pt, 10pt).
            var outer = group.DrawingNode.DescendantElements(WordXml.Wpg, "wgp").First();
            var shapes = outer.Elements(WordXml.Wps, "wsp").ToArray();
            var nested = outer.Append(outer.CreateElement(WordXml.Wpg, "grpSp", "wpg"));
            nested.Append(nested.CreateElement(WordXml.Wpg, "cNvGrpSpPr", "wpg"));
            nested.Append(outer.Elements(WordXml.Wpg, "grpSpPr").First().Clone()).Child(WordXml.A, "xfrm").SetInt64Attribute("rot", 5400000L);
            foreach (var shape in shapes) {
                shape.Remove();
                nested.Append(shape);
            }
            var labelled = shapes[1];
            var textBox = labelled.InsertBefore(labelled.CreateElement(WordXml.Wps, "txbx", "wps"), labelled.Elements(WordXml.Wps, "bodyPr").First());
            textBox.Append(textBox.CreateElement(WordXml.W, "txbxContent")).Append(textBox.CreateElement(WordXml.W, "p"))
                .Append(textBox.CreateElement(WordXml.W, "r")).Append(textBox.CreateElement(WordXml.W, "t")).SetInnerText("Label");

            IElement label = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("div.officeimo-shape-group div.officeimo-textbox"));

            // The box's center (10pt, 10pt) turns to (50pt, -30pt).
            Assert.StartsWith("position:absolute;left:40pt;top:-40pt;width:20pt;height:20pt", label.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Contains("transform:rotate(90deg)", label.GetAttribute("style"), StringComparison.Ordinal);
        }

        // A diagram is its shapes with text over them. One without a layout to follow or a stored drawing is a picture that its labels describe.
        [Theory]
        [InlineData(WordSmartArtType.BasicProcess, false, null)]
        [InlineData(WordSmartArtType.CustomSmartArt1, true, "word-smart-art-simplified")]
        [InlineData(WordSmartArtType.BasicProcess, true, "word-smart-art-layout-approximated")]
        public void Test_WordToHtml_SmartArtIsDrawnWithItsText(object type, bool unknownLayout, string? reported) {
            using WordDocument document = WordDocument.Create();
            WordSmartArt smartArt = document.AddParagraph("Before ").AddSmartArt((WordSmartArtType)type);
            document.Paragraphs.Single(paragraph => paragraph.IsSmartArt).Alignment = OfficeAlignment.Center;
            string[] labels = Enumerable.Range(0, smartArt.NodeCount).Select(index => "Node" + index).ToArray();
            smartArt.ReplaceTexts(labels);
            if (unknownLayout) {
                var layout = Assert.Single(WordPackageXml.Parts(document, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout"));
                System.Xml.Linq.XDocument definition = WordPackageXml.XDocument(layout);
                foreach (var algorithm in definition.Descendants().Where(element => element.Name.LocalName == "alg")) algorithm.SetAttributeValue("type", "unknown");
                WordPackageXml.Replace(layout, System.Text.Encoding.UTF8.GetBytes(definition.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)));
            }
            var diagnostics = new List<string>();

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            }));

            Assert.Equal("Before", body.Children[0].TextContent.Trim());
            IElement image = Assert.Single(body.QuerySelectorAll("img"));
            if (reported != "word-smart-art-layout-approximated") {
                IElement diagram = Assert.Single(body.QuerySelectorAll("div.officeimo-shape-group"));
                Assert.EndsWith("margin:0 auto", diagram.GetAttribute("style"), StringComparison.Ordinal);
                Assert.Equal(labels, diagram.QuerySelectorAll("div.officeimo-textbox").Select(box => box.TextContent.Trim()));
                Assert.Contains("<rect", DecodeSvgImage(image), StringComparison.Ordinal);
            } else {
                Assert.Equal(string.Join(", ", labels), image.GetAttribute("alt"));
            }
            Assert.Equal(reported == null ? Array.Empty<string>() : new[] { reported }, diagnostics.Where(code => code.StartsWith("word-smart-art", StringComparison.Ordinal)).Distinct());
        }

        [Fact]
        public void Test_WordToHtml_SmartArtKeepsTheTextOfItsRun() {
            using WordDocument document = WordDocument.Create();
            WordSmartArt smartArt = document.AddParagraph("Before ").AddSmartArt(WordSmartArtType.CustomSmartArt1);
            smartArt.ReplaceTexts(Enumerable.Range(0, smartArt.NodeCount).Select(index => "Node" + index).ToArray());
            var run = document.Paragraphs.Single(paragraph => paragraph.IsSmartArt).RunNode();
            run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("beside");

            IElement body = ParseBody(document.ToHtml());

            Assert.Contains("beside", body.TextContent, StringComparison.Ordinal);
            Assert.Single(body.QuerySelectorAll("div.officeimo-shape-group"));
        }

        [Fact]
        public void Test_WordToHtml_GradientBetweenInnerStopsKeepsTheirColorsToTheEnds() {
            using WordDocument document = WordDocument.Create();
            WordShape shape = document.AddParagraph().AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(80), OfficeLength.Points(40));
            shape.FillColor = OfficeColor.Parse("#00AA00");
            var solid = shape.ShapeDrawingNode.DescendantElements().First(node => node.Is(WordXml.A, "solidFill") && node.Parent.LocalName == "spPr");
            var fill = solid.Parent.InsertBefore(solid.CreateElement(WordXml.A, "gradFill"), solid);
            solid.Remove();
            var stops = fill.Append(fill.CreateElement(WordXml.A, "gsLst"));
            foreach ((string position, string color) in new[] { ("25000", "FF0000"), ("75000", "0000FF") }) {
                var stop = stops.Append(stops.CreateElement(WordXml.A, "gs"));
                stop.SetAttribute("pos", position);
                stop.Append(stop.CreateElement(WordXml.A, "srgbClr")).SetAttribute("val", color);
            }
            fill.Append(fill.CreateElement(WordXml.A, "lin")).SetAttribute("ang", "0");

            string svg = DecodeSvgImage(Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img")));

            Assert.Contains("linearGradient", svg, StringComparison.Ordinal);
            Assert.Contains("#FF0000", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_WordToHtml_CubeInAGroupShadesItsGradientOnEachFace() {
            using WordDocument document = WordDocument.Create();
            WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Cube, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(200), OfficeLength.Points(50)) {
                    FillColor = OfficeColor.Parse("#00AA00")
                },
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(210), OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(50)),
            });
            var solid = group.DrawingNode.DescendantElements().First(node => node.Is(WordXml.A, "solidFill") && node.Parent.LocalName == "spPr");
            var fill = solid.Parent.InsertBefore(solid.CreateElement(WordXml.A, "gradFill"), solid);
            solid.Remove();
            var stops = fill.Append(fill.CreateElement(WordXml.A, "gsLst"));
            foreach ((string position, string color) in new[] { ("0", "800000"), ("100000", "000080") }) {
                var stop = stops.Append(stops.CreateElement(WordXml.A, "gs"));
                stop.SetAttribute("pos", position);
                stop.Append(stop.CreateElement(WordXml.A, "srgbClr")).SetAttribute("val", color);
            }
            fill.Append(fill.CreateElement(WordXml.A, "lin")).SetAttribute("ang", "2700000");

            string svg = DecodeSvgImage(Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img")));

            var gradients = System.Text.RegularExpressions.Regex.Matches(svg, "<linearGradient.*?</linearGradient>", System.Text.RegularExpressions.RegexOptions.Singleline)
                .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Value).ToList();
            Assert.Equal(3, gradients.Select(gradient => System.Text.RegularExpressions.Regex.Match(gradient, "stop-color=\"(#[0-9A-Fa-f]{6})").Groups[1].Value).Distinct().Count());
        }

        // A picture that many shapes show counts each time it is drawn, so that a small file cannot make an endless page.
        [Fact]
        public void Test_WordShapeGroup_LimitsThePicturesItDraws() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            WordShapeGroup group = paragraph.AddShapeGroup(Enumerable.Range(0, 30).Select(index =>
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(index * 20), OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(20)) {
                    FillColor = OfficeColor.Parse("#00AA00")
                }).ToArray());
            var random = new Random(1);
            var noise = new OfficeRasterImage(1000, 1000, OfficeColor.White);
            for (int y = 0; y < noise.Height; y++)
                for (int x = 0; x < noise.Width; x++) noise.SetPixel(x, y, OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
            byte[] picture = OfficePngWriter.Encode(noise);
            string id = WordPackageView.For(document).Main!.AddImagePart("image/png", picture);
            foreach (var solid in group.DrawingNode.DescendantElements().Where(node => node.Is(WordXml.A, "solidFill") && node.Parent.LocalName == "spPr").ToList()) {
                var fill = solid.Parent.InsertBefore(solid.CreateElement(WordXml.A, "blipFill"), solid);
                solid.Remove();
                fill.Append(fill.CreateElement(WordXml.A, "blip")).SetAttribute(WordXml.R, "embed", id);
                fill.Append(fill.CreateElement(WordXml.A, "stretch"));
            }

            OfficeDrawing scene = WordShapeDrawing.CreateGroupDrawing(paragraph, group.DrawingNode, 600D, 20D, new List<WordShapeGroupTextBox>(), out bool omitted, default)!;

            Assert.True(omitted);
            Assert.Equal(64 * 1024 * 1024 / picture.Length, scene.Elements.OfType<OfficeDrawingEffectGroup>().Count());
        }

        private static string DecodeSvgImage(IElement image) {
            const string prefix = "data:image/svg+xml;base64,";
            string source = image.GetAttribute("src") ?? string.Empty;
            Assert.StartsWith(prefix, source, StringComparison.Ordinal);
            return System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(source.Substring(prefix.Length)));
        }

        // A column-relative offset is measured against the column, not the whole text area: in two 230pt columns a
        // 40pt shape 180pt into its column sits right of the column's middle.
        [Fact]
        public void Test_WordToHtml_ColumnRelativeShapeFloatsByTheColumnsMiddle() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].ColumnCount = 2;
            document.Sections[0].ColumnsSpace = OfficeLength.Points(8);
            WordShape shape = document.AddParagraph("Wrapped text.").AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(40), OfficeLength.Points(40));
            shape.FillColor = OfficeColor.Parse("#336699");
            PlaceAt(shape, "column", OfficeLength.Points(180));

            IElement image = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img"));

            Assert.Contains("float:right", image.GetAttribute("style"), StringComparison.Ordinal);
        }

        // A header spans the text width over a body set in columns, so a column-relative offset there is measured
        // against the whole text area: a 40pt shape 180pt in sits left of its middle.
        [Fact]
        public void Test_WordToHtml_ColumnRelativeShapeInAHeaderFloatsByTheTextAreasMiddle() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].ColumnCount = 2;
            document.Sections[0].ColumnsSpace = OfficeLength.Points(8);
            document.AddParagraph("Body.");
            WordShape shape = document.Sections[0].PageSetup.Header.AddParagraph("Header text.").AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(40), OfficeLength.Points(40));
            shape.FillColor = OfficeColor.Parse("#336699");
            PlaceAt(shape, "column", OfficeLength.Points(180));

            IElement image = Assert.Single(ParseBody(document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true })).QuerySelectorAll("img"));

            Assert.Contains("float:left", image.GetAttribute("style"), StringComparison.Ordinal);
        }

        // The drawing is padded for its outline, but the shape sits where its own extent puts it: an 80pt shape whose
        // middle is at 233.9pt of a 468pt text area is left of centre.
        [Fact]
        public void Test_WordToHtml_OutlinedShapeFloatsByItsOwnWidth() {
            using WordDocument document = WordDocument.Create();
            WordShape shape = document.AddParagraph("Wrapped text.").AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(80), OfficeLength.Points(40));
            shape.FillColor = OfficeColor.Parse("#336699");
            shape.StrokeColor = OfficeColor.Parse("#000000");
            shape.StrokeWidth = OfficeLength.Points(2);
            PlaceAt(shape, "margin", OfficeLength.Points(193.9));

            IElement image = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("img"));

            Assert.Contains("float:left", image.GetAttribute("style"), StringComparison.Ordinal);
        }

        // A line whose ends meet has nothing to draw; the rest of its group is still drawn.
        [Fact]
        public void Test_WordToHtml_ShapeGroupLineWithMeetingEndsIsLeftOut() {
            using WordDocument document = WordDocument.Create();
            WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(30)) {
                    FillColor = OfficeColor.Parse("#0000FF")
                },
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(70), OfficeLength.Points(10), OfficeLength.Points(40), OfficeLength.Points(40)),
            });
            var properties = group.DrawingNode.DescendantElements(WordXml.Wps, "wsp").Last().Elements(WordXml.Wps, "spPr").First();
            properties.Child(WordXml.A, "prstGeom").SetAttribute("prst", "line");
            var extent = properties.Child(WordXml.A, "xfrm").Child(WordXml.A, "ext");
            extent.SetAttribute("cx", "0");
            extent.SetAttribute("cy", "0");
            var diagnostics = new List<string>();

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            }));

            Assert.Contains("<rect", DecodeSvgImage(Assert.Single(body.QuerySelectorAll("img"))), StringComparison.Ordinal);
            Assert.Contains("word-shape-group-content-omitted", diagnostics);
        }

        // A text box with a custom frame keeps its text over the group's drawing, but its frame is still missing.
        [Fact]
        public void Test_WordToHtml_ShapeGroupTextBoxWithACustomFrameReportsTheFrame() {
            using WordDocument document = WordDocument.Create();
            WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(100), OfficeLength.Points(40)),
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(50), OfficeLength.Points(80), OfficeLength.Points(30)),
            });
            var labelledShape = group.DrawingNode.DescendantElements(WordXml.Wps, "wsp").Last();
            var properties = labelledShape.Elements(WordXml.Wps, "spPr").First();
            var preset = properties.Child(WordXml.A, "prstGeom");
            preset.InsertAfterSelf(properties.CreateElement(WordXml.A, "custGeom"));
            preset.Remove();
            var textBox = labelledShape.InsertBefore(labelledShape.CreateElement(WordXml.Wps, "txbx", "wps"), labelledShape.Elements(WordXml.Wps, "bodyPr").First());
            textBox.Append(textBox.CreateElement(WordXml.W, "txbxContent")).Append(textBox.CreateElement(WordXml.W, "p"))
                .Append(textBox.CreateElement(WordXml.W, "r")).Append(textBox.CreateElement(WordXml.W, "t")).SetInnerText("Label");
            var diagnostics = new List<string>();

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            }));

            Assert.Equal("Label", body.QuerySelector("div.officeimo-textbox")?.TextContent.Trim());
            Assert.Contains("word-shape-group-content-omitted", diagnostics);
        }

        private static void PlaceAt(WordShape shape, string relativeFrom, OfficeLength offset) {
            WordWrapTextImage.Write(shape.ShapeDrawingNode, WordTextWrapping.Square, nullAllowedOnInline: false);
            var position = shape.ShapeDrawingNode.Child(WordXml.Wp, "anchor").Child(WordXml.Wp, "positionH");
            position.SetAttribute("relativeFrom", relativeFrom);
            position.Child(WordXml.Wp, "align").Remove();
            position.Append(position.CreateElement(WordXml.Wp, "posOffset")).SetInnerText(Convert.ToInt64(offset.ToEmus()).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }
}
