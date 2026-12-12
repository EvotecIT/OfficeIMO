using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using A = DocumentFormat.OpenXml.Drawing;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests {
    public class PowerPointPowerPointVisioRoadmapTests {
        [Fact]
        public void ThreeDimensionalSeriesShapeFlattensOnlyWithThreeDimensionalFamily() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointChart chart = presentation.AddSlide().AddChart();
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plot = markup.GetFirstChild<C.Chart>()!.PlotArea!;
            C.BarChart bar = plot.GetFirstChild<C.BarChart>()!;
            C.BarChartSeries series = bar.Elements<C.BarChartSeries>().First();
            // Keep the authored fill explicit: an automatic native series colour
            // cannot be projected faithfully into a static chart snapshot.
            series.AddChild(new C.ChartShapeProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "4472C4" }),
                new A.Shape3DType(new A.BevelTop())), true);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            var advanced = new C.Bar3DChart(bar.ChildElements.Select(child => child.CloneNode(true)));
            plot.ReplaceChild(advanced, bar);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Theory]
        [InlineData("bar3DChart", OfficeChartType.BarStacked100)]
        [InlineData("line3DChart", OfficeChartType.LineStacked)]
        [InlineData("area3DChart", OfficeChartType.AreaStacked100)]
        [InlineData("pie3DChart", OfficeChartType.Pie)]
        [InlineData("ofPieChart", OfficeChartType.Pie)]
        [InlineData("stockChart", OfficeChartType.Line)]
        [InlineData("surfaceChart", OfficeChartType.Line)]
        [InlineData("surface3DChart", OfficeChartType.Line)]
        public void AdvancedChartProjectionRetainsRepresentableFamilySemantics(
            string family, OfficeChartType expected) {
            OpenXmlElement group = family switch {
                "bar3DChart" => new C.Bar3DChart(
                    new C.BarDirection { Val = C.BarDirectionValues.Bar },
                    new C.BarGrouping { Val = C.BarGroupingValues.PercentStacked }),
                "line3DChart" => new C.Line3DChart(
                    new C.Grouping { Val = C.GroupingValues.Stacked }),
                "area3DChart" => new C.Area3DChart(
                    new C.Grouping { Val = C.GroupingValues.PercentStacked }),
                "pie3DChart" => new C.Pie3DChart(),
                "ofPieChart" => new C.OfPieChart(),
                "stockChart" => new C.StockChart(),
                "surfaceChart" => new C.SurfaceChart(),
                "surface3DChart" => new C.Surface3DChart(),
                _ => throw new InvalidOperationException()
            };
            Assert.Equal(expected, PowerPointChart.GetAdvancedProjection(PowerPointPackageFixture.ReadNode(group)));
        }

        [Fact]
        public void AdvancedImportedChartEditsCachesWithoutReplacingNativeFamily() {
            using var stream = new MemoryStream();
            using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
                PowerPointChart chart = presentation.AddSlide().AddChart();
                C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
                C.PlotArea plot = markup.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
                C.BarChart bar = plot.GetFirstChild<C.BarChart>()!;
                var advanced = new C.Bar3DChart();
                foreach (var child in bar.ChildElements.ToArray()) advanced.Append(child.CloneNode(true));
                advanced.GetFirstChild<C.BarDirection>()!.Val = C.BarDirectionValues.Bar;
                advanced.GetFirstChild<C.BarGrouping>()!.Val = C.BarGroupingValues.PercentStacked;
                plot.ReplaceChild(advanced, bar);

                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                PowerPointImportedChartReport report = chart.InspectImportedContent();
                Assert.Equal("bar3DChart", report.Family);
                Assert.Equal(PowerPointImportedChartSupport.EditableWithProjectedRendering, report.Support);
                Assert.Equal(OfficeChartType.BarStacked100, report.ExportProjection);

                Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot before));
                OfficeSeries[] replacementSeries = before.Data.Series
                    .Select((series, index) => new OfficeSeries(
                        index == 0 ? "Revenue" : series.Name,
                        new[] { 10D + index, 20D + index })).ToArray();
                chart.UpdateData(new OfficeChartData(new[] { "North", "South" },
                    replacementSeries));
                plot = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.PlotArea!;
                advanced = Assert.IsType<C.Bar3DChart>(plot.GetFirstChild<C.Bar3DChart>());
                Assert.Null(plot.GetFirstChild<C.BarChart>());
                Assert.Equal("Revenue", advanced.Descendants<C.StringPoint>().First().NumericValue!.Text);
                Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                Assert.Equal(OfficeChartType.BarStacked100, snapshot.ChartKind);
                Assert.Contains("semantic projection", report.Diagnostics.Single(), StringComparison.OrdinalIgnoreCase);
                OfficeImageExportResult svg = presentation.Slides[0]
                    .ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
                Assert.NotEmpty(svg.Bytes);
                Assert.Contains("Revenue", System.Text.Encoding.UTF8.GetString(svg.Bytes),
                    StringComparison.Ordinal);
                byte[] pdf = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
                Assert.True(pdf.Length > 100);
                Assert.Equal("%PDF-", System.Text.Encoding.ASCII.GetString(pdf, 0, 5));
            }
        }

        [Fact]
        public void SmartArtTopologyCanReorderProcessButRejectsMeaningChangingParent() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSmartArt smartArt = presentation.AddSlide().AddSmartArt(
                PowerPointSmartArtType.BasicProcess, new[] { "Plan", "Build", "Ship" });
            Assert.True(smartArt.TryGetTopology(out PowerPointSmartArtTopology topology, out string diagnostic), diagnostic);
            PowerPointSmartArtNode[] reordered = topology.Nodes.Reverse().ToArray();
            for (uint index = 0; index < reordered.Length; index++) reordered[index].Order = index;
            smartArt.UpdateTopology(reordered);
            Assert.Equal(new[] { "Ship", "Build", "Plan" }, smartArt.GetNodeTexts());
            reordered[0].ParentId = reordered[1].Id;
            Assert.Throws<InvalidOperationException>(() => smartArt.UpdateTopology(reordered));
        }

        [Fact]
        public void AdvancedChartWithoutEditableWorkbookIsDiagnosedAndLeftUnchanged() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointChart chart = presentation.AddSlide().AddChart();
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plot = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BarChart bar = plot.GetFirstChild<C.BarChart>()!;
            var advanced = new C.Bar3DChart();
            foreach (OpenXmlElement child in bar.ChildElements.ToArray())
                advanced.Append(child.CloneNode(true));
            plot.ReplaceChild(advanced, bar);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            using var fixture = PowerPointPackageFixture.LoadEdited(presentation, package => {
                var nativeChart = package.PresentationPart!.SlideParts.Single().ChartParts.Single();
                nativeChart.DeletePart(Assert.Single(nativeChart.GetPartsOfType<EmbeddedPackagePart>()));
            });
            chart = fixture.Slides.Single().Charts.Single();
            byte[] before = chart.ChartPartRef.ReadBytes();

            PowerPointImportedChartReport report = chart.InspectImportedContent();
            Assert.Equal(PowerPointImportedChartSupport.PreservationOnly, report.Support);
            Assert.Contains(report.Diagnostics, detail => detail.Contains(
                "no single referenced embedded workbook",
                StringComparison.OrdinalIgnoreCase));
            Assert.Throws<NotSupportedException>(() => chart.UpdateData(
                new OfficeChartData(new[] { "A" },
                    new[] { new OfficeSeries("S", new[] { 1D }) })));
            Assert.Equal(before, chart.ChartPartRef.ReadBytes());
        }

        [Fact]
        public void AdvancedChartRejectsRicherReferencedWorkbookWithoutMutation() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointChart chart = presentation.AddSlide().AddChart();
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plot = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BarChart bar = plot.GetFirstChild<C.BarChart>()!;
            var advanced = new C.Bar3DChart();
            foreach (OpenXmlElement child in bar.ChildElements.ToArray())
                advanced.Append(child.CloneNode(true));
            plot.ReplaceChild(advanced, bar);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            var embedded = chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType);
            using var workbookBytes = new MemoryStream();
            PowerPointPackageFixture.WriteBytes(workbookBytes, embedded.ReadBytes());
            workbookBytes.Position = 0;
            using (SpreadsheetDocument workbook = SpreadsheetDocument.Open(
                       workbookBytes, true)) {
                WorksheetPart extra = workbook.WorkbookPart!.AddNewPart<WorksheetPart>();
                extra.Worksheet = new S.Worksheet(new S.SheetData());
                workbook.WorkbookPart.Workbook.Sheets!.Append(new S.Sheet {
                    Id = workbook.WorkbookPart.GetIdOfPart(extra),
                    Name = "Producer Details", SheetId = 2U
                });
                workbook.WorkbookPart.Workbook.Save();
            }
            byte[] richer = workbookBytes.ToArray();
            embedded.ReplaceBytes(richer);

            PowerPointImportedChartReport report = chart.InspectImportedContent();
            Assert.Equal(PowerPointImportedChartSupport.PreservationOnly,
                report.Support);
            Assert.Contains("richer", report.Diagnostics.Single(),
                StringComparison.OrdinalIgnoreCase);
            Assert.Throws<NotSupportedException>(() => chart.UpdateData(
                new OfficeChartData(new[] { "A" }, new[] {
                    new OfficeSeries("S", new[] { 1D })
                })));
            Assert.Equal(richer, embedded.ReadBytes());
        }

        [Fact]
        public void MixedChartWithAdvancedGroupIsPreservationOnlyInsteadOfPartialProjection() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointChart chart = presentation.AddSlide().AddChart();
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plot = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BarChart bar = plot.GetFirstChild<C.BarChart>()!;
            var line = new C.LineChart(new C.Grouping {
                Val = C.GroupingValues.Standard
            });
            foreach (C.BarChartSeries source in bar.Elements<C.BarChartSeries>())
                line.Append(new C.LineChartSeries(source.ChildElements
                    .Select(child => child.CloneNode(true))));
            var advanced = new C.StockChart();
            foreach (C.BarChartSeries source in bar.Elements<C.BarChartSeries>())
                advanced.Append(new C.LineChartSeries(source.ChildElements
                    .Select(child => child.CloneNode(true))));
            plot.InsertAfter(line, bar);
            plot.InsertAfter(advanced, line);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);

            PowerPointImportedChartReport report = chart.InspectImportedContent();
            Assert.Equal("mixed", report.Family);
            Assert.Equal(PowerPointImportedChartSupport.PreservationOnly,
                report.Support);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void TimelineEditsMotionRotationAndCommandWithoutRemovingUnknownSibling() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointSlide emptyTimelineSlide = presentation.AddSlide();
            PowerPointTextBox shape = slide.AddTextBox("Animate me");
            var unknown = new AnimateColor();
            PowerPointPackageFixture.SetSlideChild(slide, "timing", new Timing(new TimeNodeList(
                new ParallelTimeNode(new CommonTimeNode(new ChildTimeNodeList(unknown)) {
                    Id = 1U, Duration = "indefinite", NodeType = TimeNodeValues.TmingRoot
                }))));
            PowerPointTimelineAction motion = slide.AddMotionAnimation(shape, "M 0 0 L 1 0 E");
            PowerPointTimelineAction rotation = slide.AddRotationAnimation(shape, 90D);
            PowerPointTimelineAction command = slide.AddCommandAnimation(shape, "play");
            Assert.True(slide.SetAnimationDuration(rotation.TimingId, 750U));
            Assert.True(slide.RemoveAnimation(motion.TimingId));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Single(savedPart.Slide.Timing.Descendants<AnimateColor>()));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Single(savedPart.Slide.Timing.Descendants<AnimateRotation>()));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Single(savedPart.Slide.Timing.Descendants<Command>()));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Equal(750U.ToString(), savedPart.Slide.Timing.Descendants<AnimateRotation>()
                    .Single().CommonBehavior!.CommonTimeNode!.Duration!.Value));
            Assert.Equal(PowerPointAnimationKind.Command, command.Kind);

            PowerPointTextBox emptyTimelineShape = emptyTimelineSlide.AddTextBox("Fresh");
            emptyTimelineSlide.AddMotionAnimation(emptyTimelineShape,
                "M 0 0 L 0 1 E");
            uint[] timingIds = PowerPointPackageFixture.ReadSlideMarkup(emptyTimelineSlide).Timing!
                .Descendants<CommonTimeNode>().Select(node => node.Id!.Value).ToArray();
            Assert.Equal(timingIds.Length, timingIds.Distinct().Count());
        }

        [Fact]
        public void TimelineEditsIgnoreMatchingTimingIdsInExtensionMarkup() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            PowerPointTextBox shape = slide.AddTextBox("Animated");
            PowerPointTimelineAction motion = slide.AddMotionAnimation(shape, "M 0 0 L 1 0 E");
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace future = "urn:test:future-timing";
            using var input = new MemoryStream(source.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
            const string slidePart = "/ppt/slides/slide1.xml";
            XDocument markup = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(slidePart)));
            XElement timing = markup.Root!.Element(p + "timing")!;
            XElement list = timing.Element(p + "tnLst")!;
            list.AddFirst(new XComment("producer timing comment"));
            list.Add(new XElement(mc + "AlternateContent",
                new XElement(mc + "Choice",
                    new XAttribute(XNamespace.Xmlns + "future", future.NamespaceName), new XAttribute("Requires", "future"),
                    new XElement(future + "state", new XElement(p + "par",
                        new XElement(p + "cTn", new XAttribute("id", uint.MaxValue), new XAttribute("dur", "88"))))),
                new XElement(mc + "Fallback", new XElement(p + "par", new XElement(p + "cTn", new XAttribute("id", 40))))));
            timing.Add(new XElement(p + "bldLst", new XElement(p + "bldP", new XAttribute("spid", shape.Id!.Value),
                new XAttribute("grpId", 0), new XElement(p + "tmplLst", new XElement(p + "tmpl", new XAttribute("lvl", 0),
                    new XElement(p + "tnLst", new XElement(p + "par", new XElement(p + "cTn", new XAttribute("id", 50)))))))));
            timing.Add(new XElement(p + "extLst", new XElement(p + "ext", new XAttribute("uri", "{3FD813FC-DF0B-4F2B-844C-441282BA8A9D}"),
                new XElement(p + "cTn", new XAttribute("id", motion.TimingId), new XAttribute("dur", "99")))));
            byte[] xml = Encoding.UTF8.GetBytes(markup.ToString());
            package.ReplacePart(slidePart, xml, xml.Length);
            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;

            using var presentation = PowerPointDocument.Load(edited);
            PowerPointSlide loaded = presentation.Slides.Single();
            PowerPointTimelineAction rotation = loaded.AddRotationAnimation(loaded.TextBoxes.Single(), 90);
            Assert.Equal(51U, rotation.TimingId);
            Assert.True(loaded.SetAnimationDuration(motion.TimingId, 150));
            Assert.True(loaded.SetAnimationDuration(40, 350));
            Assert.True(loaded.SetAnimationDuration(50, 450));
            Assert.False(loaded.SetAnimationDuration(uint.MaxValue, 100));
            Assert.True(loaded.RemoveAnimation(rotation.TimingId));
            byte[] saved = presentation.ToBytes();

            using OfficeOpcEditablePackage result = OfficeOpcEditablePackage.Open(new MemoryStream(saved));
            XDocument savedSlide = XDocument.Parse(Encoding.UTF8.GetString(result.ReadPartBytes(slidePart)));
            XElement newTiming = savedSlide.Root!.Element(p + "timing")!;
            Assert.Equal("producer timing comment", Assert.Single(newTiming.DescendantNodes().OfType<XComment>()).Value);
            Assert.Single(newTiming.Descendants(p + "childTnLst"), children => children.Elements(p + "par").Any());
            Assert.DoesNotContain(newTiming.Descendants(p + "childTnLst"), children => !children.Elements().Any());
            Assert.Equal("150", (string?)newTiming.Descendants(p + "animMotion").Single()
                .Element(p + "cBhvr")!.Element(p + "cTn")!.Attribute("dur"));
            Assert.Equal("99", (string?)newTiming.Element(p + "extLst")!.Descendants(p + "cTn").Single().Attribute("dur"));
            Assert.Equal("88", (string?)newTiming.Descendants(mc + "Choice").Single().Descendants(p + "cTn").Single().Attribute("dur"));
            Assert.Equal("350", (string?)newTiming.Descendants(mc + "Fallback").Single().Descendants(p + "cTn").Single().Attribute("dur"));
            Assert.Equal("450", (string?)newTiming.Descendants(p + "tmpl").Single().Descendants(p + "cTn").Single().Attribute("dur"));
        }

        [Fact]
        public void FirstTimelineActionPreservesExistingMorphTransitionMarkup() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.Transition = PowerPointSlideTransition.Morph;
            slide.AddMotionAnimation(slide.AddTextBox("Animated"), "M 0 0 L 1 0 E");

            using var bytes = new MemoryStream(presentation.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(bytes);
            XElement root = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes("/ppt/slides/slide1.xml"))).Root!;
            Assert.Equal(new[] { "cSld", "clrMapOvr", "AlternateContent", "timing" }, root.Elements().Select(element => element.Name.LocalName));
            Assert.Equal(PowerPointSlideTransition.Morph, slide.Transition);
        }

        [Fact]
        public void FirstTimelineActionInsertsTheTimeNodeListBeforeExistingBuilds() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide original = source.AddSlide();
            PowerPointTextBox shape = original.AddTextBox("Animated");
            PowerPointPackageFixture.SetSlideChild(original, "timing", new Timing(new BuildList(new BuildParagraph {
                ShapeId = shape.Id!.Value.ToString(), GroupId = 0U
            })));
            using var model = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));
            PowerPointSlide slide = Assert.Single(model.Slides);
            slide.AddMotionAnimation(Assert.Single(slide.TextBoxes), "M 0 0 L 1 0 E");

            using var saved = new MemoryStream(model.ToBytes(), writable: false);
            using var package = PresentationDocument.Open(saved, false);
            Timing timing = package.PresentationPart!.SlideParts.Single().Slide!.Timing!;
            Assert.Equal(new[] { "tnLst", "bldLst" }, timing.ChildElements.Select(node => node.LocalName));
        }

        [Fact]
        public void RemovingTheOnlyMotionInASequenceKeepsTheRootCommand() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide original = source.AddSlide();
            PowerPointTextBox shape = original.AddTextBox("Animated");
            PowerPointTimelineAction motion = original.AddMotionAnimation(shape, "M 0 0 L 1 0 E");
            original.AddCommandAnimation(shape, "play");
            Timing timing = PowerPointPackageFixture.ReadSlideMarkup(original).Timing!;
            AnimateMotion moved = timing.Descendants<AnimateMotion>().Single();
            ParallelTimeNode motionOwner = moved.Ancestors<ParallelTimeNode>().First();
            moved.Remove();
            motionOwner.InsertAfterSelf(new SequenceTimeNode(new CommonTimeNode(new ChildTimeNodeList(moved)) {
                Id = 100U, Duration = "indefinite"
            }));
            Command command = timing.Descendants<Command>().Single();
            ParallelTimeNode commandOwner = command.Ancestors<ParallelTimeNode>().First();
            command.Remove();
            commandOwner.InsertAfterSelf(command);
            motionOwner.Remove();
            commandOwner.Remove();
            PowerPointPackageFixture.SetSlideChild(original, "timing", timing);

            using var model = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));
            Assert.True(Assert.Single(model.Slides).RemoveAnimation(motion.TimingId));
            using var saved = new MemoryStream(model.ToBytes(), writable: false);
            using var package = PresentationDocument.Open(saved, false);
            Timing result = package.PresentationPart!.SlideParts.Single().Slide!.Timing!;
            Assert.Empty(result.Descendants<AnimateMotion>());
            Assert.Empty(Assert.Single(result.Descendants<SequenceTimeNode>()).Descendants<ChildTimeNodeList>());
            Assert.Equal("play", Assert.Single(result.Descendants<Command>()).GetAttribute("cmd", "").Value);
        }

        [Fact]
        public void RemovingTypedAnimationPreservesUnknownSiblingInsideItsOwner() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTimelineAction motion = slide.AddMotionAnimation(
                slide.AddTextBox("Target"), "M 0 0 L 1 0 E");
            Timing timing = PowerPointPackageFixture.ReadSlideMarkup(slide).Timing!;
            AnimateMotion action = timing.Descendants<AnimateMotion>().Single();
            ChildTimeNodeList ownerList = (ChildTimeNodeList)action.Parent!;
            var producer = new OpenXmlUnknownElement("p99", "producer",
                "urn:producer:timing");
            producer.SetAttribute(new OpenXmlAttribute("", "value", "", "keep"));
            ownerList.Append(producer);
            PowerPointPackageFixture.SetSlideChild(slide, "timing", timing);

            Assert.True(slide.RemoveAnimation(motion.TimingId));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Single(savedPart.Slide.Timing!
                    .Descendants<OpenXmlUnknownElement>()));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Contains("urn:producer:timing",
                    savedPart.Slide.Timing!.OuterXml, StringComparison.Ordinal));
        }

        [Fact]
        public void SmartArtRejectsCustomLayoutAndPreservesRichTextOnTopologyOnlyEdit() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointSmartArt smartArt = slide.AddSmartArt(
                PowerPointSmartArtType.BasicProcess, new[] { "Plan", "Build" });
            var dataPart = slide.PartRef.RelatedPart(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramData");
            XDocument data;
            using (Stream input = dataPart.OpenRead()) data = XDocument.Load(input);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement planText = data.Descendants(a + "t")
                .First(element => element.Value == "Plan");
            planText.Parent!.AddBeforeSelf(new XElement(a + "r",
                new XElement(a + "rPr", new XAttribute("b", "1")),
                new XElement(a + "t", "Rich ")));
            using var output = new MemoryStream();
            data.Save(output);
            dataPart.ReplaceBytes(output.ToArray());

            Assert.True(smartArt.TryGetTopology(out PowerPointSmartArtTopology topology,
                out string diagnostic), diagnostic);
            PowerPointSmartArtNode[] reordered = topology.Nodes.Reverse().ToArray();
            for (uint index = 0; index < reordered.Length; index++)
                reordered[index].Order = index;
            smartArt.UpdateTopology(reordered);
            Assert.Contains("b=\"1\"", Encoding.UTF8.GetString(dataPart.Root.OuterXml()),
                StringComparison.Ordinal);
            PowerPointSmartArtNode richNode = reordered.Single(node =>
                node.Text == "Rich Plan");
            richNode.Text = "Changed";
            Assert.Throws<NotSupportedException>(() =>
                smartArt.UpdateTopology(reordered));
            Assert.Contains("Rich ", Encoding.UTF8.GetString(dataPart.Root.OuterXml()),
                StringComparison.Ordinal);

            var layout = slide.PartRef.RelatedPart(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramLayout");
            var root = layout.Root;
            root.SetAttribute(root.Tree!.Namespaces.GetId("urn:producer:smartart"), "flag", "1");
            layout.MarkEdited();
            Assert.False(smartArt.TryGetTopology(out _, out diagnostic));
            Assert.Contains("canonical", diagnostic,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PlaybackValidationAndLinkedOlePreflightAreNonDestructive() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointMedia video = slide.AddLinkedVideo(
                new Uri("https://example.test/video.mp4"));
            const int p = OfficeXmlNamespaces.PresentationML;
            video.XmlElement.Child(p, "nvPicPr").Child(p, "nvPr").Child(p, "extLst").Child(p, "ext")
                .Child("http://schemas.microsoft.com/office/powerpoint/2010/main", "media").Remove();
            slide.PartRef.MarkEdited();
            OfficeXmlNode timing = slide.PartRef.Root.Child(p, "timing");
            byte[] timingBefore = timing.OuterXml();
            Assert.Throws<InvalidOperationException>(() => video.PlaybackOptions(
                new PowerPointMediaPlaybackOptions { VolumePercent = 12,
                    Mute = true, Loop = true }));
            Assert.Equal(timingBefore, timing.OuterXml());

            slide.AddLinkedOleObject(new Uri("https://example.test/data.xlsx"),
                "Excel.Sheet.12");
            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.Contains(preflight.Findings, finding =>
                finding.Feature == LegacyPptFeature.LinkedOle &&
                finding.Code == "ppt-write-linked-ole");
        }

        [Fact]
        public void LinkedMediaAndOleRoundTripWithTypedPlaybackAndTargets() {
            string path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointMedia video = slide.AddLinkedVideo(new Uri("https://example.test/video.mp4"));
                    video.PlaybackOptions(new PowerPointMediaPlaybackOptions {
                        VolumePercent = 55, Mute = true, Loop = true,
                        FullScreen = true, TrimStartMilliseconds = 1000,
                        TrimEndMilliseconds = 9000, FadeInMilliseconds = 250
                    });
                    PowerPointOleObject ole = slide.AddLinkedOleObject(
                        new Uri("https://example.test/data.xlsx"), "Excel.Sheet.12", true);
                    presentation.Save();
                    Assert.Equal(PowerPointMediaSourceKind.Linked, video.SourceKind);
                    Assert.True(ole.IsLinked);
                }
                using PowerPointDocument loaded = PowerPointDocument.Load(path);
                PowerPointMedia loadedVideo = Assert.Single(loaded.Slides[0].Media);
                Assert.Equal(new Uri("https://example.test/video.mp4"), loadedVideo.LinkUri);
                PowerPointMediaPlaybackOptions playback = loadedVideo.GetPlaybackOptions();
                Assert.Equal(55, playback.VolumePercent);
                Assert.True(playback.Mute);
                Assert.True(playback.Loop);
                Assert.True(playback.FullScreen);
                Assert.Equal(1000U, playback.TrimStartMilliseconds);
                PowerPointOleObject loadedOle = Assert.Single(loaded.Slides[0].OleObjects);
                Assert.True(loadedOle.AutoUpdate);
                Assert.Equal(new Uri("https://example.test/data.xlsx"), loadedOle.LinkUri);
                loadedOle.UpdateLink(new Uri("https://example.test/new.xlsx"));
                Assert.Equal(new Uri("https://example.test/new.xlsx"), loadedOle.LinkUri);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
