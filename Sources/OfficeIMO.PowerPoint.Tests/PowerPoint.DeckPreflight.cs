using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointDeckPreflightTests {
        [Fact]
        public void Preflight_ReportsMeasuredTextOverflowAndSerializesStableJson() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(225));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox text = slide.AddTextBox(
                "A deliberately long paragraph that cannot fit inside a tiny text frame without losing content.",                global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(80),global::OfficeIMO.OfficeLength.Points(14));
            text.FontSize = global::OfficeIMO.OfficeLength.Points(20);
            text.TextAutoFit = PowerPointTextAutoFit.None;

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectShapeCollisions = false,
                IncludeVisualSnapshotDiagnostics = false
            });

            PowerPointDeckPreflightFinding finding = Assert.Single(report.Findings,
                item => item.Code == "text-clipped");
            Assert.Equal(OfficeDiagnosticSeverity.Error, finding.Severity);
            Assert.Equal(0, finding.SlideIndex);
            Assert.NotNull(finding.Bounds);
            Assert.Equal(OfficeLength.Points(20), finding.ResolvedFontSize);
            Assert.False(report.IsSuccessful);

            string json = report.ToJson(indented: false);
            Assert.Contains("\"schemaVersion\": 1", json, StringComparison.Ordinal);
            Assert.Contains("text-clipped", json, StringComparison.Ordinal);
            Assert.Contains("\"resolvedFontSizePoints\":20", json, StringComparison.Ordinal);
        }

        [Fact]
        public void Preflight_InspectsTextNestedInsideGroups() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(225));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox text = slide.AddTextBox(
                "A deliberately long grouped paragraph that cannot fit inside its tiny text frame.",                global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(80),global::OfficeIMO.OfficeLength.Points(14));
            text.FontSize = global::OfficeIMO.OfficeLength.Points(20);
            text.TextAutoFit = PowerPointTextAutoFit.None;
            PowerPointAutoShape anchor = slide.AddRectangle(OfficeIMO.OfficeLength.Points(110), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), "Group anchor");
            slide.GroupShapes(new PowerPointShape[] { text, anchor }, "Preflight group");

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectShapeCollisions = false,
                DetectMissingVisualAssets = false,
                IncludeVisualSnapshotDiagnostics = false
            });

            Assert.Contains(report.Findings, finding =>
                finding.Code == "text-clipped" && finding.ShapeId == text.Id);
        }

        [Fact]
        public void Preflight_ChecksUnreadableReductionWhenOverflowDetectionIsDisabled() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointTextBox text = presentation.AddSlide().AddTextBox(
                "Auto-fit text must shrink to remain inside this deliberately tiny frame.",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(80),global::OfficeIMO.OfficeLength.Points(14));
            text.FontSize = global::OfficeIMO.OfficeLength.Points(20);
            text.TextAutoFit = PowerPointTextAutoFit.Normal;

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectTextOverflow = false,
                DetectUnreadableFontReduction = true,
                MinimumReadableFontSize = global::OfficeIMO.OfficeLength.Points(19.5D),
                DetectShapeCollisions = false,
                DetectMissingVisualAssets = false,
                IncludeVisualSnapshotDiagnostics = false
            });

            Assert.Contains(report.Findings, finding => finding.Code == "text-unreadable-font-reduction");
            Assert.DoesNotContain(report.Findings, finding => finding.Code == "text-clipped");
        }

        [Fact]
        public void Preflight_ChecksCollisionsBetweenGroupedPeers() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape first = slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80), "Grouped first");
            PowerPointAutoShape second = slide.AddRectangle(OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80), "Grouped second");
            PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] { first, second }, "Collision group");

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectTextOverflow = false,
                DetectUnreadableFontReduction = false,
                DetectMissingVisualAssets = false,
                IncludeVisualSnapshotDiagnostics = false,
                MinimumCollisionOverlapRatio = 0.1D
            });

            Assert.Contains(report.Findings, finding =>
                finding.Code == "layout-shape-collision" && finding.ShapeIndex == 0 &&
                finding.ShapeId != group.Id);
        }

        [Fact]
        public void Preflight_FindsCollisionsInLongColumnsAndSkipsHiddenShapesWithInvalidSizes() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            for (int index = 0; index < 20; index++)
                slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20 * index), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(index == 7 ? 32 : 15), "Row " + index);
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Emus(7777), OfficeIMO.OfficeLength.Points(20), "Broken").Hidden = true;
            PowerPointPackagePart part = presentation.GetPackagePart("/ppt/slides/slide1.xml")!;
            part.ReplaceXml(part.ReadXml().Replace("cx=\"7777\"", "cx=\"-7777\""));

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions { IncludeVisualSnapshotDiagnostics = false });

            PowerPointDeckPreflightFinding collision = Assert.Single(report.Findings, finding => finding.Code == "layout-shape-collision");
            Assert.Equal("Row 7", collision.ShapeName);
        }

        [Fact]
        public void Preflight_ListsAThousandCollisionsAndCountsTheRest() {
            const int count = 60;
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            for (int index = 0; index < count; index++)
                slide.AddRectangle(OfficeIMO.OfficeLength.Points(20 + 2 * index), OfficeIMO.OfficeLength.Points(20 + 2 * index), OfficeIMO.OfficeLength.Points(300), OfficeIMO.OfficeLength.Points(300));

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions { IncludeVisualSnapshotDiagnostics = false });

            Assert.Equal(1_000, report.Findings.Count(finding => finding.Code == "layout-shape-collision" && finding.Severity == OfficeDiagnosticSeverity.Warning));
            PowerPointDeckPreflightFinding rest = Assert.Single(report.Findings, finding => finding.Code == "layout-shape-collision" && finding.Severity == OfficeDiagnosticSeverity.Information);
            Assert.StartsWith((count * (count - 1) / 2 - 1_000).ToString() + " more", rest.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Preflight_ReportsOffSlideShapesAndSignificantPeerCollisions() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(225));
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80), "First panel");
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80), "Second panel");
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(370), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(60), "Off-canvas panel");

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectTextOverflow = false,
                DetectMissingVisualAssets = false,
                IncludeVisualSnapshotDiagnostics = false,
                AllowDecorativeShapeBleed = false,
                MinimumCollisionOverlapRatio = 0.1D
            });

            Assert.Contains(report.Findings, finding => finding.Code == "layout-shape-collision");
            Assert.Contains(report.Findings, finding => finding.Code == "layout-shape-off-slide");
        }

        [Fact]
        public void SaveWithPreflight_RejectsSelectedSeverityBeforeSaving() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                    presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(225));
                    PowerPointSlide slide = presentation.AddSlide();
                    presentation.Save();
                    slide.AddRectangle(OfficeIMO.OfficeLength.Points(390), OfficeIMO.OfficeLength.Points(210), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(30), "Outside");

                    var options = new PowerPointDeckPreflightOptions {
                        DetectTextOverflow = false,
                        DetectShapeCollisions = false,
                        DetectMissingVisualAssets = false,
                        IncludeVisualSnapshotDiagnostics = false,
                        AllowDecorativeShapeBleed = false,
                        FailureSeverity = OfficeDiagnosticSeverity.Error
                    };

                    PowerPointDeckPreflightException exception = Assert.Throws<PowerPointDeckPreflightException>(
                        () => presentation.SaveWithPreflight(options));
                    Assert.Contains(exception.Report.Findings,
                        finding => finding.Code == "layout-shape-off-slide");
                }

                using PowerPointDocument reopened = PowerPointDocument.Load(path, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
                Assert.DoesNotContain(reopened.Slides[0].Shapes, shape => shape.Name == "Outside");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Preflight_AllowsReadableContainedComposition() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(225));
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(360), OfficeIMO.OfficeLength.Points(185), "Panel");
            PowerPointTextBox text = slide.AddTextBox("Readable content",global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(45),global::OfficeIMO.OfficeLength.Points(250),global::OfficeIMO.OfficeLength.Points(50));
            text.FontSize = global::OfficeIMO.OfficeLength.Points(18);

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectMissingVisualAssets = false,
                IncludeVisualSnapshotDiagnostics = false
            });

            Assert.DoesNotContain(report.Findings, finding => finding.Code == "text-clipped");
            Assert.DoesNotContain(report.Findings, finding => finding.Code == "layout-shape-collision");
            Assert.True(report.IsSuccessful);
        }

        [Fact]
        public void Preflight_AllowsBoundedDecorativeBleedButStillRejectsContentOffSlide() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(225));
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddRectangle(OfficeIMO.OfficeLength.Points(-20), OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(220), OfficeIMO.OfficeLength.Points(225), "Intentional plane");
            PowerPointTextBox outside = slide.AddTextBox("Content outside",global::OfficeIMO.OfficeLength.Points(390),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(30));
            outside.Name = "Outside content";

            PowerPointDeckPreflightReport report = presentation.Preflight(new PowerPointDeckPreflightOptions {
                DetectTextOverflow = false,
                DetectShapeCollisions = false,
                DetectMissingVisualAssets = false,
                IncludeVisualSnapshotDiagnostics = false,
                MaxDecorativeBleed = global::OfficeIMO.OfficeLength.Points(24)
            });

            Assert.DoesNotContain(report.Findings, finding => finding.ShapeName == "Intentional plane");
            Assert.Contains(report.Findings, finding => finding.ShapeName == "Outside content" &&
                finding.Code == "layout-shape-off-slide");
        }
    }
}
