using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareStructure_ReportsDrawingMlShapeContentAndGroupInsertion() {
            string sourcePath = Path.Combine(_directoryWithFiles, "Compare.Shape.Source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "Compare.Shape.Target.docx");
            CreateShapeComparisonPair(sourcePath, targetPath);

            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions { CompareGeneratedIds = false });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Shape &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.Message == "DrawingML shape content changed.");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Shape &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText!.Contains("shape-group", System.StringComparison.Ordinal));
            Assert.All(result.Findings.Where(finding => finding.Scope == WordComparisonScope.Shape), finding =>
                Assert.StartsWith("body/shape[", finding.DetailedLocation, System.StringComparison.Ordinal));

            WordComparisonResult disabled = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions { CompareShapes = false, CompareGeneratedIds = false });
            Assert.DoesNotContain(disabled.Findings, finding => finding.Scope == WordComparisonScope.Shape);
        }

        [Fact]
        public void CompareRedlineKeepsATextBoxWhenTextIsAddedBesideIt() {
            string prefix = Path.Combine(_directoryWithFiles, "Redline.TextBesideBox");
            string source = prefix + ".Source.docx", target = prefix + ".Target.docx", output = prefix + ".Output.docx";
            foreach ((string path, bool edited) in new[] { (source, false), (target, true) }) {
                using WordDocument document = WordDocument.Create(path);
                document.AddParagraph("Opening line");
                WordParagraph paragraph = document.AddParagraph();
                paragraph.AddTextBox("Box text");
                if (edited) paragraph.AddText("Added beside");
                document.AddParagraph("Closing line");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(TextOf(source), TextOf(ResolveRedline(output, prefix, accept: false)));
            Assert.Equal(TextOf(target), TextOf(ResolveRedline(output, prefix, accept: true)));

            static string[] TextOf(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray();
            }
        }

        [Fact]
        public void CreateRedlineDocument_TracksShapesWithoutAddingText() {
            string sourcePath = Path.Combine(_directoryWithFiles, "Redline.Shape.Source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "Redline.Shape.Target.docx");
            string reportPath = Path.Combine(_directoryWithFiles, "Redline.Shape.Report.docx");
            string inPlacePath = Path.Combine(_directoryWithFiles, "Redline.Shape.InPlace.docx");
            CreateShapeComparisonPair(sourcePath, targetPath);

            WordComparisonResult report = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                reportPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    CompareGeneratedIds = false
                });
            Assert.Contains(report.Findings, finding => finding.Scope == WordComparisonScope.Shape);
            using (WordDocument artifact = WordDocument.Load(reportPath)) {
                Assert.Contains(artifact.Paragraphs, paragraph =>
                    paragraph.Text.Contains("shape-group", System.StringComparison.Ordinal));
                Assert.Empty(artifact.ValidateDocument());
            }

            WordComparisonResult inPlace = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                inPlacePath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    CompareGeneratedIds = false
                });
            Assert.DoesNotContain(inPlace.Limitations, limitation =>
                limitation.Code == "redline-shape-in-place-text-fallback");
            // The replaced rectangle is deleted and the new shapes are inserted, as Word's compare writes them.
            Assert.Equal(new[] { "ellipse", "chevron,chevron" }, ShapesOf(ResolveRedline(inPlacePath, inPlacePath, accept: true)));
            Assert.Equal(new[] { "rect" }, ShapesOf(ResolveRedline(inPlacePath, inPlacePath, accept: false)));
            using WordDocument redline = WordDocument.Load(inPlacePath);
            Assert.DoesNotContain(redline.Paragraphs, paragraph =>
                paragraph.Text.Contains("Shape Modified", System.StringComparison.Ordinal));
            Assert.Empty(redline.ValidateDocument());

            static string[] ShapesOf(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>()
                    .Select(drawing => string.Join(",", drawing.Descendants<DocumentFormat.OpenXml.Drawing.PresetGeometry>().Select(geometry => geometry.Preset!.InnerText)))
                    .ToArray();
            }
        }

        [Fact]
        public void CompareStructure_IgnoresGeneratedShapeGroupIdsOnlyWhenRequested() {
            string sourcePath = Path.Combine(_directoryWithFiles, "Compare.ShapeGroup.GeneratedIds.Source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "Compare.ShapeGroup.GeneratedIds.Target.docx");
            CreateIdenticalShapeGroupDocument(sourcePath);
            CreateIdenticalShapeGroupDocument(targetPath);
            using (WordDocument target = WordDocument.Load(targetPath)) {
                WordPartXml.EditDocument(target, root => root
                    .Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingGroup.NonVisualDrawingProperties>()
                    .Single().Id = 700U);
                target.Save();
            }

            WordComparisonResult suppressed = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions { CompareGeneratedIds = false });
            Assert.DoesNotContain(suppressed.Findings, finding => finding.Scope == WordComparisonScope.Shape);

            WordComparisonResult included = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions { CompareGeneratedIds = true });
            Assert.Contains(included.Findings, finding =>
                finding.Scope == WordComparisonScope.Shape &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
        }

        [Fact]
        public void CompareStructure_ReportsPersistedAnchorPolicyOnlyChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "Compare.Shape.AnchorPolicy.Source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "Compare.Shape.AnchorPolicy.Target.docx");
            using (WordDocument source = WordDocument.Create(sourcePath)) {
                WordShape.AddDrawingShape(source.AddParagraph(), OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(24));
                source.Save();
            }
            using (WordDocument target = WordDocument.Create(targetPath)) {
                WordShape shape = WordShape.AddDrawingShape(target.AddParagraph(), OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(24));
                var anchor = shape.ShapeDrawingNode.Child(WordXml.Wp, "anchor");
                anchor.SetAttribute("relativeHeight", "77");
                anchor.SetAttribute("behindDoc", "1");
                anchor.SetAttribute("layoutInCell", "0");
                anchor.SetAttribute("allowOverlap", "0");
                target.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions { CompareGeneratedIds = false });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Shape &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.Message == "DrawingML shape placement or frame layout changed.");
        }

        private static void CreateShapeComparisonPair(string sourcePath, string targetPath) {
            using (WordDocument source = WordDocument.Create(sourcePath)) {
                source.AddParagraph().AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
                source.Save();
            }
            using (WordDocument target = WordDocument.Create(targetPath)) {
                target.AddParagraph().AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
                target.AddParagraph().AddShapeGroup(new[] {
                    new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(30)),
                    new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(48), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(30))
                });
                target.Save();
            }
        }

        private static void CreateIdenticalShapeGroupDocument(string path) {
            using WordDocument document = WordDocument.Create(path);
            document.AddParagraph().AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(30)),
                new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(48), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(30))
            });
            document.Save();
        }
    }
}
