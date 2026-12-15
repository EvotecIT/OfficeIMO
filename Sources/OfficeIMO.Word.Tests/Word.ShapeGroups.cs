using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Word;
using Xunit;
using Wpg = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void ShapeGroup_PersistsBoundedChildrenColorsAndInlineLayout() {
            string filePath = System.IO.Path.Combine(_directoryWithFiles, "ShapeGroup.Inline.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph paragraph = document.AddParagraph();
                WordShapeGroup group = paragraph.AddShapeGroup(new[] {
                    new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(72), OfficeLength.Points(36)) {
                        FillColor = OfficeColor.Parse("#336699"),
                        StrokeColor = OfficeColor.Parse("112233")
                    },
                    new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(90), OfficeLength.Points(18), OfficeLength.Points(54), OfficeLength.Points(54)) {
                        FillColor = OfficeColor.Parse("F0A000")
                    }
                });

                Assert.Equal(2, group.ChildCount);
                Assert.True(paragraph.IsShapeGroup);
                Assert.False(paragraph.IsShape);
                Assert.True(group.TryGetLayoutSnapshot(out WordDrawingLayoutInfo? layout));
                Assert.NotNull(layout);
                Assert.Equal(WordDrawingPlacementKind.Inline, layout.Placement);
                Assert.True(layout.IsGroup);
                Assert.Equal(144D, layout.Width.ToPoints(), 6);
                Assert.Equal(72D, layout.Height.ToPoints(), 6);
                document.Save();
            }

            using WordDocument reloaded = WordDocument.Load(filePath);
            WordParagraph importedParagraph = Assert.Single(reloaded.Paragraphs);
            WordShapeGroup imported = Assert.IsType<WordShapeGroup>(importedParagraph.ShapeGroup);
            Assert.Equal(2, imported.ChildCount);
            Assert.False(importedParagraph.IsShape);
            Wpg.WordprocessingGroup xmlGroup = importedParagraph.RunXml()!
                .Descendants<Wpg.WordprocessingGroup>().Single();
            Wps.WordprocessingShape first = xmlGroup.Descendants<Wps.WordprocessingShape>().First();
            Assert.Equal("336699", first.Descendants<RgbColorModelHex>().First().Val!.Value);
            using (var package = WordprocessingDocument.Open(new MemoryStream(reloaded.ToBytes(), writable: false), false)) {
                Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2010).Validate(package));
            }
        }

        [Fact]
        public void ShapeGroup_PersistsAnchoredPlacementWithoutFlatteningChildren() {
            string filePath = System.IO.Path.Combine(_directoryWithFiles, "ShapeGroup.Anchored.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
                    new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(80), OfficeLength.Points(40)),
                    new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(72), OfficeLength.Points(0), OfficeLength.Points(80), OfficeLength.Points(40)),
                    new WordShapeGroupItem(OfficePresetShapeType.Chevron, OfficeLength.Points(144), OfficeLength.Points(0), OfficeLength.Points(80), OfficeLength.Points(40))
                }, OfficeLength.Points(24), OfficeLength.Points(48));
                Assert.True(group.TryGetLayoutSnapshot(out WordDrawingLayoutInfo? layout));
                Assert.NotNull(layout);
                Assert.Equal(WordDrawingPlacementKind.Anchored, layout.Placement);
                Assert.Equal(24D, layout.HorizontalOffset!.Value.ToPoints(), 6);
                Assert.Equal(48D, layout.VerticalOffset!.Value.ToPoints(), 6);
                Assert.Equal(WordTextWrapping.Square, layout.Wrap);
                Assert.True(layout.IsGroup);
                document.Save();
            }

            using WordDocument reloaded = WordDocument.Load(filePath);
            WordShapeGroup imported = Assert.IsType<WordShapeGroup>(Assert.Single(reloaded.Paragraphs).ShapeGroup);
            Assert.Equal(3, imported.ChildCount);
            Assert.True(imported.TryGetLayoutSnapshot(out WordDrawingLayoutInfo? persisted));
            Assert.NotNull(persisted);
            Assert.Equal(WordDrawingPlacementKind.Anchored, persisted.Placement);
            Assert.Equal(224D, persisted.Width.ToPoints(), 6);
            using (var package = WordprocessingDocument.Open(new MemoryStream(reloaded.ToBytes(), writable: false), false)) {
                Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2010).Validate(package));
            }
        }

        [Fact]
        public void DrawingShapes_AllocateIdsAboveExistingPackageIdsAfterReload() {
            string filePath = System.IO.Path.Combine(_directoryWithFiles, "ShapeGroup.DocumentScopedIds.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordShape existing = WordShape.AddDrawingShape(document.AddParagraph(), OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(20));
                existing.ShapeDrawingNode.Child(OfficeIMO.Word.OpenXml.WordXml.Wp, "inline").Child(OfficeIMO.Word.OpenXml.WordXml.Wp, "docPr").SetUInt32Attribute("id", 100U);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.AddParagraph().AddShapeGroup(new[] {
                    new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(20), OfficeLength.Points(20)),
                    new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(30), OfficeLength.Points(0), OfficeLength.Points(20), OfficeLength.Points(20)),
                });
                WordShape.AddDrawingShape(document.AddParagraph(), OfficePresetShapeType.Diamond, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(30));
                WordShape.AddDrawingShape(document.AddParagraph(), OfficePresetShapeType.Chevron, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10));
                WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                    new OfficeIMO.OfficeChartData(new[] { "A" }, new[] { new OfficeIMO.OfficeSeries("Series", new[] { 1D }) { Color = OfficeIMO.OfficeColor.Blue } }),
                    new WordChartOptions { Title = "ID allocation" });
                document.AddSmartArt(WordSmartArtType.BasicProcess);
                document.AddParagraph().AddImage(System.IO.Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
                document.AddParagraph().AddImage(System.IO.Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
                document.AddTextBox("Allocated text box");
                _ = document.PageSetup.Header;
                RequireSectionHeader(document, 0, DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues.Default)
                    .AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.VerticalOutline2 });

                IEnumerable<OpenXmlElement> roots = new[] { (OpenXmlElement)WordPartXml.Document(document) }
                    .Concat(WordPartXml.Headers(document))
                    .Concat(WordPartXml.Footers(document)).ToList();
                uint[] ids = roots.SelectMany(root => root.Descendants<DW.DocProperties>()).Select(properties => properties.Id!.Value)
                    .Concat(roots.SelectMany(root => root.Descendants<PIC.NonVisualDrawingProperties>()).Select(properties => properties.Id!.Value))
                    .Concat(roots.SelectMany(root => root.Descendants<Wpg.NonVisualDrawingProperties>()).Select(properties => properties.Id!.Value))
                    .Concat(roots.SelectMany(root => root.Descendants<Wps.NonVisualDrawingProperties>()).Select(properties => properties.Id!.Value))
                    .ToArray();
                Assert.Equal(ids.Length, ids.Distinct().Count());
                Assert.All(ids.Where(id => id != 100U), id => Assert.True(id > 100U));
                using var package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes(), writable: false), false);
                var validationErrors = new OpenXmlValidator(FileFormatVersions.Office2010)
                    .Validate(package)
                    .Where(error => error.Id != "Sch_AttributeValueDataTypeDetailed" ||
                                    error.Description?.Contains("attribute 'title' has invalid value ''", StringComparison.Ordinal) != true)
                    .ToList();
                Assert.Empty(validationErrors);
            }
        }
    }
}
