using OfficeIMO.Drawing;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void BuildingBlocksKeepTheirContentAndPicturesAndInsertIntoTheBody() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                WordParagraph signature = document.AddParagraph("Kind regards,");
                WordParagraph logo = document.AddParagraph();
                logo.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                WordBuildingBlock block = document.BuildingBlocks.Add("Signature", WordBuildingBlockGallery.AutoText,
                    new WordElement[] { signature, logo }, "Letters", "Closing with the logo");
                signature.Remove();
                logo.Remove();
                document.AddParagraph("Body");
                Assert.Equal(WordBuildingBlockGallery.AutoText, block.Gallery);
                document.Settings.AttachedTemplate = @"C:\Templates\Letter.dotx";
                document.Settings.LinkStyles = true;
                saved = document.ToBytes();
            }

            using (var package = WordprocessingDocument.Open(new MemoryStream(saved), false)) {
                GlossaryDocumentPart glossary = package.MainDocumentPart!.GlossaryDocumentPart!;
                var part = Assert.Single(glossary.GlossaryDocument.DocParts!.Elements<DocumentFormat.OpenXml.Wordprocessing.DocPart>());
                Assert.Equal("Signature", part.DocPartProperties!.DocPartName!.Val!.Value);
                Assert.Single(glossary.ImageParts);
                ExternalRelationship template = Assert.Single(package.MainDocumentPart.DocumentSettingsPart!.ExternalRelationships);
                Assert.EndsWith("attachedTemplate", template.RelationshipType);
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                Assert.Equal(@"C:\Templates\Letter.dotx", reloaded.Settings.AttachedTemplate);
                Assert.True(reloaded.Settings.LinkStyles);
                WordBuildingBlock block = reloaded.BuildingBlocks.Find("signature", WordBuildingBlockGallery.AutoText)!;
                Assert.Equal("Letters", block.Category);
                Assert.Equal("Closing with the logo", block.Description);
                Assert.NotNull(block.Id);
                Assert.StartsWith("Kind regards,", block.Text);

                IReadOnlyList<WordParagraph> inserted = block.InsertAfter(reloaded.Paragraphs[0]);
                Assert.Equal("Kind regards,", inserted[0].Text);
                Assert.Equal(3, reloaded.Paragraphs.Count);
                Assert.Single(reloaded.Images);
                reloaded.Settings.AttachedTemplate = null;
                saved = reloaded.ToBytes();
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                Assert.Null(reloaded.Settings.AttachedTemplate);
                Assert.Equal("Kind regards,", reloaded.Paragraphs[1].Text);
                Assert.True(reloaded.Images[0].ToBytes().Length > 0);
            }
            using var cleared = WordprocessingDocument.Open(new MemoryStream(saved), false);
            Assert.Empty(cleared.MainDocumentPart!.DocumentSettingsPart!.ExternalRelationships);
            Assert.Single(cleared.MainDocumentPart.ImageParts);
        }

        [Fact]
        public void InsertingABuildingBlockTwiceGivesEachCopyItsOwnIdentifiers() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                WordParagraph logo = document.AddParagraph("Logo");
                logo.AddBookmark("Logo");
                logo.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                WordBuildingBlock block = document.BuildingBlocks.Add("Logo", WordBuildingBlockGallery.AutoText, new WordElement[] { logo });
                WordParagraph body = document.AddParagraph("Body");
                block.InsertAfter(body);
                block.InsertAfter(body);
                saved = document.ToBytes();
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            var root = package.MainDocumentPart!.Document!;
            uint[] drawingIds = root.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>().Select(p => p.Id!.Value).ToArray();
            Assert.Equal(3, drawingIds.Length);
            Assert.Equal(drawingIds.Length, drawingIds.Distinct().Count());
            var bookmarks = root.Descendants<DocumentFormat.OpenXml.Wordprocessing.BookmarkStart>().ToArray();
            Assert.Equal(3, bookmarks.Length);
            Assert.Equal(3, bookmarks.Select(b => b.Name!.Value).Distinct(StringComparer.OrdinalIgnoreCase).Count());
            Assert.Equal(3, bookmarks.Select(b => b.Id!.Value).Distinct().Count());
        }

        [Fact]
        public void InsertedBuildingBlockChartsAndContentControlsAreIndependentCopies() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                WordParagraph source = document.AddParagraph("Figure");
                source.AddStructuredDocumentTag("Value", tag: "Field");
                document.AddParagraph().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" },
                    new[] { new OfficeSeries("Value", new[] { 1D, 2D }) }), new OfficeChartOptions { Title = "Original" });
                WordParagraph chartParagraph = Assert.Single(document.ParagraphsCharts);
                WordBuildingBlock block = document.BuildingBlocks.Add("Figure", WordBuildingBlockGallery.QuickParts,
                    new WordElement[] { source, chartParagraph });
                WordParagraph body = document.AddParagraph("Body");
                block.InsertAfter(body);
                block.InsertAfter(body);

                IReadOnlyList<WordChart> bodyCharts = document.Charts;
                Assert.Equal(3, bodyCharts.Count);
                bodyCharts[2].Title = "Changed";
                Assert.Equal(new[] { "Original", "Original", "Changed" }, document.Charts.Select(chart => chart.Title));
                saved = document.ToBytes();
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            MainDocumentPart main = package.MainDocumentPart!;
            ChartPart[] charts = main.ChartParts.ToArray();
            Assert.Equal(3, charts.Length);
            Assert.Equal(3, charts.Select(chart => chart.Uri).Distinct().Count());
            Assert.All(charts, chart => Assert.NotNull(chart.EmbeddedPackagePart));
            Assert.Equal(3, charts.Select(chart => chart.EmbeddedPackagePart!.Uri).Distinct().Count());
            Assert.Single(charts, chart => chart.ChartSpace.InnerText.Contains("Changed"));
            int[] controlIds = main.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.SdtId>().Select(id => id.Val!.Value).ToArray();
            Assert.Equal(3, controlIds.Length);
            Assert.Equal(3, controlIds.Distinct().Count());
        }

        [Fact]
        public void AddingABuildingBlockFromAnotherDocumentLeavesTheGlossaryUnchanged() {
            using var other = WordDocument.Create();
            WordParagraph foreign = other.AddParagraph("Elsewhere");
            using var document = WordDocument.Create();
            WordParagraph own = document.AddParagraph("Here");

            Assert.Throws<ArgumentException>(() => document.BuildingBlocks.Add("Mixed", WordBuildingBlockGallery.AutoText, new WordElement[] { own, foreign }));
            Assert.Throws<ArgumentOutOfRangeException>(() => document.BuildingBlocks.Add("Unknown", (WordBuildingBlockGallery)99, new WordElement[] { own }));
            Assert.Empty(document.BuildingBlocks);
            Assert.Null(document.BuildingBlocks.Find("Mixed"));
        }
    }
}
