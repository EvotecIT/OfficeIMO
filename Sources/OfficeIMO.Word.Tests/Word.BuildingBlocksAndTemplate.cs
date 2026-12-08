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
    }
}
