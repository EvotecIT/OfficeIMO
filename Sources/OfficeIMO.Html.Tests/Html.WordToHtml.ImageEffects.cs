using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // Picture crop, rotation, flips, transparency and color effects appeared only as review attributes,
        // so the picture in HTML looked unedited.
        [Fact]
        public void Test_WordToHtml_CroppedPictureIsClippedToItsCropWindow() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddEffectPicture(document);
            image.CropLeftRatio = 0.25D;
            image.CropTopRatio = 0.5D;

            IElement body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

            IElement frame = Assert.Single(body.QuerySelectorAll("span.officeimo-image-crop"));
            Assert.Equal("display:inline-block;overflow:hidden;vertical-align:bottom;width:48px;height:36px", frame.GetAttribute("style"));
            IElement picture = Assert.Single(frame.Children);
            Assert.Equal("display:block;max-width:none;width:64px;height:72px;margin:-36px 0 0 -16px", picture.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_FloatingCroppedPictureFloatsItsCropFrame() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddFloatingPicture(document, WordTextWrapping.Square);
            AlignPicture(image, "right");
            image.CropRightRatio = 0.5D;

            IElement frame = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("span.officeimo-image-crop"));

            Assert.Contains("float:right", frame.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_PictureRotationFlipAndTransparencyAreDrawn() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddEffectPicture(document);
            image.Rotation = 30;
            image.HorizontalFlip = true;
            image.Transparency = 40;

            Assert.Equal("transform:rotate(30deg) scaleX(-1);opacity:0.6", SinglePicture(document).GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_PictureColorEffectsAreCssFilters() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddEffectPicture(document);
            image.GrayScale = true;
            image.LuminanceBrightness = 20;
            image.LuminanceContrast = -50;
            var diagnostics = new List<string>();

            string html = document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            IElement picture = Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("img"));
            Assert.Equal("filter:grayscale(1) brightness(1.2) contrast(0.5)", picture.GetAttribute("style"));
            Assert.Contains("word-image-effect-approximation", diagnostics);
        }

        [Fact]
        public void Test_WordToHtml_DuotonePictureUsesAnSvgFilterOfItsTwoColors() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddEffectPicture(document);
            image.DuotoneColor1 = OfficeColor.Parse("#000080");
            image.DuotoneColor2 = OfficeColor.Parse("#FFFFFF");

            IElement body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

            IElement picture = Assert.Single(body.QuerySelectorAll("img"));
            string filterId = picture.GetAttribute("style")!.Split(new[] { "url(#" }, StringSplitOptions.None)[1].TrimEnd(')');
            IElement filter = Assert.Single(body.QuerySelectorAll("filter"));
            Assert.Equal(filterId, filter.Id);
            Assert.Equal(
                new[] { "0 1", "0 1", "0.5 1" },
                filter.QuerySelectorAll("feComponentTransfer > *").Select(_ => _.GetAttribute("tableValues")).ToArray());
        }

        [Fact]
        public void Test_WordToHtml_UndrawnPictureEffectIsReported() {
            using WordDocument document = WordDocument.Create();
            WordImage image = AddEffectPicture(document);
            image.TintAmount = 50;
            image.TintHue = 300;
            var diagnostics = new List<string>();

            document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            Assert.Contains("word-image-effect-omitted", diagnostics);
        }

        // The root's size limits would hold the picture smaller than its crop frame, so only its paint styles stay.
        [Fact]
        public void Test_WordToHtml_CroppedInlineSvgKeepsItsRootPaintStyleAndDropsItsSizeLimits() {
            using WordDocument document = WordDocument.Create();
            byte[] svg = System.Text.Encoding.UTF8.GetBytes(
                "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 4 4\" style=\"fill:red;width:4px;max-height:4px;min-width:2px;min-height:2px\"><rect width=\"4\" height=\"4\"/></svg>");
            using (var stream = new MemoryStream(svg)) {
                document.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(36), new OfficeIMO.Word.WordImageOptions { FileName = "picture.svg" });
            }
            document.Images.Last().CropLeftRatio = 0.25D;

            IElement frame = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("span.officeimo-image-crop"));

            Assert.Equal("fill:red;display:block;max-width:none;width:64px;height:36px;margin:0px 0 0 -16px", Assert.Single(frame.Children).GetAttribute("style"));
        }

        // Fixed opacity replaces the picture's alpha, which CSS opacity can only approximate.
        [Fact]
        public void Test_WordToHtml_FixedOpacityIsReportedAsApproximation() {
            using WordDocument document = WordDocument.Create();
            AddEffectPicture(document).FixedOpacity = 50;
            var diagnostics = new List<string>();

            string html = document.ToHtml(new WordHtmlExportOptions {
                OnReport = _ => diagnostics.AddRange(_.Diagnostics.Select(diagnostic => diagnostic.Code))
            });

            Assert.Equal("opacity:0.5", Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("img")).GetAttribute("style"));
            Assert.Contains("word-image-effect-approximation", diagnostics);
        }

        private static WordImage AddEffectPicture(WordDocument document) {
            byte[] pixels = Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
            using var stream = new MemoryStream(pixels);
            document.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(36), new OfficeIMO.Word.WordImageOptions { FileName = "picture.png" });
            return Assert.IsType<WordImage>(document.Images.Last());
        }
    }
}
