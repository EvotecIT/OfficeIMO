using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Tests.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Theory]
        [InlineData("morph-transition", "ppt-write-transition")]
        [InlineData("hidden-slide-morph-transition", "ppt-write-transition")]
        [InlineData("shape-glow", "ppt-write-shape-style")]
        [InlineData("outline-arrowheads", "ppt-write-shape-style")]
        [InlineData("picture-glow", "ppt-write-shape-style")]
        public void BinarySaveReportsContentItCannotCarry(string content, string code) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(100), OfficeLength.Points(50));
            shape.FillColor = OfficeColor.Parse("FF0000");
            switch (content) {
                case "morph-transition":
                    slide.Transition = PowerPointSlideTransition.Morph;
                    break;
                case "hidden-slide-morph-transition":
                    slide.Hidden = true;
                    slide.Transition = PowerPointSlideTransition.Morph;
                    break;
                case "shape-glow":
                    shape.SetGlow(OfficeColor.Parse("4472C4"), OfficeLength.Points(4));
                    break;
                case "outline-arrowheads":
                    shape.StartArrow = OfficeLineMarkerKind.Triangle;
                    shape.EndArrow = OfficeLineMarkerKind.Triangle;
                    break;
                case "picture-glow":
                    slide.AddImage(new MemoryStream(PdfPngTestImages.CreateRgbPng(40, 10)), OfficeIMO.OfficeImageFormat.Png)
                        .SetGlow(OfficeColor.Parse("00FF00"));
                    break;
            }

            byte[] untouched = { 1, 2, 3 };
            using var refused = new MemoryStream();
            refused.Write(untouched, 0, untouched.Length);
            OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
                presentation.Save(refused, new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Single(refusal.Report.Diagnostics, diagnostic => diagnostic.Code == code);
            Assert.Equal(untouched, refused.ToArray());

            using var written = new MemoryStream();
            OfficeConversionReport report = presentation.Save(written,
                new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
            Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == code);
            LegacyPptDocument saved = LegacyPptDocument.Load(written.ToArray());
            Assert.Single(saved.Slides);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void BinarySaveReplacesPictureBulletsItCannotCarryWithPlainBullets(bool onMaster) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            PowerPointTextBox textBox = slide.AddTextBox("Bitmap bullet");
            PowerPointPartRef owner = onMaster ? GetFixtureMaster(presentation) : slide.PartRef;
            const string imageName = "/ppt/media/bitmap-bullet.bmp";
            presentation.EditablePackage!.CreateBinaryPart(imageName, "image/bmp", CreateBitmapBullet());
            string relationshipId = presentation.EditablePackage.AddRelationship(owner.Name,
                OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image", imageName);
            presentation.InvalidatePackageRelationships();
            if (onMaster) {
                P.BodyStyle bodyStyle = ReadBodyStyle(owner);
                bodyStyle.RemoveAllChildren();
                bodyStyle.Append(new A.Level1ParagraphProperties(
                    new A.BulletColor(new A.RgbColorModelHex { Val = "C00000" }),
                    new A.PictureBullet(new A.Blip { Embed = relationshipId })) { LeftMargin = 342900, Indent = -342900 });
                WriteBodyStyle(owner, bodyStyle);
            } else {
                Assert.Single(textBox.Paragraphs).SetFixtureParagraphProperties(new A.ParagraphProperties(
                    new A.BulletColor(new A.RgbColorModelHex { Val = "C00000" }),
                    new A.PictureBullet(new A.Blip { Embed = relationshipId })) { LeftMargin = 342900, Indent = -342900 });
            }

            byte[] untouched = { 1, 2, 3 };
            using var refused = new MemoryStream();
            refused.Write(untouched, 0, untouched.Length);
            OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
                presentation.Save(refused, new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Single(refusal.Report.Diagnostics, diagnostic => diagnostic.Code == "ppt-write-picture-bullet");
            Assert.Equal(untouched, refused.ToArray());

            using var written = new MemoryStream();
            OfficeConversionReport report = presentation.Save(written,
                new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
            Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "ppt-write-picture-bullet");
            LegacyPptDocument saved = LegacyPptDocument.Load(written.ToArray());
            Assert.Empty(saved.PictureBullets);
            if (onMaster) {
                LegacyPptParagraphRun level = Assert.Single(Assert.Single(saved.Masters).TextMasterStyles,
                    style => style.TextType == LegacyPptTextType.Body).Levels[0].ParagraphProperties;
                Assert.True(level.HasBullet == true);
                Assert.Null(level.PictureBullet);
            } else {
                LegacyPptParagraphRun run = Assert.Single(saved.Slides.Single().Shapes
                    .Single(shape => shape.TextBody != null).TextBody!.ParagraphRuns);
                Assert.True(run.HasBullet == true);
                Assert.Null(run.PictureBullet);
            }
        }

        private static byte[] CreateBitmapBullet() {
            // A 1x1 24-bit BMP: 14-byte file header, 40-byte info header and one padded pixel row.
            var bytes = new byte[58];
            bytes[0] = (byte)'B'; bytes[1] = (byte)'M';
            BitConverter.GetBytes(58).CopyTo(bytes, 2);
            BitConverter.GetBytes(54).CopyTo(bytes, 10);
            BitConverter.GetBytes(40).CopyTo(bytes, 14);
            BitConverter.GetBytes(1).CopyTo(bytes, 18);
            BitConverter.GetBytes(1).CopyTo(bytes, 22);
            BitConverter.GetBytes((short)1).CopyTo(bytes, 26);
            BitConverter.GetBytes((short)24).CopyTo(bytes, 28);
            bytes[54] = 0x20; bytes[55] = 0x40; bytes[56] = 0xC0;
            return bytes;
        }
    }
}
