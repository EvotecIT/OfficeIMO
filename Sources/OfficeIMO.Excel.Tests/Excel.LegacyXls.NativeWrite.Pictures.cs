using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Saves worksheet pictures as .xls under the default policy that refuses any loss, and reads them back.</summary>
    public class ExcelLegacyXlsPictures {
        [Fact]
        public void PicturesKeepTheirImagePlaceAndLookBesideComments() {
            byte[] small = CreateImage(20, 10), large = CreateImage(120, 90);
            Assert.True(large.Length > 3 * 8224, "The image has to fill several BIFF records.");
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddImage(3, 2, large, new ExcelImageOptions {
                Name = "Logo", AltText = "Zażółć", Width = OfficeLength.Points(200), Height = OfficeLength.Points(100),
                OffsetX = OfficeLength.Points(13.5), OffsetY = OfficeLength.Points(3.75)
            });
            ExcelImage turned = sheet.AddImage(20, 3, large, new ExcelImageOptions {
                Name = "Turned", Width = OfficeLength.Points(90), Height = OfficeLength.Points(40), Rotation = 30, LockAspectRatio = false
            });
            turned.Crop = new OfficeImageSourceCrop(0.25, 0.125, 0.5, 0);
            turned.HorizontalFlip = true;
            sheet.AddImage("B40:D44", small, new ExcelImageOptions { Name = "Range" });
            sheet.AddComment(6, 1, "Beside the pictures");
            document.AddSheet("Notes").AddComment(2, 2, "On its own");
            document.AddSheet("More").AddImage(1, 1, small, new ExcelImageOptions { Name = "Again" });

            using ExcelDocument saved = SaveAsXls(document);
            Assert.Equal(new[] { "Logo", "Turned", "Range" }, saved.Sheets[0].Images.Select(image => image.Name));
            ExcelImage logo = saved.Sheets[0].Images[0];
            Assert.Equal(large, logo.ToBytes());
            Assert.Equal("Zażółć", logo.AltText);
            Assert.Equal((3, 2), (logo.RowIndex, logo.ColumnIndex));
            Assert.Equal(13.5, logo.OffsetX.ToPoints(), 1);
            Assert.Equal(3.75, logo.OffsetY.ToPoints(), 1);
            Assert.Equal(200, logo.Width.ToPoints(), 0);
            Assert.Equal(100, logo.Height.ToPoints(), 0);
            Assert.Equal(ExcelDrawingPlacement.MoveOnly, logo.Placement);

            ExcelImage copy = saved.Sheets[0].Images[1];
            Assert.Equal(30, copy.Rotation);
            Assert.True(copy.HorizontalFlip);
            Assert.False(copy.VerticalFlip);
            Assert.False(copy.LockAspectRatio);
            Assert.Equal((0.25, 0.125, 0.5, 0d), (copy.Crop.Left, copy.Crop.Top, copy.Crop.Right, copy.Crop.Bottom));

            ExcelImage range = saved.Sheets[0].Images[2];
            Assert.Equal((40, 2, 45, 5), (range.RowIndex, range.ColumnIndex, range.ToRowIndex, range.ToColumnIndex));
            Assert.Equal(ExcelDrawingPlacement.MoveAndSize, range.Placement);
            Assert.Equal(small, Assert.Single(saved.Sheets[2].Images).ToBytes());

            ExcelCommentInfo comment = Assert.Single(saved.Sheets[0].GetComments());
            Assert.Equal((6, 1), (comment.Row, comment.Column));
            Assert.Contains("Beside the pictures", comment.Text);
            Assert.Contains("On its own", Assert.Single(saved.Sheets[1].GetComments()).Text);
        }

        [Fact]
        public void OffsetsOutsideTheirCellKeepThePlaceOfThePicture() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelImage source = document.AddSheet("Data").AddImage("C3:D4", CreateImage(20, 10), new ExcelImageOptions {
                OffsetX = OfficeLength.Pixels(-10), OffsetY = OfficeLength.Pixels(25)
            });

            using ExcelDocument saved = SaveAsXls(document);
            ExcelImage picture = Assert.Single(saved.Sheets[0].Images);
            Assert.Equal((4, 2), (picture.RowIndex, picture.ColumnIndex));
            Assert.Equal(5, picture.OffsetY.ToPixels(), 0);
            Assert.InRange(picture.Width.ToPoints(), source.Width.ToPoints() - 1, source.Width.ToPoints() + 1);
            Assert.InRange(picture.Height.ToPoints(), source.Height.ToPoints() - 1, source.Height.ToPoints() + 1);
            Assert.Equal(ExcelDrawingPlacement.MoveAndSize, picture.Placement);
        }

        [Fact]
        public void APictureFarDownTheSheetKeepsItsRowsWhenAnOffsetPointsOutsideItsCell() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddImage("C20000:D20001", CreateImage(20, 10), new ExcelImageOptions { OffsetX = OfficeLength.Pixels(-10) });

            using ExcelDocument saved = SaveAsXls(document);
            ExcelImage picture = Assert.Single(saved.Sheets[0].Images);
            Assert.Equal((20000, 2, 20002), (picture.RowIndex, picture.ColumnIndex, picture.ToRowIndex));
        }

        [Fact]
        public void APictureThatDoesNotResizeWithItsCellsKeepsItsSize() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelImage source = sheet.AddImage("B2:C4", CreateImage(20, 10), new ExcelImageOptions { Placement = ExcelDrawingPlacement.MoveOnly });
            double width = source.Width.ToPoints(), height = source.Height.ToPoints();
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(30));
            sheet.RowHeight(3, OfficeLength.Points(45));

            using ExcelDocument saved = SaveAsXls(document);
            ExcelImage picture = Assert.Single(saved.Sheets[0].Images);
            Assert.InRange(picture.Width.ToPoints(), width - 1, width + 1);
            Assert.InRange(picture.Height.ToPoints(), height - 1, height + 1);
            Assert.Equal(ExcelDrawingPlacement.MoveOnly, picture.Placement);
        }

        [Fact]
        public void HiddenUnlockedAndHeavilyCroppedPicturesStayThatWay() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddImage(1, 1, CreateImage(20, 10), new ExcelImageOptions { Name = "Secret" }).Crop = new OfficeImageSourceCrop(0.1, 0, 0.89999, 0);
            sheet.AddImage(9, 1, CreateImage(10, 20), new ExcelImageOptions { Name = "Shown" });
            using ExcelDocument hidden = EditDrawing(document, "name=\"Secret\"", "name=\"Secret\" hidden=\"1\"");
            using ExcelDocument source = EditDrawing(hidden, @"<xdr:clientData\s*/>(?=.*Shown)", "<xdr:clientData fLocksWithSheet=\"0\" fPrintsWithSheet=\"0\"/>");

            using ExcelDocument saved = SaveAsXls(source);
            using var archive = new ZipArchive(new MemoryStream(saved.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
            using Stream drawing = archive.Entries.Single(item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal)).Open();
            XDocument xml = XDocument.Load(drawing);
            Assert.Equal(new[] { ("0", "0"), (null, null) }, xml.Descendants().Where(element => element.Name.LocalName == "clientData")
                .Select(element => ((string?)element.Attribute("fLocksWithSheet"), (string?)element.Attribute("fPrintsWithSheet"))));
            Assert.Equal(0.89999, saved.Sheets[0].Images[0].Crop.Right, 4);
            Assert.Equal(new[] { ("Secret", true), ("Shown", false) }, xml.Descendants()
                .Where(element => element.Name.LocalName == "cNvPr")
                .Select(element => ((string)element.Attribute("name")!, (string?)element.Attribute("hidden") is "1" or "true")));
        }

        [Fact]
        public void ALongAlternativeTextKeepsTheFirstPictureAndTheShapesAfterIt() {
            string text = string.Concat(Enumerable.Range(0, 1000).Select(number => $"Word {number} "));
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddImage(3, 2, CreateImage(20, 10), new ExcelImageOptions { Name = "First", AltText = text });
            sheet.AddImage(9, 4, CreateImage(10, 20), new ExcelImageOptions { Name = "Second" });
            sheet.AddComment(6, 1, "Beside the pictures");

            using ExcelDocument saved = SaveAsXls(document);
            Assert.Equal(new[] { ("First", text, 3, 2), ("Second", "", 9, 4) },
                saved.Sheets[0].Images.Select(image => (image.Name, image.AltText, image.RowIndex, image.ColumnIndex)));
            ExcelCommentInfo comment = Assert.Single(saved.Sheets[0].GetComments());
            Assert.Equal((6, 1), (comment.Row, comment.Column));
        }

        [Theory]
        [InlineData("title")]
        [InlineData("decorative")]
        [InlineData("tile")]
        [InlineData("stretch")]
        [InlineData("too wide")]
        [InlineData("before the first cell")]
        [InlineData("locked in place")]
        [InlineData("linked")]
        public void PictureDetailsXlsLacksAreReported(string detail) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelImage picture = document.AddSheet("Data").AddImage(1, 1, CreateImage(20, 10), detail switch {
                "too wide" => new ExcelImageOptions { Width = OfficeLength.Pixels(100000) },
                "before the first cell" => new ExcelImageOptions { OffsetX = OfficeLength.Pixels(-10) },
                _ => null
            });
            if (detail == "title") picture.AltTextTitle = "Map";
            if (detail == "decorative") picture.Decorative = true;
            using ExcelDocument? edited = detail == "locked in place" ? EditDrawing(document, "<a:picLocks ", "<a:picLocks noMove=\"1\" ")
                : detail == "linked" ? EditDrawing(document, "r:embed=\"", "r:link=\"rId99\" r:embed=\"")
                : detail is "tile" or "stretch" ? EditDrawing(document, @"<a:stretch(\s[^>]*)?(/>|>.*?</a:stretch>)", detail == "tile" ? "<a:tile xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'/>"
                    : "<a:stretch xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:fillRect l=\"10000\"/></a:stretch>") : null;

            OfficeConversionReport? report = null;
            byte[] xls = (edited ?? document).ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value });
            Assert.Equal(OfficeConversionLossKind.Approximation,
                Assert.Single(report!.Diagnostics, diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None).LossKind);
            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(xls));
            Assert.Single(saved.Sheets[0].Images);
        }

        [Fact]
        public void CommentsLeftOutTakeNoRoomFromPictures() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= 1024; row++) sheet.AddComment(row, 1, "Note");
            sheet.AddImage(1, 3, CreateImage(20, 10));

            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(
                document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report })));
            Assert.Empty(saved.Sheets[0].GetComments());
            Assert.Single(saved.Sheets[0].Images);
        }

        [Fact]
        public void PicturesInFormatsXlsLacksKeepTheirPixels() {
            byte[] gif = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Images", "Gif", "exiftool-xmp.gif"));
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddImage(1, 1, gif, new ExcelImageOptions { ContentType = "image/gif" });

            using ExcelDocument saved = SaveAsXls(document);
            ExcelImage picture = Assert.Single(saved.Sheets[0].Images);
            Assert.Equal("image/png", picture.ContentType);
            Assert.Equal(OfficeRasterImageDecoder.Decode(gif).GetPixels(), OfficeRasterImageDecoder.Decode(picture.ToBytes()).GetPixels());
        }

        [Fact]
        public void VectorPicturesAreSavedAsTheirImageAndReported() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddImage(1, 1, Encoding.UTF8.GetBytes(
                "<svg xmlns='http://www.w3.org/2000/svg' width='40' height='30'><rect width='40' height='30' fill='red'/></svg>"));

            OfficeConversionReport? report = null;
            byte[] xls = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value });
            Assert.Equal(OfficeConversionLossKind.Approximation,
                Assert.Single(report!.Diagnostics, diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None).LossKind);
            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(xls));
            Assert.Equal("image/png", Assert.Single(saved.Sheets[0].Images).ContentType);
        }

        private static ExcelDocument EditDrawing(ExcelDocument document, string pattern, string replacement) {
            var package = new MemoryStream();
            byte[] bytes = document.ToBytes();
            package.Write(bytes, 0, bytes.Length);
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                string changed = Regex.Replace(xml, pattern, replacement, RegexOptions.Singleline);
                Assert.NotEqual(xml, changed);
                using var writer = new StreamWriter(entry.Open());
                writer.BaseStream.SetLength(0);
                writer.Write(changed);
            }
            package.Position = 0;
            return ExcelDocument.Load(package);
        }

        private static ExcelDocument SaveAsXls(ExcelDocument document) =>
            ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

        // Noise, so that the compressed image keeps its size.
        private static byte[] CreateImage(int width, int height) {
            var image = new OfficeRasterImage(width, height);
            uint state = 12345;
            for (int y = 0; y < height; y++) {
                for (int x = 0; x < width; x++) {
                    state = unchecked(state * 1664525U + 1013904223U);
                    image.SetPixel(x, y, OfficeColor.FromRgb((byte)(state >> 24), (byte)(state >> 16), (byte)(state >> 8)));
                }
            }
            return OfficePngWriter.Encode(image);
        }
    }
}
