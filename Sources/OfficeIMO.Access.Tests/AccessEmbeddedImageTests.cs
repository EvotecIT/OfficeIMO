using OfficeIMO.Access;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessEmbeddedImageTests {
        [Fact]
        public void ImagesWithAColorProfileAreEmbeddedInSrgb() {
            byte[] profile = File.ReadAllBytes(AccessTestFiles.ColorProfile());
            var picture = new OfficeRasterImage(2, 2, OfficeColor.FromRgb(230, 60, 40)) { Metadata = new OfficeImageMetadata { IccProfile = profile } };
            OfficeRasterImage shown = OfficeRasterImage.Load(picture.ToBytes(OfficeImageExportFormat.Bmp));
            using var model = AccessDocument.Create();
            var form = model.Forms.Add("Form", new AccessDesign("Product").EmbeddedImage("Photo", picture, 200, 300));

            Assert.True(form.Definition!.Children.Single().Children.Single(n => n.Name == "Photo").TryDecodeEmbeddedImage(out var image));

            Assert.NotEqual(picture.GetPixels(), image!.GetPixels());
            Assert.Equal(shown.GetPixels(), image.GetPixels());
        }

        [Fact]
        public void NewImagesRoundTripThroughFormsReportsAndLayoutEdits() {
            using var model = AccessDocument.Create();
            var raster = new OfficeRasterImage(5, 3);
            var layout = new AccessDesign("Product");
            Assert.Throws<ArgumentException>(() => layout.EmbeddedImage("Photo", raster, 200, 300));
            for (int y = 0; y < 3; y++)
                for (int x = 0; x < 5; x++)
                    raster.SetPixel(x, y, OfficeColor.FromRgb((byte)(30 * x), (byte)(100 * y), 120));
            var expected = raster.GetPixels();
            layout.EmbeddedImage("Photo", raster, 200, 300);
            raster.SetPixel(0, 0, OfficeColor.White);
            var form = model.Forms.Add("ProductForm", layout);
            model.Reports.Add("ProductReport", layout);
            form.EditLayout(edit => edit.Label("Title", "Products", 500, 300, 2000, 300));
            using var output = new MemoryStream();
            model.Save(output);
            output.Position = 0;
            using var reopened = AccessDocument.Load(output);
            var savedForm = reopened.Forms["ProductForm"];
            var photo = savedForm.Definition!.Children.Single().Children.Single(n => n.Name == "Photo");
            Assert.True(photo.TryDecodeEmbeddedImage(out var image));
            Assert.Equal(expected, image!.GetPixels());
            void Check(OfficeDrawing drawing, double x, double y) {
                var picture = Assert.Single(drawing.Images);
                var rect = picture.Projection.Placement;
                Assert.Equal(x, rect.X);
                Assert.Equal(y, rect.Y);
                Assert.Equal(3.75, rect.Width);
                Assert.Equal(2.25, rect.Height);
                Assert.Equal(expected, OfficeRasterImageDecoder.Decode(picture.Bytes).GetPixels());
            }
            Check(savedForm.CreateFormPreview(), 10, 15);
            var report = reopened.Reports["ProductReport"];
            Check(report.CreateUnboundReportPage(new AccessReportPageSettings(12000, 15000, 200, 100, 200, 100)).CreateDrawing(), 20, 20);
            Assert.Throws<ArgumentException>(() => report.Controls["Photo"].ReplaceImage(new OfficeRasterImage(6, 3)));
            Assert.Throws<KeyNotFoundException>(() => report.Controls["Missing"].ReplaceImage(raster));
            Assert.Throws<OperationCanceledException>(() => report.ReplaceEmbeddedImage("Photo", raster, new CancellationToken(true)));
            Assert.False(reopened.IsModified);
            using (reopened.BeginUpdate()) {
                report.Controls["Photo"].ReplaceImage(raster);
                var edited = report.Definition!.Children.Single().Children.Single();
                Assert.True(edited.TryDecodeEmbeddedImage(out var changed));
                Assert.Equal(raster.GetPixels(), changed!.GetPixels());
            }
            Assert.False(reopened.IsModified);
            Check(report.CreateUnboundReportPage(new AccessReportPageSettings(12000, 15000, 200, 100, 200, 100)).CreateDrawing(), 20, 20);
            savedForm.EditLayout(edit => edit.RemoveControl("Photo"));
            Assert.Empty(savedForm.CreateFormPreview().Images);
            using var jet = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb });
            Assert.Throws<NotSupportedException>(() => jet.Forms.Add("ProductForm", layout));
            Assert.Empty(jet.Forms);
        }

        [Fact]
        public void MovingAnImagePreservesItsPixelsAndConstrainsTheSurroundingLayout() {
            using var model = AccessDocument.Create();
            var raster = new OfficeRasterImage(3, 2);
            for (int y = 0; y < 2; y++)
                for (int x = 0; x < 3; x++)
                    raster.SetPixel(x, y, x == y ? OfficeColor.White : OfficeColor.FromRgb(10, 30, 70));
            var design = new AccessDesign("Product", 1500, 900).EmbeddedImage("Photo", raster, 10, 20);
            var form = model.Forms.Add("Editor", design);
            var report = model.Reports.Add("Listing", design);
            long revision = model.Revision;
            using (model.BeginUpdate()) {
                form.Controls["Photo"].Bounds = Bounds(300, 400, 45, 30);
                Assert.Equal(15, Assert.Single(form.CreateFormPreview().Images).Projection.Placement.X);
            }
            Assert.Equal(revision, model.Revision);
            Assert.Equal(0.5, Assert.Single(form.CreateFormPreview().Images).Projection.Placement.X);
            foreach (var host in new[] { form, report }) {
                Assert.Throws<ArgumentException>(() => host.Controls["Photo"].Bounds = Bounds(0, 0, 60, 30));
                Assert.Throws<ArgumentException>(() => host.Controls["Photo"].Bounds = Bounds(0, 0, 45, 45));
                host.Controls["Photo"].Bounds = Bounds(600, 240, 45, 30);
                Assert.Throws<ArgumentOutOfRangeException>(() => host.Width = Twips(644));
                Assert.Throws<ArgumentOutOfRangeException>(() => host.Sections[AccessSection.Detail].Height = Twips(269));
                host.Width = Twips(645);
                host.Sections[AccessSection.Detail].Height = Twips(270);
            }
            using var output = new MemoryStream();
            model.Save(output);
            output.Position = 0;
            using var saved = AccessDocument.Load(output);
            foreach (var host in new[] { saved.Forms["Editor"], saved.Reports["Listing"] }) {
                var section = Assert.Single(host.Definition!.Children);
                var image = Assert.Single(section.Children);
                Assert.Equal(645, host.Definition.WidthTwips);
                Assert.Equal(270, section.HeightTwips);
                Assert.Equal(600, image.LeftTwips);
                Assert.Equal(240, image.TopTwips);
                Assert.True(image.TryDecodeEmbeddedImage(out var pixels));
                Assert.Equal(raster.GetPixels(), pixels!.GetPixels());
            }
        }

        [Fact]
        public void BitmapBudgetAppliesAcrossControlsAndRemovalReleasesIt() {
            using var model = AccessDocument.Create();
            var raster = new OfficeRasterImage(512, 512);
            for (int y = 0; y < raster.Height; y++)
                for (int x = 0; x < raster.Width; x++)
                    raster.SetPixel(x, y, OfficeColor.White);
            var layout = new AccessDesign("Product", 18000, 8000).EmbeddedImage("Photo", raster, 0, 0);
            Assert.Throws<NotSupportedException>(() => layout.EmbeddedImage("Other", raster, 8000, 0));
            layout.RemoveControl("Photo").EmbeddedImage("Other", raster, 8000, 0);
            var form = model.Forms.Add("ProductForm", layout);
            Assert.Equal("Other", form.Definition!.Children.Single().Children.Single().Name);
        }

        private static byte[] Indexed(int depth, int trailer = 0) {
            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output);
            int colors = 1 << depth;
            writer.Write(40);
            writer.Write(3);
            writer.Write(2);
            writer.Write((short)1);
            writer.Write((short)depth);
            writer.Write(0);
            writer.Write(8);
            writer.Write(3780);
            writer.Write(3780);
            writer.Write(depth == 4 ? colors : 0);
            writer.Write(colors);
            for (int i = 0; i < colors; i++)
                writer.Write(new byte[] { (byte)i, 20, 30, 42 });
            // Bottom row first. The unused nibble and padding must not become pixels.
            writer.Write(depth == 4 ? new byte[] { 0x34, 0x5f, 99, 99, 0xf1, 0x2f, 99, 99 }
                : new byte[] { 3, 4, 5, 99, 255, 1, 2, 99 });
            writer.Write(new byte[trailer]);
            return output.ToArray();
        }

        [Theory]
        [InlineData(4)]
        [InlineData(8)]
        public void IndexedPicturesRequireCompletePalettesAndRows(int depth) {
            var bytes = Indexed(depth, depth == 4 ? 44 : 0);
            Assert.True(Read(bytes).TryDecodeEmbeddedImage(out var image));
            for (int i = 0; i < 6; i++)
                Assert.Equal(OfficeColor.FromRgb(30, 20, (byte)(i == 0 ? (1 << depth) - 1 : i)), image!.GetPixel(i % 3, i / 3));
            Assert.False(Read(Indexed(depth).Take(47 + (4 << depth)).ToArray()).TryDecodeEmbeddedImage(out _));
            Assert.False(Read(Indexed(depth, depth == 4 ? 48 : 4)).TryDecodeEmbeddedImage(out _));
            foreach (int index in new[] { 7, 11, 16, 20, 32, 39 }) {
                var changed = (byte[])bytes.Clone();
                changed[index] ^= 1;
                Assert.False(Read(changed).TryDecodeEmbeddedImage(out _));
            }
        }

        [Theory]
        [InlineData(4)]
        [InlineData(8)]
        public void IndexedPicturesRenderWithoutAllowingTrueColorOverwrites(int depth) {
            using var model = AccessDocument.Create();
            var raster = new OfficeRasterImage(3, 2, OfficeColor.White);
            var layout = new AccessDesign("Product").EmbeddedImage("Photo", raster, 200, 300);
            model.Forms.Add("ProductForm", layout);
            model.Reports.Add("ProductReport", layout);
            using var saved = new MemoryStream();
            model.Save(saved);
            saved.Position = 0;
            using var copy = AccessDocument.Load(saved);
            var indexed = Indexed(depth);
            var changes = new Dictionary<string, byte[]>();
            foreach (var host in copy.Forms.Concat(copy.Reports)) {
                var photo = host.Definition!.Children.Single().Children.Single();
                var prop = photo.Properties.Single(p => p.NativeCode == 188);
                var blob = host.Streams.Single(s => s.Path.EndsWith("/Blob", StringComparison.Ordinal));
                var bytes = blob.Payload.ToBytes();
                changes[blob.Path] = bytes.Take(prop.PayloadOffset - 4).Concat(BitConverter.GetBytes(indexed.Length))
                    .Concat(indexed).Concat(bytes.Skip(prop.PayloadOffset + prop.Payload.Length)).ToArray();
            }
            using var output = new MemoryStream();
            copy.NativeDatabase!.BuildApplicationStreamReplacement(changes, 16 * 1024 * 1024, default).Write(output, default);
            output.Position = 0;
            using var reopened = AccessDocument.Load(output);
            Assert.True(Read(indexed).TryDecodeEmbeddedImage(out var expected));
            void Check(OfficeDrawing drawing) => Assert.Equal(expected!.GetPixels(),
                OfficeRasterImageDecoder.Decode(Assert.Single(drawing.Images).Bytes).GetPixels());
            var form = reopened.Forms["ProductForm"];
            Check(form.CreateFormPreview());
            Check(reopened.Reports["ProductReport"].CreateUnboundReportPage(
                new AccessReportPageSettings(12000, 15000, 200, 100, 200, 100)).CreateDrawing());
            Assert.Throws<NotSupportedException>(() => form.Controls["Photo"].ReplaceImage(raster));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(edit => edit.RemoveControl("Photo")));
            Assert.False(reopened.IsModified);
        }

        private static byte[] Bitmap(bool trailer) {
            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output);
            writer.Write(40);
            writer.Write(2);
            writer.Write(2);
            writer.Write((short)1);
            writer.Write((short)24);
            writer.Write(0);
            writer.Write(trailer ? 18 : 16);
            writer.Write(3780);
            writer.Write(3780);
            writer.Write(0L);
            // Bottom-up BGR, two padding bytes per row.
            writer.Write(new byte[] { 255, 0, 0, 255, 255, 255, 0, 0, 0, 0, 255, 0, 255, 0, 0, 0 });
            if (trailer) writer.Write((short)0);
            return output.ToArray();
        }

        private static AccessDesignerNode Read(byte[] data, ushort kind = 103, int copies = 1) {
            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output);
            writer.Write((short)21);
            writer.Write((short)20);
            writer.Write(0);
            writer.Write(kind);
            for (int i = 0; i < copies; i++) {
                writer.Write(223);
                writer.Write((short)188);
                writer.Write(11);
                writer.Write(0xffff0000u);
                writer.Write(data.Length);
                writer.Write(data);
            }
            writer.Write(253);
            return AccessNativeDesigner.Read(output.ToArray(), 10, default)!;
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void EmbeddedBitmapPreservesOrientationChannelsAndOriginalBytes(bool trailer) {
            var bytes = Bitmap(trailer);
            var node = Read(bytes);
            Assert.True(node.TryDecodeEmbeddedImage(out var image));
            Assert.Equal(2, image!.Width);
            Assert.Equal(2, image.Height);
            Assert.Equal(OfficeColor.FromRgb(255, 0, 0), image.GetPixel(0, 0));
            Assert.Equal(OfficeColor.FromRgb(0, 255, 0), image.GetPixel(1, 0));
            Assert.Equal(OfficeColor.FromRgb(0, 0, 255), image.GetPixel(0, 1));
            Assert.Equal(OfficeColor.White, image.GetPixel(1, 1));
            image.SetPixel(0, 0, OfficeColor.White);
            Assert.Equal(bytes, Assert.Single(node.Properties).Payload.ToBytes());
            Assert.Throws<OperationCanceledException>(() => node.TryDecodeEmbeddedImage(out _, new CancellationToken(true)));
        }

        [Fact]
        public void AmbiguousAndMalformedPicturesRemainOpaque() {
            var bytes = Bitmap(true);
            Assert.False(Read(bytes, 104).TryDecodeEmbeddedImage(out _));
            Assert.False(Read(bytes, copies: 2).TryDecodeEmbeddedImage(out _));
            foreach (int index in new[] { 0, 7, 11, 12, 14, 16, 20, 32, 36, bytes.Length - 1 }) {
                var changed = (byte[])bytes.Clone();
                changed[index] ^= 1;
                var node = Read(changed);
                Assert.False(node.TryDecodeEmbeddedImage(out _));
                Assert.Equal(changed, Assert.Single(node.Properties).Payload.ToBytes());
            }
        }
    }
}
