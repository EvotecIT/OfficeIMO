using OfficeIMO.Access;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessEmbeddedImageTests {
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
            Assert.Equal(bytes, Assert.Single(node.Properties).Payload.GetBytes());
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
                Assert.Equal(changed, Assert.Single(node.Properties).Payload.GetBytes());
            }
        }
    }
}
