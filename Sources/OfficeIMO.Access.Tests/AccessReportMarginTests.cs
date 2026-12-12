namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessReportMarginTests {
        private static AccessDocument Load(string file) =>
            AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", file));

        [Fact]
        public void SavedMarginsPreserveCallerPaperAndRequirePrintableSpace() {
            using var document = Load("Application/objects-ace12.accdb");
            var report = Assert.Single(document.Reports);
            var page = report.ReadPageSettings(16840, 11908);
            Assert.Equal((16840, 11908), (page.Width, page.Height));
            Assert.Equal((360, 360, 360, 360), (page.LeftMargin, page.TopMargin, page.RightMargin, page.BottomMargin));
            Assert.Throws<ArgumentOutOfRangeException>("width", () => report.ReadPageSettings(720, 1000));
            Assert.Throws<ArgumentOutOfRangeException>("height", () => report.ReadPageSettings(1000, 720));
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].ReadPageSettings(1000, 1000));
        }

        [Fact]
        public void DistinctMarginsKeepTheirEdgesAndInvalidRecordsFailClosed() {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            var root = report.Definition!;
            var data = new byte[56];
            void SetMargins(int left, int top, int right, int bottom) {
                using var writer = new BinaryWriter(new MemoryStream(data));
                writer.Write(left);
                writer.Write(top);
                writer.Write(right);
                writer.Write(bottom);
                var properties = root.Properties.Select(p => p.NativeCode == 189
                    ? new AccessDesignerProperty(p.NativeId, p.NativeCode, p.NativeType, p.NativeDefaultWidth, data, null, 0, 0)
                    : p).ToArray();
                report.Definition = new AccessDesignerNode(root.NativeKind, properties, root.Children.ToArray());
            }

            SetMargins(120, 240, 360, 480);
            var page = report.ReadPageSettings(481, 721);
            Assert.Equal((120, 240, 360, 480), (page.LeftMargin, page.TopMargin, page.RightMargin, page.BottomMargin));
            SetMargins(120, -1, 360, 480);
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings(481, 721));
            SetMargins(int.MaxValue, 0, 1, 0);
            Assert.Throws<ArgumentOutOfRangeException>("width", () => report.ReadPageSettings(int.MaxValue, 721));
        }

        [Theory]
        [InlineData("Designer/designer-ace12.accdb")] // The stored profile is ACE 14.
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Designer/designer-jet4.mdb")]
        public void UnsupportedReportsNeverFallBackToPrinterDefaults(string file) {
            using var document = Load(file);
            Assert.Throws<NotSupportedException>(() => document.Reports[0].ReadPageSettings(11908, 16840));
        }
    }
}
